# -*- coding: utf-8 -*-
"""
report_layout_export.py -- export the ORIGINAL xlsx report grid (every cell,
including matrices like CARGO OPERATION 20'/40' quantities that the field
parser misses) into per-vessel encrypted files for the fuel report's
Report Explorer.

Design:
  - For each parsed report in reports.db, open its archived xlsx, take the
    main sheet (first sheet that is not a code-list reference), and serialize
    a SPARSE grid: only non-empty cells [row, col, value] + merged ranges.
    Preserves the exact original layout so nothing is lost to parsing.
  - One encrypted file per vessel key: report_layout/<KEY>.enc (AES /
    CryptoJS-compatible, SAME password as the page -> browser can decrypt).
  - Plaintext manifest.json lists vessels + report counts (no prices).
  - Incremental: a vessel file is rewritten only when its signature changes
    (report count + last collected_at). reports.db + archive stay local.
  - Links to Report Explorer rows by (id, rt), same as report_fields_export.

Run (from repo root):
  python report_layout_export.py              # incremental
  python report_layout_export.py --force      # rebuild every vessel
  python report_layout_export.py --limit N    # only newest N reports (test)
"""
import argparse
import json
import os
import re
import sqlite3
import sys
import warnings
from collections import defaultdict
from datetime import datetime, date

warnings.filterwarnings("ignore")

HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "rob_data", "reports.db")
OUT_DIR = os.path.join(HERE, "report_layout")
STATE = os.path.join(OUT_DIR, ".state.json")
MANIFEST = os.path.join(OUT_DIR, "manifest.json")
PASSWORD = "CUL1234"   # same as rob_refresh.PASSWORD -- required for browser decrypt


def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


CODE_ALIAS = {"EVHA": "THMY"}


def key_for(code, vessel):
    c = (code or "").strip()
    if c and re.fullmatch(r"[A-Za-z0-9_-]+", c):
        key = c.upper()
        return CODE_ALIAS.get(key, key)
    return norm(vessel) or "UNKNOWN"


def load_encryptor():
    sys.path.insert(0, HERE)
    import rob_refresh as R
    return R.cryptojs_encrypt


def cellval(v):
    """Turn an openpyxl cell value into a compact JSON scalar/string."""
    if v is None:
        return None
    if isinstance(v, datetime):
        s = v.strftime("%Y-%m-%d %H:%M:%S")
        return s if not s.endswith(" 00:00:00") else v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v if isinstance(v, (int, float)) else str(v)


def col_to_idx(ref):
    """'AB12' -> (col_index_1based, row_index_1based)."""
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + (ord(ch) - 64)
    return col, int(m.group(2))


def ref_to_rc(ref):
    """'A1:C3' -> (r1,c1,r2,c2); single cell 'B2' -> (2,2,2,2)."""
    parts = ref.split(":")
    c1, r1 = col_to_idx(parts[0])
    if len(parts) == 1:
        return r1, c1, r1, c1
    c2, r2 = col_to_idx(parts[1])
    return r1, c1, r2, c2


def read_merges_from_xml(path, sheet_index, sheetname):
    """Read merged-cell ranges straight from the xlsx zip XML (fast, no 2nd load)."""
    import zipfile
    merges = []
    try:
        z = zipfile.ZipFile(path)
        # find the sheet xml for our sheet via workbook order (sheetN.xml)
        xmlname = "xl/worksheets/sheet%d.xml" % (sheet_index + 1)
        if xmlname not in z.namelist():
            z.close()
            return merges
        xml = z.read(xmlname).decode("utf-8", errors="replace")
        z.close()
        m = re.search(r"<mergeCells[^>]*>(.*?)</mergeCells>", xml, re.S)
        if m:
            for ref in re.findall(r'ref="([A-Z0-9:]+)"', m.group(1)):
                try:
                    merges.append(list(ref_to_rc(ref)))
                except Exception:
                    pass
    except Exception:
        pass
    return merges


def read_grid(path):
    """Return (cells, merges, maxr, maxc, sheetname) for the report's main sheet."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheets = [s for s in wb.worksheets if "code list" not in s.title.lower()]
    sheet_index = 0
    if sheets:
        ws = sheets[0]
        sheet_index = wb.worksheets.index(ws)
    else:
        ws = wb.worksheets[0]
    cells = []
    maxr = maxc = 0
    # limit columns: real reports use <= 12 cols; some sheets falsely report 5841.
    for r, row in enumerate(ws.iter_rows(max_col=20, values_only=True), 1):
        for cidx, v in enumerate(row, 1):
            if v is None or not str(v).strip():
                continue
            val = cellval(v)
            if val is None or (isinstance(val, str) and not val.strip()):
                continue
            cells.append([r, cidx, val])
            if r > maxr:
                maxr = r
            if cidx > maxc:
                maxc = cidx
    sheetname = ws.title
    wb.close()
    merges = read_merges_from_xml(path, sheet_index, sheetname)
    return cells, merges, maxr, maxc, sheetname


def _idx_col(n):
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true", help="rebuild every vessel file")
    ap.add_argument("--limit", type=int, default=0, help="only newest N reports (test)")
    args = ap.parse_args()

    if not os.path.exists(DB):
        print("reports.db not found:", DB)
        return
    encrypt = load_encryptor()
    os.makedirs(OUT_DIR, exist_ok=True)
    state = {}
    if os.path.exists(STATE):
        try:
            state = json.load(open(STATE, encoding="utf-8"))
        except Exception:
            state = {}

    c = sqlite3.connect(DB)
    q = ("SELECT mail_id, received, subject, report_type, vessel, code, "
         "coalesce(file_path,''), coalesce(collected_at,'') FROM reports "
         "WHERE parsed_at IS NOT NULL AND file_path!='' ORDER BY received DESC")
    if args.limit:
        q += " LIMIT %d" % args.limit
    reps = c.execute(q).fetchall()
    c.close()

    by_key = defaultdict(list)
    for mid, received, subject, rtype, vessel, code, fp, collected in reps:
        if not os.path.exists(fp):
            continue
        k = key_for(code, vessel)
        if k == "UNKNOWN":
            continue
        by_key[k].append({
            "id": mid[:10], "mid": mid, "fp": fp,
            "rt": (received or "")[:19], "ty": (rtype or "").strip(),
            "su": (subject or "")[:90], "v": vessel or "",
            "collected": collected,
        })

    manifest = {"updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "vessels": {}, "kind": "layout"}
    new_state = {}
    changed = 0
    total_reports = 0
    total_cells = 0
    for key in sorted(by_key):
        rows = by_key[key]
        n = len(rows)
        last_collected = max((r["collected"] for r in rows), default="")
        sig = "%d|%s" % (n, last_collected)
        out_path = os.path.join(OUT_DIR, key + ".enc")
        force = args.force or state.get(key) != sig or not os.path.exists(out_path)
        if not force:
            # still need manifest entry from existing file size
            manifest["vessels"][key] = {"v": rows[0]["v"], "n": n,
                                        "kb": round(os.path.getsize(out_path) / 1024, 1)}
            new_state[key] = sig
            total_reports += n
            continue

        reports = []
        vessel_name = ""
        keycells = 0
        for r in rows:
            if not vessel_name:
                vessel_name = r["v"]
            try:
                cells, merges, maxr, maxc, sheet = read_grid(r["fp"])
            except Exception as e:
                print("  [WARN] grid failed %s: %s" % (r["id"], str(e)[:60]))
                cells, merges, maxr, maxc, sheet = [], [], 0, 0, ""
            keycells += len(cells)
            reports.append({
                "id": r["id"], "rt": r["rt"], "ty": r["ty"], "su": r["su"],
                "sh": sheet, "g": cells, "m": merges,
                "r": maxr, "c": maxc,
            })
        payload = {
            "code": key, "vessel": vessel_name, "count": len(reports),
            "updated": max([x["rt"] for x in reports], default=""),
            "reports": reports,
        }
        enc = encrypt(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), PASSWORD)
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(enc)
        manifest["vessels"][key] = {"v": vessel_name, "n": len(reports),
                                    "kb": round(len(enc) / 1024, 1)}
        new_state[key] = sig
        changed += 1
        total_reports += len(reports)
        total_cells += keycells
        print("  %-10s %4d reports %6d cells -> %-10s (%6.0f KB)"
              % (key, len(reports), keycells, key + ".enc", len(enc) / 1024))

    # If nothing was rewritten, keep the previous manifest bytes identical so
    # daily runs with no new reports produce ZERO git changes (no noisy commit).
    if changed == 0 and os.path.exists(MANIFEST):
        try:
            old = json.load(open(MANIFEST, encoding="utf-8"))
            manifest["updated"] = old.get("updated", manifest["updated"])
        except Exception:
            pass
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, separators=(",", ":"))
    with open(STATE, "w", encoding="utf-8") as f:
        json.dump(new_state, f, ensure_ascii=False)
    print("DONE: %d vessels (%d rewritten), %d reports, %d cells, %d .enc files%s"
          % (len(manifest["vessels"]), changed, total_reports, total_cells,
             len(manifest["vessels"]), " [LIMIT %d]" % args.limit if args.limit else ""))


if __name__ == "__main__":
    main()
