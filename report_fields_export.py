# -*- coding: utf-8 -*-
"""
report_fields_export.py -- export ALL fields of ALL reports into per-vessel
encrypted data files for the fuel report's Report Explorer (scheme B).

Design:
  - One encrypted file per vessel key: report_fields/<KEY>.enc
    (AES / CryptoJS-compatible, SAME password as the page -> the browser can
    decrypt with the existing unlock logic).
  - A small plaintext manifest.json lists which vessels have data (no prices).
  - Incremental: a vessel file is rewritten only when its signature changes
    (report count + last collected_at), so daily runs only touch vessels that
    got new mail -- no big daily upload.
  - reports.db + archive stay local / gitignored; only these small encrypted
    .enc files are committed so GitHub Pages can serve them.

Run (from repo root):
  python report_fields_export.py            # incremental export
  python report_fields_export.py --force    # rebuild every vessel file
"""
import argparse
import json
import os
import re
import sqlite3
import sys
from collections import defaultdict
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "rob_data", "reports.db")
OUT_DIR = os.path.join(HERE, "report_fields")
STATE = os.path.join(OUT_DIR, ".state.json")
MANIFEST = os.path.join(OUT_DIR, "manifest.json")
PASSWORD = "CUL1234"   # same as rob_refresh.PASSWORD -- required for browser decrypt


def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


# Renamed vessels: merge old code into the current one so history stays
# continuous (matches the ROB page convention, e.g. EVERLASTING HARVEST -> THE HARMONY).
CODE_ALIAS = {"EVHA": "THMY"}


def key_for(code, vessel):
    """Stable file key: prefer code; fall back to normalized vessel name."""
    c = (code or "").strip()
    if c and re.fullmatch(r"[A-Za-z0-9_-]+", c):
        key = c.upper()
        return CODE_ALIAS.get(key, key)
    return norm(vessel) or "UNKNOWN"


def load_encryptor():
    sys.path.insert(0, HERE)
    import rob_refresh as R
    return R.cryptojs_encrypt


def chunks(lst, n):
    for i in range(0, len(lst), n):
        yield lst[i:i + n]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true", help="rebuild every vessel file")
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

    # ---- load every parsed report once, group by stable key ----
    reps = c.execute(
        "SELECT mail_id, received, subject, report_type, vessel, code, "
        "coalesce(collected_at,'') FROM reports WHERE parsed_at IS NOT NULL "
        "ORDER BY received DESC"
    ).fetchall()
    by_key = defaultdict(list)
    for mid, received, subject, rtype, vessel, code, collected in reps:
        k = key_for(code, vessel)
        if k == "UNKNOWN":
            continue
        by_key[k].append({
            "id": mid[:10], "mid": mid,
            "rt": (received or "")[:19], "ty": (rtype or "").strip(),
            "su": (subject or "")[:90], "v": vessel or "",
            "collected": collected,
        })

    # ---- load all field rows once, index by mail_id ----
    fields_by_mid = defaultdict(list)
    for mid, field, vt, vn, stage, label, unit in c.execute(
        "SELECT mail_id, field, coalesce(value_text,''), coalesce(value_num,''), "
        "coalesce(stage,''), coalesce(label,''), coalesce(unit,'') FROM fields"
    ):
        v = vn if vn != "" else vt
        if v == "":
            continue
        fields_by_mid[mid].append([field, v, stage, label, unit])
    c.close()

    manifest = {"updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "vessels": {}}
    new_state = {}
    changed = 0
    total_reports = 0
    for key in sorted(by_key):
        rows = by_key[key]
        n = len(rows)
        last_collected = max((r["collected"] for r in rows), default="")
        sig_s = "%d|%s" % (n, last_collected)
        out_path = os.path.join(OUT_DIR, key + ".enc")
        force = args.force or state.get(key) != sig_s or not os.path.exists(out_path)

        if force:
            reports = []
            vessel_name = ""
            for r in rows:
                if not vessel_name:
                    vessel_name = r["v"]
                reports.append({
                    "id": r["id"], "rt": r["rt"], "ty": r["ty"], "su": r["su"],
                    "fl": fields_by_mid.get(r["mid"], []),
                })
            payload = {
                "code": key,
                "vessel": vessel_name,
                "count": len(reports),
                "updated": max([x["rt"] for x in reports], default=""),
                "reports": reports,
            }
            raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
            enc = encrypt(raw, PASSWORD)
            with open(out_path, "w", encoding="ascii") as f:
                f.write(enc)
            changed += 1
            print("  %-18s %4d reports -> %-18s (%.0f KB)" % (key, n, key + ".enc", len(enc) / 1024))

        total_reports += n
        new_state[key] = sig_s
        manifest["vessels"][key] = {
            "v": rows[0]["v"],
            "n": n,
            "kb": round(os.path.getsize(out_path) / 1024, 1) if os.path.exists(out_path) else 0,
        }

    json.dump(new_state, open(STATE, "w", encoding="utf-8"), separators=(",", ":"))
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, separators=(",", ":"))

    # remove stale .enc files (e.g. merged old code EVHA) no longer in manifest
    live = {k + ".enc" for k in manifest["vessels"]}
    removed = []
    for fn in os.listdir(OUT_DIR):
        if fn.endswith(".enc") and fn not in live:
            try:
                os.remove(os.path.join(OUT_DIR, fn)); removed.append(fn)
            except Exception:
                pass
    # drop stale state keys too
    for k in list(new_state):
        if k not in manifest["vessels"]:
            new_state.pop(k, None)
    json.dump(new_state, open(STATE, "w", encoding="utf-8"), separators=(",", ":"))

    n_enc = len([x for x in os.listdir(OUT_DIR) if x.endswith(".enc")])
    print("DONE: %d vessels (%d rewritten), %d reports total, %d .enc files%s"
          % (len(manifest["vessels"]), changed, total_reports, n_enc,
             ("; removed " + ",".join(removed)) if removed else ""))


if __name__ == "__main__":
    main()
