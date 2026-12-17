# -*- coding: utf-8 -*-
"""
ROB sync from ORIGINAL crew report emails (not the 1data.info summary).

Why this exists: the summary emails (servicesc-3@1data.info) miss a large share of
crew reports -- on 2026-10-22 the mailbox held 44 original report emails but the
summary path only refreshed 14 vessels. This script scans the mailbox directly,
matches report emails to fleet vessels, and parses ROB from the Excel attachments.

Design notes (learned the hard way):
  - Use Items.Restrict("[ReceivedTime] >= ...") instead of walking every item.
  - Only KEEP (folder, EntryID) for mails that could actually improve a vessel;
    holding thousands of COM objects triggers "out of memory or system resources".
  - Release COM objects + gc.collect() periodically.
  - Match by longest fleet token to avoid short-name false positives.

Usage:
  python rob_mail_sync.py --days 3            # dry run
  python rob_mail_sync.py --days 3 --apply    # write rob_results.json + rob_history.csv
"""
import argparse
import csv
import datetime
import gc
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rob_refresh as R  # reuse norm / pick_report_attachment / extract_rob

BASE = os.path.dirname(os.path.abspath(__file__))
ROB_DIR = os.path.join(BASE, "rob_data")
RESULTS = os.path.join(ROB_DIR, "rob_results.json")
HISTORY_CSV = os.path.join(ROB_DIR, "rob_history.csv")
SEEN_IDS = os.path.join(ROB_DIR, "rob_mail_seen_ids.json")  # already-parsed mail EntryIDs
SNAP_FIELDS = R.SNAP_FIELDS

MAX_DEPTH = 4
PER_FOLDER_CAP = int(os.environ.get("ROB_FOLDER_CAP", "1200"))
PER_VESSEL = int(os.environ.get("ROB_PER_VESSEL", "60"))   # max report mails kept per vessel in one run


def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def ensure_outlook(max_wait=600):
    """Make sure Outlook is running and the MAPI cache is FULLY synced.

    Only mode >= 700 (cached-connected-full) is safe to scan.  Dispatch can
    succeed while the cache is still syncing (mode=400 right after launch):
    scanning then silently misses most reports (2026-11-09 lost 10 vessels
    this way).  So wait up to max_wait; on timeout exit(2) so the calling
    .bat skips this round instead of pushing half-synced data.
    """
    import subprocess
    import sys
    import time
    import win32com.client

    app = None
    try:
        app = win32com.client.Dispatch("Outlook.Application")
        ns = app.GetNamespace("MAPI")
        try:
            ns.Logon("", "", False, False)
        except Exception:
            pass
    except Exception:
        app = None

    if app is None:
        paths = [
            r"C:\Program Files\Microsoft Office\Root\Office16\OUTLOOK.EXE",
            r"C:\Program Files (x86)\Microsoft Office\Root\Office16\OUTLOOK.EXE",
            r"C:\Program Files\Microsoft Office\Office16\OUTLOOK.EXE",
        ]
        p = next((x for x in paths if os.path.exists(x)), None)
        if not p:
            print("[outlook] unavailable and OUTLOOK.EXE not found")
            sys.exit(2)
        print("[outlook] not running, launching: %s" % p)
        subprocess.Popen([p])

    mode = 0
    t0 = time.time()
    while time.time() - t0 < max_wait:
        try:
            app = win32com.client.Dispatch("Outlook.Application")
            ns = app.GetNamespace("MAPI")
            try:
                ns.Logon("", "", False, False)
            except Exception:
                pass
            try:
                mode = ns.ExchangeConnectionMode or 0
            except Exception:
                mode = 0
            if mode >= 700:
                print("[outlook] ready (mode=%s, %.0fs)" % (mode, time.time() - t0))
                return app, ns
        except Exception:
            pass
        print("[outlook] waiting for sync (mode=%s, %.0fs elapsed) ..." % (mode, time.time() - t0))
        time.sleep(10)

    print("[outlook][SKIP] cache not synced after %.0fs (mode=%s) -> exit 2; next scheduled run will backfill" % (max_wait, mode))
    sys.exit(2)


def walk_folders(f, depth=0, out=None):
    if out is None:
        out = []
    if depth > MAX_DEPTH:
        return out
    try:
        for c in f.Folders:
            out.append(c)
            walk_folders(c, depth + 1, out)
    except Exception:
        pass
    return out


def build_fleet_tokens(results):
    """vessel name / code -> (token, vessel). Longest token wins on match."""
    toks = []
    for r in results:
        v = r.get("vessel") or ""
        if not v:
            continue
        nv = norm(v)
        if len(nv) >= 4:
            toks.append((nv, v))
        c = norm(r.get("code") or "")
        if len(c) >= 5:
            toks.append((c, v))
    toks.sort(key=lambda x: -len(x[0]))
    return toks


def build_sender_map(results):
    """sender email -> vessel (from runtime history; richer than vessel_senders.json)."""
    m = {}
    for r in results:
        s = (r.get("sender") or "").strip().lower()
        if s and "@" in s:
            m[s] = r["vessel"]
    return m


def is_report_att(att_names):
    """Only parse Excel files that actually look like a crew report.

    Filters out terminal sailing reports (TSR.xls), load lists, DG declarations,
    booking reports etc. -- parsing those wastes minutes and never yields ROB.
    """
    up = [a.upper() for a in att_names]
    if any(k in a for k in R.REPORT_KEYS for a in up):
        return True
    return any("CUL" in a and "REPORT" in a for a in up)


def looks_like_report(att_names):
    return any("CUL" in a.upper() and any(k in a.upper() for k in R.REPORT_KEYS)
               for a in att_names)


def match_vessel(blob, toks):
    for tok, vname in toks:
        if tok and tok in blob:
            return vname
    return None


def collect_candidates(ns, days, results, toks, sender_map):
    """Scan recent mail; return {vessel: (recv_str, folder, entryID, subject)} newest only.

    Two match strategies:
      1. fleet name/code token inside subject or attachment name
      2. for reports with NO vessel name in the subject (e.g. "CUL NOON REPORT20261022"),
         resolve the sender's SMTP address and look it up in the runtime sender map
    """
    # 2026-11-19: dedicated mailbox ONLY. RPA_* folders are SIBLINGS of Inbox
    # at the mailbox root -> walk from GetRootFolder(), not the Inbox subtree.
    target = None
    for si in range(1, ns.Stores.Count + 1):
        st = ns.Stores(si)
        if "vesselreport" in (st.DisplayName or "").lower():
            target = st
            break
    if target is None:
        raise RuntimeError("vesselreport@culines.com store not found in Outlook")
    root = target.GetRootFolder()
    folders = [root] + walk_folders(root)
    print("store: %s | folders: %d" % (target.DisplayName, len(folders)))

    since = datetime.datetime.now() - datetime.timedelta(days=days)
    filt = "[ReceivedTime] >= '%s'" % since.strftime("%m/%d/%Y %H:%M %p")
    print("filter: %s" % filt)

    cur = {}
    for r in results:
        rt = (r.get("report_time") or "")[:19]
        if rt:
            cur[r["vessel"]] = rt

    best = {}     # vessel -> (recv_str, folder, entryID, subject)
    scanned = 0
    for fi, f in enumerate(folders):
        try:
            items = f.Items
            items.Sort("[ReceivedTime]", True)
            try:
                sub = items.Restrict(filt)
            except Exception:
                sub = items
        except Exception:
            continue
        n = 0
        try:
            for it in sub:
                n += 1
                if n > PER_FOLDER_CAP:
                    break
                scanned += 1
                try:
                    t = it.ReceivedTime
                except Exception:
                    continue
                ts = t.strftime("%Y-%m-%d %H:%M:%S")
                try:
                    subj = it.Subject or ""
                except Exception:
                    subj = ""
                att = []
                try:
                    for a in it.Attachments:
                        try:
                            att.append(a.FileName)
                        except Exception:
                            pass
                except Exception:
                    pass
                xl = [a for a in att if a.lower().endswith((".xlsx", ".xls", ".xlsm"))]
                if not xl:
                    continue
                if not is_report_att(xl):
                    continue
                blob = norm(subj) + " " + " ".join(norm(a) for a in xl)
                vname = match_vessel(blob, toks)
                via = "name"
                if not vname and looks_like_report(xl):
                    # report with no vessel name in subject -> resolve by sender
                    try:
                        sa = (R.get_sender(it) or "").strip().lower()
                    except Exception:
                        sa = ""
                    if sa:
                        vname = sender_map.get(sa)
                        via = "sender"
                if not vname:
                    continue
                # guard against shared mailboxes: if a *different* fleet vessel is
                # named in the subject, the sender match is not trustworthy
                if via == "sender":
                    other = [t for t, vn in toks if t in blob and vn != vname]
                    if other:
                        continue
                lst = best.setdefault(vname, [])
                if len(lst) >= PER_VESSEL:
                    continue
                try:
                    eid = it.EntryID
                except Exception:
                    continue
                lst.append((ts, f, eid, subj, via))
        except Exception as e:
            print("  [warn] folder %d: %s" % (fi, str(e)[:60]))
        try:
            del sub
            del items
        except Exception:
            pass
        if fi % 20 == 0:
            gc.collect()
        print("  scanned folders %d/%d (rows=%d, candidates=%d)"
              % (fi + 1, len(folders), scanned, len(best)), end="\r")
    print()
    return best


def parse_one(ns, folder, eid, retries=2):
    for attempt in range(retries):
        try:
            it = ns.GetItemFromID(eid)
        except Exception:
            it = None
        if it is None:
            try:
                it = ns.GetItemFromID(eid, folder.StoreID)
            except Exception:
                it = None
        if it is None:
            continue
        try:
            att = R.pick_report_attachment(it)
            if att is None:
                return None
            rob = R.extract_rob(att)
            if not any(k in rob for k in R.OIL_KEYS):
                return None
            try:
                subj = it.Subject or ""
            except Exception:
                subj = ""
            try:
                recv = it.ReceivedTime
            except Exception:
                return None
            try:
                se = R.get_sender(it)
            except Exception:
                se = ""
            return rob, recv, subj, se
        except Exception as e:
            print("    [parse retry %d] %s" % (attempt + 1, str(e)[:60]))
    return None


def append_history(results, newhist):
    """Append rows to rob_history.csv, idempotent on (vessel, report_time)."""
    existing = set()
    if os.path.exists(HISTORY_CSV):
        try:
            with open(HISTORY_CSV, encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    rt = (row.get("report_time") or "")[:19]
                    if rt:
                        existing.add((row.get("vessel"), rt))
        except Exception:
            pass
    rows = []
    for r in newhist:
        key = (r["vessel"], r["report_time"][:19])
        if key in existing:
            continue
        existing.add(key)
        rows.append(r)
    if not rows:
        return 0
    write_header = not os.path.exists(HISTORY_CSV) or os.path.getsize(HISTORY_CSV) == 0
    with open(HISTORY_CSV, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=SNAP_FIELDS, extrasaction="ignore")
        if write_header:
            w.writeheader()
        for r in rows:
            w.writerow(r)
    return len(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=3)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--reset-seen", action="store_true",
                    help="clear the parsed-mail cache and reparse everything")
    args = ap.parse_args()

    # already-parsed mail EntryIDs: skip them so long-window backfills only
    # parse newly arrived/sorted mail
    seen = set()
    if os.path.exists(SEEN_IDS) and not args.reset_seen:
        try:
            seen = set(json.load(open(SEEN_IDS, encoding="utf-8")))
        except Exception:
            pass
    if args.reset_seen and os.path.exists(SEEN_IDS):
        os.remove(SEEN_IDS)
    new_seen = set()
    print("mail cache: %d known IDs" % len(seen))

    import pythoncom
    pythoncom.CoInitialize()

    results = json.load(open(RESULTS, encoding="utf-8"))
    byname = {r["vessel"]: r for r in results}
    toks = build_fleet_tokens(results)
    # 2026-12-14: 也用船期表(cul_daily_movement.html)的有效船建 token。
    # 新船加进船期表但还没进 rob_results.json 时, 它的报告主题也能被认出来,
    # 否则新船会被静默跳过(DEDE KORKUT/DDKK 漏抓就是这个原因)。
    fleet_by_name = {}
    try:
        _fleet = R.load_fleet()
        fleet_by_name = {v["vessel"]: v for v in _fleet}
        extra_toks = build_fleet_tokens(_fleet)
        known = {t for t, _ in toks}
        toks += [x for x in extra_toks if x[0] not in known]
        toks.sort(key=lambda x: -len(x[0]))
        print("fleet schedule: %d vessels, +%d new tokens" % (len(fleet_by_name), len(extra_toks)))
        # 2026-12-17: 船期表里的每一艘未下线船都要在 fuel report 里显示, 不管有没有
        # 收到过 ROB 报告。之前只在抓到报告时才动态建记录, 导致 schedule 有 56 艘
        # 而报表只有 50 艘。这里按 schedule 全量补骨架(found=false), 网页会标注
        # "No ROB report from Master found in mailbox"。已有船的记录绝不动。
        _added = 0
        for _vname, _fl in fleet_by_name.items():
            if _vname in byname:
                continue
            byname[_vname] = {
                "vessel": _vname, "code": _fl.get("code", ""),
                "lane": _fl.get("lane", ""), "pic": _fl.get("pic", ""),
                "rob_lsfo": None, "rob_hsfo": None, "rob_mgo": None, "rob_ulsfo": None,
                "rob_bw": None, "rob_fw": None, "rob_refeer": None, "rob_speed": None,
                "report_type": "", "report_time": None, "source": None,
                "sender": "", "found": False,
                "rob_draft_fwd": None, "rob_draft_mid": None, "rob_draft_aft": None,
            }
            results.append(byname[_vname])
            _added += 1
            print("  [SKELETON] %s (%s) added from fleet schedule (no report yet)"
                  % (_vname, _fl.get("code", "")))
        if _added:
            print("  -> %d skeleton vessel(s) added; every active schedule vessel is now in the report" % _added)
    except Exception as e:
        print("[WARN] load_fleet for tokens failed: %s" % str(e)[:80])
    sender_map = build_sender_map(results)
    # merge the curated master->vessel map (vessel_senders.json), keyed by norm code.
    # 2026-12-17: JSON 的 key 是小写无空格船名变体(如 dbrjfbh / hongdaxin708), 不是
    # rob_results.json 里的真实船名。collect_candidates 用 sender_map 得到的值当
    # vname 去 byname 查记录 —— 必须解析回真实船名, 否则 sender 命中也会被丢弃。
    # 这样以后只要在 vessel_senders.json 加 "变体key": "发件邮箱", 就能秒级匹配。
    try:
        vs = json.load(open(os.path.join(ROB_DIR, "vessel_senders.json"),
                            encoding="utf-8"))
        name_by_norm = {}
        for r in results:
            name_by_norm.setdefault(norm(r.get("vessel")), r["vessel"])
            if r.get("code"):
                name_by_norm.setdefault(norm(r["code"]), r["vessel"])
        for k, v in vs.items():
            if isinstance(v, str) and "@" in v:
                real = name_by_norm.get(norm(k))
                if not real:
                    # 船期表里可能有、但 ROB 表还没有的船, 用 schedule 名单解析
                    real = next((fn for fk, fn in name_by_norm.items()
                                 if fk == norm(k)), None)
                if real:
                    sender_map.setdefault(v.strip().lower(), real)
                else:
                    print("  [WARN] sender map key '%s' -> no vessel in fleet" % k)
    except Exception as e:
        print("[WARN] vessel_senders.json merge failed: %s" % str(e)[:80])
    print("fleet: %d vessels, %d match tokens, %d senders"
          % (len(results), len(toks), len(sender_map)))

    app, ns = ensure_outlook()
    cands = collect_candidates(ns, args.days, results, toks, sender_map)
    print("\ncandidate vessels with newer mail: %d" % len(cands))

    updates = []      # (vessel, old_rec, new_rec)
    newhist = []      # history rows (dedup happens at write time)
    nparsed = nhit = nnorob = 0

    for vname in sorted(cands):
        lst = sorted(cands[vname], key=lambda x: x[0], reverse=True)  # newest first
        rec = byname.get(vname)
        if rec is None:
            # 2026-12-17: 所有未下线的 schedule 船在读表阶段已建好骨架, 这里不应再
            # 出现缺记录。若真出现(例如邮件里提到船期表外的新船), 不建记录, 跳过。
            continue
        cur_rt = (rec.get("report_time") or "")[:19]
        for ts, folder, eid, subj, via in lst:
            if eid in seen:
                continue
            got = parse_one(ns, folder, eid)
            nparsed += 1
            if got is None:
                nnorob += 1
                continue
            rob, recv, subj2, se = got
            new_seen.add(eid)
            new = recv.strftime("%Y-%m-%d %H:%M:%S")
            nhit += 1
            rt = (rob.get("REPORT_KIND") or "").strip().upper()
            if not rt:
                subjU = (subj2 or "").upper()
                for k in R.REPORT_KEYS:
                    if k in subjU:
                        rt = k
                        break
            newhist.append({
                "date": new[:10], "vessel": vname, "code": rec.get("code"),
                "lane": rec.get("lane"), "pic": rec.get("pic"),
                "lsfo": rob.get("LSFO"), "hsfo": rob.get("HSFO"),
                "mgo": rob.get("MGO"), "ulsfo": rob.get("ULSFO"),
                "bw": rob.get("BW"), "fw": rob.get("FW"),
                "refeer": rob.get("REFEER"),
                "found": "1", "report_time": new,
                "speed": rob.get("SPEED"), "report_type": rt,
            })
            if new <= cur_rt:
                continue   # older than what we already show -> history only
            # this one is the newest for the vessel (lst is newest-first)
            if any(u[0] == vname for u in updates):
                continue
            old = cur_rt[:16]
            print("  [HIT] %-22s %s -> %s (%s) | %s"
                  % (vname, old or "-", new[5:16], via, (subj2 or "")[:38]))
            rec2 = dict(rec)
            R.apply_hit(rec2, (rob, recv, subj2, se))
            # never blank out a value we already have
            for k in ("rob_lsfo", "rob_hsfo", "rob_mgo", "rob_ulsfo",
                      "rob_bw", "rob_fw", "rob_refeer", "rob_speed",
                      "rob_draft_fwd", "rob_draft_mid", "rob_draft_aft"):
                if rec2.get(k) is None and rec.get(k) is not None:
                    rec2[k] = rec[k]
            updates.append((vname, rec, rec2))

    print("\nparsed %d mails | with ROB: %d | no-rob: %d" % (nparsed, nhit, nnorob))
    print("would update %d vessels, add up to %d history rows"
          % (len(updates), len(newhist)))
    if not args.apply:
        print("(dry-run) add --apply to write")
        return

    for vname, old, new in updates:
        old.update(new)
    json.dump(results, open(RESULTS, "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    n = append_history(results, newhist)
    print("wrote %d vessels, %d new history rows" % (len(updates), n))
    if new_seen:
        seen |= new_seen
        json.dump(sorted(seen), open(SEEN_IDS, "w", encoding="utf-8"))
        print("mail cache: +%d new IDs (total %d)" % (len(new_seen), len(seen)))


if __name__ == "__main__":
    main()
