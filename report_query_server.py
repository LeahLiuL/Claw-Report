# -*- coding: utf-8 -*-
"""
Full-field report DB - LOCAL query server (stdlib only, no Flask).

Serves a small single-page UI + read-only JSON APIs over rob_data/reports.db.
Binds to 127.0.0.1 only -- the 200MB DB and 18k archived xlsx never leave
this machine. Start via report_query.bat.

Endpoints:
  GET /                         -> report_query.html
  GET /api/meta                 -> vessels, fields, report types, date range, stats
  GET /api/reports?...          -> paged report list
  GET /api/report?mid=...       -> all key-value fields of one report
  GET /api/values?...           -> one field's values across reports (pivot/trend)
  GET /api/fieldstats?field=..  -> distribution stats for a field
"""
import os
import sys
import json
import sqlite3
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, "rob_data", "reports.db")
HTML = os.path.join(BASE, "report_query.html")
HOST = "127.0.0.1"
PORT = int(os.environ.get("REPORT_QUERY_PORT", "8765"))


def conn():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c


def qarg(qs, key, default=""):
    v = qs.get(key, [default])
    return v[0] if v else default


class Handler(BaseHTTPRequestHandler):
    server_version = "ReportQuery/1.0"

    def log_message(self, fmt, *args):
        # Keep console clean; log only errors implicitly via stderr default off
        pass

    def _send(self, status, body, ctype):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, status=200):
        self._send(status,
                   json.dumps(obj, ensure_ascii=False, default=str),
                   "application/json; charset=utf-8")

    def _err(self, msg, status=400):
        self._json({"error": str(msg)}, status)

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        path = u.path
        qs = urllib.parse.parse_qs(u.query)
        try:
            if path in ("/", "/index.html"):
                if not os.path.exists(HTML):
                    return self._send(500, "report_query.html not found", "text/plain; charset=utf-8")
                with open(HTML, "rb") as f:
                    return self._send(200, f.read(), "text/html; charset=utf-8")
            if path == "/api/meta":
                return self._json(self.api_meta())
            if path == "/api/reports":
                return self._json(self.api_reports(qs))
            if path == "/api/report":
                return self._json(self.api_report(qs))
            if path == "/api/values":
                return self._json(self.api_values(qs))
            if path == "/api/fieldstats":
                return self._json(self.api_fieldstats(qs))
            return self._err("not found", 404)
        except Exception as e:
            return self._err(e, 500)

    # ---------------- API ----------------
    def api_meta(self):
        c = conn()
        vessels = [r[0] for r in c.execute(
            "SELECT DISTINCT vessel FROM reports WHERE vessel IS NOT NULL AND vessel!='' ORDER BY vessel")]
        codes = [r[0] for r in c.execute(
            "SELECT DISTINCT code FROM reports WHERE code IS NOT NULL AND code!='' ORDER BY code")]
        fields = [{"field": r[0], "n": r[1]} for r in c.execute(
            "SELECT field, COUNT(*) n FROM fields GROUP BY field ORDER BY n DESC")]
        types = [r[0] or "(空)" for r in c.execute(
            "SELECT DISTINCT report_type FROM reports ORDER BY report_type")]
        mn, mx = c.execute("SELECT MIN(received), MAX(received) FROM reports").fetchone()
        stats = {
            "reports": c.execute("SELECT COUNT(*) FROM reports").fetchone()[0],
            "fields_rows": c.execute("SELECT COUNT(*) FROM fields").fetchone()[0],
            "distinct_fields": len(fields),
            "archives": c.execute("SELECT COUNT(*) FROM reports WHERE file_path IS NOT NULL").fetchone()[0],
            "min_received": mn, "max_received": mx,
        }
        c.close()
        return {"vessels": vessels, "codes": codes, "fields": fields,
                "types": types, "stats": stats}

    def api_reports(self, qs):
        vessel = qarg(qs, "vessel").strip()
        code = qarg(qs, "code").strip()
        rtype = qarg(qs, "type").strip()
        dfrom = qarg(qs, "from").strip()
        dto = qarg(qs, "to").strip()
        q = qarg(qs, "q").strip()
        try:
            limit = min(int(qarg(qs, "limit", "50")), 500)
            offset = max(int(qarg(qs, "offset", "0")), 0)
        except ValueError:
            limit, offset = 50, 0

        where, args = [], []
        if vessel:
            where.append("vessel LIKE ?"); args.append("%" + vessel + "%")
        if code:
            where.append("code=?"); args.append(code)
        if rtype and rtype != "(空)":
            where.append("report_type=?"); args.append(rtype)
        if dfrom:
            where.append("received>=?"); args.append(dfrom)
        if dto:
            where.append("received<=?"); args.append(dto + " 23:59:59")
        if q:
            where.append("(subject LIKE ? OR vessel LIKE ? OR sender LIKE ?)")
            args += ["%" + q + "%"] * 3
        wsql = (" WHERE " + " AND ".join(where)) if where else ""

        c = conn()
        total = c.execute("SELECT COUNT(*) FROM reports" + wsql, args).fetchone()[0]
        rows = c.execute(
            "SELECT mail_id, received, vessel, code, report_type, subject, "
            "sender, folder, field_count FROM reports" + wsql +
            " ORDER BY received DESC LIMIT ? OFFSET ?", args + [limit, offset]
        ).fetchall()
        c.close()
        return {"total": total, "limit": limit, "offset": offset,
                "rows": [dict(r) for r in rows]}

    def api_report(self, qs):
        mid = qarg(qs, "mid").strip()
        if not mid:
            return {"error": "missing mid"}
        c = conn()
        rec = c.execute(
            "SELECT mail_id, received, vessel, code, report_type, subject, "
            "sender, folder, attach_name, file_path, field_count, parsed_at "
            "FROM reports WHERE mail_id=?", (mid,)).fetchone()
        if rec is None:
            c.close()
            return {"error": "report not found"}
        rows = c.execute(
            "SELECT sheet, cell, stage, label, field, "
            "value_num, value_text, unit FROM fields WHERE mail_id=? "
            "ORDER BY (stage='') DESC, stage, cell", (mid,)).fetchall()
        c.close()
        out = []
        for r in rows:
            d = dict(r)
            d["value"] = d["value_num"] if d["value_num"] is not None else d["value_text"]
            out.append(d)
        return {"report": dict(rec), "fields": out}

    def api_values(self, qs):
        field = qarg(qs, "field").strip()
        if not field:
            return {"error": "missing field"}
        vessel = qarg(qs, "vessel").strip()
        rtype = qarg(qs, "type").strip()
        dfrom = qarg(qs, "from").strip()
        dto = qarg(qs, "to").strip()
        try:
            limit = min(int(qarg(qs, "limit", "200")), 1000)
        except ValueError:
            limit = 200
        where = ["f.field=?"]
        args = [field]
        if vessel:
            where.append("r.vessel LIKE ?"); args.append("%" + vessel + "%")
        if rtype and rtype != "(空)":
            where.append("r.report_type=?"); args.append(rtype)
        if dfrom:
            where.append("r.received>=?"); args.append(dfrom)
        if dto:
            where.append("r.received<=?"); args.append(dto + " 23:59:59")
        c = conn()
        rows = c.execute(
            "SELECT r.received, r.vessel, r.report_type, f.stage, "
            "COALESCE(f.value_num, f.value_text) val, f.unit "
            "FROM fields f JOIN reports r ON r.mail_id=f.mail_id "
            "WHERE " + " AND ".join(where) +
            " ORDER BY r.received DESC LIMIT ?", args + [limit]).fetchall()
        c.close()
        return {"field": field, "count": len(rows),
                "rows": [dict(r) for r in rows]}

    def api_fieldstats(self, qs):
        field = qarg(qs, "field").strip()
        if not field:
            return {"error": "missing field"}
        c = conn()
        total = c.execute("SELECT COUNT(*) FROM fields WHERE field=?", (field,)).fetchone()[0]
        by_type = [dict(r) for r in c.execute(
            "SELECT r.report_type t, COUNT(*) n FROM fields f "
            "JOIN reports r ON r.mail_id=f.mail_id WHERE f.field=? "
            "GROUP BY r.report_type ORDER BY n DESC", (field,))]
        by_stage = [dict(r) for r in c.execute(
            "SELECT stage, COUNT(*) n FROM fields WHERE field=? "
            "GROUP BY stage ORDER BY n DESC", (field,))]
        nums = [r[0] for r in c.execute(
            "SELECT value_num FROM fields WHERE field=? AND value_num IS NOT NULL", (field,))]
        stat = {}
        if nums:
            nums_sorted = sorted(nums)
            stat = {
                "n_num": len(nums),
                "min": nums_sorted[0],
                "max": nums_sorted[-1],
                "avg": round(sum(nums) / len(nums), 4),
            }
        c.close()
        return {"field": field, "total": total, "by_type": by_type,
                "by_stage": by_stage, "num_stat": stat}


def main():
    if not os.path.exists(DB):
        print("DB not found:", DB)
        sys.exit(1)
    srv = ThreadingHTTPServer((HOST, PORT), Handler)
    print("Report query server ready: http://%s:%d" % (HOST, PORT))
    print("DB:", DB)
    print("Press Ctrl+C to stop.")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nstopped.")
        srv.server_close()


if __name__ == "__main__":
    main()
