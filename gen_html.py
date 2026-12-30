"""
gen_html.py  —  CUL Daily Movement HTML Generator
每次运行会从 Excel 提取最新数据，将 TODAY_DATA 和 FULL_SCHEDULE_DATA 注入到 HTML 中，
保留历史快照机制，输出 cul_daily_movement.html（含 Summary + 完整船期 两个视图）。

新增功能 (2026-07-01):
  - 解析全部列（PORT, man in, wait, Proforma, ltm eta/etd, Voy, date, ETA, ETB, ETD,
    run, Port Stay, fsp distance, speed, ETA Delay, ETD Delay）
  - 两个视图均支持"显示列"下拉选择器（可勾选显示/隐藏列）
  - Full Schedule 默认展示 Proforma 列

用法:
    python gen_html.py
    python gen_html.py --excel "P:/path/to/CUL DAILY MOVEMENT.xlsx"
    python gen_html.py --out "P:/path/to/output/cul_daily_movement.html"
"""

import openpyxl, json, re, sys, os, argparse, glob, io, urllib.request, base64, hashlib
from datetime import datetime, date, timedelta


# ── Defaults ──────────────────────────────────────────────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# 数据更新目录: 2026-12-02 起 Z 盘映射取消, 改用 UNC 直连(优先); P:/Z: 为回退。自动探测。
_BASES = [
    r"\\10.2.4.15\culines\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
    r"Z:\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
    r"P:\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
]
UPD_DIR = next((b for b in _BASES if os.path.isdir(b)), _BASES[0])
from build_fleet_movement import (GEN_DIR, KNOWN_LANES, ROUTE_ORDER, is_lane_code,
                                  PORT_CODES, load_dynamic_lanes)
DEFAULT_EXCEL = os.path.join(GEN_DIR, "CUL DAILY MOVEMENT.rebuilt.xlsx")
DEFAULT_HTML  = os.path.join(SCRIPT_DIR, "cul_daily_movement.html")

# 载入 build 阶段自动吸收的新航线码(跨进程持久化), 让 is_lane_code 认得新开航线。
# 否则新 lane 恒为 False → cur_lane 不更新 → 沿用上一条航线而静默串台。
_n_dyn = load_dynamic_lanes()
if _n_dyn:
    print('  [新航线] gen_html 载入 %d 条动态航线码' % _n_dyn)

# ── Column definitions ─────────────────────────────────────────────────────
# Full column list (all columns in the Excel schedule rows)
# Used for Full Schedule view; Summary view uses a subset.
FULL_COLUMNS = [
    ('route',       'Route',            True,   True),
    ('vessel',      'Vessel',           True,   True),
    ('code',        'Code',             True,   True),
    ('port',        'Port',             True,   True),
    ('manIn',       'Man In',           True,   False),  # C2 - default hidden
    ('wait',        'Wait',             True,   True),   # C3
    ('proforma',    'Proforma',         False,  True),   # C4
    ('ltmEta',      'LTM ETA / LTS ETB',False,  False),
    ('ltmEtd',      'LTM ETD / LTS ETD',False,  False),
    ('voy',         'Voy. No',          True,   True),   # C7
    ('date',        'Date',             True,   True),   # C8
    ('eta',         'ETA',              True,   True),   # C9
    ('etb',         'ETB',              True,   True),   # C10
    ('etd',         'ETD',              True,   True),   # C11
    ('run',         'Run',              True,   True),   # C12
    ('portStay',    'Port Stay(hr)',    True,   True),   # C13
    ('fspDistance', 'FSP Distance',     True,   False),  # C14 - default hidden
    ('speed',       'Speed',            True,   True),   # C15
    ('etaDelay',    'ETA Delay',        True,   True),   # C16
    ('etdDelay',    'ETD Delay',        True,   False),  # C17
    ('remark',      'Remark',           True,   True),   # Wait>24h无备注时显示 Port Congestion
    ('pic',         'PIC',              True,   True),
]
# Summary view columns (subset)
SUMMARY_COLUMNS = [
    ('_idx',       '#',                True),   # Row number, not sortable
    ('route',      'Route',            True),
    ('vessel',     'Vessel',           True),
    ('code',       'Code',             True),
    ('port',       'Port',             True),
    ('wait',       'Wait',             True),
    ('voy',        'Voy. No',          True),
    ('eta',        'ETA',              True),
    ('etb',        'ETB',              True),
    ('etd',        'ETD',              True),
    ('portStay',   'Port Stay(hr)',    True),
    ('etaDelay',   'ETA Delay',        True),
    ('etdDelay',   'ETD Delay',        True),
    ('remark',     'Remark',           True),
    ('pic',        'PIC',              True),
    ('loadVoy',     'Load Voy',            True),
    ('loadF20',     "20'F",                True),
    ('loadE20',     "20'E",                True),
    ('loadF40',     "40'F",                True),
    ('loadE40',     "40'E",                True),
    ('loadTeu',     'TEU',                 True),
    ('voyFuel',     'Prev Voy Fuel',       True),
]

# ── Helpers ────────────────────────────────────────────────────────────────
def fmt_dt(v):
    if v is None: return ''
    if isinstance(v, datetime):
        return v.strftime('%m/%d %H:%M')   # ETA/ETB/ETD 始终显示时间(含00:00)
    return str(v).strip()

def get_str(v):
    if v is None: return ''
    if isinstance(v, datetime): return v.strftime('%m/%d %H:%M')
    return str(v).strip()

# ── Port Congestion 自动标注 (2026-11-16 用户口径) ──────────────────────────
# Wait > 24h 且该行没有任何 remark → remark 显示 "Port Congestion";
# remark 已有内容的行原样保留, 绝不追加。Summary / Full Schedule / 导出 Excel 同源。
CONGESTION_WAIT_H = 24.0
CONGESTION_LABEL = 'Port Congestion'

def _parse_wait_hours(v):
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None

def _row_remark(wait_val, remark):
    r = str(remark or '').strip()
    if r:
        return r                      # 已有备注: 原样保留
    h = _parse_wait_hours(wait_val)
    if h is not None and h > CONGESTION_WAIT_H:
        return CONGESTION_LABEL       # Wait>24h 且无备注 → 标注拥堵
    return r

def fmt_sort(v):
    """Minute-precision sortable key 'YYYY-MM-DD HH:MM'.

    显示列（eta/etb/etd）只有 'MM/DD HH:MM'，跨年排序会错；*Raw 又有日期精度，
    同一天多个港口/多次挂靠时排序退化成 Port 字母序（CUL HUANGPU 2636W 的
    TWKEL/TWTXG 同一天 ETB 被排反）。所以单列一个带年份+时分的键专供排序，
    *Raw 保持纯日期语义不动（日期筛选边界依赖它）。"""
    if isinstance(v, datetime):
        return v.strftime('%Y-%m-%d %H:%M')
    return ''

# ── Full Schedule 去重口径（2026-12-09 用户确认替换旧口径）─────────────────
# 'biz'   : 同一船身份(vid，无 vid 回退船名) + 同一港口 + ETA/ETB/ETD 中
#           **任意一个对应字段**相同（ETA 比 ETA、ETB 比 ETB、ETD 比 ETD）
#           → 视为同一次挂靠的重复记录。
#           不做跨字段比对：A 行 ETB = B 行 ETA 不算重复。
#           键里**不含** route / voy —— 跨航线段只要满足上面条件也会被合并。
#           时间用 *Sort（%Y-%m-%d %H:%M，**含年份**），*Sort 为空时回退显示值
#           （保留 OMIT / Mon 等文本标记之间的区别）。
#           三个时间全为空的行不参与判定，一律保留；不会跟其他行撞成同一组。
# 'exact' : 除 isSummary 外全部字段逐字相同才算重复（最保守）
# 'off'   : 不去重
FULL_DEDUP_MODE = 'biz'
FULL_DEDUP_TIME_FIELDS = ("eta", "etb", "etd")

# 重复组里留哪一条（沿用 2026-10-28 确认的 'last'）
#   'last'  : 保留【后出现的那条】整行数据，丢弃先出现的那条（默认）
#             —— 业务上后写的通常是更正/更新的值（如换航线 PHASE IN）。
#             跨航线段（船+港+任一时间相同但 route 不同）时同样保留后面那条。
#   'first' : 保留先出现的那条
FULL_DEDUP_KEEP = 'last'

def _dedup_time_value(rec, field):
    """去重比较用的时间值：优先带年份/时分的 *Sort，回退显示值。"""
    s = str(rec.get(field + 'Sort', '') or '')
    return s if s else str(rec.get(field, '') or '')

def _dedup_groups(rows):
    """并查集分组：同船身份 + 同港口 + 任一【对应时间字段】相同即同一重复组。

    可传递：A 的 ETA 撞 B、B 的 ETB 撞 C → A/B/C 全部算重复，只保留最后一条。
    返回 (root_of, groups)：root_of[i] 为第 i 行的根下标，groups 按根聚合所有行下标。
    """
    parent = list(range(len(rows)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra == rb:
            return
        if ra < rb:
            parent[rb] = ra
        else:
            parent[ra] = rb

    by_key = {}
    for i, rec in enumerate(rows):
        base = (str(rec.get('vid') or rec.get('vessel', '')), str(rec.get('port', '')))
        for _f in FULL_DEDUP_TIME_FIELDS:
            _v = _dedup_time_value(rec, _f)
            if not _v:
                continue
            _key = (base, _f, _v)
            if _key in by_key:
                union(i, by_key[_key])
            else:
                by_key[_key] = i

    root_of = [find(i) for i in range(len(rows))]
    groups = {}
    for i, root in enumerate(root_of):
        groups.setdefault(root, []).append(i)
    return root_of, groups

def _merge_remark(dst, src):
    """去重合并时保留备注：被丢弃行上的 remark 不能跟着消失。

    同一个挂靠被重复采集时，备注可能只挂在其中一条上（也常因 build 只写
    首条而落在前一条），若直接丢行，页面上这条备注就没了。
    """
    a = str(dst.get('remark') or '').strip()
    b = str(src.get('remark') or '').strip()
    if not b or b == a or b in a:
        return
    dst['remark'] = (a + '; ' + b) if a else b


# ── Extract data ──────────────────────────────────────────────────────────
def extract(excel_path, pic_map=None):
    pic_map = pic_map or {}
    today = date.today()
    data_eta_min = None   # capture ALL rows from Excel (no date window)
    data_eta_max = None
    wb_src = openpyxl.load_workbook(excel_path)
    ws_src = wb_src.active

    vessel_blocks = []
    cur_lane = ''         # 向上最近的 lane 行（col1 经 is_lane_code 确认为 lane 且 col9 非日期）
    rows_total = ws_src.max_row
    i = 1
    remark_unmatched_total = 0
    _warn_budget = [10]   # 前 10 条逐条打印, 其余只计数(避免旧大Excel刷屏)
    while i <= rows_total:
        c16 = ws_src.cell(i, 16).value
        c1_i = ws_src.cell(i, 1).value
        c9_i = ws_src.cell(i, 9).value
        s1_i = str(c1_i).strip() if c1_i is not None else ''
        # 外层扫描同样维护 cur_lane（lane 行可能出现在两个船块之间）
        if is_lane_code(s1_i) and not isinstance(c9_i, datetime):
            cur_lane = s1_i
        if c16 and isinstance(c16, str) and 'PIC' in c16:
            block_route = s1_i   # PIC 行 col1 即本块 route（已由 is_lane_code 门控确保为合法 lane/标题码）
            # 每块开头必须重置 cur_lane: 否则上一块的 lane 会泄漏到本块。
            # 典型故障(2026-10-28): ME3 / RBC1 不在 KNOWN_LANES 白名单 -> is_lane_code 为假
            # -> cur_lane 永远不会被更新成它们 -> 因 `cur_lane or block_route` 而沿用上一条航线
            # (KR CELEBES、CUL NANSHA/HOOGE 的 RBC1 段全被标成 NSCT1)。
            # 重置后: 块内有 lane 行则用它(同船跨 lane), 否则兜底本块自己的 block_route。
            cur_lane = ''
            vessel_full = get_str(ws_src.cell(i, 4).value)
            # ── 块标志行(C16) 解析 ──────────────────────────────────────────
            # 格式（2026-11-06 起）: "PIC: Leah Liu |VID=CUL HAIPHONG |CUR=CUL HAIPHONG"
            #   VID = 船身份（同一文件夹 = 同一条船；改船名后旧段/新段 VID 相同）
            #   CUR = 当前船名（最近的名字），用于筛选/分组，不用于单元格显示
            # 老格式只有 "PIC: xxx"，此时 VID/CUR 缺失 → 全部回退船名本身，行为不变。
            _c16 = str(c16)
            _pic_txt = _c16
            _meta = {}
            if '|' in _c16:
                _segs = [s.strip() for s in _c16.split('|')]
                _pic_txt = _segs[0]
                for _s in _segs[1:]:
                    if '=' in _s:
                        _k, _v = _s.split('=', 1)
                        _meta[_k.strip().upper()] = _v.strip()
            # CODE（2026-09-22）：优先 PIC汇总 D 列按船名匹配，查不到再回退 PIC 行 col9
            vessel_code = pic_map.get(_norm_vessel(vessel_full)) or get_str(ws_src.cell(i, 9).value)
            pic = _pic_txt.replace('PIC:', '').replace('PIC :', '').strip()
            # 船身份: 同一条船改名前后的段共用同一个 VID；缺标记时退化为船名
            vessel_vid = _meta.get('VID') or _norm_vessel(vessel_full) or vessel_full
            # 当前船名: 改名后 PIC/文件夹的最新名
            vessel_cur = _meta.get('CUR') or vessel_full

            schedule_rows = []   # list of (row, route) — route = 该行向上最近的 lane 行
            remark_unmatched = 0   # 定位不到挂靠行的 remark 计数(块级), 汇总后打印
            remarks_by_row = {}  # row_number -> remark for per-row association
            j = i + 2
            while j <= rows_total:
                c1_j = ws_src.cell(j, 1).value
                # 块内 lane 行也更新 cur_lane（同船跨 lane 块的关键）
                s1j = str(c1_j).strip() if c1_j is not None else ''
                c9_j0 = ws_src.cell(j, 9).value
                if is_lane_code(s1j) and not isinstance(c9_j0, datetime):
                    cur_lane = s1j
                if c1_j and isinstance(c1_j, str) and c1_j.strip().startswith('Remark'):
                    remark_text = c1_j.strip().replace('Remark:', '').replace('Remark :', '').strip()
                    if remark_text:
                        # Remark 行格式: "Remark:<voy> <port> [mm/dd] <正文>"
                        #   port 为源表原文; mm/dd 可选(2026-11-05 起 build 写出), 用来区分
                        #   同一 voy + 同一港口的多次挂靠。
                        # ⚠️ 2026-11-05 修复「HONG DA XIN 728 12/06 宁波莫名出现 Bunkering」:
                        #   旧逻辑按字符串全等比对 voy/port, 而 build 当年写的是归一化 port
                        #   ('SGSIN(Bunkering)' → 'SGSIN(BUNKERING)'), 与显示值大小写不一致 →
                        #   永远匹配不上 → 兜底「甩到块内最后一行」→ 四条加油备注连着覆盖,
                        #   最后一条 'Bunkering'(2630E) 落在 12/06 CNNGB 上。
                        #   现改为归一化比对(忽略大小写/空格, 必要时忽略括号内终端后缀),
                        #   **彻底取消「兜底到最后一行」**, 定位不到就丢弃并告警, 绝不张冠李戴。
                        parts = remark_text.split()

                        def _n(s):
                            return re.sub(r'\s+', '', str(s or '')).upper()

                        def _np(s):   # 去掉括号内终端/备注后缀: SGSIN(Bunkering) -> SGSIN
                            return re.sub(r'\(.*?\)', '', str(s or ''))

                        def _port_eq(cell, tgt):
                            """港口比对：归一化相等 / 去括号相等 / 首 token 相等。

                            源表 PORT 单元格里常带附注（'CJK & NGB\\nanchoage'、
                            'SGSIN(Bunkering)'），备注行只写港口码，需容错。
                            """
                            if _n(cell) == _n(tgt) or _n(_np(cell)) == _n(_np(tgt)):
                                return True
                            toks = [t for t in re.split(r'[\s/&,;]+', str(cell or '')) if t]
                            return any(_n(t) == _n(tgt) or _n(_np(t)) == _n(_np(tgt)) for t in toks)

                        def _isdate(t):
                            return bool(re.fullmatch(r'\d{1,2}/\d{1,2}', t or ''))

                        def _isvoy(t):
                            # 航次形如 2647W / 2611E / 2605S(4 位数字 + 至多 2 位方向码)
                            return bool(re.fullmatch(r'\d{3,4}[A-Z]{0,2}', (t or '').strip().upper()))

                        # 两种行格式:
                        #   ① 常规: "<voy> <port> [mm/dd] <正文>"
                        #   ② 源行没有 Voy.No 时: build 拿不到航次, 首 token 就是港口
                        #      ("Remark: HKHKG 03/18 change ship name and flag only")
                        #      —— 不能只靠 PORT_CODES 判: HKHKG/CNCJK/CNSHK 等港不在码表里,
                        #      故再加"首 token 不像航次 + 第二个 token 是日期"作为识别条件。
                        if parts and (_n(parts[0]) in PORT_CODES or
                                      (not _isvoy(parts[0]) and len(parts) > 1
                                       and _isdate(parts[1]))):
                            target_voy, target_port = '', parts[0]
                            i0 = 1
                        else:
                            target_voy = parts[0] if parts else ''
                            target_port = parts[1] if len(parts) > 1 else ''
                            i0 = 2
                        target_date = parts[i0] if len(parts) > i0 and _isdate(parts[i0]) else ''
                        remark_body = ' '.join(parts[i0 + (1 if target_date else 0):]).strip()
                        if not remark_body and target_date:
                            # 源备注本身就是个日期(如 'Remark:2604W CNNGB 02/02 02/02'):
                            # 别把唯一内容当日期吃掉, 否则这条备注会变空消失
                            remark_body = target_date

                        def _put(sr, body):
                            body = (body or '').strip()
                            if not body:
                                return
                            cur = remarks_by_row.get(sr)
                            if not cur:
                                remarks_by_row[sr] = body
                                return
                            # 同样的句子不重复堆(源表同一备注被采两次时会撞成 'xx; xx')
                            if body in [x.strip() for x in cur.split(';')]:
                                return
                            remarks_by_row[sr] = cur + '; ' + body

                        def _rows_for(voy='', port='', dstr=''):
                            out = []
                            for (sr, _srt) in schedule_rows:
                                if voy and _n(get_str(ws_src.cell(sr, 7).value)) != _n(voy):
                                    continue
                                if port and not _port_eq(get_str(ws_src.cell(sr, 1).value), port):
                                    continue
                                if dstr:
                                    ev = ws_src.cell(sr, 9).value
                                    if not isinstance(ev, datetime) or ev.strftime('%m/%d') != dstr:
                                        continue
                                out.append(sr)
                            return out

                        def _attempt(voy, port, dstr, body, need_unique=False):
                            if not voy and not port:
                                return False
                            hit = _rows_for(voy, port, dstr)
                            if not hit:
                                return False
                            if need_unique:
                                # 同一挂靠可能被源表重复采集(去重前会有多行),
                                # 按 voyage+port+ETA 去重后再判"是否唯一"
                                sig = set()
                                for _sr in hit:
                                    _ev = ws_src.cell(_sr, 9).value
                                    sig.add((_n(get_str(ws_src.cell(_sr, 7).value)),
                                             _n(get_str(ws_src.cell(_sr, 1).value)),
                                             _ev.strftime('%Y-%m-%d %H:%M')
                                             if isinstance(_ev, datetime) else ''))
                                if len(sig) > 1:
                                    return False
                            _put(hit[0], body)
                            return True

                        ok = _attempt(target_voy, target_port, target_date, remark_body)
                        if not ok:
                            ok = _attempt(target_voy, target_port, '', remark_body)
                        if not ok and target_date:
                            # 日期其实不是独立字段(旧格式正文恰好以 mm/dd 开头) → 并回正文重试
                            _body2 = ' '.join(parts[i0:]).strip()
                            if _attempt(target_voy, target_port, '', _body2):
                                ok, remark_body = True, _body2
                        if not ok:
                            # 航次号能唯一锁定时才按船期兜底(多港备注如 "CJK & NGB" 靠这一层)
                            ok = _attempt(target_voy, '', '', remark_body, need_unique=True)
                        if not ok and not target_voy:
                            # 无 voy 的备注: 靠 港口+日期 唯一锁定
                            ok = _attempt('', target_port, target_date, remark_body, need_unique=True)

                        if not ok:
                            remark_unmatched += 1
                            if _warn_budget[0] > 0:
                                _warn_budget[0] -= 1
                                print('  [WARN] Remark 无法定位到具体挂靠行, 已丢弃: %s'
                                      % remark_text[:90])
                    j += 1
                    continue
                c16_j = ws_src.cell(j, 16).value
                if c16_j and isinstance(c16_j, str) and 'PIC' in c16_j:
                    i = j
                    break
                eta_val = ws_src.cell(j, 9).value
                if isinstance(eta_val, datetime):
                    eta_d = eta_val.date()
                    if data_eta_min is None or eta_d < data_eta_min:
                        data_eta_min = eta_d
                    if data_eta_max is None or eta_d > data_eta_max:
                        data_eta_max = eta_d
                    # 关键：route = 该行向上最近的 lane 行（无任何 lane 行时兜底 PIC 行 col1）
                    schedule_rows.append((j, cur_lane or block_route))
                j += 1
            else:
                i = rows_total + 1

            remark_unmatched_total += remark_unmatched
            vessel_blocks.append({'route': block_route, 'vessel_full': vessel_full,
                                   'vessel_code': vessel_code, 'pic': pic,
                                   'vid': vessel_vid, 'vessel_cur': vessel_cur,
                                   'schedule_rows': schedule_rows,
                                   'remarks_by_row': remarks_by_row})
        else:
            i += 1
    if remark_unmatched_total:
        print('  [WARN] 共 %d 条 Remark 无法定位到挂靠行(已丢弃, 不再兜底到最后一行)'
              % remark_unmatched_total)

    # ── Summary: nearest ETB per vessel (dedup by vessel across routes) ──
    # Rule: prefer ETB >= today (next upcoming call); among futures pick earliest;
    #       if no future ETB, pick the most recent past ETB (closest to today).
    # 2026-11-06 起按【船身份 vid】聚合：同一艘船改名后旧段/新段仍只出一行
    # （显示的是"最近那条船期"所属段的名字，因此自然显示新名）。
    vessel_rows = {}  # vid -> list of (etb_d, row, route, vb)
    for vb in vessel_blocks:
        for (r, rt) in vb['schedule_rows']:
            etb_v = ws_src.cell(r, 10).value
            if isinstance(etb_v, datetime):
                vessel_rows.setdefault(vb.get('vid') or vb['vessel_full'], []).append((etb_v.date(), r, rt, vb))

    vessel_best = {}
    summary_row_set = set()
    for vname, entries in vessel_rows.items():
        def _key(e):
            etb_d = e[0]
            if etb_d >= today:
                return (0, etb_d)          # future: always preferred, earlier = better
            return (1, today - etb_d)      # past: (1, gap); smaller gap (more recent) = better
        best_etb, best_row, best_rt, vb = sorted(entries, key=_key)[0]
        vessel_best[vname] = (best_etb, best_row, best_rt, vb)

    results = []
    for vname, (best_etb, best_row, best_rt, vb) in vessel_best.items():
        summary_row_set.add(best_row)
        r = best_row
        rec = {
            'route':       best_rt,
            'vessel':      vb['vessel_full'],
            'vesselCur':   vb.get('vessel_cur') or vb['vessel_full'],
            'vid':         vb.get('vid') or vb['vessel_full'],
            'code':        vb['vessel_code'],
            'pic':         vb['pic'],
            'port':        get_str(ws_src.cell(r, 1).value),
            'manIn':       get_str(ws_src.cell(r, 2).value),
            'wait':        get_str(ws_src.cell(r, 3).value),
            'proforma':    get_str(ws_src.cell(r, 4).value),
            'voy':         get_str(ws_src.cell(r, 7).value),
            'ltmEta':      fmt_dt(ws_src.cell(r, 5).value),
            'ltmEtd':      fmt_dt(ws_src.cell(r, 6).value),
            'date':        fmt_dt(ws_src.cell(r, 8).value),
            'eta':         fmt_dt(ws_src.cell(r, 9).value),
            'etaRaw':      ws_src.cell(r, 9).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 9).value, datetime) else '',
            'etbRaw':      ws_src.cell(r, 10).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 10).value, datetime) else '',
            'etdRaw':      ws_src.cell(r, 11).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 11).value, datetime) else '',
            'etaSort':     fmt_sort(ws_src.cell(r, 9).value),
            'etbSort':     fmt_sort(ws_src.cell(r, 10).value),
            'etdSort':     fmt_sort(ws_src.cell(r, 11).value),
            'etb':         fmt_dt(ws_src.cell(r, 10).value),
            'etd':         fmt_dt(ws_src.cell(r, 11).value),
            'run':         get_str(ws_src.cell(r, 12).value),
            'portStay':    get_str(ws_src.cell(r, 13).value),
            'fspDistance': get_str(ws_src.cell(r, 14).value),
            'speed':       get_str(ws_src.cell(r, 15).value),
            'etaDelay':    get_str(ws_src.cell(r, 16).value),
            'etdDelay':    get_str(ws_src.cell(r, 17).value),
            'remark':      vb['remarks_by_row'].get(r, ''),
        }
        results.append(rec)

    # ── Full Schedule: ALL port rows for ALL vessels ──
    full_schedule = []
    for vb in vessel_blocks:
        for (r, rt) in vb['schedule_rows']:
            full_schedule.append({
                'route':       rt,
                'vessel':      vb['vessel_full'],
                'vesselCur':   vb.get('vessel_cur') or vb['vessel_full'],
                'vid':         vb.get('vid') or vb['vessel_full'],
                'code':        vb['vessel_code'],
                'pic':         vb['pic'],
                'port':        get_str(ws_src.cell(r, 1).value),
                'manIn':       get_str(ws_src.cell(r, 2).value),
                'wait':        get_str(ws_src.cell(r, 3).value),
                'proforma':    get_str(ws_src.cell(r, 4).value),
                'voy':         get_str(ws_src.cell(r, 7).value),
                'ltmEta':      fmt_dt(ws_src.cell(r, 5).value),
                'ltmEtd':      fmt_dt(ws_src.cell(r, 6).value),
                'date':        fmt_dt(ws_src.cell(r, 8).value),
                'eta':         fmt_dt(ws_src.cell(r, 9).value),
                'etaRaw':      ws_src.cell(r, 9).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 9).value, datetime) else '',
                'etbRaw':      ws_src.cell(r, 10).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 10).value, datetime) else '',
                'etdRaw':      ws_src.cell(r, 11).value.strftime('%Y-%m-%d') if isinstance(ws_src.cell(r, 11).value, datetime) else '',
                'etb':         fmt_dt(ws_src.cell(r, 10).value),
                'etd':         fmt_dt(ws_src.cell(r, 11).value),
                'run':         get_str(ws_src.cell(r, 12).value),
                'portStay':    get_str(ws_src.cell(r, 13).value),
                'fspDistance': get_str(ws_src.cell(r, 14).value),
                'speed':       get_str(ws_src.cell(r, 15).value),
                'etaDelay':    get_str(ws_src.cell(r, 16).value),
                'etdDelay':    get_str(ws_src.cell(r, 17).value),
                'remark':      vb['remarks_by_row'].get(r, ''),
                'isSummary':   r in summary_row_set,
            })

    # ── Full Schedule 去重（2026-12-09 用户确认替换旧口径）─────────────────
    # 同一条船 + 同一港口，只要 ETA / ETB / ETD 有一个对应字段相同即视为重复。
    # 重复来源通常是：同一段船期被多个源文件 / 多个 sheet 重复采集，
    #                或同一艘船在「在营」与「已下线船舶」目录里各留了一份。
    #
    # 口径由 FULL_DEDUP_MODE 控制（见文件顶部），默认 'biz'：
    #   船身份 + 港口 + 任一对应时间字段相同 → 同一重复组（可传递）。
    #   （键里**不含** route / voy —— 用户明确指定，跨航线段也会被合并）
    # 保留策略（FULL_DEDUP_KEEP，默认 'last'）：**数据以最后一条为准** ——
    #   后出现的整行替换先出现的整行，并占据后者的位置。
    #   isSummary（UI 派生高亮标记，非业务数据）单独处理：组内任一条被 Summary
    #   选中，保留下来的那条也要带上高亮，防止黄色标记在去重后丢失。
    if FULL_DEDUP_MODE == 'off':
        full_dedup_removed = 0
    elif FULL_DEDUP_MODE == 'biz':
        _root_of, _groups = _dedup_groups(full_schedule)
        _sum_roots = set(_root_of[i] for i, _r in enumerate(full_schedule) if _r.get('isSummary'))
        _seen, _kept, _deduped = {}, {}, []
        for _i, _rec in enumerate(full_schedule):
            _root = _root_of[_i]
            if len(_groups[_root]) == 1:
                # 唯一行（含三个时间全空的行）：直接保留，不参与合并
                _deduped.append(_rec)
                continue
            _hit = _seen.get(_root)
            if _hit is None:
                # 该组首次出现：直接保留
                _seen[_root] = len(_deduped)
                _kept[_root] = _rec
                _deduped.append(_rec)
            elif FULL_DEDUP_KEEP == 'last':
                # 重复且保留后者：作废先出现的那条，当前行顶替其位置
                # 备注不随被作废的行一起丢 —— 同组是同一挂靠，备注应合并保留
                _merge_remark(_rec, _kept[_root])
                _deduped[_hit] = None
                _seen[_root] = len(_deduped)
                _kept[_root] = _rec
                _deduped.append(_rec)
            else:
                # 'first' —— 保留先出现的那条，当前行丢弃
                _merge_remark(_kept[_root], _rec)
                continue
        # 高亮标记补回保留行（_kept 与 _deduped 里的 dict 是同一对象，直接改即可）
        for _root, _r in _kept.items():
            if _root in _sum_roots:
                _r['isSummary'] = True
        _deduped = [_r for _r in _deduped if _r is not None]
        full_dedup_removed = len(full_schedule) - len(_deduped)
        full_schedule = _deduped
    else:
        # 'exact' —— 除 isSummary 外全部字段逐字相同才算重复（保持旧行为）
        _seen, _kept, _sum, _deduped = {}, {}, {}, []
        for _rec in full_schedule:
            _key = tuple(str(_v) for _k, _v in sorted(_rec.items()) if _k != 'isSummary')
            if _rec.get('isSummary'):
                _sum[_key] = True
            _hit = _seen.get(_key)
            if _hit is None:
                _seen[_key] = len(_deduped)
                _kept[_key] = _rec
                _deduped.append(_rec)
            elif FULL_DEDUP_KEEP == 'last':
                _merge_remark(_rec, _kept[_key])
                _deduped[_hit] = None
                _seen[_key] = len(_deduped)
                _kept[_key] = _rec
                _deduped.append(_rec)
            else:
                _merge_remark(_kept[_key], _rec)
                continue
        for _k, _r in _kept.items():
            if _sum.get(_k):
                _r['isSummary'] = True
        _deduped = [_r for _r in _deduped if _r is not None]
        full_dedup_removed = len(full_schedule) - len(_deduped)
        full_schedule = _deduped
    print('  Full Schedule 去重[%s/keep=%s]: 移除 %d 行重复船期, 剩余 %d 行'
          % (FULL_DEDUP_MODE, FULL_DEDUP_KEEP, full_dedup_removed, len(full_schedule)))

    # ── Port Congestion 自动标注（去重【之后】做：标注跟保留行自己的 wait 走，
    #    否则被丢弃行(wait>24)的标注会经 _merge_remark 带到保留行(wait<=24)上）──
    _cong_cnt = 0
    for _lst in (results, full_schedule):
        for _rec in _lst:
            if not str(_rec.get('remark') or '').strip():
                _h = _parse_wait_hours(_rec.get('wait'))
                if _h is not None and _h > CONGESTION_WAIT_H:
                    _rec['remark'] = CONGESTION_LABEL
                    _cong_cnt += 1
    if _cong_cnt:
        print('  [Port Congestion] Wait>24h 且无备注: 自动标注 %d 行 (Summary+Full)' % _cong_cnt)

    return {
        'date': today.strftime('%Y-%m-%d'),
        'generatedAt': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'vessels': results,
        'fullSchedule': full_schedule,
        'fullDedupRemoved': full_dedup_removed,
        'defaultEtaFrom': (today - timedelta(days=14)).strftime('%Y-%m-%d'),
        'defaultEtaTo':   (today + timedelta(days=30)).strftime('%Y-%m-%d'),
        'defaultEtbFrom': (today - timedelta(days=14)).strftime('%Y-%m-%d'),
        'defaultEtbTo':   (today + timedelta(days=30)).strftime('%Y-%m-%d'),
        'dataEtaMin':     data_eta_min.strftime('%Y-%m-%d') if data_eta_min else '',
        'dataEtaMax':     data_eta_max.strftime('%Y-%m-%d') if data_eta_max else '',
    }

# ── BOA 映射 (Port & Lane Mapping + 补充映射) ─────────────────────────────
# BOA 数据行从 Daily Movement 船期实时聚合 (前端跟随 Port Wait 日期筛选)，
# Lane→Trade / Port→Region 归类从映射表找；映射表未覆盖的在此补充。
# 映射表源: 2026-12-02 起 P 盘取消, 改 UNC 直连(优先); P:/Z: 为回退。候选列表自动探测。
_BOA_BASES = [
    r"\\10.2.4.15\culines\04 上海操作中心\01 船期管理科\船期管理\准班率BOA\2026\船期统计 2026 week 31.xlsx",
    r"P:\04 上海操作中心\01 船期管理科\船期管理\准班率BOA\2026\船期统计 2026 week 31.xlsx",
]
BOA_SRC = next((b for b in _BOA_BASES if os.path.exists(b)), _BOA_BASES[0])

# 代理联系表（各港口代理/本地操作岗联系人），用于 Maintenance 未维护明细的 Agent/OP 列
# 仅抽取岗位含 operation / ops / vsl operation 者（船东代表处 Operations Representative、
# 本地代理 Operation Manager / Vsl Operation 等），排除 Equipment Control 等非操作岗。
AGENT_SRC = next((b for b in [
    r"\\10.2.4.15\culines\04 上海操作中心\01 船期管理科\船期管理\CUL Agent Contact List 20260825 Thailand.xlsx",
    r"P:\04 上海操作中心\01 船期管理科\船期管理\CUL Agent Contact List 20260825 Thailand.xlsx",
] if os.path.exists(b)), r"\\10.2.4.15\culines\04 上海操作中心\01 船期管理科\船期管理\CUL Agent Contact List 20260825 Thailand.xlsx")

# 维护率数据源：Vessel Schedule / Port Log 维护情况台账
# 列: B=Service C=Vessel D=Voyage E=Direction F=Operator G=Port H=ETD
#      I=Port Log Y/N (Y/N)  J=Vessel Schedule Maintain Status (Maintain timely / Not maintained)
MAINT_SRC = r"C:\CULINES\Claw Report\Vessel Schedule Maintain Over Time.xlsx"
# 其他机器(如 culadmin, 挂 Z 盘)无 C:\CULINES 本地路径，改为从 SFTP(10.5.4.2:6622) 拉取，
# 保证任意机器生成的看板都含 Maintenance 数据。路径可用环境变量覆盖。
MAINT_SFTP_HOST = os.environ.get("MAINT_SFTP_HOST", "10.5.4.2")
MAINT_SFTP_PORT = int(os.environ.get("MAINT_SFTP_PORT", "6622"))
MAINT_SFTP_USER = os.environ.get("MAINT_SFTP_USER", "leah")
MAINT_SFTP_PASS = os.environ.get("MAINT_SFTP_PASS", "Fine@B!")
# SFTP 上 MAINT xlsx 的路径（默认与 Bapfile 同目录 /finebi/Master Data - Leah/）
MAINT_SFTP_REMOTE = os.environ.get("MAINT_SFTP_REMOTE", "/finebi/Master Data - Leah/Vessel Schedule Maintain Over Time.xlsx")
# 下载到 .cache/ (已被 .gitignore 忽略)，避免污染仓库
MAINT_LOCAL_CACHE = os.path.join(SCRIPT_DIR, ".cache", "Vessel Schedule Maintain Over Time.xlsx")

# ── BOA 映射：完整兜底映射表 ─────────────────────────────────────────────
# 说明：以下 lane→trade 与 port→region 为「Port & Lane Mapping」表全量快照
#       (船期统计 2026 week 31, 读取时间 2026-08-24) + 代码补充映射。
#       运行时优先读 P 盘映射表覆盖；P 盘不可达时用本兜底，保证 0 Unknown。
# 更新方式：映射表有增删时，手动同步本字典（或运行 gen_html.py 打印 diff）。

# Lane → Trade（42 条来自映射表 + 8 条补充 = 50 条）
BOA_LANE_TRADE_FALLBACK = {
    # ── 来自映射表 Port & Lane Mapping (42) ──
    'AEM': 'MD', 'AEX': 'EU', 'AG2': 'ME', 'AGX': 'ME', 'CCT': 'TH',
    'CES': 'EU', 'CGX': 'ME', 'CHT': 'TH', 'CIS': 'IN', 'CP1': 'PH',
    'CPX': 'MN', 'CST': 'TH', 'CV3': 'VN', 'CVT': 'TH', 'CVX': 'VN',
    'CVX2': 'VN', 'CVX3': 'VN', 'HDT': 'TW', 'IMR': 'ME', 'ISS': 'IN',
    'JPS': 'ME', 'NP2': 'PH', 'NSCT1': 'TW', 'NSX': 'TH', 'RBC1': 'TH',
    'REX': 'ME', 'SCT': 'TH', 'SCT2': 'TH', 'SGX': 'ME', 'SHX': 'VN',
    'SJA': 'ME', 'SL1': 'TH', 'ST3': 'TW', 'STD': 'TW', 'STX': 'TH',
    'SV2': 'VN', 'SVG': 'VN', 'TP1': 'US', 'TPC': 'TP', 'TPN': 'TP',
    'TPX': 'TP', 'VGX': 'ME',
    # ── 补充映射（映射表未覆盖，2026-08-13 用户确认/数据推断）──
    'RTS':  'ME',  # 红海-中东 (SAJED/EGSOK/OMSOH)，船期统计中 RTS→ME
    'NAX':  'MD',  # 用户确认 NAX=NAF→MD；地中海-北非线 (TRALI/TRIST)，与 AEM(MD) 港口重叠
    'RES':  'ME',  # 船期统计中 RES→ME (JOAQJ/EGSOK/SAJED)
    'HLX':  'ME',  # 船期统计中 HLX→ME (THLCH/SGSIN/INNSA/PKKHI)
    'GTS':  'ME',  # KR TASMAN: SAJED/YEADE/EGSOK/OMSOH 中东红海；同区域映射航线 SGX/CGX→ME
    'CGS':  'ME',  # 靠 AEKLF 为主；映射表中靠 AEKLF 的 SGX/CGX 都归 ME
    'CST/SL1': 'TH',  # 组合航线 CST/SL1 → TH (映射表中 CST→TH、SL1→TH)
}

# 某些船期的 route 列会错误地放 vessel code（如 ZGCD），需纠正为实际航线
VESSEL_ROUTE_OVERRIDE = {
    'ZGCD': 'AEM',  # ZHONG GU CHENG DU 实际属 AEM 航线
}

# ── Lane 行识别（2026-09-22）：每个港口行的 route = 向上最近的 lane 行 ──────
# 一艘船可能跨多个 lane 块（如 M. MARINER 同时有 CST 和 SGX 船期），
# 旧逻辑按 PIC 行 col1 向下继承会把整块抓成同一个 route（SGX 块被错抓成 SL1）。
# 正确做法：扫描时维护 cur_lane，col1∈ROUTE_SET 且 col9 非日期即 lane 行；
# 每个港口行(route) = 该时刻的 cur_lane。
# ROUTE_ORDER / is_lane_code / PORT_CODES 均从 build_fleet_movement 导入(单一事实来源), 不再本地重复定义。
ROUTE_SET = set(ROUTE_ORDER)

# ── CODE 来源（2026-09-22 用户指定）：PIC汇总.xlsx 的 D 列，按船名(B列)匹配 ──
PIC_XLSX = os.path.join(GEN_DIR, "PIC汇总.xlsx")

def _norm_vessel(s):
    return re.sub(r'[^A-Z0-9]', '', str(s).upper())

def load_pic_code_map(pic_path=None):
    """PIC汇总.xlsx: 返回 {规范化船名: 船代码}，文件不可达时返回空 dict（回退旧 col9 逻辑）。

    列位置【按表头定位】(2026-11-06)：用户在原 B「船名(显示)」后插入了「重命名」列，
    旧硬编码 row[3]=D 列(原船代码) 现在变成"文件夹名" —— 会把 Code 列整列污染成船名。
    表头识别: 「船名…」→ 船名列（排除"重命名"）；「…代码/CODE」→ 代码列。
    """
    pic_path = pic_path or PIC_XLSX
    m = {}
    if not os.path.exists(pic_path):
        print('WARN: PIC汇总.xlsx 不存在，Code 回退 PIC 行 col9:', pic_path)
        return m
    try:
        wb = openpyxl.load_workbook(pic_path, read_only=True, data_only=True)
        ws = wb.active
        col_name, col_code = 1, 3          # 旧布局兜底(B=船名, D=船代码)
        for ri, row in enumerate(ws.iter_rows(values_only=True), 1):
            if ri == 1:
                col_name = col_code = None
                for i, h in enumerate(row):
                    hs = str(h or '').upper().replace(' ', '')
                    if col_name is None and ('船名' in hs or 'VESSEL' in hs or 'SHIP' in hs):
                        col_name = i
                    if col_code is None and ('代码' in hs or 'CODE' in hs):
                        col_code = i
                col_name = 1 if col_name is None else col_name
                col_code = 3 if col_code is None else col_code
                continue
            vessel = row[col_name] if len(row) > col_name else None
            code = row[col_code] if len(row) > col_code else None
            if vessel and code:
                m[_norm_vessel(vessel)] = str(code).strip()
        wb.close()
        print(f'  -> PIC汇总 code 映射 {len(m)} 条 ({pic_path})')
    except Exception as e:
        print('WARN load PIC汇总 failed:', e)
    return m

# Port → Region（75 条来自映射表 + 19 条补充 = 94 条）
BOA_PORT_REGION_FALLBACK = {
    # ── 来自映射表 Port & Lane Mapping (75) ──
    'AEJEA': 'Intra Asia', 'BEANR': 'Europe', 'CNGCT': 'China Mainland',
    'CNHMN': 'China Mainland', 'CNHUA': 'China Mainland', 'CNHUI': 'China Mainland',
    'CNNAS': 'China Mainland', 'CNNGB': 'China Mainland', 'CNSHA': 'China Mainland',
    'CNSHH': 'China Mainland', 'CNSHK': 'China Mainland', 'CNSWA': 'China Mainland',
    'CNTAO': 'China Mainland', 'CNTNJ': 'China Mainland', 'CNWIT': 'China Mainland',
    'CNXGG': 'China Mainland', 'CNXMN': 'China Mainland', 'CNXNA': 'China Mainland',
    'CNXNG': 'China Mainland', 'CNYPN': 'China Mainland', 'CNYTN': 'China Mainland',
    'DEHAM': 'Europe', 'DJJIB': 'AF', 'EGALY': 'Intra Asia', 'EGSOK': 'Intra Asia',
    'EGSUE': 'Intra Asia', 'GBSOU': 'Europe', 'GBTIL': 'Europe', 'GRPIR': 'Europe',
    'HKHKG': 'China HK & TW', 'IDJKT': 'Intra Asia', 'ILASD': 'Europe',
    'ILHFA': 'Europe', 'INMUN': 'Intra Asia', 'INNSA': 'Intra Asia',
    'KHKOS': 'Intra Asia', 'KRPUS': 'Intra Asia', 'MYPKG': 'Intra Asia',
    'MYPKN': 'Intra Asia', 'MYPKW': 'Intra Asia', 'NLAMS': 'Europe',
    'NLRTM': 'Europe', 'OMSOH': 'Intra Asia', 'PHMNL': 'Intra Asia',
    'PHMNN': 'Intra Asia', 'PHSPS': 'Intra Asia', 'PKKHI': 'Intra Asia',
    'QAHMD': 'Intra Asia', 'SADMM': 'Intra Asia', 'SAJED': 'Intra Asia',
    'SDPZU': 'AF', 'SGSIN': 'Intra Asia', 'THBKK': 'Intra Asia',
    'THBKS': 'Intra Asia', 'THLCH': 'Intra Asia', 'THSCS': 'Intra Asia',
    'TRALI': 'Europe', 'TRGEB': 'Intra Asia', 'TRIST': 'Europe',
    'TRIZT': 'Europe', 'TRMER': 'Europe', 'TWKEL': 'China HK & TW',
    'TWKHH': 'China HK & TW', 'TWTPE': 'China HK & TW', 'TWTXG': 'China HK & TW',
    'USLAX': 'US', 'USLGB': 'US', 'USOAK': 'US', 'VNDAD': 'Intra Asia',
    'VNDAN': 'Intra Asia', 'VNHCM': 'Intra Asia', 'VNHPH': 'Intra Asia',
    'VNSGN': 'Intra Asia', 'VNVUT': 'Intra Asia', 'YEADE': 'Intra Asia',
    # ── 补充映射（映射表未覆盖，2026-08-13）──
    'DZALG': 'AF', 'AEKLF': 'Intra Asia', 'LYMRA': 'AF', 'LYBEN': 'AF',
    'EGSUZ': 'Intra Asia', 'SAGIZ': 'Intra Asia', 'MALTA': 'Europe', 'JOAQJ': 'Intra Asia',
    'EGSGA': 'Intra Asia', 'INKDL': 'Intra Asia', 'CNDCB': 'China Mainland', 'EGSAF': 'Intra Asia',
    'AOAQJ': 'AF', 'EGDAM': 'Intra Asia', 'TNRDS': 'AF', 'GRSKG': 'Europe',
    'THPAT': 'Intra Asia', 'THSSW': 'Intra Asia',  # 泰国港口，与映射表 THBKK/THSCS/THLCH/THBKS 一致
    'TUZLA': 'Europe',  # 土耳其伊斯坦布尔附近，与映射表 TRIST/TRIZT 一致
}

def load_boa_mappings():
    """读取映射表 Port & Lane Mapping 覆盖兜底映射；映射表缺失(P 盘不可达)时用兜底，不报错。
    返回 (lane_trade, port_region) dict。任何环境下都保证完整映射 → BOA 0 Unknown。
    """
    lane_trade  = dict(BOA_LANE_TRADE_FALLBACK)
    port_region = dict(BOA_PORT_REGION_FALLBACK)
    n_map_lane = n_map_port = 0
    try:
        wb = openpyxl.load_workbook(BOA_SRC, data_only=True, read_only=True)
        if 'Port & Lane Mapping' in wb.sheetnames:
            ws_map = wb['Port & Lane Mapping']
            for row in ws_map.iter_rows(min_row=2, max_col=6, values_only=True):
                port, region, _, lane, trade = row[0], row[1], row[3], row[4], row[5]
                if port and region:
                    p_norm = re.sub(r'\s*\(.*?\)', '', str(port).strip()).strip()
                    port_region[p_norm] = str(region).strip()
                    n_map_port += 1
                if lane and trade:
                    lane_trade[str(lane).strip()] = str(trade).strip()
                    n_map_lane += 1
            print(f'  [BOA] mapping source OK: {n_map_lane} lanes, {n_map_port} ports from sheet')
        else:
            print('  [BOA] sheet "Port & Lane Mapping" not found, using fallback')
    except Exception as e:
        print('  [BOA] mapping source unavailable, using FALLBACK mapping:', e)
    print(f'  [BOA] final mappings: {len(lane_trade)} lanes, {len(port_region)} ports')
    return lane_trade, port_region

# ── Maintenance (Vessel Schedule / Port Log 维护率) 数据源 ────────────────
def ensure_maint_source():
    """返回可用的 MAINT xlsx 本地路径。读取优先级：
    1) 本机 C:\\CULINES 副本（leahliu 机器，无需 VPN）；
    2) 从 SFTP(10.5.4.2:6622) 下载到 .cache/（culadmin 等无本地副本的机器，需 VPN）。
    两者皆不可达返回 None，load_maint_data 将输出空 records 而不崩溃。"""
    if os.path.exists(MAINT_SRC):
        mt = datetime.fromtimestamp(os.path.getmtime(MAINT_SRC)).strftime('%Y-%m-%d %H:%M')
        return MAINT_SRC, mt + ' (local copy)'
    try:
        import paramiko
        os.makedirs(os.path.dirname(MAINT_LOCAL_CACHE), exist_ok=True)
        t = paramiko.Transport((MAINT_SFTP_HOST, MAINT_SFTP_PORT))
        try:
            t.connect(username=MAINT_SFTP_USER, password=MAINT_SFTP_PASS)
            sftp = paramiko.SFTPClient.from_transport(t)
            st = sftp.stat(MAINT_SFTP_REMOTE)
            rmt_time = datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M')
            print(f"  [MAINT] SFTP found {MAINT_SFTP_REMOTE}  mtime={rmt_time}", flush=True)
            tmp = MAINT_LOCAL_CACHE + ".part"
            sftp.get(MAINT_SFTP_REMOTE, tmp)
            os.replace(tmp, MAINT_LOCAL_CACHE)
            print(f"  [MAINT] downloaded from SFTP -> {MAINT_LOCAL_CACHE} ({os.path.getsize(MAINT_LOCAL_CACHE):,} bytes)", flush=True)
        finally:
            try: sftp.close()
            except Exception: pass
            try: t.close()
            except Exception: pass
        return MAINT_LOCAL_CACHE, rmt_time + ' (SFTP)'
    except Exception as e:
        msg = str(e)
        print(f"  [MAINT] SFTP fetch failed: {msg}", file=sys.stderr, flush=True)
        if "10060" in msg or "timed out" in msg.lower() or "Unable to connect" in msg:
            print("  [MAINT] Hint: 10.5.4.2 is internal — connect VPN first.", file=sys.stderr, flush=True)
        return None, ''

# ── 维护率台账列头识别（新旧文件兼容）───────────────────────────────────
# 旧文件列: B=Service C=Vessel D=Voyage E=Direction F=Operator G=Port H=ETD
#           I=Port Log Y/N J=Vessel Schedule Maintain Status
# 新文件(SFTP 改名后)删除了 Vessel 列、整体左移，ETD 时间列落在原 Port 位置，
# 必须按表头名映射，不能依赖固定列位置。
MAINT_HEADER_TOKENS = [
    ('plog',     ('port log', 'portlog', 'plog'),  None),
    ('vsched',   ('vessel schedule', 'vsched'),    None),
    ('service',  ('service',),    None),
    ('vessel',   ('vessel',),     ('vessel schedule',)),
    ('voyage',   ('voyage',),     None),
    ('dir',      ('direction', 'dir'),  None),
    ('operator', ('operator', 'op'),   None),
    ('port',     ('port',),       ('port log',)),
    ('etd',      ('etd',),        None),
]

def _norm_hdr(h):
    """表头归一化：转小写、去非字母数字。"""
    return re.sub(r'[^a-z0-9]', '', str(h or '').strip().lower())

def _hdr_has(nh, *tokens):
    for t in tokens:
        nt = _norm_hdr(t)
        if nh == nt or nh.startswith(nt) or nt in nh:
            return True
    return False

def detect_maint_columns(header_row):
    """按表头名解析列索引(0-based)；表头不可识别返回 None。
    复合名('port log'/'vessel schedule')优先匹配，防止 'port'/'vessel' 误吞。"""
    if not header_row:
        return None
    cols = {}
    for key, tokens, guard in MAINT_HEADER_TOKENS:
        for ci, h in enumerate(header_row):
            nh = _norm_hdr(h)
            if not nh or not _hdr_has(nh, *tokens):
                continue
            if guard and _hdr_has(nh, *guard):
                continue
            cols[key] = ci
            break
    if 'service' not in cols or 'port' not in cols:
        return None
    return cols

# 旧固定布局（0-based）: service=1 vessel=2 voyage=3 dir=4 operator=5
#                        port=6 etd=7 plog=8 vsched=9
LEGACY_MAINT_COLS = {'service': 1, 'vessel': 2, 'voyage': 3, 'dir': 4,
                     'operator': 5, 'port': 6, 'etd': 7, 'plog': 8, 'vsched': 9}
PORT_CODE_RE = re.compile(r'^[A-Z]{4,5}[A-Z0-9]{0,2}$')

def load_maint_data():
    """读取维护率台账，返回 {date, generatedAt, source, records:[...], sourceMtime}。
    列映射优先级：1) 表头名识别(兼容列顺序变化/缺列)；2) port 列内容校验(港口码 vs 时间)；
    3) 旧固定布局回退。任何环境（含源文件不可达）都返回合法结构，生成脚本不崩溃。"""
    src_ret = ensure_maint_source()
    if isinstance(src_ret, tuple) and len(src_ret) >= 2:
        src, src_mtime = src_ret[0], src_ret[1]
    else:
        src, src_mtime = src_ret, ''
    out = {'date': '', 'generatedAt': datetime.now().strftime('%Y-%m-%d %H:%M'),
           'source': src or '(no source)', 'records': [], 'sourceMtime': src_mtime,
           'vschedAvailable': False}
    if not src or not os.path.exists(src):
        print('  [MAINT] no source available -> empty records')
        return out
    try:
        wb = openpyxl.load_workbook(src, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            out['source'] = (src or '') + '  ·  UNAVAILABLE: empty workbook'
            print('  [MAINT] source unavailable: empty workbook')
            return out

        def _get(row, key):
            ci = cols.get(key)
            return row[ci] if ci is not None and ci < len(row) else None

        def _looks_like_port_col(r0):
            sample = [_get(r, 'port') for r in rows[r0:r0 + 300]]
            vals = [str(v).strip() for v in sample if v is not None and str(v).strip()]
            if not vals:
                return False
            hits = sum(1 for v in vals if PORT_CODE_RE.match(v))
            return hits / len(vals) >= 0.5

        # 1) 表头名识别（第 1 行可能是标题行，再试行 2）
        cols, data_start = None, 1
        for ri in (0, 1):
            if ri >= len(rows):
                break
            c = detect_maint_columns(rows[ri])
            if c:
                cols, data_start = c, ri + 1
                print('  [MAINT] columns mapped by header (row %d): %s' %
                      (ri + 1, ', '.join('%s=%s' % (k, v) for k, v in sorted(c.items()))))
                break
        # 2) 回退旧固定布局
        if cols is None:
            cols = dict(LEGACY_MAINT_COLS)
            data_start = 1
            print('  [MAINT] header not recognized, fallback to legacy fixed layout')
        # 3) port 列内容校验：超过一半非空值是港口码才认为正确，否则试旧布局
        if not _looks_like_port_col(data_start) and cols != LEGACY_MAINT_COLS:
            print('  [MAINT] port column validation failed (looks like non-port values), trying legacy layout')
            cols = dict(LEGACY_MAINT_COLS)
            data_start = 1

        recs = []
        etds = []
        vsched_seen = False
        for row in rows[data_start:]:
            svc = _get(row, 'service')
            port = _get(row, 'port')
            if (svc is None or str(svc).strip() == '') and (port is None or str(port).strip() == ''):
                continue  # 跳过空行
            etd_raw = _get(row, 'etd')
            if etd_raw is not None:
                etd = etd_raw.strftime('%Y-%m-%d') if hasattr(etd_raw, 'strftime') else str(etd_raw)[:10]
            else:
                etd = ''
            if etd:
                etds.append(etd)
            vsched_raw = _get(row, 'vsched')
            plog_raw = _get(row, 'plog')
            vsched_s = '' if vsched_raw is None else str(vsched_raw).strip().lower()
            if vsched_s:
                vsched_seen = True   # 上游仍导出 Vessel Schedule 列(存在非空值)
            recs.append({
                'service':  '' if svc is None else str(svc).strip(),
                'vessel':   '' if _get(row, 'vessel') is None else str(_get(row, 'vessel')).strip(),
                'voyage':   '' if _get(row, 'voyage') is None else str(_get(row, 'voyage')).strip(),
                'dir':      '' if _get(row, 'dir') is None else str(_get(row, 'dir')).strip(),
                'operator': '' if _get(row, 'operator') is None else str(_get(row, 'operator')).strip(),
                'port':     '' if port is None else str(port).strip(),
                'etd':      etd,
                'plog':     '' if plog_raw is None else str(plog_raw).strip().upper(),
                # Vessel Schedule Maintain Status: 仅 "Maintain timely" 视为已维护，其余(Not maintained/空)视为未维护
                'vsched':   1 if vsched_s == 'maintain timely' else 0,
            })
        out['records'] = recs
        out['vschedAvailable'] = vsched_seen
        out['date'] = (min(etds) + ' ~ ' + max(etds)) if etds else ''
        out['source'] = src + f"  ·  {len(recs)} rows  ·  ETD {out['date']}"
        print(f'  [MAINT] source OK: {len(recs)} rows from {os.path.basename(src)}')
    except Exception as e:
        out['source'] = (src or '') + '  ·  UNAVAILABLE: ' + str(e)
        print('  [MAINT] source unavailable:', e)
    return out

# ── 防回退保护：坏源(有记录却 vsched 全 0) 时恢复 last-good 数据 ──────────
def _maint_is_broken(maint):
    """坏源特征：记录数充足、且 Vessel Schedule 列【存在】却全 0。
    2026-08 起上游 SFTP 导出删除了 'Vessel Schedule' 列(新格式)——列缺失
    (vschedAvailable=False)属正常格式：照常采用最新数据，前端 vsched 部分显示 '—'，
    不算坏源。仅当列有值却没有任何一条 'Maintain timely'(疑似坏下载)才回退 last-good。"""
    recs = maint.get('records') or []
    if len(recs) < 50:
        return False
    if not maint.get('vschedAvailable', True):
        return False   # 新格式：Vessel Schedule 列已停供，数据本身有效
    vsched_ok = sum(1 for r in recs if r.get('vsched') == 1)
    return vsched_ok == 0

def _maint_shrunk(maint, ref, ratio=0.8):
    """源数据相对 last-good 明显缩水（默认 <80% 行数）→ 上游导出范围变窄/坏导出。

    2026-09-03 实例：C:\\CULINES\\Claw Report\\Vessel Schedule Maintain Over Time.xlsx
    被上游刷新后从 24,917 行（2025-01-01 ~ 2026-08）掉到 9,283 行（只剩 2026 年），
    vsched 列仍然有值所以 _maint_is_broken() 抓不到 —— 直接发布会让 2025 年历史
    整个消失。缩水时不硬拒绝（那会让看板永久冻结在旧数据），而是走 _maint_merge()
    做并集：老记录保住、新记录补进来。"""
    n_new = len(maint.get('records') or [])
    n_ref = len((ref or {}).get('records') or [])
    return n_ref >= 200 and n_new < n_ref * ratio

def _maint_key(r):
    """一条维护记录的唯一键：同一艘船同一个航次同一个港口同一天只应有一条。"""
    return (str(r.get('vessel') or '').strip(), str(r.get('voyage') or '').strip(),
            str(r.get('dir') or '').strip(),     str(r.get('port') or '').strip(),
            str(r.get('etd') or '').strip())

def _maint_merge(old, new):
    """并集合并 last-good(old) 与新源(new)，键 = _maint_key()。
      · old 独有的键  → 保留（2025 历史不会因上游导出范围缩到 2026 而消失）
      · 两边都有      → 采用 new（上游是更晚的导出，维护状态以新为准）
      · new 独有的键  → 追加（新增航次能进来，看板不会被冻结）
    返回合并后的 dict，并带上 _merged 统计供日志核对。"""
    merged, order = {}, []
    for r in (old.get('records') or []):
        k = _maint_key(r)
        merged[k] = r
        order.append(k)
    n_add = n_upd = 0
    for r in (new.get('records') or []):
        k = _maint_key(r)
        if k in merged:
            n_upd += 1
        else:
            n_add += 1
            order.append(k)
        merged[k] = r
    recs = [merged[k] for k in order]
    out = dict(new)
    out['records'] = recs
    # date / source 要按合并后的记录重算，否则前端显示的范围会跟数据对不上
    etds = sorted({str(r.get('etd') or '') for r in recs if r.get('etd')})
    out['date'] = (etds[0] + ' ~ ' + etds[-1]) if etds else ''
    out['source'] = (new.get('source') or '') + '  ·  MERGED with last-good'
    out['_merged'] = {'kept': len(order) - n_add - n_upd, 'updated': n_upd,
                      'added': n_add, 'total': len(recs)}
    return out

def _extract_maint_from_html(html_path):
    """从已生成的 HTML 抽取 const MAINT_DATA = {...}; 返回 dict 或 None。"""
    try:
        with open(html_path, 'r', encoding='utf-8') as f:
            txt = f.read()
    except Exception:
        return None
    m = re.search(r'const MAINT_DATA\s*=\s*(\{.*\})\s*;$', txt, re.M)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except Exception:
        return None

MAINT_SNAPSHOT = os.path.join(SCRIPT_DIR, 'maint_snapshot.json')

def _save_maint_snapshot(maint):
    try:
        with open(MAINT_SNAPSHOT, 'w', encoding='utf-8') as f:
            json.dump(maint, f, ensure_ascii=False)
    except Exception as e:
        print('  [MAINT] snapshot save failed:', e, file=sys.stderr)

def load_agent_contacts(src=None):
    """从《CUL Agent Contact List》xlsx 抽取各港口「操作岗(operation/ops)」联系人。

    返回 {PORT_CODE: [{'name','desig','src','email','tel','mobile'}, ...]}
    港口码 = 分表名（与 MAINT_DATA.port 一致：EGSOK / SAJED / THLCH …）。
    无操作岗联系人的港口不进入结果（前端显示 —）。

    ── 2026-08-31 重写（Leah 反馈：TRIZT 只抓到船东代表 Nick Tian，当地代理的
       operations 人员一个都没抓到）。三条关键改动 ──────────────────────
    1) 抓全部区块，不再只有「船东代表处」：
         · 船东代表处 Owner's Representative Office（我司驻外代表，如 Nick Tian）
         · General Agent（当地代理，如 TRIZT 的 Sertaç KURT 等 Operations 组）
         · Cargo Agent / Sub Agent（第三方代理里挂 operation 头衔的人）
       用 src 字段区分来源，前端与导出都会标出来。
    2) Department 列 forward-fill：General Agent 区块只在「区块首行」写部门名
       （如 "Operations"），后续行留空表示同部门。旧版逐行判断 → 每行都要自带
       部门值才被收录 → 这就是漏人的根因（TRIZT 11 人只进了 1 个）。
    3) email / tel / mobile 拆成独立字段（前端与 Excel 导出各占一列），
       不再挤在一个单元格里。
    """
    import re as _re, glob as _glob
    if src is None:
        src = AGENT_SRC
    # 文件不存在时回退到同目录最新版本
    if not os.path.exists(src):
        cand = sorted(_glob.glob(os.path.join(os.path.dirname(src) or '.',
                        'CUL Agent Contact List*.xlsx')))
        if cand:
            src = cand[-1]
    if not os.path.exists(src):
        print('  [AGENT] WARN: contact list not found (%s) — Agent/OP column will be empty.' % src,
              file=sys.stderr, flush=True)
        return {}
    try:
        wb = openpyxl.load_workbook(src, data_only=True)
    except Exception as e:
        print('  [AGENT] WARN: failed to open %s: %s' % (src, e), file=sys.stderr, flush=True)
        return {}

    # Operation 岗判定：英文 operation(s)/ops，中文 操作/船务/现场
    OP_RE    = _re.compile(r'(operat|\bops\b|操作|船务|现场)', _re.I)
    # 简写 "OP"（如青岛「销售副经理兼OP / Assistant Sales Manager & OP」）。
    # 必须前后都不是英文字母，否则 SHOP / TOP / COOP 会误命中；中文紧邻时 \b 失效，
    # 所以用 lookaround 而不是 \b。
    OP_ABBR_RE = _re.compile(r'(?<![A-Za-z])OP(?![A-Za-z])')
    def is_op(dept, desig):
        t = (dept or '') + ' ' + (desig or '')
        return bool(OP_RE.search(t) or OP_ABBR_RE.search(t))
    EMAIL_RE = _re.compile(r'@')
    ADDR_RE  = _re.compile(r'(地址|Office\s*address|Postal|邮编)', _re.I)

    def norm(s):
        return _re.sub(r'[^a-z0-9]', '', str(s or '').strip().lower())

    def _nkey(s):
        """姓名归一：小写 + 去掉所有非字母数字/汉字，用于判断「是不是同一个人」。"""
        return _re.sub(r'[^a-z0-9\u4e00-\u9fff]', '', str(s or '').lower())

    # 列识别：关键字按 (字段, 英文关键字, 中文关键字) 顺序匹配，每列只认领一个角色。
    # 顺序有意：dept/desig 先于 name，mobile 先于 tel（否则 "Mobile Phone" 会被
    # phone 抢去当固话），email 最后（"E-mail" 里没有 dept/desig/tel 关键字）。
    KW = [
        ('dept',   ('department', 'branch'),              ('部门', '分支')),
        ('desig',  ('position', 'designation', 'jobtitle'), ('岗位', '职务', '职衔')),
        ('name',   ('name',),                             ('姓名', '名字')),
        ('mobile', ('mobile', 'handphone', 'cellphone'),  ('手机', '移动电话')),
        ('tel',    ('telephone', 'directline', 'tel', 'phone', 'line'), ('电话', '座机', '直线', '固话')),
        ('email',  ('email', 'mail'),                     ('邮件', '邮箱', '电子信箱')),
    ]
    def scan_header(cells):
        h = dict((k, None) for k, _, _ in KW)
        for i, raw in enumerate(cells):
            n = norm(raw); s = str(raw or '').strip()
            if not n and not s:
                continue
            for key, en, cn in KW:
                if h[key] is not None:
                    continue
                if any(k in n for k in en) or any(k in s for k in cn):
                    h[key] = i
                    break
        # 必须能认出「姓名」列，且至少有一种联系方式，否则不是联系人表
        if h['name'] is None:
            return None
        if h['email'] is None and h['tel'] is None and h['mobile'] is None:
            return None
        return h

    # 区块标题行（占 1~2 个单元格、短文本），决定 src 归属
    SEC_PAT = [
        (_re.compile(r"(船东代表|owner'?s?\s*rep)", _re.I),   'Owner Rep'),
        (_re.compile(r"cargo\s*agent", _re.I),                'Cargo Agent'),
        (_re.compile(r"sub[\s\-]*agent", _re.I),              'Sub Agent'),
        (_re.compile(r"general\s*agent", _re.I),              'General Agent'),
    ]
    # 代理公司名/办事处名不能当成区块标题（否则会覆盖掉上一行的 "General Agent"）
    NOT_SEC_RE = _re.compile(r'(ltd|llc|inc|co\.|corp|公司|办事处|office|branch|@|pte|sdn|jsc)', _re.I)
    def section_of(cells):
        ne = [c for c in cells if c]
        if not ne or len(ne) > 2:
            return None
        txt = ' '.join(ne).strip()
        if len(txt) > 60:
            return None
        # 已知区块名优先（"Owner's Representative Office" 里也带 Office，
        # 所以必须在公司名排除规则之前判断，否则会被误当成公司名丢掉）
        for pat, label in SEC_PAT:
            if pat.search(txt):
                return label
        if NOT_SEC_RE.search(txt):
            return None
        if _re.search(r'(agent|代理|代表处)', txt, _re.I):
            return txt[:24]
        return None

    SRC_ORDER = {'Owner Rep': 0, 'General Agent': 1, 'Cargo Agent': 2, 'Sub Agent': 3}

    def clean(v):
        v = _re.sub(r'\s+', ' ', str(v or '')).strip()
        return '' if v in ('/', '-', '—', '–', 'N/A', 'n/a') else v

    result = {}
    for sheet in wb.sheetnames:
        if norm(sheet) == 'masterlist':
            continue
        ws = wb[sheet]
        port = sheet.strip().upper()
        contacts, by_name, by_email = [], {}, {}
        header = None      # 当前表头（列索引 dict）
        head_cells = []    # 表头那一行的原始文本（用于找「姓名」后面那个无表头列）
        ff_dept = ''       # Department 列向下填充值
        cur_sec = ''

        for row in ws.iter_rows(values_only=True):
            cells = [("" if v is None else
                      (v.strftime('%Y-%m-%d') if hasattr(v, 'strftime') else str(v)).strip())
                     for v in row]
            if not any(cells):
                continue

            sec = section_of(cells)
            if sec:
                cur_sec = sec
                continue

            h = scan_header(cells)
            if h:
                header, head_cells = h, cells
                ff_dept = ''          # 换表头 → 部门填充从头开始
                continue
            if header is None:
                continue

            def get(k):
                i = header[k]
                return cells[i] if (i is not None and i < len(cells)) else ''

            raw_dept = get('dept')
            if raw_dept:
                ff_dept = raw_dept          # ← forward-fill 的关键
            desig = get('desig')
            name  = get('name')

            # 很多表把「英文名」放在姓名列右边一个「无表头」的列里
            # （如 TRIZT：田益君 | Nick Tian；CNSHA：李佳 | Laszlo Li）→ 拼上
            ni = header['name']
            nxt = (ni + 1) if ni is not None else None
            if (nxt is not None and nxt < len(head_cells)
                    and not str(head_cells[nxt] or '').strip()
                    and nxt not in [header['email'], header['tel'], header['mobile'],
                                    header['dept'], header['desig']]):
                n2 = cells[nxt] if nxt < len(cells) else ''
                if n2 and len(n2) <= 40 and not _re.search(r'[@\d]', n2):
                    name = (name + ' ' + n2).strip()

            if not name or not _re.search(r'[A-Za-z\u4e00-\u9fff]', name):
                continue
            if ADDR_RE.search(name):                       # 地址行 / 备注行
                continue
            if norm(name) in ('ops', 'operation', 'operations'):
                continue

            # 部门（含向下填充）或岗位命中 operation 才算「操作岗」
            if not is_op(ff_dept, desig):
                continue

            email  = clean(get('email'))
            tel    = clean(get('tel'))
            mobile = clean(get('mobile'))
            if not (EMAIL_RE.search(email) or tel or mobile):
                continue

            em = ''
            for part in _re.split(r'[;,\s/]+', email):
                if EMAIL_RE.search(part):
                    em = part.strip().strip('.,;')
                    break
            if not em:
                for part in _re.split(r'[\n;]+', email):
                    if EMAIL_RE.search(part):
                        em = part.strip()
                        break

            # ── 去重 ──────────────────────────────────────────────────
            # 只合并「确属同一人」，命中时补全新信息而不是简单丢弃：
            #   a) 姓名归一后相同；
            #   b) 邮箱相同 且 两个姓名互相包含（CNXMN 的「王永煜 JeremyWang」与
            #      「Jeremy Wang」——同一人在两个区块各写了一遍）。
            # ⚠️ 不能只按 email 去重：INKOL 的 Kolkata Operations 五个人共用部门
            #    邮箱 ssacal.eqp@… ，按 email 去重会把 5 人压成 1 人。
            nk = _nkey(name)
            dup = by_name.get(nk) if nk else None
            if dup is None and em:
                for cand in by_email.get(em.lower(), []):
                    a, b = _nkey(cand['name']), nk
                    if a and b and (a in b or b in a):
                        dup = cand
                        break
            if dup is not None:
                if tel    and not dup['tel']:    dup['tel']    = tel
                if mobile and not dup['mobile']: dup['mobile'] = mobile
                if desig  and not dup['desig']:  dup['desig']  = desig
                if len(name.strip()) > len(dup['name']): dup['name'] = name.strip()
                continue
            # 船东代表处区块常见「岗位列留空、只有部门列有值」（如 TRIZT 的 Nick Tian
            # 部门=Operation Representative、岗位为空）→ 岗位回退用部门名
            rec = {'name': name.strip(), 'desig': (desig or ff_dept or '').strip(),
                   'src': cur_sec or 'Agent',
                   'email': em, 'tel': tel, 'mobile': mobile}
            if nk:
                by_name[nk] = rec
            if em:
                by_email.setdefault(em.lower(), []).append(rec)
            contacts.append(rec)

        if contacts:
            contacts.sort(key=lambda c: SRC_ORDER.get(c['src'], 9))
            result[port] = contacts

    n = sum(len(v) for v in result.values())
    print('  [AGENT] loaded OP contacts: %d ports / %d people from %s'
          % (len(result), n, os.path.basename(src)))
    return result

AGENT_SNAPSHOT = os.path.join(SCRIPT_DIR, 'agent_snapshot.json')

def _extract_agent_from_html(html_path):
    """从已生成的 HTML 抽取 const AGENT_BY_PORT = {...}; 返回 dict 或 None。"""
    try:
        with open(html_path, 'r', encoding='utf-8') as f:
            txt = f.read()
    except Exception:
        return None
    m = re.search(r'const AGENT_BY_PORT\s*=\s*(\{.*\})\s*;$', txt, re.M)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except Exception:
        return None

def _save_agent_snapshot(agent):
    try:
        with open(AGENT_SNAPSHOT, 'w', encoding='utf-8') as f:
            json.dump(agent, f, ensure_ascii=False)
    except Exception as e:
        print('  [AGENT] snapshot save failed:', e, file=sys.stderr)

def resolve_agent(out_path):
    """加载代理联系人；若为空（典型：culadmin 机器读不到 P: 盘的 CUL Agent Contact
    List，生成的 AGENT_BY_PORT 是 {}），从「现有 HTML 已嵌入数据」或「仓库内置快照」
    恢复，避免 Maintenance 未维护明细的 Agent / OP 列整列变成 —。
    源正常时刷新内置快照，供其他机器（culadmin）回退。

    与 resolve_maint() 同模式：本保护对「运行本脚本」的机器生效，
    且 agent_snapshot.json 已提交进仓库 —— culadmin pull 后即便读不到 P: 盘也能恢复。"""
    agent = load_agent_contacts()
    if agent:
        _save_agent_snapshot(agent)   # 源正常 → 刷新快照
        return agent
    print('  [AGENT] WARNING: no OP contacts loaded (P: drive contact list unreachable). '
          'Recovering last-good AGENT_BY_PORT to keep Agent/OP column populated...',
          file=sys.stderr, flush=True)
    # 1) 复用现有 HTML 内已嵌入的联系人（不依赖 git pull / VPN / P: 盘）
    if os.path.exists(out_path):
        rec = _extract_agent_from_html(out_path)
        if rec:
            print('  [AGENT] recovered %d ports from existing HTML.' % len(rec), flush=True)
            return rec
    # 2) 回退到内置快照（随仓库分发，culadmin 也能拿到）
    if os.path.exists(AGENT_SNAPSHOT):
        try:
            with open(AGENT_SNAPSHOT, 'r', encoding='utf-8') as f:
                rec = json.load(f)
            if rec:
                print('  [AGENT] recovered %d ports from bundled snapshot.' % len(rec), flush=True)
                return rec
        except Exception:
            pass
    print('  [AGENT] no recoverable contacts; Agent/OP column will be empty.',
          file=sys.stderr, flush=True)
    return agent

def _last_good_maint(out_path):
    """取 last-good MAINT_DATA → (dict|None, 来源说明)。
    优先复用现有 HTML 里已嵌入的数据（不依赖 git pull / VPN），其次用内置快照。"""
    if os.path.exists(out_path):
        rec = _extract_maint_from_html(out_path)
        if rec and not _maint_is_broken(rec):
            return rec, 'existing HTML'
    if os.path.exists(MAINT_SNAPSHOT):
        try:
            with open(MAINT_SNAPSHOT, 'r', encoding='utf-8') as f:
                rec = json.load(f)
            if not _maint_is_broken(rec):
                return rec, 'bundled snapshot'
        except Exception:
            pass
    return None, ''

def resolve_maint(out_path):
    """加载 MAINT；两道保护都命中 last-good 才回退：
      1) 坏源 —— 有记录却 vsched 全 0（会显示成 0% 维护率）；
      2) 缩水 —— 行数掉到 last-good 的 60% 以下（Maintenance 板块大面积消失）。
    源正常时刷新内置快照供其他机器回退。

    注意：本保护对「运行本脚本」的机器生效。culadmin 机器若长期不 git pull 旧代码，
    仍需先修复 SFTP 源文件(见技能文档)才能根除——因为 culadmin 的坏数据来自 SFTP 下载，
    而非本脚本逻辑。"""
    maint = load_maint_data()
    if not _maint_is_broken(maint):
        ref, src = _last_good_maint(out_path)
        if ref and _maint_shrunk(maint, ref):
            n_ref = len(ref.get('records') or [])
            n_new = len(maint.get('records') or [])
            merged = _maint_merge(ref, maint)
            m = merged['_merged']
            print('  [MAINT] WARNING: source shrank %d -> %d rows (%.0f%% of last-good) — '
                  'MERGING with last-good from %s: kept %d historical, updated %d, added %d, '
                  'total %d rows (ETD %s)'
                  % (n_ref, n_new, 100.0 * n_new / max(1, n_ref), src,
                     m['kept'], m['updated'], m['added'], m['total'], merged['date']),
                  file=sys.stderr, flush=True)
            _save_maint_snapshot(merged)
            return merged
        _save_maint_snapshot(maint)   # 源正常 → 刷新快照
        return maint
    print('  [MAINT] WARNING: source looks broken (records present but vsched all 0). '
          'Recovering last-good MAINT_DATA to avoid shipping 0% rate...',
          file=sys.stderr, flush=True)
    rec, src = _last_good_maint(out_path)
    if rec:
        print('  [MAINT] recovered from %s (kept last-good data).' % src, flush=True)
        return rec
    print('  [MAINT] no recoverable MAINT_DATA; shipping source data as-is (rate may be 0).',
          file=sys.stderr, flush=True)
    return maint

# ── HTML Template ────────────────────────────────────────────────────────
# JS: COLUMN_DEFS_SUMMARY and COLUMN_DEFS_FULL are injected from Python.
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>CUL Daily Movement</title>
<!-- Lazy-load xlsx-js-style -->
<script>
var _xlsxReady=false,_xlsxStyled=true;
function _loadXlsx(cb){
  if(window.XLSX){cb();return;}
  var s=document.createElement('script');
  s.src='https://unpkg.com/xlsx-js-style@1.2.0/dist/xlsx.bundle.js';
  s.onerror=function(){
    _xlsxStyled=false;
    s.src='https://cdn.bootcdn.net/ajax/libs/SheetJS/xlsx.full.min.js';
    s.onerror=function(){
      s.src='https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js';
      s.onerror=function(){alert('Failed to load Excel library. Please check your network.');};
      document.head.appendChild(s);
    };
    document.head.appendChild(s);
  };
  s.onload=cb;
  document.head.appendChild(s);
}
</script>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #f0f4f8; color: #1a2332; }

  /* ── Header ─────────────────────────────────────────────────────────── */
  .header {
    background: linear-gradient(135deg, #1F4E79 0%, #2E75B6 100%);
    color: #fff; padding: 14px 28px 10px;
    box-shadow: 0 3px 12px rgba(31,78,121,.35);
  }
  .header-top { display: flex; align-items: center; justify-content: space-between; }
  .header-left h1 { font-size: 18px; font-weight: 700; letter-spacing: .5px; }
  .header-left .sub { font-size: 11px; opacity: .75; margin-top: 2px; }
  .header-right { display: flex; gap: 10px; align-items: center; }
  .btn { padding: 7px 16px; border: none; border-radius: 5px; font-size: 13px; font-weight: 600; cursor: pointer; transition: .15s; }
  .btn-export { background: #F6A623; color: #fff; }
  .btn-export:hover { background: #d4891a; }
  .btn-history { background: rgba(255,255,255,.18); color: #fff; border: 1px solid rgba(255,255,255,.4); }
  .btn-history:hover { background: rgba(255,255,255,.30); }

  /* ── Tabs ────────────────────────────────────────────────────────────── */
  .tabs { display: flex; gap: 0; padding: 0 28px; background: #fff; border-bottom: 2px solid #dde4ed; }
  .tab-btn {
    padding: 10px 24px; font-size: 13px; font-weight: 600; cursor: pointer;
    border: none; background: none; color: #5a6e82; border-bottom: 3px solid transparent;
    transition: .15s; margin-bottom: -2px;
  }
  .tab-btn:hover { color: #1F4E79; }
  .tab-btn.active { color: #1F4E79; border-bottom-color: #1F4E79; }
  .tab-content { display: none; }
  .tab-content.active { display: block; }

  /* ── Sticky top bar: header + tabs ─────────────────────────────────────── */
  .top-pinned {
    position: sticky; top: 0; z-index: 100;
  }

  /* ── Controls (sticky: stays pinned below the header+tabs bar) ───────── */
  .controls {
    padding: 14px 28px; background: #fff; border-bottom: 1px solid #dde4ed;
    display: flex; gap: 14px; align-items: center; flex-wrap: wrap;
    position: sticky; top: var(--top-h, 105px); z-index: 60;
    box-shadow: 0 3px 10px rgba(31,78,121,.12);
  }
  /* Section-level filter bars (non-sticky) so their dropdowns never overlay top controls */
  .sub-controls {
    padding: 14px 28px; background: #fff; border-bottom: 1px solid #dde4ed;
    display: flex; gap: 14px; align-items: center; flex-wrap: wrap;
  }
  .controls input, .controls select {
    padding: 6px 12px; border: 1px solid #c9d5e2; border-radius: 5px;
    font-size: 13px; outline: none; height: 34px;
  }
  .controls input:focus, .controls select:focus { border-color: #2E75B6; box-shadow: 0 0 0 2px rgba(46,117,182,.15); }
  .controls input { width: 220px; }
  .controls input[type="date"] {
    width: 138px; padding: 6px 10px; font-size: 12px;
    color: #1F4E79; font-weight: 500; font-family: inherit;
  }
  .eta-label { font-size: 12px; color: #5a6e82; font-weight: 600; margin-right: -6px; }
  .date-type-select { padding: 6px 8px; border: 1px solid #c8d6e5; border-radius: 6px; background: #fff; color: #333; font-size: 12px; font-weight: 600; cursor: pointer; }
  .eta-sep { color: #a8b8c8; font-weight: 400; margin: 0 -2px; }
  /* Vessel Calls —— 时间窗口 */
  .vc-presets { display: flex; gap: 4px; }
  .vc-preset {
    padding: 0 10px; height: 30px; border: 1px solid #c9d5e2; border-radius: 5px;
    background: #fff; color: #1F4E79; font-size: 11.5px; font-weight: 600;
    cursor: pointer; font-family: inherit; transition: .15s; letter-spacing: .02em;
  }
  .vc-preset:hover { background: #EBF3FB; border-color: #2E75B6; }
  .vc-preset.on { background: #1F4E79; border-color: #1F4E79; color: #fff; }
  .vc-sep { color: #a8b8c8; font-weight: 400; margin: 0 -6px; }
  .controls select { min-width: 130px; }
  .col-toggle-btn {
    padding: 6px 14px; border: 1px solid #c9d5e2; border-radius: 5px;
    font-size: 12px; cursor: pointer; background: #fff; color: #1F4E79;
    font-weight: 600; transition: .15s; height: 34px;
  }
  .col-toggle-btn:hover { background: #EBF3FB; border-color: #2E75B6; }
  .filter-btn {
    padding: 6px 14px; border: 1px solid #c9d5e2; border-radius: 5px;
    font-size: 12px; cursor: pointer; background: #fff; color: #1F4E79;
    font-weight: 600; transition: .15s; min-width: 130px; text-align: left;
    height: 34px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 180px;
  }
  .filter-btn:hover { background: #EBF3FB; border-color: #2E75B6; }
  .filter-btn.has-selection { background: #EBF3FB; border-color: #2E75B6; color: #0d3b5e; }
  .decom-toggle {
    display: inline-flex; align-items: center; gap: 4px;
    height: 34px; padding: 0 10px;
    border: 1px solid #c9d5e2; border-radius: 5px;
    background: #fff; color: #8a9bb0; font-size: 12px; font-weight: 600;
    cursor: pointer; white-space: nowrap; user-select: none;
    transition: .15s;
  }
  .decom-toggle:hover { background: #F5F8FB; }
  .decom-toggle .decom-dot {
    width: 14px; height: 14px; border-radius: 50%;
    background: #e4ecf5; color: #fff; font-size: 9px; font-weight: 700;
    display: inline-flex; align-items: center; justify-content: center;
    transition: .15s;
  }
  .decom-toggle.on { color: #1F4E79; border-color: #2E75B6; background: #EBF3FB; }
  .decom-toggle.on .decom-dot { background: #2E75B6; }
  .decom-toggle input { display: none; }
  .filter-dropdown { min-width: 200px; }
  .filter-dropdown .filter-actions {
    display: flex; gap: 0; border-bottom: 1px solid #e4ecf5; padding: 4px 8px;
    margin-bottom: 4px;
  }
  .filter-dropdown .filter-actions button {
    flex: 1; padding: 4px 8px; border: none; background: none; font-size: 11px;
    color: #2E75B6; cursor: pointer; font-weight: 600; border-radius: 3px; transition:.1s;
  }
  .filter-dropdown .filter-actions button:hover { background: #EBF3FB; }
  .filter-dropdown label { font-size: 12px; }
  .col-dropdown {
    display: none; position: absolute; background: #fff; border: 1px solid #c9d5e2;
    border-radius: 8px; padding: 10px 0; min-width: 200px;
    box-shadow: 0 8px 30px rgba(0,0,0,.18); z-index: 50; max-height: 400px; overflow-y: auto;
  }
  .col-dropdown.open { display: block; }
  .col-dropdown label {
    display: flex; align-items: center; gap: 8px; padding: 6px 16px;
    font-size: 12.5px; cursor: pointer; transition: .1s;
  }
  .col-dropdown label:hover { background: #f0f7ff; }
  .col-dropdown input[type="checkbox"] { accent-color: #1F4E79; width: 15px; height: 15px; }
  /* ── Remark handling: three-way switch per category ──────────────────────
     计入 = counted normally · 剔除 = out of numerator AND denominator ·
     BOA  = stays in the denominator and counts as berth-on-arrival (wait 0) */
  .rm-row { display:flex; align-items:center; gap:10px; padding:4px 16px; font-size:12.5px; }
  .rm-row:hover { background:#f0f7ff; }
  .rm-name { flex:1; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .rm-cnt { flex:none; font-size:10.5px; color:#8a9bb0; font-variant-numeric:tabular-nums; }
  .rm-seg { flex:none; display:flex; border:1px solid #c9d5e2; border-radius:5px; overflow:hidden; }
  .rm-seg button {
    border:none; background:#fff; font-size:10.5px; padding:3px 7px; cursor:pointer;
    color:#6a7b8d; font-weight:600; border-left:1px solid #e4ecf5; transition:.1s;
  }
  .rm-seg button:first-child { border-left:none; }
  .rm-seg button:hover { background:#EBF3FB; }
  .rm-seg button.on { background:#1F4E79; color:#fff; }
  .rm-seg button.on.rm-ex  { background:#C0392B; }
  .rm-seg button.on.rm-boa { background:#1E7145; }
  .rm-hint { font-size:10.5px; color:#8a9bb0; padding:2px 16px 6px; line-height:1.55; }
  .rm-hint b { color:#5a697a; }
  .stat-chip { margin-left: auto; background: #EBF3FB; border: 1px solid #c3d9f0; border-radius: 20px; padding: 4px 14px; font-size: 12px; color: #1F4E79; font-weight: 600; }
  .ctl-spacer { flex: 1 1 0; min-width: 0; }
  .stat-chip.count-chip { display: inline-flex; align-items: center; gap: 7px; margin-left: 0; background: #1F4E79; border-color: #1F4E79; color: #ffffff; }
  .stat-chip.count-chip b { font-weight: 700; font-size: 12.5px; color: #ffffff; }
  .stat-chip.count-chip #statTotal2 { font-weight: 500; font-size: 11.5px; color: rgba(255,255,255,.78); }
  .stat-chip.count-chip .cc-sep { color: rgba(255,255,255,.45); }
  .delay-chip { background: #fff0f0; border: 1px solid #f5c6c6; border-radius: 20px; padding: 4px 14px; font-size: 12px; color: #c00000; font-weight: 600; }
  td.delay { background: #fff0f0 !important; color: #c00000; font-weight: 700; }
  td.ontime { color: #27ae60; font-weight: 600; }
  tr.port-row:hover { filter: brightness(0.96); }
  tr.detail-wrap td { border-bottom: 2px solid #d4e0eb; }
  tr.detail-row:hover { background: #f5f8fb !important; }

  /* ── Tables ──────────────────────────────────────────────────────────── */
  /* ── Port Wait chart cards (deck-template colours on white) ─────────── */
  #portCharts { width:100%; padding:0 28px 28px; }
  .ch-card { background:#ffffff; border:1px solid #E3E8EC; border-radius:6px; padding:10px 12px 12px; margin:0 0 12px; }
  .ch-card h4 { margin:0 0 3px; color:#0E2841; font-size:15px; font-weight:600; }
  .ch-card h4.ch-center { text-align:center; }
  .ch-note { font-size:10.5px; color:#8a9bb0; margin:0 0 8px; line-height:1.5; }
  .ch-table { width:100%; table-layout:fixed; min-width:720px; border-collapse:collapse; font-size:11.5px; }
  .ch-table th { background:#156082; color:#ffffff; font-weight:600; text-align:center; padding:5px 8px; font-size:11px; }
  .ch-table td { border-bottom:1px solid #E3E8EC; padding:4px 8px; text-align:center; }
  .ch-table tr.ch-total td { background:#EAF2F7; font-weight:700; color:#0E2841; border-top:2px solid #156082; }
  .ch-legend { display:flex; gap:18px; font-size:11px; color:#0E2841; margin:0 0 6px; align-items:center; }
  .ch-legend .ch-sw { display:inline-block; width:11px; height:11px; border-radius:2px; margin-right:6px; vertical-align:-1px; }
  #portChartSummary { background:#EAF2F7; border:1px solid #D6E3EC; border-radius:5px; padding:7px 11px; }
  .ch-pick { text-align:right; font-size:11px; color:#6B7A8C; margin:0 0 6px; }
  .ch-pick select { font-size:11px; padding:1px 4px; border:1px solid #C9D6DF; border-radius:3px; color:#0E2841; background:#fff; }
  .ch-others { font-size:10.5px; color:#8a9bb0; margin:7px 0 0; line-height:1.5; }
  .ch-others b { color:#E97132; }
  /* ── Slide (PPT) layout: centred, one card = one slide ─────────────── */
  #portCharts.ch-ppt { margin-left:auto; margin-right:auto; }
  #portCharts.ch-ppt .ch-card { display:flex; flex-direction:column; justify-content:center; }
  #portCharts.ch-ppt .ch-card h4 { font-size:20px; margin-bottom:5px; }
  #portCharts.ch-ppt .ch-note { font-size:11px; line-height:1.34; }
  #portCharts.ch-ppt .ch-legend { justify-content:center; font-size:12.5px; }
  #portCharts.ch-ppt .ch-pick { text-align:center; font-size:12px; }
  #portCharts.ch-ppt .ch-table { font-size:13.5px; max-width:1040px; margin:0 auto; }
  /* two stacked port blocks (Red Sea + Middle East) need a slightly tighter
     row to keep the card at one 720 px slide page */
  #portCharts.ch-ppt .ch-table td { padding-top:3.5px; padding-bottom:3.5px; }
  #portCharts.ch-ppt .ch-others { text-align:center; }
  #portCharts.ch-ppt svg { margin:0 auto; }
  /* slide mode = one row on one page: the pair keeps its columns so a row
     screenshot fills a 16:9 page exactly like the standalone deck page */
  #portCharts .ch-row-a { display:block; }
  #portCharts.ch-ppt .ch-row { flex-wrap:nowrap; align-items:stretch; }
  #portCharts.ch-ppt .ch-row > .ch-card { min-width:0 !important; }
  #portCharts.ch-ppt.ch-split .ch-row-a { display:flex; flex-wrap:nowrap; gap:14px; align-items:stretch; }
  #portCharts.ch-ppt .ch-row-a .ch-card { margin-bottom:0; }
  #portCharts.ch-ppt .ch-table { min-width:0; max-width:none; }
  /* the waiting-time pair stacks in slide mode: one chart per page, full width,
     because 23 country rows do not survive a half-width card */
  .ch-row-c > .ch-card { flex:1 1 380px; }
  #portCharts.ch-ppt .ch-row-c { flex-wrap:wrap !important; }
  #portCharts.ch-ppt .ch-row-c > .ch-card { flex:1 1 100%; }
  .ch-layout { display:flex; align-items:center; gap:8px; flex-wrap:wrap; margin:0 0 10px; font-size:11px; color:#6B7A8C; }
  .ch-layout select { font-size:11px; padding:2px 5px; border:1px solid #C9D6DF; border-radius:3px; color:#0E2841; background:#fff; }
  .table-wrap {
    overflow-x: auto; padding: 0 28px 28px; position: relative;
    /* inner vertical scroll so the sticky header stays visible:
       viewport minus pinned top bar height minus controls height minus a small margin */
    max-height: calc(100vh - var(--top-h, 105px) - var(--ctrl-h, 62px) - 12px);
    overflow-y: auto;
  }
  table { width: 100%; border-collapse: collapse; margin-top: 16px; font-size: 12.5px; min-width: 1200px; }
  th {
    background: #1F4E79; color: #fff; font-weight: 600; padding: 9px 8px;
    text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 5;
    cursor: pointer; user-select: none;
  }
  th:hover { background: #163b5f; }
  th .sort-arrow { display: inline-block; margin-left: 4px; opacity: .5; font-size: 10px; }
  th.sort-asc .sort-arrow::after { content: '\25b2'; opacity: 1; }
  th.sort-desc .sort-arrow::after { content: '\25bc'; opacity: 1; }
  th:not(.sort-asc):not(.sort-desc) .sort-arrow::after { content: '\21c5'; }
  td { padding: 7px 9px; border-bottom: 1px solid #e4ecf5; vertical-align: middle; text-align: center; }

  /* Summary table row striping */
  #summaryView tr:nth-child(even) td { background: #f5f9fe; }
  #summaryView tr:nth-child(odd)  td { background: #fff; }
  #summaryView tr:hover td { background: #dcedf9 !important; }

  /* Full schedule: color-band by vessel group */
  .vessel-group-even td { background: #f5f9fe !important; }
  .vessel-group-odd  td { background: #fff !important; }
  .vessel-group-even:hover td, .vessel-group-odd:hover td { background: #dcedf9 !important; }
  .summary-highlight td { background: #fff3cd !important; }
  .summary-highlight:hover td { background: #ffe69c !important; }
  .vessel-group-first td { border-top: 3px solid #2E75B6; }
  .vessel-group-last  td { border-bottom: 2px solid #c3d9f0; }

  .td-center { text-align: center; }
  .td-idx { text-align: center; color: #8fa3b8; font-size: 11px; font-weight: 500; width: 40px; }
  .td-mono { font-family: 'Consolas', 'Courier New', monospace; font-size: 12px; }
  .badge-route { display: inline-block; padding: 2px 8px; border-radius: 4px; font-weight: 700; font-size: 11px; background: #1F4E79; color: #fff; letter-spacing: .5px; }
  .badge-code { display: inline-block; padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: 600; background: #E8F4FD; color: #1F4E79; border: 1px solid #a8cfe8; }
  .weekday-tag { display: inline-block; padding: 2px 7px; border-radius: 3px; font-size: 11px; font-weight: 600; background: #1F4E79; color: #fff; }
  .delay-tag { display: inline-block; padding: 2px 7px; border-radius: 3px; font-size: 11px; font-weight: 700; background: #fff0f0; color: #c00000; border: 1px solid #f5c6c6; }
  .ahead-tag { display: inline-block; padding: 2px 7px; border-radius: 3px; font-size: 11px; font-weight: 700; background: #f0fff4; color: #1a7340; border: 1px solid #b7dfca; }
  .no-data { text-align: center; padding: 40px; color: #8a9bb0; font-size: 14px; }
  .remark-cell { max-width: 260px; white-space: normal; line-height: 1.4; color: #5a6e82; font-size: 11.5px; }
  .remark-cell.congestion-note { color: #e67e22; font-weight: 600; }
  .remark-note { display: block; max-width: 200px; white-space: normal; line-height: 1.3; color: #e67e22; font-size: 10.5px; font-weight: normal; margin-top: 2px; }
  .vessel-label {
    font-weight: 700; color: #1F4E79; font-size: 12px;
    display: inline-block; padding: 1px 6px; border-radius: 3px;
    background: #E8F4FD; border: 1px solid #a8cfe8;
  }
  .proforma-cell { font-family: 'Consolas', monospace; font-size: 11px; color: #5a6e82; background: #f8fafc; border-radius: 3px; padding: 1px 5px; }

  /* ── Modal ───────────────────────────────────────────────────────────── */
  .modal-overlay { display: none; position: fixed; inset: 0; background: rgba(0,0,0,.5); z-index: 100; align-items: center; justify-content: center; }
  .modal-overlay.open { display: flex; }
  .modal { background: #fff; border-radius: 10px; width: 92%; max-width: 980px; max-height: 85vh; display: flex; flex-direction: column; box-shadow: 0 20px 60px rgba(0,0,0,.3); }
  .modal-header { padding: 16px 22px; background: #1F4E79; color: #fff; border-radius: 10px 10px 0 0; display: flex; justify-content: space-between; align-items: center; }
  .modal-header h3 { font-size: 15px; }
  .modal-close { cursor: pointer; font-size: 20px; opacity: .7; background: none; border: none; color: #fff; }
  .modal-close:hover { opacity: 1; }
  .modal-body { overflow-y: auto; padding: 16px 22px; }
  .history-date-list { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 16px; }
  .history-date-btn { padding: 5px 14px; border: 1px solid #c9d5e2; border-radius: 20px; font-size: 12px; cursor: pointer; background: #fff; transition: .15s; }
  .history-date-btn:hover, .history-date-btn.active { background: #1F4E79; color: #fff; border-color: #1F4E79; }
  .history-table-wrap { overflow-x: auto; }
  .history-table-wrap table { font-size: 11.5px; min-width: 900px; }
  .footer { text-align: center; padding: 12px; color: #8a9bb0; font-size: 11px; }

  /* ── Lane Order modal ─────────────────────────────────────────────── */
  .lane-row { display: flex; align-items: center; gap: 10px; padding: 5px 8px; border-radius: 5px; }
  .lane-row:nth-child(odd) { background: #f6f9fc; }
  .lane-row .lane-idx { width: 24px; text-align: center; color: #8a9bb0; font-size: 12px; font-variant-numeric: tabular-nums; }
  .lane-row .lane-code { flex: 1; font-weight: 600; color: #1F4E79; font-size: 13px; font-family: 'Consolas', monospace; }
  .lane-move { width: 30px; height: 26px; border: 1px solid #c9d5e2; background: #fff; border-radius: 5px; cursor: pointer; font-size: 13px; color: #3b4a5a; line-height: 1; }
  .lane-move:hover:not(:disabled) { background: #1F4E79; color: #fff; border-color: #1F4E79; }
  .lane-move:disabled { opacity: .3; cursor: default; }

  /* ── Login Overlay ──────────────────────────────────────────────── */
  .login-overlay { display: flex; position: fixed; inset: 0; background: #0a1628; z-index: 9999; align-items: center; justify-content: center; }
  .login-overlay.hidden { display: none; }
  .login-box { background: #fff; border-radius: 10px; padding: 32px 40px; width: 360px; box-shadow: 0 20px 60px rgba(0,0,0,.5); text-align: center; }
  .login-box h2 { margin: 0 0 6px; color: #1F4E79; font-size: 20px; }
  .login-box .sub { color: #8a9bb0; font-size: 12px; margin-bottom: 24px; }
  .login-box input { width: 100%; padding: 10px 14px; border: 1px solid #c9d5e2; border-radius: 6px; font-size: 14px; box-sizing: border-box; margin-bottom: 12px; outline: none; }
  .login-box input:focus { border-color: #2E75B6; box-shadow: 0 0 0 2px rgba(46,117,182,.15); }
  .login-box .login-err { color: #e74c3c; font-size: 12px; margin-bottom: 8px; min-height: 18px; }
  .login-box button { width: 100%; padding: 10px; background: #1F4E79; color: #fff; border: none; border-radius: 6px; font-size: 14px; cursor: pointer; font-weight: 600; }
  .login-box button:hover { background: #2E75B6; }
  .login-box .remember { display: flex; align-items: center; justify-content: center; gap: 7px; font-size: 12px; color: #5a6e82; margin: -2px 0 14px; cursor: pointer; }
  .login-box .remember input { width: auto; margin: 0; cursor: pointer; }
  .login-box button:disabled { opacity: .7; cursor: progress; }

  /* ── BOA berth-on-arrival stats section ─────────────────────────────── */
  .range-opt { display: inline-flex; align-items: center; gap: 6px; background: #eef2f7; border: 1px solid #d5dee8; border-radius: 16px; padding: 4px 11px; cursor: pointer; font-size: 12px; color: #3b4a5a; user-select: none; }
  .range-opt input { margin: 0; accent-color: #1F4E79; }
  .range-opt.sel { background: #1F4E79; border-color: #1F4E79; color: #fff; }
  .range-opt.sel input { accent-color: #fff; }
  .boa-chips { display: flex; gap: 10px; flex-wrap: wrap; margin-top: 10px; }
  .boa-chip { background: #fff; border: 1px solid #e2e8f0; border-radius: 8px; padding: 8px 16px; min-width: 120px; }
  .boa-chip .num { font-size: 20px; font-weight: 700; color: #1F4E79; }
  .boa-chip .lbl2 { font-size: 11px; color: #8a9bb0; }
  .boa-chip.green .num { color: #2e8b57; }
  .boa-chip.orange .num { color: #e67e22; }
  #boaTblTrade th, #boaTblLane th, #boaTblRegion th, #boaTblPort th { cursor: pointer; white-space: nowrap; font-size: 12px; }
  #boaTblTrade th:hover, #boaTblLane th:hover, #boaTblRegion th:hover, #boaTblPort th:hover { background: #e2ebf5; }
  #boaTblTrade td, #boaTblLane td, #boaTblRegion td, #boaTblPort td { font-size: 12px; }
  .rate-bad { color: #c0392b; font-weight: 600; }
  .rate-mid { color: #e67e22; font-weight: 600; }
  .rate-good { color: #2e8b57; font-weight: 600; }
  .boa-grp { font-weight: 600; color: #33475b; }
  .boa-subrow td { background: #fbfcfe; }
  .boa-sumrow td { background: #eef4fa; font-weight: 600; color: #1F4E79; }
  .boa-grand td { background: #1F4E79; color: #fff; font-weight: 700; }
  .boa-grand td.rate-bad, .boa-grand td.rate-mid, .boa-grand td.rate-good { color: #fff; }
</style>
</head>
<body>

<!-- ── Login Overlay ──────────────────────────────────────────────── -->
<div class="login-overlay" id="loginOverlay">
  <div class="login-box">
    <h2>&#128274; Access Restricted</h2>
    <div class="sub">CUL Daily Movement Dashboard</div>
    <input type="password" id="loginPwd" placeholder="Enter password" onkeydown="if(event.key==='Enter')doLogin()" autofocus>
    <label class="remember"><input type="checkbox" id="loginRemember"> Remember this device for 30 days</label>
    <div class="login-err" id="loginErr"></div>
    <button onclick="doLogin()">Sign In</button>
  </div>
</div>

<!-- ── Sticky top bar: header + tabs stay pinned on scroll ───────────── -->
<div class="top-pinned">
  <!-- ── Header ──────────────────────────────────────────────────────────── -->
  <div class="header">
    <div class="header-top">
      <div class="header-left">
        <h1>&#9875; CUL VESSEL DAILY MOVEMENT</h1>
        <div class="sub" id="headerDate">Loading&hellip;</div>
      </div>
      <div class="header-right">
        <select id="yearSel" onchange="switchYear(this.value)" title="Select year" style="padding:6px 10px;border-radius:6px;border:1px solid #cfd8dc;background:#fff;color:#222;font-size:13px;font-weight:600;cursor:pointer;">
          <option value="2026">2026 YTD</option>
          <option value="2025">2025</option>
          <option value="2024">2024</option>
          <option value="2023">2023</option>
          <option value="2022">2022</option>
          <option value="2021">2021</option>
          <option value="2020">2020</option>
          <option value="2019">2019</option>
        </select>
        <button class="btn btn-history" onclick="openHistory()">&#128203; History</button>
        <button class="btn btn-export" id="btnExport" onclick="exportExcel()">&#8595; Export Excel</button>
        <button class="btn btn-export" onclick="openExportTablesModal()">&#128196; Export Tables</button>
      </div>
    </div>
  </div>

  <!-- ── Tabs ────────────────────────────────────────────────────────────── -->
  <div class="tabs">
    <button class="tab-btn active" data-tab="summaryView" onclick="switchTab('summaryView',this)">&#128202; Summary</button>
    <button class="tab-btn" data-tab="fullScheduleView" onclick="switchTab('fullScheduleView',this)">&#128203; Full Schedule</button>
    <button class="tab-btn" data-tab="portView" onclick="switchTab('portView',this)">&#9889; Port Wait</button>
    <button class="tab-btn" data-tab="vesselCallsView" onclick="switchTab('vesselCallsView',this)">&#128674; Vessel Calls</button>
    <button class="tab-btn" data-tab="maintView" onclick="switchTab('maintView',this)">&#128203; Maintenance</button>
    <button class="tab-btn" data-tab="agentView" onclick="switchTab('agentView',this)">&#128100; Agent / OP</button>
    <button class="tab-btn" data-tab="speedView" onclick="switchTab('speedView',this)">&#128168; Speed</button>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW 1: Summary (one row per vessel, nearest ETA)
     ═════════════════════════════════════════════════════════════════════ -->
<div id="summaryView" class="tab-content active">
  <div class="controls">
    <input type="text" id="searchBox" placeholder="&#128269; Search vessel / port / PIC&hellip;" oninput="renderSummary()">
    <div style="position:relative;">
      <button class="filter-btn" id="filterRouteBtn1" onclick="toggleFilterDropdown('route','1')">All Routes</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownRoute1"></div>
    </div>
    <div style="position:relative;">
      <button class="filter-btn" id="filterVesselBtn1" onclick="toggleFilterDropdown('vessel','1')">All Vessels</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownVessel1"></div>
    </div>
    <div style="position:relative;">
      <button class="filter-btn" id="filterPicBtn1" onclick="toggleFilterDropdown('pic','1')">All PIC</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownPic1"></div>
    </div>
    <select id="filterDelay" onchange="renderSummary()">
      <option value="">All Status</option>
      <option value="delay">Delay Only</option>
      <option value="ahead">Ahead Only</option>
      <option value="normal">No Delay</option>
    </select>
    <div style="position:relative;">
      <button class="col-toggle-btn" id="colToggleBtn1" onclick="toggleColDropdown('1')">&#9881; Columns</button>
      <div class="col-dropdown" id="colDropdown1"></div>
    </div>
    <label class="decom-toggle" title="Show / hide decommissioned vessels">
      <input type="checkbox" class="decom-cb" onchange="onDecomToggle(this)">
      <span class="decom-dot">+</span>
      <span>Show decommissioned</span>
    </label>
    <span class="stat-chip" id="statTotal">&#8212; vessels</span>
    <span class="delay-chip" id="statDelay">&#8212; delayed</span>
  </div>
  <div class="table-wrap">
    <table id="summaryTable">
      <thead><tr id="summaryThead"></tr></thead>
      <tbody id="summaryTbody"></tbody>
    </table>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW 2: Full Schedule (all ports for all vessels)
     ═════════════════════════════════════════════════════════════════════ -->
<div id="fullScheduleView" class="tab-content">
  <div class="controls">
    <input type="text" id="searchBox2" placeholder="&#128269; Search vessel / port / PIC / voyage&hellip;" oninput="renderFullSchedule()">
    <select id="dateFilterType2" class="date-type-select" onchange="onDateFilterTypeChange()">
      <option value="eta" selected>ETA</option>
      <option value="etb">ETB</option>
    </select>
    <input type="date" id="etaFrom2" title="ETA from" onchange="renderFullSchedule()">
    <span class="eta-sep">–</span>
    <input type="date" id="etaTo2" title="ETA to" onchange="renderFullSchedule()">
    <div style="position:relative;">
      <button class="filter-btn" id="filterRouteBtn2" onclick="toggleFilterDropdown('route','2')">All Routes</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownRoute2"></div>
    </div>
    <div style="position:relative;">
      <button class="filter-btn" id="filterVesselBtn2" onclick="toggleFilterDropdown('vessel','2')">All Vessels</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownVessel2"></div>
    </div>
    <div style="position:relative;">
      <button class="filter-btn" id="filterPicBtn2" onclick="toggleFilterDropdown('pic','2')">All PIC</button>
      <div class="filter-dropdown col-dropdown" id="filterDropdownPic2"></div>
    </div>
    <div style="position:relative;">
      <button class="col-toggle-btn" id="colToggleBtn2" onclick="toggleColDropdown('2')">&#9881; Columns</button>
      <div class="col-dropdown" id="colDropdown2"></div>
    </div>
    <button class="filter-btn" id="laneOrderBtn" onclick="openLaneOrderModal()">&#8644; Lane Order</button>
    <label class="decom-toggle" title="Show / hide decommissioned vessels">
      <input type="checkbox" class="decom-cb" onchange="onDecomToggle(this)">
      <span class="decom-dot">+</span>
      <span>Show decommissioned</span>
    </label>
    <span class="ctl-spacer"></span>
    <span class="stat-chip count-chip" title="Distinct vessels and rows under the current date range and filters"><b id="statVessel2">&#8212; vessels</b><span class="cc-sep">&#183;</span><span id="statTotal2">&#8212; rows</span></span>
  </div>
  <div class="table-wrap">
    <table id="fullTable">
      <thead><tr id="fullThead"></tr></thead>
      <tbody id="fullTbody"></tbody>
    </table>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW 3: Port Wait Analytics
     ═══════════════════════════════════════════════════════════════════ -->
<div id="portView" class="tab-content">
  <div class="controls" style="flex-wrap:wrap;">
    <span style="font-weight:600;font-size:14px;margin-right:4px;">&#128197; Date:</span>
    <input type="date" id="portDateFrom" title="From" onchange="onPortDateChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:130px;">
    <span style="margin:0 4px;font-size:13px;">to</span>
    <input type="date" id="portDateTo" title="To" onchange="onPortDateChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:130px;">
    <span style="font-weight:600;font-size:14px;margin:0 6px;">&#9201; By:</span>
    <select id="portDateBasis" onchange="onPortDateChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;">
      <option value="eta" selected>ETA</option>
      <option value="etb">ETB</option>
      <option value="etd">ETD</option>
    </select>
    <span style="font-weight:600;font-size:14px;margin:0 8px;">&#128205; Port:</span>
    <div style="position:relative;">
      <button class="filter-btn" id="portFilterBtn" onclick="togglePortFilter()">All Ports</button>
      <div class="filter-dropdown col-dropdown" id="portFilterDropdown"></div>
    </div>
    <input type="text" id="portSearch" placeholder="&#128269; Search ports..." oninput="onPortSearch()" style="margin-left:8px;padding:5px 8px;border:1px solid #b8c6d6;border-radius:4px;font-size:12px;width:160px;">

    <span style="font-weight:600;font-size:14px;margin:0 8px;">&#128674; Lane:</span>
    <div style="position:relative;">
      <button class="filter-btn" id="laneFilterBtn" onclick="toggleLaneFilter()">All Lanes</button>
      <div class="filter-dropdown col-dropdown" id="laneFilterDropdown"></div>
    </div>
    <span style="font-weight:600;font-size:14px;margin:0 8px;">&#128205; Remark:</span>
    <div style="position:relative;">
      <button class="filter-btn" id="remarkFilterBtn" onclick="toggleRemarkFilter()">All Remarks</button>
      <div class="filter-dropdown col-dropdown" id="remarkFilterDropdown"></div>
    </div>
    <span class="stat-chip" id="statPortWait" style="margin-left:12px;">&#8212; port entries</span>
  </div>

  <!-- Port Wait Analysis -->
  <h3 style="margin:16px 0 8px;color:#1F4E79;">&#9889; Port Wait Time Analysis</h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Ports normalized (terminal suffixes merged). Bunkering-only calls excluded. BOA Rate = calls berthed within the selected window / total calls in selected range. The BOA window follows the Over-range selector above: All over = standard (CNSHA/CNNGB 12h, others 6h); 12h+ = 12h for all ports; 24h+ = 24h for all ports; 48h+ = 48h for all ports (wait beyond the window counts as no BOA). Each remark category can be handled three ways in the <b>Remark</b> dropdown: <b>Counted</b> as-is &#183; <b>Excluded</b> from both numerator and denominator &#183; <b>BOA</b> kept in the denominator and counted as berth-on-arrival (wait &#8594; 0). Ranked best&#8594;worst by default.</p>
  <div class="sub-controls" style="padding:8px 12px;margin-bottom:8px;">
    <span style="font-weight:600;font-size:13px;margin-right:6px;">&#9201; Over-range:</span>
    <label class="range-opt sel" id="port-opt-all"><input type="radio" name="portrange" value="all" checked> All over (&gt; standard)</label>
    <label class="range-opt" id="port-opt-12"><input type="radio" name="portrange" value="12+"> 12h+</label><label class="range-opt" id="port-opt-24"><input type="radio" name="portrange" value="24+"> 24h+</label>
    <label class="range-opt" id="port-opt-48"><input type="radio" name="portrange" value="48+"> 48h+</label>
  </div>
  <div class="table-wrap">
    <table id="portWaitTable">
      <thead><tr id="portWaitThead"></tr></thead>
      <tbody id="portWaitTbody"></tbody>
    </table>
  </div>

  <!-- Wait by Port Region -->
  <h3 style="margin:20px 0 8px;color:#1F4E79;">&#9889; Wait by Port Region</h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Port wait aggregated by region (Port&#8594;Region per mapping). Over (range) follows the over-range selector above. Shows Calls / Total Wait / Avg Wait / Over / Over rate.</p>
  <div class="table-wrap">
    <table id="portWaitRegionTable"><thead><tr id="portWaitRegionThead"></tr></thead><tbody id="portWaitRegionTbody"></tbody></table>
  </div>

  <!-- Port Call Count by Lane / Region (side by side) -->
  <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:8px;">
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h3 style="margin:20px 0 8px;color:#1F4E79;">&#128202; Port Call Count by Lane</h3>
      <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Count of port calls per lane, grouped by trade (Lane&#8594;Trade mapping). Follows Port Wait date/port/lane/remark filters.</p>
      <table id="callCountLaneTable" style="min-width:auto;"><thead><tr id="callCountLaneThead"></tr></thead><tbody id="callCountLaneTbody"></tbody></table>
    </div>
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h3 style="margin:20px 0 8px;color:#1F4E79;">&#128202; Port Call Count by Region</h3>
      <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Count of port calls per port, grouped by region (Port&#8594;Region mapping). Follows Port Wait date/port/lane/remark filters.</p>
      <table id="callCountRegionTable" style="min-width:auto;"><thead><tr id="callCountRegionThead"></tr></thead><tbody id="callCountRegionTbody"></tbody></table>
    </div>
  </div>

  <!-- Remark Category Wait Breakdown & Monthly Trend (side by side) -->
  <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:8px;">
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h4 style="margin:6px 0 10px;color:#1F4E79;font-size:13px;text-align:center;">&#128202; Wait Time by Remark Category</h4>
      <p style="font-size:10px;color:#8a9bb0;margin:0 0 8px;">Category breakdown of port wait within selected filters and time range. Calls with <b>no remark</b> are excluded here &mdash; they have no attributable delay cause. A category switched to <b>BOA</b> contributes 0h and disappears from this chart.</p>
      <div id="remarkSummary" style="display:flex;flex-direction:column;gap:6px;"></div>
    </div>
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h4 style="margin:6px 0 10px;color:#1F4E79;font-size:13px;text-align:center;">&#128200; Monthly Port Wait Trend</h4>
      <p style="font-size:10px;color:#8a9bb0;margin:0 0 8px;">Monthly aggregation of port wait data within the selected time range and filters. A call counts as BOA (berth-on-arrival) when wait &#8804; threshold (CNSHA/CNNGB 12h, others 6h); &#8220;x/y BOA&#8221; = y calls in the month, x of them BOA.</p>
      <div id="monthlyTrend" style="display:flex;flex-direction:column;gap:6px;"></div>
      <table id="monthlyTrendTable" style="display:none;">
        <thead><tr><th>Month</th><th>Calls</th><th>BOA Calls</th><th>BOA Rate (%)</th><th>Total Wait (h)</th><th>Avg Wait (h)</th></tr></thead>
        <tbody></tbody>
      </table>
    </div>
  </div>

  <!-- Port Wait charts (deck-template styling; follow all Port Wait filters) -->
  <div id="portCharts" style="margin-top:22px;">
    <h3 style="margin:0 0 4px;color:#1F4E79;">&#128202; Port Call &amp; BOA Charts</h3>
    <p style="font-size:11px;color:#8a9bb0;margin:0 0 10px;">Every chart below is computed from the same filtered call set as the tables above, so it follows the date range, port filter / search, remark three-way mode (Include / Exclude / BOA) and the Over-range window. Orange marks the Red Sea &amp; Middle East focus markets in the BOA-by-port and waiting-time charts. Charts size themselves to the panel width, or to a slide when Layout below is set to Slide 16:9 / 4:3.</p>
    <div class="ch-layout"><b style="color:#0E2841;">Layout</b>
      <select id="chLayout" onchange="setChartLayout(this.value)">
        <option value="ppt169">Slide 16:9 &mdash; 1280 &times; 720</option>
        <option value="ppt43">Slide 4:3 &mdash; 960 &times; 720</option>
        <option value="fit">Fit screen (full panel width)</option>
      </select>
      <span>Slide mode lays the block out at slide size, one page per row: country chart + Red Sea / Middle East table side by side on the first 16:9 page, BOA by port + monthly trend on the second, then the waiting-time charts &mdash; BOA and non-BOA, one per page. Screenshot a row &mdash; it drops into a 16:9 deck at 1:1. The 4:3 size is narrower, so the country chart and the table stack there. The choice is remembered per browser.</span>
    </div>
    <div id="portChartSummary"></div>

    <div class="ch-row ch-row-a">
    <div class="ch-card" style="margin-top:12px;flex:1;min-width:0;">
      <h4>&#128202; Average Port Calls per Week by Country / Region</h4>
      <p class="ch-note">Calls per week = calls in range / weeks in range. Number in brackets = total calls in the selected range. China is split into Mainland, Taiwan and Hong Kong, and the mainland is read by coast (North / East / South). Red Sea and Middle East (Gulf) are market groups, not countries, so they sit alongside the country bars.</p>
      <div id="chartCountryCalls"></div>
      <p class="ch-others" id="chartCountryOthers"></p>
    </div>

    <div class="ch-card" style="flex:1.12;min-width:0;">
      <h4 class="ch-center">&#128203; Port Call Activity &mdash; Red Sea &amp; Middle East</h4>
      <p class="ch-note" style="text-align:center;">Red Sea = Jeddah, Jizan, Ain Sokhna, Suez, Safaga, Port Sudan, Aden, Djibouti, Aqaba. Middle East (Gulf) = Jebel Ali, Khor Fakkan, Sharjah, Sohar, Duqm, Dammam. Egyptian Mediterranean ports (Alexandria / Port Said / Damietta / El Dekheila) are reported as Egypt (Med.) and are not part of the Red Sea group. Avg / month = calls divided by the number of calendar months the selected range spans.</p>
      <div id="chartMeRedSea" style="overflow-x:auto;"></div>
    </div>
    </div>

    <div class="ch-row" style="display:flex;flex-wrap:wrap;gap:12px;">
      <div class="ch-card" style="flex:1.35;min-width:430px;">
        <h4>&#128202; Berth-On-Arrival Rate by Port</h4>
        <div class="ch-pick">Show
          <select id="boaPortLimit" onchange="renderPortCharts()">
            <option value="12">Top 12 by calls</option>
            <option value="24" selected>Top 24 by calls</option>
            <option value="0">All ports with calls</option>
          </select>
        </div>
        <p class="ch-note">BOA = waiting time &le; the window set by the Over-range selector. Only ports that actually have a call in the selected range are drawn &mdash; a port with zero calls never appears. Hover a bar for BOA calls / total calls.</p>
        <div id="chartBoaByPort"></div>
      </div>
      <div class="ch-card" style="flex:1;min-width:380px;">
        <h4>&#128200; Monthly BOA Rate Trend</h4>
        <p class="ch-note">BOA share of calls per month inside the selected range.</p>
        <div id="chartBoaTrend"></div>
      </div>
    </div>

    <div class="ch-row ch-row-c" style="display:flex;flex-wrap:wrap;gap:12px;">
      <div class="ch-card" style="min-width:380px;">
        <h4>&#9201; Average Waiting Time &mdash; BOA Calls</h4>
        <p class="ch-note">Only the calls that berthed inside the BOA window, on their own scale. Same country / region buckets and the same row order as the non-BOA chart next to it, so the two read together. Hours.</p>
        <div id="chartWaitBoa"></div>
      </div>
      <div class="ch-card" style="min-width:380px;">
        <h4>&#9201; Average Waiting Time &mdash; Non-BOA Calls</h4>
        <p class="ch-note">Only the calls that missed the window, on their own scale &mdash; a remark switched to BOA contributes 0h and therefore moves to the BOA chart. Hours.</p>
        <div id="chartWaitNon"></div>
      </div>
    </div>
    <p class="ch-others" id="chartWaitOthers"></p>
  </div>
  <!-- BOA berth-on-arrival stats (computed from Daily Movement, follows Port Wait date filter) -->
  <div style="margin-top:24px;border-top:2px solid #1F4E79;padding-top:14px;">
    <h3 style="margin:0 0 4px;color:#1F4E79;">&#128202; BOA Berth-On-Arrival Stats <span id="boaLabelSpan" style="font-weight:400;font-size:12px;color:#8a9bb0;"></span></h3>
    <p style="font-size:11px;color:#8a9bb0;margin:0 0 10px;">Source: CUL Daily Movement (follows Port Wait date range above) &middot; BOA = WAIT &le; window (All over: CNSHA &amp; CNNGB 12h, others 6h; 12h+: 12h for all ports; 24h+: 24h for all ports; 48h+: 48h for all ports) &middot; Lane&#8594;Trade / Port&#8594;Region per &#8220;Port &amp; Lane Mapping&#8221;. Both the BOA count and Over count follow the Over-range selector, so BOA Rate changes with it too.</p>

    <div class="sub-controls" style="padding:8px 12px;">
      <span style="font-weight:600;font-size:13px;margin-right:6px;">&#9201; Over-range:</span>
      <label class="range-opt sel" id="boa-opt-all"><input type="radio" name="boarange" value="all" checked> All over (&gt; standard)</label>
      <label class="range-opt" id="boa-opt-12"><input type="radio" name="boarange" value="12+"> 12h+</label><label class="range-opt" id="boa-opt-24"><input type="radio" name="boarange" value="24+"> 24h+</label>
      <label class="range-opt" id="boa-opt-48"><input type="radio" name="boarange" value="48+"> 48h+</label>
    </div>

    <div class="boa-chips">
      <div class="boa-chip"><div class="num" id="boaChipTotal">&#8212;</div><div class="lbl2">Total calls</div></div>
      <div class="boa-chip green"><div class="num" id="boaChipBerth">&#8212;</div><div class="lbl2">BOA</div></div>
      <div class="boa-chip orange"><div class="num" id="boaChipOver">&#8212;</div><div class="lbl2">Over (current range)</div></div>
      <div class="boa-chip"><div class="num" id="boaChipRate">&#8212;</div><div class="lbl2">BOA rate (current range)</div></div>
    </div>

    <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:10px;">
      <div class="table-wrap" style="flex:1;min-width:380px;">
        <h4 style="margin:6px 0 8px;color:#1F4E79;font-size:13px;">&#9312; BOA by Trade</h4>
        <table id="boaTblTrade" style="min-width:auto"><thead><tr></tr></thead><tbody></tbody></table>
      </div>
      <div class="table-wrap" style="flex:1;min-width:380px;">
        <h4 style="margin:6px 0 8px;color:#1F4E79;font-size:13px;">&#9313; BOA by Trade &rarr; Lane (Lane mapped to its Trade)</h4>
        <table id="boaTblLane" style="min-width:auto"><thead><tr></tr></thead><tbody></tbody></table>
      </div>
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:10px;">
      <div class="table-wrap" style="flex:1;min-width:380px;">
        <h4 style="margin:6px 0 8px;color:#1F4E79;font-size:13px;">&#9314; BOA by Port Region</h4>
        <table id="boaTblRegion" style="min-width:auto"><thead><tr></tr></thead><tbody></tbody></table>
      </div>
      <div class="table-wrap" style="flex:1;min-width:380px;">
        <h4 style="margin:6px 0 8px;color:#1F4E79;font-size:13px;">&#9315; BOA by Port (with Region subtotals)</h4>
        <table id="boaTblPort" style="min-width:auto"><thead><tr></tr></thead><tbody></tbody></table>
      </div>
    </div>
    <p style="font-size:10px;color:#8a9bb0;margin:4px 0 0;">Click headers to sort &middot; Green &#8805;80% &middot; Orange 50&#8211;80% &middot; Red &lt;50%</p>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW 4: Speed Analytics
     ═══════════════════════════════════════════════════════════════════ -->
<div id="vesselCallsView" class="tab-content">
  <div class="controls" style="flex-wrap:wrap;">
    <span style="font-weight:600;font-size:14px;">&#128197; Window:</span>
    <input type="date" id="vcFrom" title="ETB from" onchange="onVcRangeChange()"
           style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:132px;">
    <span class="vc-sep">&rarr;</span>
    <input type="date" id="vcTo" title="ETB to" onchange="onVcRangeChange()"
           style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:132px;">
    <div class="vc-presets" id="vcPresets">
      <button type="button" class="vc-preset" data-r="ytd" onclick="vcSetPreset('ytd')" title="Year to date">YTD</button>
      <button type="button" class="vc-preset" data-r="6m" onclick="vcSetPreset('6m')" title="Last 6 months">6M</button>
      <button type="button" class="vc-preset" data-r="3m" onclick="vcSetPreset('3m')" title="Last 3 months">3M</button>
      <button type="button" class="vc-preset" data-r="mtd" onclick="vcSetPreset('mtd')" title="Month to date">MTD</button>
    </div>
    <label class="decom-toggle" style="margin-left:10px;" title="Show / hide decommissioned vessels">
      <input type="checkbox" class="decom-cb" id="vcShowDecom" onchange="onDecomToggle(this)">
      <span class="decom-dot">+</span>
      <span>Show decommissioned</span>
    </label>
    <input type="text" id="vcSearch" placeholder="&#128269; Search vessel / code / route / port&hellip;" oninput="renderVesselCalls()" style="width:260px;">
    <button class="btn btn-export" onclick="exportVesselCallsExcel()">&#8595; Export Excel</button>
    <span class="stat-chip" id="vcChip" style="margin-left:12px;">&mdash; calls</span>
  </div>
  <p style="font-size:11px;color:#8a9bb0;margin:8px 0 12px;line-height:1.6;">
    <b>1 call</b> = one terminal visit already berthed inside the selected window (never later than the data date).
    The window filters on <b>ETB</b>; the default <i>YTD</i> runs from Jan&nbsp;1 to the data date.
    Bunker-only calls excluded only when <i>bunker only</i> is written in the remark or voyage
    (<i>Only for bunker</i>, <i>Bunker Only</i>, <i>ONLYBUNKER</i> / <i>BUNKERONLY</i>) &mdash; same rule as Port Wait.
    A port marked <i>(Bunkering)</i>, <i>BUNKER CALL</i>, <i>Bunkering</i> or a bunker quantity
    (e.g. <i>NAS Bunker 180T</i>) is a real call and stays counted.
    Duplicate rows of the same call (same vessel / voyage / port / ETB) are merged &mdash; a genuine second berthing in the same voyage counts separately.
  </p>
  <div id="vcKpis" style="display:flex;flex-wrap:wrap;gap:10px;margin-bottom:16px;"></div>

  <h3 style="margin:16px 0 8px;color:#1F4E79;">&#128674; Terminal Calls by Vessel</h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Click a column header to sort. Avg stay = average Port Stay(hr) of that vessel's counted calls.</p>
  <div class="table-wrap" style="max-height:560px;overflow-y:auto;">
    <table id="vcTable" style="min-width:auto;">
      <thead><tr id="vcThead"></tr></thead>
      <tbody id="vcTbody"></tbody>
    </table>
  </div>

  <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:8px;">
    <div class="table-wrap" style="flex:1;min-width:340px;">
      <h4 style="margin:16px 0 8px;color:#1F4E79;font-size:13px;">&#128202; Calls by Lane</h4>
      <table id="vcLaneTable" style="min-width:auto;">
        <thead><tr id="vcLaneThead"></tr></thead>
        <tbody id="vcLaneTbody"></tbody>
      </table>
    </div>
    <div style="flex:1;min-width:340px;">
      <h4 style="margin:16px 0 8px;color:#1F4E79;font-size:13px;">&#128200; Top 10 Vessels by Calls</h4>
      <div id="vcTopChart" style="padding:2px 12px 2px 2px;"></div>
    </div>
  </div>
</div>

<div id="speedView" class="tab-content">
  <div class="controls">
    <span style="font-weight:600;font-size:14px;margin-right:8px;">&#128674; Vessel Filter:</span>
    <div style="position:relative;">
      <button class="filter-btn" id="speedVesselFilterBtn" onclick="toggleSpeedVesselFilter()">All Vessels</button>
      <div class="filter-dropdown col-dropdown" id="speedVesselFilterDropdown"></div>
    </div>
    <input type="text" id="speedVesselSearch" placeholder="&#128269; Search vessel..." oninput="onSpeedVesselSearch()" style="margin-left:10px;padding:5px 8px;border:1px solid #b8c6d6;border-radius:4px;font-size:12px;width:170px;">
    <span class="stat-chip" id="statSpeed" style="margin-left:12px;">&#8212; vessels</span>
    <button class="filter-btn" style="margin-left:12px;" onclick="exportSpeedExcel()">&#8595; Export Speed</button>
  </div>

  <!-- Vessel Speed Analysis -->
  <h3 style="margin:16px 0 8px;color:#1F4E79;">&#128168; Vessel Speed Analysis</h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 8px;">Speed values from source Excel column "SPEED" (calculated as leg distance &#247; sailing time). Min/Max = extreme values per vessel; values &#8804;0 or >20kn excluded as dirty data. Hover values to see raw source.</p>
  <div class="table-wrap">
    <table id="speedTable">
      <thead><tr id="speedThead"></tr></thead>
      <tbody id="speedTbody"></tbody>
    </table>
  </div>
</div>

<!-- ── History Modal ──────────────────────────────────────────────────── -->
<div class="modal-overlay" id="historyModal">
  <div class="modal">
    <div class="modal-header">
      <h3>&#128203; Historical Records</h3>
      <button class="modal-close" onclick="closeHistory()">&#10005;</button>
    </div>
    <div class="modal-body">
      <div class="history-date-list" id="historyDateList"></div>
      <div class="history-table-wrap" id="historyTableWrap"></div>
    </div>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW 3b: Maintenance Rate (Vessel Schedule / Port Log 维护率)
     ═══════════════════════════════════════════════════════════════════ -->
<div id="maintView" class="tab-content">
  <div class="controls" style="flex-wrap:wrap;">
    <span style="font-weight:600;font-size:14px;margin-right:4px;">&#128100; Operator:</span>
    <select id="maintOpFilter" onchange="onMaintChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;">
      <option value="ALL">All Operators</option>
    </select>
    <span style="font-weight:600;font-size:14px;margin:0 8px;">&#128197; ETD:</span>
    <input type="date" id="maintFrom" title="ETD from" onchange="onMaintChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:130px;">
    <span style="margin:0 4px;font-size:13px;">to</span>
    <input type="date" id="maintTo" title="ETD to" onchange="onMaintChange()" style="font-size:12px;padding:3px 6px;border:1px solid #ccc;border-radius:4px;width:130px;">
    <span class="stat-chip" id="statMaint" style="margin-left:12px;">&#8212; calls</span>
    <span style="font-weight:600;font-size:13px;margin:0 6px 0 14px;">&#128205; Service:</span>
    <div style="position:relative;display:inline-block;">
      <button class="filter-btn" id="maintServiceFilterBtn" onclick="toggleMaintServiceFilter()">All Services</button>
      <div class="filter-dropdown col-dropdown" id="maintServiceFilterDropdown"></div>
    </div>
    <span style="font-weight:600;font-size:13px;margin:0 6px 0 14px;">&#128674; Vessel:</span>
    <div style="position:relative;display:inline-block;">
      <button class="filter-btn" id="maintVesselFilterBtn" onclick="toggleMaintVesselFilter()">All Vessels</button>
      <div class="filter-dropdown col-dropdown" id="maintVesselFilterDropdown"></div>
    </div>
    <span style="font-weight:600;font-size:13px;margin:0 6px 0 14px;">&#128205; Port:</span>
    <div style="position:relative;display:inline-block;">
      <button class="filter-btn" id="maintPortFilterBtn" onclick="toggleMaintPortFilter()">All Ports</button>
      <div class="filter-dropdown col-dropdown" id="maintPortFilterDropdown"></div>
    </div>
    <input type="text" id="maintPortSearch" placeholder="&#128269; Search ports..." oninput="onMaintPortSearch()" style="margin-left:8px;padding:5px 8px;border:1px solid #b8c6d6;border-radius:4px;font-size:12px;width:160px;">
  </div>

  <p style="font-size:11px;color:#8a9bb0;margin:8px 0 6px;">Source: Vessel Schedule / Port Log maintenance log (follows Operator &amp; ETD filters above). Rule: Port Log maintained = column I is Y; Vessel Schedule maintained = column J is &quot;Maintain timely&quot; (anything else = not maintained). The two kinds of unmaintained records are listed separately below.</p>
  <p style="font-size:12px;color:#1F4E79;margin:0 0 8px;font-weight:600;">&#128336; Maintenance data updated: <span id="maintSourceTs">—</span></p>

  <!-- Overall chips -->
  <div class="boa-chips" id="maintChips">
    <div class="boa-chip"><div class="num" id="maintChipTotal">&#8212;</div><div class="lbl2">Total calls</div></div>
    <div class="boa-chip"><div class="num" id="maintChipPortLog">&#8212;</div><div class="lbl2">Port Log maintained</div></div>
    <div class="boa-chip" style="background:#fdecea;border-color:#e6b8af;"><div class="num" id="maintChipPortLogNo" style="color:#C0392B;">&#8212;</div><div class="lbl2" style="color:#C0392B;">Port Log NOT maintained</div></div>
    <div class="boa-chip"><div class="num" id="maintChipVSched">&#8212;</div><div class="lbl2">Vessel Sched maintained</div></div>
    <div class="boa-chip" style="background:#fdecea;border-color:#e6b8af;"><div class="num" id="maintChipVSchedNo" style="color:#C0392B;">&#8212;</div><div class="lbl2" style="color:#C0392B;">Vessel Sched NOT maintained</div></div>
  </div>

  <!-- Per-Port Maintenance Rate (dedicated rate summary) -->
  <h3 style="margin:22px 0 8px;color:#1F4E79;">&#128202; Per-Port Maintenance Rate
    <span style="font-size:11px;font-weight:400;margin-left:8px;color:#8a9bb0;">Port Log / Vessel Schedule maintenance rate per port (current filters; click a header to sort)</span>
  </h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 6px;">Port Log Rate = calls with Port Log maintained &divide; total calls at that port; Vessel Sched Rate = calls with &quot;Maintain timely&quot; &divide; total calls at that port. Green &ge;80%, amber &ge;50%, red &lt;50%.</p>
  <div class="table-wrap" style="max-height:520px;overflow-y:auto;">
    <table id="maintRateTable" style="min-width:auto;"><thead><tr id="maintRateThead"></tr></thead><tbody id="maintRateTbody"></tbody></table>
  </div>

  <!-- By Port -->
  <h3 style="margin:20px 0 8px;color:#1F4E79;">&#128205; Maintenance by Port
    <span style="font-size:11px;font-weight:400;margin-left:10px;white-space:nowrap;">
      <button onclick="expandAllMaintPort()" style="font-size:11px;padding:2px 8px;cursor:pointer;border:1px solid #ccc;border-radius:4px;background:#fff;">Expand all</button>
      <button onclick="collapseAllMaintPort()" style="font-size:11px;padding:2px 8px;cursor:pointer;border:1px solid #ccc;border-radius:4px;background:#fff;margin-left:4px;">Collapse all</button>
    </span>
  </h3>
  <p style="font-size:11px;color:#8a9bb0;margin:0 0 6px;">Click a port row to expand <b>all calls</b> for that port, each with its Port Log (Y/N) and Vessel Schedule (Maintain timely / Not maintained) status. Red = not maintained.</p>
  <div class="table-wrap">
    <table id="maintPortTable" style="min-width:auto;"><thead><tr id="maintPortThead"></tr></thead><tbody id="maintPortTbody"></tbody></table>
  </div>

  <!-- Unmaintained Details: Port Log and Vessel Schedule separated -->
  <h3 style="margin:24px 0 4px;color:#C0392B;">&#128308; Port Log Not Maintained <span id="maintPlogNoCount" style="font-size:11px;font-weight:400;color:#C0392B;">&#8212;</span>
    <span style="font-size:11px;font-weight:400;margin-left:8px;color:#8a9bb0;">Schedules with Port Log Y/N = N (Port Log not maintained)</span>
    <span style="font-size:11px;font-weight:400;margin-left:8px;white-space:nowrap;">
      <input id="maintPlogNoSearch" type="search" placeholder="Filter: port / vessel / voyage / operator…" oninput="renderMaintUnmaintained()" style="font-size:11px;padding:3px 8px;border:1px solid #ccc;border-radius:4px;width:280px;">
    </span>
  </h3>
  <p style="font-size:11px;color:#8a9bb0;margin:4px 0 6px;">Agent / OP shows the <b>primary contact</b> only (Owner Rep first, otherwise the first local agent). Same port = same contact in both tables. Click <b>+N more &#8594;</b> for the full list on the Agent / OP tab.</p>
  <div class="table-wrap" style="max-height:400px;overflow-y:auto;">
    <table id="maintPlogNoTable" style="min-width:auto;"><thead><tr id="maintPlogNoThead"></tr></thead><tbody id="maintPlogNoTbody"></tbody></table>
  </div>

  <h3 style="margin:24px 0 4px;color:#C0392B;">&#128308; Vessel Schedule Not Maintained <span id="maintVsNoCount" style="font-size:11px;font-weight:400;color:#C0392B;">&#8212;</span>
    <span style="font-size:11px;font-weight:400;margin-left:8px;color:#8a9bb0;">Schedules with Maintain Status = Not maintained</span>
    <span style="font-size:11px;font-weight:400;margin-left:8px;white-space:nowrap;">
      <input id="maintVsNoSearch" type="search" placeholder="Filter: port / vessel / voyage / operator…" oninput="renderMaintUnmaintained()" style="font-size:11px;padding:3px 8px;border:1px solid #ccc;border-radius:4px;width:280px;">
    </span>
  </h3>
  <p style="font-size:11px;color:#8a9bb0;margin:4px 0 6px;">Same contact rule as above: one primary contact per port; <b>+N more &#8594;</b> opens the full Agent / OP directory.</p>
  <div class="table-wrap" style="max-height:400px;overflow-y:auto;">
    <table id="maintVsNoTable" style="min-width:auto;"><thead><tr id="maintVsNoThead"></tr></thead><tbody id="maintVsNoTbody"></tbody></table>
  </div>

  <!-- Monthly Trend -->
  <div style="display:flex;flex-wrap:wrap;gap:16px;margin-top:8px;">
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h4 style="margin:6px 0 10px;color:#1F4E79;font-size:13px;text-align:center;">&#128200; Monthly Maintenance Trend</h4>
      <p style="font-size:10px;color:#8a9bb0;margin:0 0 8px;">Port Log rate (blue) &amp; Vessel Schedule rate (orange) by ETD month, within current Operator/ETD filters.</p>
      <div id="maintMonthBars" style="display:flex;flex-direction:column;gap:10px;"></div>
    </div>
    <div class="table-wrap" style="flex:1;min-width:380px;">
      <h4 style="margin:6px 0 10px;color:#1F4E79;font-size:13px;text-align:center;">&#128202; Monthly Rates</h4>
      <table id="maintMonthTable" style="min-width:auto;"><thead><tr id="maintMonthThead"></tr></thead><tbody id="maintMonthTbody"></tbody></table>
    </div>
  </div>
</div>

<!-- ═══════════════════════════════════════════════════════════════════
     VIEW: Agent / OP Directory — every port's contacts on one page
     ═════════════════════════════════════════════════════════════════════ -->
<div id="agentView" class="tab-content">
  <div class="controls" style="flex-wrap:wrap;">
    <span style="font-weight:600;font-size:14px;margin-right:4px;">&#128100; Agent / OP Directory</span>
    <span style="font-weight:600;font-size:13px;margin:0 6px 0 14px;">&#128205; Port:</span>
    <select id="agentPortFilter" onchange="onAgentFilterChange()" style="font-size:12px;padding:4px 6px;border:1px solid #ccc;border-radius:4px;min-width:170px;">
      <option value="ALL">All Ports</option>
    </select>
    <input type="text" id="agentSearch" placeholder="&#128269; Search port / name / role / email / phone..." oninput="renderAgentDirectory()" style="margin-left:8px;padding:5px 8px;border:1px solid #b8c6d6;border-radius:4px;font-size:12px;width:300px;">
    <button onclick="clearAgentFilter()" style="margin-left:6px;padding:4px 10px;font-size:11px;cursor:pointer;border:1px solid #ccc;border-radius:4px;background:#fff;">Clear</button>
  </div>
  <p style="font-size:11px;color:#8a9bb0;margin:8px 0 6px 28px;">All agent / OP contacts in one place. Pick a port to see only that port; search matches port code, name, role, source, email and phone. The two Maintenance tables show the <b>primary contact</b> only — click <b>+N more &#8594;</b> to jump here with that port pre-selected.</p>
  <div class="boa-chips" style="padding:0 28px;margin:6px 0 4px;">
    <div class="boa-chip"><div class="num" id="agentChipPorts">&#8212;</div><div class="lbl2">Ports</div></div>
    <div class="boa-chip"><div class="num" id="agentChipContacts">&#8212;</div><div class="lbl2">Contacts</div></div>
    <div class="boa-chip"><div class="num" id="agentChipShowing">&#8212;</div><div class="lbl2">Showing contacts</div></div>
  </div>
  <div id="agentCards" style="padding:0 28px 28px;"></div>
</div>

<!-- ── Export Tables Modal (multi-select → one workbook) ──────────────── -->
<div class="modal-overlay" id="exportTablesModal" onclick="if(event.target===this)closeExportTablesModal()">
  <div class="modal" style="max-width:480px;">
    <div class="modal-header">
      <h3>&#128196; Export Tables to Excel</h3>
      <button class="modal-close" onclick="closeExportTablesModal()">&#10005;</button>
    </div>
    <div class="modal-body">
      <p style="font-size:11px;color:#8a9bb0;margin:0 0 10px;">Tick the tables to export; unticked tables are skipped. All selected tables go into one Excel file, each on its own worksheet. The export follows the current filters and column visibility.</p>
      <div id="exportTableChecks" style="max-height:52vh;overflow:auto;border:1px solid #e3e9f0;border-radius:6px;padding:6px 10px;"></div>
      <div style="display:flex;gap:8px;margin-top:14px;align-items:center;">
        <button class="btn" onclick="exportSelToggleAll(true)" style="font-size:12px;padding:4px 10px;">&#10003; All</button>
        <button class="btn" onclick="exportSelToggleAll(false)" style="font-size:12px;padding:4px 10px;">&#10007; Clear</button>
        <span style="flex:1;"></span>
        <button class="btn" onclick="closeExportTablesModal()">Cancel</button>
        <button class="btn btn-export" onclick="exportSelectedTables()">&#8595; Export Selected</button>
      </div>
    </div>
  </div>
</div>

<!-- ── Lane Order Modal (reorder Full Schedule lanes) ─────────────────── -->
<div class="modal-overlay" id="laneOrderModal" onclick="if(event.target===this)closeLaneOrderModal()">
  <div class="modal" style="max-width:420px;">
    <div class="modal-header">
      <h3>&#8644; Lane Display Order</h3>
      <button class="modal-close" onclick="closeLaneOrderModal()">&#10005;</button>
    </div>
    <div class="modal-body">
      <p style="font-size:11px;color:#8a9bb0;margin:0 0 10px;">Reorder lanes with the arrows (&uarr;/&darr;). Full Schedule follows this order; the order is saved automatically and survives a refresh.</p>
      <div id="laneOrderList" style="max-height:54vh;overflow:auto;border:1px solid #e3e9f0;border-radius:6px;padding:4px 6px;"></div>
      <div style="display:flex;gap:8px;margin-top:14px;align-items:center;">
        <button class="btn" onclick="resetLaneOrder()" style="font-size:12px;padding:4px 10px;">&#8634; Reset to default</button>
        <span style="flex:1;"></span>
        <button class="btn btn-export" onclick="closeLaneOrderModal()">Done</button>
      </div>
    </div>
  </div>
</div>

<div class="footer">CUL Daily Movement Dashboard &nbsp;|&nbsp; Data from CUL DAILY MOVEMENT.xlsx &nbsp;|&nbsp; <span id="footerTs"></span></div>

<!-- ── JavaScript ───────────────────────────────────────────────────────── -->
<script>
const SNAPSHOTS = {};
const TODAY_DATA = __TODAY_DATA__;
const COLUMN_DEFS_SUMMARY = __COLUMN_DEFS_SUMMARY__;
const COLUMN_DEFS_FULL    = __COLUMN_DEFS_FULL__;
const MAINT_DATA          = __MAINT_DATA__;
const AGENT_BY_PORT       = __AGENT_BY_PORT__;

// Default route display order (user-specified 2026-08-05). Unknown routes sort to the end.
// Expanded from combined tokens: NP2-REX -> NP2,REX | RES-CGX -> RES,CGX | CGS-AEM-IMR -> CGS,AEM,IMR
var ROUTE_ORDER = ['ST3','SCT3','NSCT1','HDT','NSX','CST','CCT','NP2','REX','CGS','AEM','SGX','SJA','JPS','SHTG','RTS','WAT','KCI','GTS','SL1','CGX','HLX','IMR','NAX','RES'];
// 时间列 → 分钟级排序键（显示值 'MM/DD HH:MM' 无年份，*Raw 只有日期，只有 *Sort 可精确排序）
var TIME_SORT_KEY = {eta:'etaSort', etb:'etbSort', etd:'etdSort'};

// ── User-adjustable Lane display order ──────────────────────────────────
// Full Schedule (and the route filter dropdown) sort lanes by routeOrderKey.
// The user can override the order via the "Lane Order" modal; the override is
// persisted to localStorage so it survives page reloads.
var LANE_ORDER_KEY = 'cul_movement_laneorder';
var LANE_ORDER_OVERRIDE = null;  // array of route codes, or null (= use ROUTE_ORDER)

function loadLaneOrder(){
  try {
    var raw = localStorage.getItem(LANE_ORDER_KEY);
    if(raw){
      var arr = JSON.parse(raw);
      if(Array.isArray(arr) && arr.length){ LANE_ORDER_OVERRIDE = arr; return; }
    }
  } catch(e){}
  LANE_ORDER_OVERRIDE = null;
}

// Effective lane order: override (if set) merged with ROUTE_ORDER.
function getLaneOrder(){
  return (LANE_ORDER_OVERRIDE && LANE_ORDER_OVERRIDE.length) ? LANE_ORDER_OVERRIDE.slice() : ROUTE_ORDER.slice();
}

function saveLaneOrder(){
  try {
    if(LANE_ORDER_OVERRIDE && LANE_ORDER_OVERRIDE.length) localStorage.setItem(LANE_ORDER_KEY, JSON.stringify(LANE_ORDER_OVERRIDE));
    else localStorage.removeItem(LANE_ORDER_KEY);
  } catch(e){}
}

function routeOrderKey(r){
  var order = getLaneOrder();
  var i = order.indexOf(r);
  return i<0 ? 9999 : i;
}

// Visible columns state (key = viewId '1' or '2', value = Set of colKeys)
var visibleCols = {
  '1': new Set(COLUMN_DEFS_SUMMARY.filter(c=>c.defaultVisible).map(c=>c.key)),
  '2': new Set(COLUMN_DEFS_FULL.filter(c=>c.defaultVisible).map(c=>c.key)),
};

// Persist column-visibility selections across page reloads (localStorage).
// We store, per view, the full set of column keys ("all") plus the subset that was
// explicitly hidden ("hidden"). On load:
//   - a column NOT in "all"  -> brand-new since save -> follow its defaultVisible flag
//   - a column in "all" & in "hidden" -> keep hidden (user's explicit choice)
//   - a column in "all" & not in "hidden" -> keep visible (covers both default-visible
//     and a default-hidden column the user explicitly turned on)
var COLVIS_KEY = 'cul_movement_cols_v2';   // v2: Remark 改为默认显示(2026-11-16 Port Congestion 口径), 丢弃旧保存状态
function loadColVisibility(){
  try{
    var raw = localStorage.getItem(COLVIS_KEY);
    if(!raw) return;
    var saved = JSON.parse(raw); // {'1':{all:[...],hidden:[...]}, '2':{...}}
    ['1','2'].forEach(function(vid){
      var rec = saved[vid];
      if(!rec || !Array.isArray(rec.all)) return;
      var defs = vid==='1' ? COLUMN_DEFS_SUMMARY : COLUMN_DEFS_FULL;
      var allSet = new Set(rec.all);
      var hiddenSet = new Set(rec.hidden || []);
      var merged = new Set();
      defs.forEach(function(c){
        if(!allSet.has(c.key)) merged.add(c.key);   // new column -> default visible
        else if(hiddenSet.has(c.key)) {}            // explicitly hidden -> keep hidden
        else merged.add(c.key);                     // was visible -> keep visible
      });
      visibleCols[vid] = merged;
    });
  }catch(e){}
}
function saveColVisibility(){
  try{
    var out = {'1':{all:[],hidden:[]}, '2':{all:[],hidden:[]}};
    ['1','2'].forEach(function(vid){
      var defs = vid==='1' ? COLUMN_DEFS_SUMMARY : COLUMN_DEFS_FULL;
      defs.forEach(function(c){
        out[vid].all.push(c.key);
        if(!visibleCols[vid].has(c.key)) out[vid].hidden.push(c.key);
      });
    });
    localStorage.setItem(COLVIS_KEY, JSON.stringify(out));
  }catch(e){}
}
loadColVisibility();

// Multi-select filter state: {route1: Set, pic1: Set, route2: Set, pic2: Set}
// Default: null means "show all" (empty Set also means show all, used after init)
var filterSelections = {route1: null, vessel1: null, pic1: null, route2: null, vessel2: null, pic2: null};

// ── 船名变更(rename)支持 ────────────────────────────────────────────────
// 一艘船改过名后: 旧航段 vessel=旧名、新航段 vessel=新名, 但 vid(船身份)相同。
//   · 单元格照原样显示 r.vessel（旧段旧名、新段新名 —— 用户要求）
//   · 筛选/统计/分组用 vkey() 合并为一艘船
//   · 下拉选项与过滤值用 fval()：显示"当前船名"，选一次就能看到这艘船的全部航段
function fval(r, type){
  if(type === 'vessel'){
    return (r.vesselCur === undefined || r.vesselCur === null || r.vesselCur === '') ? r.vessel : r.vesselCur;
  }
  return r[type];
}
function vkey(r){
  return (r.vid === undefined || r.vid === null || r.vid === '') ? r.vessel : r.vid;
}

function setAllFilterOptions(type, viewId){
  var key = type + viewId;
  // Build set of all possible values
  var allValues;
  if(viewId==='1'){
    allValues = new Set(summaryData.map(function(r){return fval(r, type);}));
  } else {
    allValues = new Set(fullData.map(function(r){return fval(r, type);}));
  }
  filterSelections[key] = new Set(allValues);
}

function getFilterSelected(type, viewId){
  var key = type + viewId;
  var sel = filterSelections[key];
  if(sel == null || sel.size === 0) return null;             // null / undefined / empty = show all
  return sel;
}

function buildFilterDropdown(type, viewId){
  var dd = document.getElementById('filterDropdown'+type.charAt(0).toUpperCase()+type.slice(1)+viewId);
  dd.innerHTML = '';

  // Get all unique values
  var dataArr = viewId==='1' ? summaryData : fullData;
  var values = [...new Set(dataArr.map(function(r){return fval(r, type);}))];
  if(type==='route'){
    values.sort(function(a,b){return routeOrderKey(a)-routeOrderKey(b);});
  } else {
    values.sort();
  }

  // Select All / Clear All actions
  var actions = document.createElement('div');
  actions.className = 'filter-actions';
  var selAll = document.createElement('button');
  selAll.textContent = 'Select All';
  selAll.onclick = function(e){ e.stopPropagation(); setAllFilterOptions(type, viewId); buildFilterDropdown(type, viewId); updateFilterButton(type, viewId); rerender(viewId); };
  var clrAll = document.createElement('button');
  clrAll.textContent = 'None';
  clrAll.onclick = function(e){ e.stopPropagation(); filterSelections[type+viewId]=new Set(['\x00NONE\x00']); buildFilterDropdown(type, viewId); updateFilterButton(type, viewId); rerender(viewId); };
  actions.appendChild(selAll);
  actions.appendChild(clrAll);
  dd.appendChild(actions);

  var sel = getFilterSelected(type, viewId);
  var isAll = sel===null;
  values.forEach(function(v){
    var label = document.createElement('label');
    var cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = isAll || sel.has(v);
    cb.onchange = function(e){
      e.stopPropagation();
      if(!filterSelections[type+viewId]) filterSelections[type+viewId] = new Set();
      if(isAll){
        // Transition from "all" to explicit set
        filterSelections[type+viewId] = new Set(values);
        isAll = false;
        sel = filterSelections[type+viewId];
      }
      if(this.checked) filterSelections[type+viewId].add(v);
      else filterSelections[type+viewId].delete(v);
      // If all are deselected, show nothing (not "show all")
      if(filterSelections[type+viewId].size===0) filterSelections[type+viewId]=new Set(['\x00NONE\x00']);
      updateFilterButton(type, viewId);
      rerender(viewId);
    };
    label.appendChild(cb);
    label.appendChild(document.createTextNode(' '+v));
    dd.appendChild(label);
  });
}

function updateFilterButton(type, viewId){
  var btn = document.getElementById('filter'+type.charAt(0).toUpperCase()+type.slice(1)+'Btn'+viewId);
  var key = type + viewId;
  var fs = filterSelections[key];
  var dataArr = viewId==='1' ? summaryData : fullData;
  var totalValues = new Set(dataArr.map(function(r){return fval(r, type);})).size;
  var isNone = fs && fs.has('\x00NONE\x00');
  if(fs===null || (!isNone && fs.size===totalValues)){
    btn.textContent = type==='route' ? 'All Routes' : type==='vessel' ? 'All Vessels' : 'All PIC';
    btn.classList.remove('has-selection');
  } else if(isNone){
    btn.textContent = 'None';
    btn.classList.add('has-selection');
  } else {
    btn.textContent = fs.size + ' selected';
    btn.classList.add('has-selection');
  }
}

function toggleFilterDropdown(type, viewId){
  var ddId = 'filterDropdown'+type.charAt(0).toUpperCase()+type.slice(1)+viewId;
  var dd = document.getElementById(ddId);
  // Rebuild to ensure checkboxes reflect current state
  buildFilterDropdown(type, viewId);
  var isOpen = dd.classList.contains('open');
  document.querySelectorAll('.col-dropdown,.filter-dropdown').forEach(function(d){d.classList.remove('open');});
  if(!isOpen) dd.classList.add('open');
}

function rerender(viewId){
  if(viewId==='1') renderSummary();
  else renderFullSchedule();
}

function loadSnapshots(){try{const s=localStorage.getItem('cul_movement_history');if(s)Object.assign(SNAPSHOTS,JSON.parse(s));}catch(e){}}
function saveSnapshot(d){SNAPSHOTS[d.date]=d.vessels;try{localStorage.setItem('cul_movement_history',JSON.stringify(SNAPSHOTS));}catch(e){}}

/* ── Column toggle dropdown ──────────────────────────────────────────── */
function buildColDropdown(viewId){
  var defs = viewId==='1' ? COLUMN_DEFS_SUMMARY : COLUMN_DEFS_FULL;
  var dd = document.getElementById('colDropdown'+viewId);
  dd.innerHTML = '';
  defs.forEach(function(col){
    var label = document.createElement('label');
    var cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = visibleCols[viewId].has(col.key);
    cb.onchange = function(){
      if(this.checked) visibleCols[viewId].add(col.key);
      else visibleCols[viewId].delete(col.key);
      saveColVisibility();
      if(viewId==='1') renderSummary();
      else renderFullSchedule();
    };
    label.appendChild(cb);
    label.appendChild(document.createTextNode(' '+col.label));
    dd.appendChild(label);
  });
}
function toggleColDropdown(viewId){
  var dd = document.getElementById('colDropdown'+viewId);
  var isOpen = dd.classList.contains('open');
  // Close all dropdowns first
  document.querySelectorAll('.col-dropdown').forEach(function(d){d.classList.remove('open');});
  if(!isOpen) dd.classList.add('open');
}
// Close dropdowns when clicking outside
document.addEventListener('click', function(e){
  if(!e.target.closest('.col-toggle-btn') && !e.target.closest('.col-dropdown') && !e.target.closest('.filter-btn') && !e.target.closest('.filter-dropdown')){
    document.querySelectorAll('.col-dropdown,.filter-dropdown').forEach(function(d){d.classList.remove('open');});
  }
});

/* ── Build table header row (respecting visibleCols) ───────────────── */
function buildTableHeader(viewId, sortState){
  // sortState = {col: idx, dir: 1/-1} or null
  var defs = viewId==='1' ? COLUMN_DEFS_SUMMARY : COLUMN_DEFS_FULL;
  var html = '';
  defs.forEach(function(col, idx){
    if(!visibleCols[viewId].has(col.key)) return;
    var cls = '';
    if(sortState && sortState.col===idx){
      cls = sortState.dir===1 ? 'sort-asc' : 'sort-desc';
    }
    // Index column (#) is not sortable
    if(col.key==='_idx'){
      html += '<th style="width:40px">'+col.label+'</th>';
    } else {
      var onclick = 'onclick="sort' + (viewId==='1'?'Summary':'Full') + '(' + idx + ')"';
      html += '<th class="'+cls+'" '+onclick+'>'+col.label+'<span class="sort-arrow"></span></th>';
    }
  });
  return html;
}

/* ── Tab switching ─────────────────────────────────────────────────────── */
function switchTab(viewId, btn){
  document.querySelectorAll('.tab-content').forEach(el=>el.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(el=>el.classList.remove('active'));
  document.getElementById(viewId).classList.add('active');
  btn.classList.add('active');
  if(viewId==='fullScheduleView'){
    document.getElementById('btnExport').textContent='\u2193 Export Full Schedule';
    document.getElementById('btnExport').style.display='';
  } else if(viewId==='summaryView'){
    document.getElementById('btnExport').textContent='\u2193 Export Excel';
    document.getElementById('btnExport').style.display='';
  } else {
    document.getElementById('btnExport').style.display='none';
  }
  // Close any open column/filter dropdown
  document.querySelectorAll('.col-dropdown,.filter-dropdown').forEach(function(d){d.classList.remove('open');});
  if(viewId==='vesselCallsView'){ renderVesselCalls(); }
  if(viewId==='agentView'){ renderAgentDirectory(); }
  updateCtrlH();
}

/* ══════════════════════════════════════════════════════════════
   VESSEL TERMINAL CALLS (YTD) — 每艘船今年至今靠泊（terminal）次数
   口径：
     · 只算已经靠上的挂靠：ETB 在今年 1/1 ~ 数据日期之间（不含未来计划）
     · 纯加油挂靠剔除：与 Port Wait 共用 isBunkerOnlyCall(sr)，只有 remark / voy
       明确写 bunker only 才剔除；PORT 带 (Bunkering)、只写 BUNKER CALL /
       Bunkering / 油量（如 NAS Bunker 180T）照常计入
     · 同一次挂靠被重复记录（同船/同航次/同港/同 ETB）合并为 1 次；
       同一航次在同一港口真正二次进靠（ETB 不同）算 2 次
     · 已下线船受 "Show 已下线" 开关控制
   ══════════════════════════════════════════════════════════════ */
var vcSortKey='calls', vcSortDir=-1;

function vcTrimLower(s){
  var t=(s===null||s===undefined)?'':String(s);
  var SP=' \t\r\n';
  while(t.length && SP.indexOf(t.charAt(0))>=0) t=t.slice(1);
  while(t.length && SP.indexOf(t.charAt(t.length-1))>=0) t=t.slice(0,t.length-1);
  return t.toLowerCase();
}

/* 纯加油挂靠？两页共用 isBunkerOnlyCall()（Port Wait 侧同一真源），
   避免 Vessel Calls 用旧口径把只写了加油量 / BUNKER CALL 的真靠泊剔掉。
   判定只看 remark / voy 里有没有明确写 bunker only。 */
function vcIsBunkerOnly(sr){
  return isBunkerOnlyCall(sr);
}

/* ── 时间窗口：默认本年 1/1 → 数据日期；可选，不许超出数据日期或早于年初 ── */
var VC_BOUNDS=null;
function vcBounds(){
  if(VC_BOUNDS) return VC_BOUNDS;
  var today=TODAY_DATA.date||'';
  VC_BOUNDS={lo:today.slice(0,4)+'-01-01', hi:today};
  return VC_BOUNDS;
}
function vcShift(iso, months){                       // 往前推 n 个月，日超出月末则取月末
  if(!iso) return iso;
  var p=iso.split('-'), y=+p[0], m=+p[1], d=+p[2];
  var t=new Date(Date.UTC(y, m-1-months, 1));
  var lastDay=new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth()+1, 0)).getUTCDate();
  var mm=('0'+(t.getUTCMonth()+1)).slice(-2);
  var dd=('0'+Math.min(d,lastDay)).slice(-2);
  return t.getUTCFullYear()+'-'+mm+'-'+dd;
}
function vcResolveRange(){
  var b=vcBounds();
  var fEl=document.getElementById('vcFrom'), tEl=document.getElementById('vcTo');
  var from=(fEl&&fEl.value)? fEl.value : b.lo;
  var to  =(tEl&&tEl.value)? tEl.value : b.hi;
  // 浏览器回填的旧值整段落在数据范围外（如切到 2025 年）→ 回到默认全程
  if(from>b.hi || to<b.lo){ from=b.lo; to=b.hi; }
  if(from>to){ var t=from; from=to; to=t; }        // 先后顺序填反了就自动换回来
  if(from<b.lo) from=b.lo;                        // 不早于年初
  if(to>b.hi)   to=b.hi;                          // 不晚于数据日期：未来计划靠泊一律不算
  if(from>to)   from=to;
  return {from:from, to:to};
}
function vcMarkPreset(k){
  var box=document.getElementById('vcPresets');
  if(!box) return;
  var bs=box.getElementsByTagName('button');
  for(var i=0;i<bs.length;i++){
    var on=(k!=='' && bs[i].getAttribute('data-r')===k);
    if(on) bs[i].classList.add('on'); else bs[i].classList.remove('on');
  }
}
function vcSetPreset(k){
  var b=vcBounds(), from=b.lo;
  if(k==='6m')      from=vcShift(b.hi,6);
  else if(k==='3m') from=vcShift(b.hi,3);
  else if(k==='mtd') from=b.hi.slice(0,7)+'-01';
  var fEl=document.getElementById('vcFrom'), tEl=document.getElementById('vcTo');
  if(fEl) fEl.value=from;
  if(tEl) tEl.value=b.hi;
  renderVesselCalls();
}
function onVcRangeChange(){ renderVesselCalls(); }

function vcBuild(q){
  var qs=(q===undefined||q===null)?'':String(q).trim().toLowerCase();
  var fs=TODAY_DATA.fullSchedule||[];
  var rng=vcResolveRange(), from=rng.from, to=rng.to;
  var seen={}, calls=[];
  for(var i=0;i<fs.length;i++){
    var sr=fs[i];
    if(sr.isSummary) continue;                       // 摘要行是最近挂靠的副本，跳过
    if(!SHOW_DECOM && isDecommissioned(sr.vessel)) continue;
    if(vcIsBunkerOnly(sr)) continue;
    if(qs){
      var hay=((sr.vessel||'')+' '+(sr.code||'')+' '+(sr.route||'')+' '+(sr.port||'')+' '+(sr.voy||'')).toLowerCase();
      if(hay.indexOf(qs)<0) continue;
    }
    var etb=sr.etbRaw||'';
    if(!etb || etb<from || etb>to) continue;         // 落在窗口内 + 已靠上
    var key=vkey(sr)+'|'+(sr.voy||'')+'|'+(sr.port||'')+'|'+etb+'|'+(sr.etb||'');  // 同船改名前后同一 key
    if(seen[key]) continue;                          // 同一次挂靠重复行合并
    seen[key]=1;
    calls.push(sr);
  }
  var byV={}, byL={};
  for(var j=0;j<calls.length;j++){
    var c=calls[j], vk=vkey(c), v=c.vesselCur||c.vessel;   // 聚合按船身份, 展示用当前船名
    var r=byV[vk];
    if(!r){ r=byV[vk]={vessel:v, code:c.code||'', routes:{}, ports:{}, calls:0, staySum:0, stayN:0, last:'', lastPort:'', decom:isDecommissioned(v)}; }
    r.calls++;
    if(c.route) r.routes[c.route]=1;
    if(c.port) r.ports[c.port]=1;
    var st=parseFloat(c.portStay);
    if(!isNaN(st)){ r.staySum+=st; r.stayN++; }
    var t=(c.etbRaw||'')+' '+(c.etb||'');
    if(t>r.last){ r.last=t; r.lastDate=c.etbRaw||''; r.lastPort=c.port||''; }
    var ln=c.route||'—';
    var L=byL[ln];
    if(!L){ L=byL[ln]={lane:ln, calls:0, vessels:{}}; }
    L.calls++; L.vessels[vk]=1;
  }
  var rows=[], k;
  for(k in byV){ if(byV.hasOwnProperty(k)){
    var x=byV[k];
    x.routeList=Object.keys(x.routes).sort().join('/');
    x.portN=Object.keys(x.ports).length;
    x.avgStay=x.stayN?(x.staySum/x.stayN):null;
    rows.push(x);
  }}
  var lanes=[];
  for(k in byL){ if(byL.hasOwnProperty(k)){
    var L2=byL[k]; L2.vesselN=Object.keys(L2.vessels).length; lanes.push(L2);
  }}
  return {rows:rows, lanes:lanes, total:calls.length, from:from, to:to, vesselN:rows.length};
}

function vcNum(n, d){
  if(n===null||n===undefined||isNaN(n)) return '—';
  return d? Number(n).toFixed(d) : String(n);
}

function vcSortBy(key){
  if(vcSortKey===key){ vcSortDir=-vcSortDir; } else { vcSortKey=key; vcSortDir=(key==='vessel'||key==='code'||key==='routeList'||key==='last')?1:-1; }
  renderVesselCalls();
}

function vcTile(label, value, sub){
  return '<div style="flex:1;min-width:150px;background:#f5f8fb;border:1px solid #dbe4ee;border-radius:8px;padding:10px 14px;">'
       + '<div style="font-size:10px;color:#8a9bb0;letter-spacing:.05em;text-transform:uppercase;">'+label+'</div>'
       + '<div style="font-size:22px;font-weight:700;color:#1F4E79;line-height:1.3;">'+value+'</div>'
       + (sub?'<div style="font-size:11px;color:#8a9bb0;margin-top:1px;">'+sub+'</div>':'')
       + '</div>';
}

/* Rows in the same order as the on-screen table (shared with the Excel export) */
function vcSortedRows(d){
  var rows=(d.rows||[]).slice();
  rows.sort(function(a,b){
    var x=a[vcSortKey], y=b[vcSortKey];
    if(vcSortKey==='calls'||vcSortKey==='portN'||vcSortKey==='avgStay'){
      x=(x===null||x===undefined)?-1:x; y=(y===null||y===undefined)?-1:y;
      return (x-y)*vcSortDir;
    }
    x=String(x||''); y=String(y||'');
    return (x<y?-1:(x>y?1:0))*vcSortDir;
  });
  return rows;
}

function renderVesselCalls(){
  var tbody=document.getElementById('vcTbody');
  if(!tbody) return;
  var qEl=document.getElementById('vcSearch');
  var q=qEl? qEl.value : '';
  var d=vcBuild(q);

  // 同步时间窗输入框（含 min/max 约束）与预设按钮高亮
  var b=vcBounds();
  var fEl=document.getElementById('vcFrom'), tEl=document.getElementById('vcTo');
  if(fEl){ fEl.min=b.lo; fEl.max=b.hi; if(fEl.value!==d.from) fEl.value=d.from; }
  if(tEl){ tEl.min=b.lo; tEl.max=b.hi; if(tEl.value!==d.to)   tEl.value=d.to;   }
  var pk='';
  if(d.from===b.lo && d.to===b.hi) pk='ytd';
  else if(d.to===b.hi){
    if(d.from===vcShift(b.hi,6))           pk='6m';
    else if(d.from===vcShift(b.hi,3))      pk='3m';
    else if(d.from===b.hi.slice(0,7)+'-01') pk='mtd';
  }
  vcMarkPreset(pk);
  var chip=document.getElementById('vcChip');
  if(chip) chip.textContent=d.total.toLocaleString()+' calls · '+d.vesselN+' vessels';
  var cbx=document.getElementById('vcShowDecom');
  if(cbx) cbx.checked=SHOW_DECOM;

  // ── KPI ──
  var avg=d.vesselN?(d.total/d.vesselN):0;
  var sortedCalls=d.rows.map(function(r){return r.calls;}).sort(function(a,b){return a-b;});
  var med=sortedCalls.length? (sortedCalls.length%2? sortedCalls[(sortedCalls.length-1)/2]
            : (sortedCalls[sortedCalls.length/2-1]+sortedCalls[sortedCalls.length/2])/2) : 0;
  var top=d.rows.slice().sort(function(a,b){return b.calls-a.calls;})[0];
  var kp=document.getElementById('vcKpis');
  if(kp){
    kp.innerHTML = vcTile('Terminal calls in window', d.total.toLocaleString(), d.from+' → '+d.to)
                 + vcTile('Vessels', String(d.vesselN), top? ('Top: '+top.vessel) : '')
                 + vcTile('Avg calls / vessel', vcNum(avg,1), 'Median '+vcNum(med,0))
                 + vcTile('Ports touched', String(d.rows.reduce(function(a,r){return a+r.portN;},0)), 'Sum of distinct ports per vessel');
  }

  // ── 表格 ──
  var cols=[
    {key:'vessel',   label:'Vessel',      align:'left'},
    {key:'code',     label:'Code',        align:'left'},
    {key:'routeList',label:'Route',       align:'left'},
    {key:'calls',    label:'Calls',       align:'right'},
    {key:'portN',    label:'Ports',       align:'right'},
    {key:'avgStay',  label:'Avg stay (h)',align:'right'},
    {key:'last',     label:'Last call',   align:'left'}
  ];
  var thead=document.getElementById('vcThead');
  if(thead){
    thead.innerHTML=cols.map(function(c){
      var mark=(vcSortKey===c.key)? (vcSortDir<0?' ▾':' ▴'):'';
      return '<th style="text-align:'+c.align+';cursor:pointer;white-space:nowrap;" onclick="vcSortBy(\''+c.key+'\')">'+c.label+mark+'</th>';
    }).join('');
  }
  var rows=vcSortedRows(d);
  if(!rows.length){
    tbody.innerHTML='<tr><td colspan="7" style="text-align:center;color:#8a9bb0;padding:18px;">'
      + (q.trim()? 'No vessel matches &ldquo;'+q.trim().replace(/[<>&]/g,'')+'&rdquo;.' : 'No calls in this window.') + '</td></tr>';
  } else {
    tbody.innerHTML=rows.map(function(r,i){
      var dec=r.decom? ' <span style="font-size:10px;color:#c0392b;">(DECOMMISSIONED)</span>':'';
      var last=r.lastDate? (r.lastDate+' · '+r.lastPort) : '—';
      return '<tr>'
        + '<td style="text-align:left;white-space:nowrap;">'+r.vessel+dec+'</td>'
        + '<td style="text-align:left;">'+(r.code||'—')+'</td>'
        + '<td style="text-align:left;">'+(r.routeList||'—')+'</td>'
        + '<td style="text-align:right;font-weight:600;color:#1F4E79;">'+r.calls+'</td>'
        + '<td style="text-align:right;">'+r.portN+'</td>'
        + '<td style="text-align:right;">'+vcNum(r.avgStay,1)+'</td>'
        + '<td style="text-align:left;white-space:nowrap;">'+last+'</td>'
        + '</tr>';
    }).join('');
  }

  // ── 按航线 ──
  var lth=document.getElementById('vcLaneThead');
  if(lth) lth.innerHTML='<th style="text-align:left;">Lane</th><th style="text-align:right;">Calls</th>'
                      +'<th style="text-align:right;">Vessels</th><th style="text-align:right;">Share</th>';
  var lanes=d.lanes.slice().sort(function(a,b){return b.calls-a.calls;});
  var ltb=document.getElementById('vcLaneTbody');
  if(ltb){
    ltb.innerHTML=lanes.length? lanes.map(function(L){
      var sh=d.total? (L.calls/d.total*100):0;
      return '<tr><td style="text-align:left;">'+L.lane+'</td>'
        + '<td style="text-align:right;font-weight:600;">'+L.calls+'</td>'
        + '<td style="text-align:right;">'+L.vesselN+'</td>'
        + '<td style="text-align:right;">'+sh.toFixed(1)+'%</td></tr>';
    }).join('') : '<tr><td colspan="4" style="text-align:center;color:#8a9bb0;padding:14px;">—</td></tr>';
  }

  // ── Top 10 柱状 ──
  var chart=document.getElementById('vcTopChart');
  if(chart){
    var top10=d.rows.slice().sort(function(a,b){return b.calls-a.calls;}).slice(0,10);
    var max=top10.length? top10[0].calls : 1;
    chart.innerHTML=top10.map(function(r){
      var w=Math.max(2, Math.round(r.calls/max*100));
      return '<div style="display:flex;align-items:center;gap:8px;margin:5px 0;font-size:11px;">'
        + '<div style="width:118px;text-align:right;color:#33475b;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="'+r.vessel+'">'+r.vessel+'</div>'
        + '<div style="flex:1;background:#eef2f7;border-radius:3px;height:14px;position:relative;">'
        + '<div style="width:'+w+'%;background:linear-gradient(90deg,#2E75B6,#5B9BD5);height:14px;border-radius:3px;"></div></div>'
        + '<div style="width:34px;text-align:right;font-weight:600;color:#1F4E79;">'+r.calls+'</div>'
        + '</div>';
    }).join('');
  }
}


/* ═══════════════════════════════════════════════════════════════════
   VESSEL CALLS -> EXCEL
   Mirrors the on-screen tab 1:1: same rows, same sort, same search filter.
   Sheet 1 = the per-vessel table, Sheet 2 = Calls by Lane.
   ═══════════════════════════════════════════════════════════════════ */
function exportVesselCallsExcel(){
  if(typeof XLSX==='undefined'){ alert('Excel library not loaded. Please reload the page.'); return; }
  var qEl=document.getElementById('vcSearch');
  var q=qEl? qEl.value.trim() : '';
  var d=vcBuild(q);
  if(!d.total){ alert('Nothing to export - no calls in the current view.'); return; }

  var todayStr=TODAY_DATA.date||'';
  var b0=vcBounds();
  function bd(){ var s={style:'thin',color:{rgb:'BFBFBF'}}; return {top:s,bottom:s,left:s,right:s}; }
  var B=bd();
  function F(rgb){ return {patternType:'solid',fgColor:{rgb:rgb}}; }
  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:{horizontal:'center',vertical:'center'},border:B};
  var sS={font:{name:'Arial',bold:true,color:{rgb:'1F4E79'},sz:9},fill:F('DCE9F7'),alignment:{horizontal:'center',vertical:'center'},border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:{horizontal:'center',vertical:'center',wrapText:true},border:B};
  var fS={font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B,alignment:{horizontal:'center',vertical:'center'}};

  function cell(v,align,bold,fill,color){
    return {v:(v===null||v===undefined)?'':v,
            s:{font:{name:'Arial',sz:9,bold:!!bold,color:{rgb:color||'333333'}},fill:F(fill||'FFFFFF'),border:B,
               alignment:{horizontal:align||'left',vertical:'center'}}};
  }

  var rows=vcSortedRows(d);
  var heads=['Vessel','Code','Route','Calls','Ports','Avg stay (h)','Last call date','Last port'];
  var nCols=heads.length;

  var sheet=[];
  var rangeLbl=(d.from===b0.lo && d.to===b0.hi)? ('YTD   --   As of '+todayStr) : (d.from+'  ->  '+d.to);
  var tr=[]; for(var i=0;i<nCols;i++) tr[i]={v:(i===0?'CUL VESSEL TERMINAL CALLS   --   '+rangeLbl:''),s:tS};
  sheet.push(tr);

  var avgCalls=d.vesselN? (d.total/d.vesselN) : 0;
  var sub='Window '+d.from+'  ->  '+d.to+'   |   '+d.total.toLocaleString()+' calls   |   '+d.vesselN+(d.vesselN===1?' vessel':' vessels')+'   |   Avg '
        + avgCalls.toFixed(1)+' calls per vessel'+(q? '   |   Filter: "'+q+'"' : '');
  var sr=[]; for(var j=0;j<nCols;j++) sr[j]={v:(j===0?sub:''),s:sS};
  sheet.push(sr);

  sheet.push(heads.map(function(h){ return {v:h,s:hS}; }));

  var iEven=0;
  rows.forEach(function(r){
    var fill=(iEven++%2===0)?'FFFFFF':'F7FAFD';
    sheet.push([
      cell(r.vessel + (r.decom? ' '+DECOM_TAG : ''),'left',true,fill,'1F4E79'),
      cell(r.code||'','left',false,fill),
      cell(r.routeList||'','left',false,fill),
      cell(Number(r.calls),'right',true,fill,'1F4E79'),
      cell(Number(r.portN),'right',false,fill),
      cell(r.avgStay===null||r.avgStay===undefined?'':Number(Number(r.avgStay).toFixed(1)),'right',false,fill),
      cell(r.lastDate||'','center',false,fill),
      cell(r.lastPort||'','left',false,fill)
    ]);
  });

  var totPorts=rows.reduce(function(a,r){ return a+r.portN; },0);
  sheet.push([
    {v:'TOTAL ('+rows.length+' vessels)',s:{font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B,alignment:{horizontal:'left',vertical:'center'}}},
    {v:'',s:{font:{name:'Arial',sz:9},fill:F('EDF2F8'),border:B}},
    {v:'',s:{font:{name:'Arial',sz:9},fill:F('EDF2F8'),border:B}},
    {v:d.total,s:{font:{name:'Arial',bold:true,sz:9,color:{rgb:'C0392B'}},fill:F('EDF2F8'),border:B,alignment:{horizontal:'right',vertical:'center'}}},
    {v:totPorts,s:{font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B,alignment:{horizontal:'right',vertical:'center'}}},
    {v:'',s:{font:{name:'Arial',sz:9},fill:F('EDF2F8'),border:B}},
    {v:'',s:{font:{name:'Arial',sz:9},fill:F('EDF2F8'),border:B}},
    {v:'',s:{font:{name:'Arial',sz:9},fill:F('EDF2F8'),border:B}}
  ]);

  var ws=XLSX.utils.aoa_to_sheet(sheet);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:nCols-1}},{s:{r:1,c:0},e:{r:1,c:nCols-1}}];
  ws['!cols']=[{wch:30},{wch:9},{wch:16},{wch:9},{wch:8},{wch:13},{wch:16},{wch:12}];
  var totalRows=sheet.length;
  ws['!rows']=[{hpt:26},{hpt:20},{hpt:26}];
  for(var k=3;k<totalRows;k++) ws['!rows'].push({hpt:16});
  ws['!autofilter']={ref:'A3:'+XLSX.utils.encode_col(nCols-1)+String(totalRows-1)};
  ws['!freeze']={xSplit:0,ySplit:3};

  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Vessel Calls');

  // ── Sheet 2: calls by lane ──
  var lanes=d.lanes.slice().sort(function(a,b){ return b.calls-a.calls; });
  var lh=['Lane','Calls','Vessels','Share of calls'];
  var sh2=[];
  var tr2=[]; for(var m=0;m<lh.length;m++) tr2[m]={v:(m===0?'CALLS BY LANE   --   '+d.from+'  ->  '+d.to:''),s:tS};
  sh2.push(tr2);
  sh2.push(lh.map(function(h){ return {v:h,s:hS}; }));
  lanes.forEach(function(L,idx){
    var fill=(idx%2===0)?'FFFFFF':'F7FAFD';
    var share=d.total? (L.calls/d.total) : 0;
    sh2.push([
      cell(L.lane,'left',true,fill,'1F4E79'),
      cell(Number(L.calls),'right',true,fill,'1F4E79'),
      cell(Number(L.vesselN),'right',false,fill),
      {v:Number((share*100).toFixed(1)),s:{font:{name:'Arial',sz:9},fill:F(fill),border:B,alignment:{horizontal:'right',vertical:'center'}}}
    ]);
  });
  sh2.push([
    {v:'TOTAL',s:{font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B}},
    {v:d.total,s:{font:{name:'Arial',bold:true,sz:9,color:{rgb:'C0392B'}},fill:F('EDF2F8'),border:B,alignment:{horizontal:'right',vertical:'center'}}},
    {v:d.vesselN,s:{font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B,alignment:{horizontal:'right',vertical:'center'}}},
    {v:100,s:{font:{name:'Arial',bold:true,sz:9},fill:F('EDF2F8'),border:B,alignment:{horizontal:'right',vertical:'center'}}}
  ]);
  var ws2=XLSX.utils.aoa_to_sheet(sh2);
  ws2['!merges']=[{s:{r:0,c:0},e:{r:0,c:3}}];
  ws2['!cols']=[{wch:16},{wch:10},{wch:10},{wch:15}];
  ws2['!rows']=[{hpt:26},{hpt:24}];
  for(var n=2;n<sh2.length;n++) ws2['!rows'].push({hpt:16});
  XLSX.utils.book_append_sheet(wb,ws2,'Calls by Lane');

  XLSX.writeFile(wb,(d.from===b0.lo && d.to===b0.hi)
      ? ('CUL Vessel Calls YTD '+todayStr+'.xlsx')
      : ('CUL Vessel Calls '+d.from+' ~ '+d.to+'.xlsx'));
}

/* ═══════════════════════════════════════════════════════════════════
   DECOMMISSIONED VESSELS
   Ships that have been redelivered / taken out of service still carry the
   suffix "已下线" in their name in the source Excel. Summary and Full Schedule
   hide them by default (including their filter dropdowns, exports and
   counters); tick "Show decommissioned" in the toolbar to reveal them.
   ═══════════════════════════════════════════════════════════════════ */
var DECOM_MARK = '已下线';          // CN marker kept: it is what the source Excel writes
var DECOM_TAG  = '(DECOMMISSIONED)'; // English label shown on screen and in exports
var DECOM_SET  = {};                 // cleaned ship names that are decommissioned
var SHOW_DECOM = false;
try{ SHOW_DECOM = sessionStorage.getItem('showDecom')==='1'; }catch(e){ SHOW_DECOM=false; }

/* Strip the CN suffix from ship names once per load (after loadSnapshots, so
   cached history snapshots are covered) and remember which ones were flagged,
   so every table / dropdown / Excel export reads in English. */
function normalizeVesselLabels(){
  function fix(o){
    if(o && typeof o.vessel==='string' && o.vessel.indexOf(DECOM_MARK)>=0){
      var clean = o.vessel.split('-' + DECOM_MARK).join('').split(DECOM_MARK).join('').replace(/[\s-]+$/, '');
      DECOM_SET[clean] = 1;
      o.vessel = clean;
    }
  }
  (TODAY_DATA.vessels||[]).forEach(fix);
  (TODAY_DATA.fullSchedule||[]).forEach(fix);
  if(typeof MAINT_RECORDS!=='undefined' && MAINT_RECORDS) MAINT_RECORDS.forEach(fix);
  if(typeof SNAPSHOTS==='object' && SNAPSHOTS){
    Object.keys(SNAPSHOTS).forEach(function(k){
      if(SNAPSHOTS[k] && SNAPSHOTS[k].forEach) SNAPSHOTS[k].forEach(fix);
    });
  }
}

function isDecommissioned(v){
  if(typeof v!=='string') return false;
  if(v.indexOf(DECOM_MARK)>=0) return true;
  if(DECOM_SET[v]===1) return true;
  return v.indexOf(DECOM_TAG)>=0;
}

/* Rebuild the Summary / Full Schedule data sources for the current SHOW_DECOM state */
function applyDecomFilter(){
  summaryData = (TODAY_DATA.vessels||[]).filter(function(r){ return SHOW_DECOM || !isDecommissioned(r.vessel); });
  fullData    = (TODAY_DATA.fullSchedule||[]).filter(function(r){ return SHOW_DECOM || !isDecommissioned(r.vessel); });
}

/* 工具栏 "Show 已下线" 勾选框 —— 两个视图共用，状态存 sessionStorage */
function onDecomToggle(cb){
  SHOW_DECOM = !!(cb && cb.checked);
  try{ sessionStorage.setItem('showDecom', SHOW_DECOM?'1':'0'); }catch(e){}
  applyDecomFilter();
  refreshFullGrouping();   // 重建 lane 定位 + vessel 分组底色（Full Schedule 交替色带）
  // 同步两个工具栏的勾选框 + 视觉指示
  var boxes = document.querySelectorAll('.decom-cb');
  var onFlag = SHOW_DECOM ? 'on' : '';
  var dotText = SHOW_DECOM ? '✓' : '+';
  document.querySelectorAll('.decom-toggle').forEach(function(lbl){
    lbl.classList.toggle('on', SHOW_DECOM);
    var d=lbl.querySelector('.decom-dot'); if(d) d.textContent=dotText;
  });
  boxes.forEach(function(b){ if(b!==cb) b.checked = SHOW_DECOM; });
  ['route','vessel','pic'].forEach(function(t){
    updateFilterButton(t,'1'); updateFilterButton(t,'2');
  });
  renderSummary();
  renderFullSchedule();
  renderVesselCalls();
}

/* ═══════════════════════════════════════════════════════════════════
   SUMMARY VIEW
   ═══════════════════════════════════════════════════════════════════ */
let summaryData=[], summarySortCol=-1, summarySortDir=1;

function initSummary(){
  applyDecomFilter();
  buildColDropdown('1');
  updateFilterButton('route', '1');
  updateFilterButton('vessel', '1');
  updateFilterButton('pic', '1');
  renderSummary();
}

const SUMMARY_NUM_COLS = new Set(['loadF20','loadE20','loadF40','loadE40','loadTeu']);
function getFilteredSummary(){
  const q=document.getElementById('searchBox').value.toLowerCase();
  const selRoute = getFilterSelected('route', '1');
  const selVessel = getFilterSelected('vessel', '1');
  const selPic = getFilterSelected('pic', '1');
  const delay=document.getElementById('filterDelay').value;
  let data=summaryData.filter(r=>{
    if(selRoute && !selRoute.has(r.route)) return false;
    if(selVessel && !selVessel.has(fval(r, 'vessel'))) return false;
    if(selPic && !selPic.has(r.pic)) return false;
    if(q && !`${r.route} ${r.vessel} ${r.vesselCur||''} ${r.port} ${r.wait} ${r.pic} ${r.code} ${r.voy} ${r.remark}`.toLowerCase().includes(q)) return false;
    if(delay==='delay') return r.etaDelay.toLowerCase().includes('delay');
    if(delay==='ahead') return r.etaDelay.toLowerCase().includes('ahead');
    if(delay==='normal') return !r.etaDelay;
    return true;
  });
  if(summarySortCol>=0){
    const defs = COLUMN_DEFS_SUMMARY;
    const colDef = defs[summarySortCol];
    if(colDef && colDef.key!=='_idx' && visibleCols['1'].has(colDef.key)){
      if(colDef.key==='route'){
        data.sort((a,b)=>(routeOrderKey(a.route)-routeOrderKey(b.route))*summarySortDir);
      } else {
        // eta/etb/etd 显示值只有 'MM/DD HH:MM'（无年份），排序改用带年份+时分的 *Sort 键
        const sk = TIME_SORT_KEY[colDef.key];
        const pick = sk ? (r=>r[sk]||r[colDef.key]||'') : (r=>r[colDef.key]||'');
        if(SUMMARY_NUM_COLS.has(colDef.key)){
          data.sort((a,b)=>((parseFloat(pick(a))||0)-(parseFloat(pick(b))||0))*summarySortDir);
        } else {
          data.sort((a,b)=>pick(a).localeCompare(pick(b))*summarySortDir);
        }
      }
    }
  } else {
    data.sort((a,b)=>routeOrderKey(a.route)-routeOrderKey(b.route));
  }
  return data;
}

function delayTag(v){
  if(!v) return '';
  if(v.toLowerCase().startsWith('ahead')) return '<span class="ahead-tag">'+v+'</span>';
  if(v.toLowerCase().startsWith('delay')) return '<span class="delay-tag">'+v+'</span>';
  return v;
}

function dateWithWeekday(dateStr){
  if(dateStr == null || dateStr === '') return '';
  var s = String(dateStr).trim();
  // Excel serial number (e.g. 46210.2291666667)
  var num = parseFloat(s);
  if(!isNaN(num) && num > 40000 && num < 100000) {
    var d = new Date((num - 25569) * 86400000);
    var days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
    return '<span class="weekday-tag">' + days[d.getUTCDay()] + '</span>';
  }
  // Format: "07/14 07:00"
  var m = s.match(/(\d{1,2})\/(\d{1,2})\s+(\d{2}:\d{2})/);
  if(m) {
    var d = new Date(new Date().getFullYear(), parseInt(m[1])-1, parseInt(m[2]), parseInt(m[3].split(':')[0]), parseInt(m[3].split(':')[1]));
    var days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
    return '<span class="weekday-tag">' + days[d.getDay()] + '</span>';
  }
  // Already weekday name: "Mon", "Thu", "TUE0800"
  var wd = s.match(/^(MON|TUE|WED|THU|FRI|SAT|SUN)/i);
  if(wd) return '<span class="weekday-tag">' + wd[1].toUpperCase() + '</span>';
  return '';
}

function renderSummary(){
  const data=getFilteredSummary();
  // Build header
  document.getElementById('summaryThead').innerHTML =
    buildTableHeader('1', {col: summarySortCol, dir: summarySortDir});

  const tbody=document.getElementById('summaryTbody');
  if(!data.length){tbody.innerHTML='<tr><td colspan="'+visibleCols['1'].size+'" class="no-data">No matching records found.</td></tr>';document.getElementById('statTotal').textContent='0 vessels';document.getElementById('statDelay').textContent='0 delayed';return;}
  const dc=data.filter(r=>r.etaDelay && r.etaDelay.toLowerCase().includes('delay'));
  document.getElementById('statTotal').textContent=new Set(data.map(r=>vkey(r))).size+' vessels';
  document.getElementById('statDelay').textContent=new Set(dc.map(r=>vkey(r))).size+' delayed';

  const defs = COLUMN_DEFS_SUMMARY;
  tbody.innerHTML = data.map(function(r, rowIdx){
    var cells = defs.map(function(col){
      if(!visibleCols['1'].has(col.key)) return null;
      // Row number column
      if(col.key==='_idx') return '<td class="td-center td-idx">'+(rowIdx+1)+'</td>';
      var v = r[col.key] || '';
      // Special formatting per column
      if(col.key==='route')     return '<td class="td-center"><span class="badge-route">'+v+'</span></td>';
      if(col.key==='vessel')    return '<td><strong>'+v+'</strong></td>';
      if(col.key==='code')      return '<td class="td-center"><span class="badge-code">'+v+'</span></td>';
      if(col.key==='pic')       return '<td>'+v+'</td>';
      if(col.key==='port')      return '<td class="td-center td-mono"><strong>'+v+'</strong></td>';
      if(col.key==='wait')      return '<td class="td-center">'+v+'</td>';
      if(col.key==='proforma')  return '<td class="proforma-cell">'+v+'</td>';
      if(col.key==='voy')       return '<td class="td-center td-mono">'+v+'</td>';
      if(col.key==='ltmEta' || col.key==='ltmEtd') return '<td class="td-center td-mono" style="font-size:11px">'+v+'</td>';
      if(col.key==='eta' || col.key==='etb' || col.key==='etd') return '<td class="td-center td-mono">'+v+'</td>';
      if(col.key==='portStay')  return '<td class="td-center">'+v+'</td>';
      if(col.key==='etaDelay')  return '<td class="td-center">'+delayTag(v)+'</td>';
      if(col.key==='etdDelay')  return '<td class="td-center">'+delayTag(v)+'</td>';
      if(col.key==='loadVoy')  return '<td class="td-center td-mono" style="color:#1F4E79;font-weight:600" title="\u4e0a\u4e00\u4e2a\u5df2\u5b8c\u6210\u65b9\u5411\u6bb5\u7684\u88c5\u8f7d">'+v+'</td>';
      if(SUMMARY_NUM_COLS.has(col.key)) return '<td class="td-center td-mono">'+(v===''?'&mdash;':v)+'</td>';
      if(col.key==='voyFuel') return '<td class="td-center" style="white-space:nowrap'+(String(v).indexOf('\u672a\u5b8c\u6210')>=0?';color:#8a9bb0':'')+'">'+v+'</td>';
      if(col.key==='remark')    return '<td class="remark-cell'+(String(v).toLowerCase()==='port congestion'?' congestion-note':'')+'">'+v+'</td>';
      return '<td>'+v+'</td>';
    });
    return '<tr>'+cells.filter(c=>c!==null).join('')+'</tr>';
  }).join('');
}

function sortSummary(col){
  const defs = COLUMN_DEFS_SUMMARY;
  if(defs[col].key==='_idx') return;
  if(!visibleCols['1'].has(defs[col].key)) return;
  if(summarySortCol===col){ summarySortDir*=-1; } else { summarySortCol=col; summarySortDir=1; }
  renderSummary();
}

/* ═══════════════════════════════════════════════════════════════════
   FULL SCHEDULE VIEW
   ═══════════════════════════════════════════════════════════════════ */
let fullData=[], fullSortCol=-1, fullSortDir=1;
let vesselGroupMap = {};
let vesselLaneRank = {};   // vessel -> 该船整簇锚定的 lane 序号（基于全量 fullData，不受视图筛选影响）

// 预计算每艘船的"锚定 lane"（2026-09-10 起按下一航次定位，用户确认）：
//   ① 有未来航次（ETA >= 报表日期）→ 取最早那条未来航次所在的 lane。
//      船换过航线时，整簇跟着它"现在在跑的航线"走，而不是被历史老航线拖着
//      （旧规则取历史最早 lane：CUL LAEMCHABANG 有 NSX/REX/RTS/SGX 却被钉在 NSX 段）。
//   ② 没有未来航次（已跑完 / 已下线）→ 回退到历史所有航次里 lane 顺序最靠前那条。
// 分钟级排序键兜底：新数据由 Python 直接产出 etaSort/etbSort/etdSort
// （'YYYY-MM-DD HH:MM'）；旧快照没有这些字段时用显示值('MM/DD HH:MM')+*Raw 的年份合成。
// 显示值无年份、*Raw 无时分，两者都不能单独用来排序（同一天多港会退化成 Port 字母序）。
function _mkSortTs(disp, raw){
  if(!disp) return raw || '';
  var m = /^(\d{2})\/(\d{2})\s+(\d{2}):(\d{2})$/.exec(disp);
  if(!m) return raw || '';
  var y = parseInt((raw||'').slice(0,4), 10) || (new Date()).getFullYear();
  var t = new Date(y, parseInt(m[1],10)-1, parseInt(m[2],10), parseInt(m[3],10), parseInt(m[4],10));
  if(raw){
    var d0 = new Date(raw+'T00:00:00');
    if(!isNaN(d0) && Math.abs(t-d0) > 180*864e5) t.setFullYear(t.getFullYear() + (t<d0 ? 1 : -1));
  }
  var p = function(n){ return (n<10?'0':'')+n; };
  return t.getFullYear()+'-'+p(t.getMonth()+1)+'-'+p(t.getDate())+' '+p(t.getHours())+':'+p(t.getMinutes());
}
function ensureSortKeys(){
  var fill = function(r){
    if(!r.etaSort) r.etaSort = _mkSortTs(r.eta, r.etaRaw);
    if(!r.etbSort) r.etbSort = _mkSortTs(r.etb, r.etbRaw);
    if(!r.etdSort) r.etdSort = _mkSortTs(r.etd, r.etdRaw);
  };
  fullData.forEach(fill);
  if(TODAY_DATA.vessels) TODAY_DATA.vessels.forEach(fill);   // Summary 视图列头排序也用它
}
function buildVesselLaneRank(){
  ensureSortKeys();
  vesselLaneRank = {};
  var todayStr = TODAY_DATA.date || '';
  var upcoming = {};   // vessel -> {k: lane 序号, eta: 'YYYY-MM-DD'}
  var fallback = {};   // vessel -> 历史最小的 lane 序号
  fullData.forEach(function(r){
    var v = vkey(r);
    if(!v) return;
    var k = routeOrderKey(r.route);
    if(!(v in fallback) || k < fallback[v]) fallback[v] = k;
    var eta = r.etaSort || r.etaRaw || '';
    if(todayStr && eta && eta >= todayStr){
      var cur = upcoming[v];
      if(!cur || eta < cur.eta || (eta === cur.eta && k < cur.k)) upcoming[v] = {k:k, eta:eta};
    }
  });
  Object.keys(fallback).forEach(function(v){
    vesselLaneRank[v] = (v in upcoming) ? upcoming[v].k : fallback[v];
  });
}

function laneRankOf(r){
  return (vkey(r) in vesselLaneRank) ? vesselLaneRank[vkey(r)] : routeOrderKey(r.route);
}

// Full Schedule 默认排序：Lane 顺序 → 船名聚簇 → 簇内 ETA 升序（跨 lane 交错）→ Port/Voy
// 簇内比较用 *Sort（'YYYY-MM-DD HH:MM'）而非 *Raw：*Raw 只有日期，同一天多港会退化到
// Port 字母序，把 TWKEL/TWTXG 这种同一天挂靠的两港排反。
function defaultFullSort(data){
  data.sort(function(a,b){
    var la = laneRankOf(a), lb = laneRankOf(b);
    if(la!==lb) return la-lb;                                  // 1. 整簇锚定 lane（用户默认/自定义序）
    var v = String(vkey(a)||'').localeCompare(String(vkey(b)||''));  // 2. 同 lane → 船聚簇(改名前后同一艘)
    if(v!==0) return v;
    var ea = a.etbSort||a.etaSort||a.etbRaw||a.etaRaw||'';
    var eb = b.etbSort||b.etaSort||b.etbRaw||b.etaRaw||'';
    if(ea!==eb) return ea.localeCompare(eb);                   // 3. 簇内 → ETA 升序（跨 lane 交错）
    var pa = (a.port||'').localeCompare(b.port||'');           // 4. 兜底 → Port → Voy
    if(pa!==0) return pa;
    return (a.voy||'').localeCompare(b.voy||'');
  });
  return data;
}

/* 重建 Lane 定位 + vessel 分组底色。fullData 变化（已下线筛选）或 Lane 顺序变化后调用 */
function refreshFullGrouping(){
  buildVesselLaneRank();
  // 按默认排序后的顺序分配交替底色，保证视觉上相邻船连续换色
  var seen = {}, gi = 0;
  defaultFullSort(fullData.slice()).forEach(function(r){
    if(!(vkey(r) in seen)){ seen[vkey(r)] = gi%2; gi++; }
  });
  vesselGroupMap = seen;
}

function initFullSchedule(){
  applyDecomFilter();
  loadLaneOrder();
  refreshFullGrouping();

  // Set default ETA date range
  document.getElementById('etaFrom2').value = TODAY_DATA.defaultEtaFrom || '';
  document.getElementById('etaTo2').value = TODAY_DATA.defaultEtaTo || '';
  document.getElementById('dateFilterType2').value = 'eta';

  buildColDropdown('2');
  updateFilterButton('route', '2');
  updateFilterButton('vessel', '2');
  updateFilterButton('pic', '2');
  renderFullSchedule();
}

function onDateFilterTypeChange(){
  const mode = document.getElementById('dateFilterType2').value;
  const key = mode === 'etb' ? 'defaultEtbFrom' : 'defaultEtaFrom';
  const keyTo = mode === 'etb' ? 'defaultEtbTo' : 'defaultEtaTo';
  document.getElementById('etaFrom2').value = TODAY_DATA[key] || '';
  document.getElementById('etaTo2').value = TODAY_DATA[keyTo] || '';
  renderFullSchedule();
}

function getFilteredFull(){
  const q=document.getElementById('searchBox2').value.toLowerCase();
  const selRoute = getFilterSelected('route', '2');
  const selVessel = getFilterSelected('vessel', '2');
  const selPic = getFilterSelected('pic', '2');
  const etaFrom = document.getElementById('etaFrom2').value;
  const etaTo   = document.getElementById('etaTo2').value;
  const dateMode = document.getElementById('dateFilterType2').value;
  const dateKey = dateMode === 'etb' ? 'etbRaw' : 'etaRaw';
  let data=fullData.filter(r=>{
    if(selRoute && !selRoute.has(r.route)) return false;
    if(selVessel && !selVessel.has(fval(r, 'vessel'))) return false;
    if(selPic && !selPic.has(r.pic)) return false;
    if(etaFrom && r[dateKey] < etaFrom) return false;
    if(etaTo   && r[dateKey] > etaTo)   return false;
    if(q && !`${r.route} ${r.vessel} ${r.vesselCur||''} ${r.port} ${r.wait} ${r.manIn} ${r.pic} ${r.code} ${r.voy} ${r.date} ${r.remark}`.toLowerCase().includes(q)) return false;
    return true;
  });
  if(fullSortCol>=0){
    const defs = COLUMN_DEFS_FULL;
    const colDef = defs[fullSortCol];
    if(colDef && visibleCols['2'].has(colDef.key)){
      if(colDef.key==='route'){
        data.sort((a,b)=>(routeOrderKey(a.route)-routeOrderKey(b.route))*fullSortDir);
      } else {
        // eta/etb/etd 显示值只有 'MM/DD HH:MM'（无年份），排序改用带年份+时分的 *Sort 键
        const sk = TIME_SORT_KEY[colDef.key];
        const pick = sk ? (r=>r[sk]||r[colDef.key]||'') : (r=>r[colDef.key]||'');
        data.sort((a,b)=>pick(a).localeCompare(pick(b))*fullSortDir);
      }
    }
  } else {
    defaultFullSort(data);
  }
  return data;
}

/* One chip for the filtered row count, one for the distinct vessels behind it,
   so the tab answers "how many ships is this?" without exporting. */
function setFullCounts(data){
  var vs = new Set();
  (data||[]).forEach(function(r){ if(r.vessel) vs.add(String(vkey(r)).trim().toUpperCase()); });
  document.getElementById('statTotal2').textContent = (data||[]).length + ' rows';
  document.getElementById('statVessel2').textContent = vs.size + ' vessels';
}

// Full Schedule: Speed shows 2 decimals; #DIV/0!, #VALUE! and empty stay as-is.
// Sorting and Excel export still use the raw source value (full precision).
function fmtSpeed2(v){
  if(v===null || v===undefined) return '';
  var t=String(v).trim();
  if(!t) return '';
  var n=Number(t);
  if(!isFinite(n)) return v;
  return n.toFixed(2);
}

function renderFullSchedule(){
  const data=getFilteredFull();
  // Build header
  document.getElementById('fullThead').innerHTML =
    buildTableHeader('2', {col: fullSortCol, dir: fullSortDir});

  const tbody=document.getElementById('fullTbody');
  if(!data.length){tbody.innerHTML='<tr><td colspan="'+visibleCols['2'].size+'" class="no-data">No matching records found.</td></tr>';setFullCounts(data);return;}
  setFullCounts(data);

  const defs = COLUMN_DEFS_FULL;
  let prevVessel = '';
  tbody.innerHTML = data.map(function(r, idx){
    var gc = vesselGroupMap[vkey(r)]===0 ? 'vessel-group-even' : 'vessel-group-odd';
    var boundaryCls = '';
    if(vkey(r) !== prevVessel){
      boundaryCls = ' vessel-group-first';
      if(idx>0) boundaryCls += ' vessel-group-last-prev';
      prevVessel = vkey(r);
    }
    var endCls = '';
    if(idx===data.length-1 || vkey(data[idx+1]) !== vkey(r)){
      endCls = ' vessel-group-last';
    }
    var cls = gc+boundaryCls+endCls;
    if(r.isSummary) cls += ' summary-highlight';

    var cells = defs.map(function(col){
      if(!visibleCols['2'].has(col.key)) return null;
      var v = r[col.key] || '';
      if(col.key==='route')      return '<td class="td-center"><span class="badge-route">'+v+'</span></td>';
      if(col.key==='vessel')     return '<td><span class="vessel-label">'+v+'</span></td>';
      if(col.key==='code')       return '<td class="td-center"><span class="badge-code">'+v+'</span></td>';
      if(col.key==='pic')        return '<td>'+v+'</td>';
      if(col.key==='port')       return '<td class="td-center td-mono"><strong>'+v+'</strong></td>';
      if(col.key==='speed') return '<td class="td-center">'+fmtSpeed2(v)+'</td>';
      if(col.key==='manIn' || col.key==='wait' || col.key==='run' || col.key==='fspDistance') return '<td class="td-center">'+v+'</td>';
      if(col.key==='proforma')   return '<td class="proforma-cell">'+v+'</td>';
      if(col.key==='voy')        return '<td class="td-center td-mono">'+v+'</td>';
      if(col.key==='ltmEta' || col.key==='ltmEtd') return '<td class="td-center td-mono" style="font-size:11px">'+v+'</td>';
      if(col.key==='date') return '<td class="td-center td-mono" style="font-size:11px">'+dateWithWeekday(r.eta)+'</td>';
      if(col.key==='eta' || col.key==='etb' || col.key==='etd') return '<td class="td-center td-mono">'+v+'</td>';
      if(col.key==='portStay')   return '<td class="td-center">'+v+'</td>';
      if(col.key==='etaDelay')   return '<td class="td-center">'+delayTag(v)+'</td>';
      if(col.key==='etdDelay')   return '<td class="td-center">'+delayTag(v)+'</td>';
      if(col.key==='remark')     return '<td class="remark-cell'+(String(v).toLowerCase()==='port congestion'?' congestion-note':'')+'">'+v+'</td>';
      return '<td>'+v+'</td>';
    });
    return '<tr class="'+cls+'">'+cells.filter(c=>c!==null).join('')+'</tr>';
  }).join('');
}

function sortFull(col){
  const defs = COLUMN_DEFS_FULL;
  if(!visibleCols['2'].has(defs[col].key)) return;
  if(fullSortCol===col){ fullSortDir*=-1; } else { fullSortCol=col; fullSortDir=1; }
  renderFullSchedule();
}

/* ═══════════════════════════════════════════════════════════════════
   EXPORT EXCEL (matches Summary Excel format exactly)
   ═══════════════════════════════════════════════════════════════════ */
function exportExcel(){
  var activeTab = document.querySelector('.tab-btn.active').getAttribute('data-tab');
  _loadXlsx(function(){
    if(activeTab==='fullScheduleView'){
      exportFullScheduleExcel();
    } else {
      exportSummaryExcel();
    }
  });
}

function exportSummaryExcel(wb){
  wb = wb || null;
  var newWb = !wb;
  if(newWb) wb = XLSX.utils.book_new();
  var data=getFilteredSummary(), todayStr=TODAY_DATA.date;
  var headers = COLUMN_DEFS_SUMMARY.filter(c=>visibleCols['1'].has(c.key) && c.key!=='_idx').map(c=>c.label);

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  function A(h,v,wrap){var o={horizontal:h,vertical:v};if(wrap)o.wrapText=true;return o;}

  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:A('center','center'),border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:A('center','center',true),border:B};

  var sheetData=[];
  var tr=[];
  var numCols = headers.length;
  for(var c=0;c<numCols;c++) tr[c]={v:(c===0?'CUL VESSEL DAILY MOVEMENT SUMMARY  --  As of '+todayStr:''),s:tS};
  sheetData.push(tr);
  sheetData.push(headers.map(function(h){return{v:h,s:hS};}));

  var defs = COLUMN_DEFS_SUMMARY;
  for(var i=0;i<data.length;i++){
    var r=data[i], fc=(i%2===0)?'EBF3FB':'FFFFFF';
    var nS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')};
    var bS={font:{name:'Arial',bold:true,sz:9},fill:F(fc),border:B,alignment:A('left','center')};
    var cS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center')};
    var rS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center',true)};
    var dS={font:{name:'Arial',bold:true,color:{rgb:'C00000'},sz:9},fill:F(fc),border:B,alignment:A('center','center')};
    function ds(v){if(!v)return cS;return(v.toLowerCase().indexOf('delay')>=0)?dS:cS;}
    var row = [];
    defs.forEach(function(col){
      if(!visibleCols['1'].has(col.key) || col.key==='_idx') return;
      var v = r[col.key]||'';
      if(col.key==='remark') row.push({v:v,s:rS});
      else if(col.key==='vessel') row.push({v:v,s:bS});
      else if(col.key==='etaDelay'||col.key==='etdDelay') row.push({v:v,s:ds(v)});
      else if(['route','port','voy','eta','etb','etd','portStay','proforma','ltmEta','ltmEtd','wait','date','run','fspDistance','speed','manIn','loadVoy','loadF20','loadE20','loadF40','loadE40','loadTeu','voyFuel'].includes(col.key)) row.push({v:v,s:cS});
      else row.push({v:v,s:nS});
    });
    sheetData.push(row);
  }

  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  ws['!cols'] = headers.map(function(h){return{wch:h.length+4};});
  ws['!rows']=[{hpt:28},{hpt:30}];for(var j=0;j<data.length;j++)ws['!rows'].push({hpt:18});
  ws['!autofilter']={ref:'A2:'+XLSX.utils.encode_col(numCols-1)+(data.length+2)};

  var wbOut = wb;
  XLSX.utils.book_append_sheet(wbOut,ws,'Daily Movement Summary');
  if(newWb) XLSX.writeFile(wbOut,'CUL Daily Movement Summary '+todayStr+'.xlsx');
  return wbOut;
}

function exportFullScheduleExcel(wb){
  wb = wb || null;
  var newWb = !wb;
  if(newWb) wb = XLSX.utils.book_new();
  var data=getFilteredFull(), todayStr=TODAY_DATA.date;
  // Detail rows respect the UI column visibility: hidden columns are NOT exported.
  // The per-vessel TITLE row (a merged combined cell) always shows the 4 identity fields
  // (Lane/route, Vessel, Code, PIC) regardless of UI hiding.
  var exportKeys = new Set(visibleCols['2']);
  var headers = COLUMN_DEFS_FULL.filter(c=>exportKeys.has(c.key)).map(c=>c.label);

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  function A(h,v,wrap){var o={horizontal:h,vertical:v};if(wrap)o.wrapText=true;return o;}

  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:A('center','center'),border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:A('center','center',true),border:B};
  var sepS={font:{name:'Arial',sz:6},fill:F('D9D9D9'),border:B};

  // Sort exactly like the UI default view: vessel clusters anchored to their
  // next-voyage lane (defaultFullSort). A vessel serving several lanes keeps
  // ALL its rows in ONE section; the Route column still shows each row's lane.
  // (旧逻辑按 lane→船名 重排，跨航线的船在 Excel 里被拆成多节 —— 2026-09-10 用户确认改掉)
  var exportData = defaultFullSort(data.slice());

  var sheetData=[];
  var numCols = headers.length;
  // Top global title
  var tr=[];
  for(var c=0;c<numCols;c++) tr[c]={v:(c===0?'CUL VESSEL FULL SCHEDULE  --  As of '+todayStr:''),s:tS};
  sheetData.push(tr);

  var defs = COLUMN_DEFS_FULL;
  // Map visible column keys to their exported indices
  var visKeys=[], keyToIdx={};
  defs.forEach(function(col){
    if(!exportKeys.has(col.key)) return;
    keyToIdx[col.key]=visKeys.length;
    visKeys.push(col.key);
  });

  // Per-vessel title row style (matches source file: route / vessel / code / pic)
  var vTitleS={font:{name:'Arial',bold:true,color:{rgb:'1F4E79'},sz:11},fill:F('DDEBF7'),border:B,alignment:A('left','center')};
  // Blank separator row inserted after each vessel's last schedule entry
  var blankS={font:{name:'Arial',sz:6},fill:F('FFFFFF'),border:B,alignment:A('left','center')};

  var prevVessel='';
  // Track merges so the top title and every per-vessel title row are merged across all columns
  var merges=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  for(var i=0;i<exportData.length;i++){
    var r=exportData[i];
    if(vkey(r)!==prevVessel){
      // Per-vessel title row: always show the 4 identity fields (Lane/route, Vessel, Code, PIC)
      // as one merged cell, independent of UI column hiding (detail rows still respect hiding)
      // Title Lane = 该船的锚定 lane（与页面聚簇位置一致）；单航线船即其航线
      // 改过名的船(vesselCur 与段名不同): 标题显示【当前船名】, 并附曾用名, 便于追溯
      var anchorLane=(vkey(r) in vesselLaneRank) ? (getLaneOrder()[vesselLaneRank[vkey(r)]]||r.route||'') : (r.route||'');
      var _vn = r.vesselCur || r.vessel || '';
      if(r.vessel && _vn && r.vessel !== _vn){ _vn += ' (was ' + r.vessel + ')'; }
      // title code: use master table (TODAY_DATA.vessels) by CURRENT ship name, so renamed
      // vessels (e.g. THE HARMONY ex EVERLASTING HARVEST) show the current code (THMY)
      // instead of the old code stored in the first grouped row.
      var _curName = r.vesselCur || r.vessel || '';
      var _master = (TODAY_DATA.vessels||[]).find(function(x){ return (x.vesselCur||x.vessel) === _curName; });
      var _titleCode = (_master && _master.code) || r.code || '';
      var titleText='Lane: '+anchorLane+'    Vessel: '+_vn+'    Code: '+_titleCode+'    PIC: '+(r.pic||'');
      var titleRow=[];
      for(var c=0;c<numCols;c++) titleRow[c]={v:'',s:vTitleS};
      titleRow[0]={v:titleText,s:vTitleS};
      var tRow=sheetData.length;
      sheetData.push(titleRow);
      merges.push({s:{r:tRow,c:0},e:{r:tRow,c:numCols-1}});
      // Column header row
      sheetData.push(headers.map(function(h){return{v:h,s:hS};}));
      prevVessel=vkey(r);
    }
    var fc='FFFFFF';
    if(r.isSummary) fc='FFF3CD';
    var nS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')};
    var bS={font:{name:'Arial',bold:true,sz:9},fill:F(fc),border:B,alignment:A('left','center')};
    var cS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center')};
    var dS={font:{name:'Arial',bold:true,color:{rgb:'C00000'},sz:9},fill:F(fc),border:B,alignment:A('center','center')};
    function ds(v){if(!v)return cS;return(v.toLowerCase().indexOf('delay')>=0)?dS:cS;}
    var row = [];
    defs.forEach(function(col){
      if(!exportKeys.has(col.key)) return;
      var v = r[col.key]||'';
      // Excel export: Speed 2 decimals, identical to the on-screen table
      if(col.key==='speed') v = fmtSpeed2(v);
      if(col.key==='vessel') row.push({v:v,s:bS});
      else if(col.key==='etaDelay'||col.key==='etdDelay') row.push({v:v,s:ds(v)});
      else if(['route','port','voy','eta','etb','etd','portStay','proforma','ltmEta','ltmEtd','wait','date','run','fspDistance','speed','manIn'].includes(col.key)) row.push({v:v,s:cS});
      else row.push({v:v,s:nS});
    });
    sheetData.push(row);
    // Blank separator row after the last schedule entry of the current vessel
    if(i+1>=exportData.length || exportData[i+1].vessel!==r.vessel){
      var blankRow=[];
      for(var c=0;c<numCols;c++) blankRow[c]={v:'',s:blankS};
      sheetData.push(blankRow);
    }
  }

  var totalRows = sheetData.length;
  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=merges;
  ws['!cols'] = headers.map(function(h){return{wch:Math.max(h.length+4, 10)};});
  ws['!rows']=[{hpt:28}];
  for(var j=1;j<totalRows;j++){
    var firstCell = sheetData[j][0];
    if(firstCell && firstCell.s===hS) ws['!rows'].push({hpt:26});
    else if(firstCell && firstCell.s===vTitleS) ws['!rows'].push({hpt:22});
    else if(firstCell && firstCell.s===blankS) ws['!rows'].push({hpt:8});
    else ws['!rows'].push({hpt:16});
  }
  // No global autofilter because header rows are repeated per vessel

  var wbOut = wb;
  XLSX.utils.book_append_sheet(wbOut,ws,'Full Schedule');
  if(newWb) XLSX.writeFile(wbOut,'CUL Daily Movement Full Schedule '+todayStr+'.xlsx');
  return wbOut;
}

/* ═══════════════════════════════════════════════════════════════════
   MULTI-SELECT EXPORT  (choose tables → one workbook, one sheet each)
   ═══════════════════════════════════════════════════════════════════ */
// Each exportable table: id = DOM <table> id; sheet = Excel sheet name;
// rich = use the dedicated formatted builder; skipFirst = drop leading
// expander # column (Port Wait triangle).
var EXPORT_TABLES = [
  {group:'Summary', items:[
    {id:'summaryTable', label:'Daily Movement Summary', sheet:'Daily Movement Summary', rich:'summary'},
  ]},
  {group:'Full Schedule', items:[
    {id:'fullTable', label:'Full Schedule', sheet:'Full Schedule', rich:'full'},
  ]},
  {group:'Port Wait', items:[
    {id:'portWaitTable', label:'Port Wait Time Analysis', sheet:'Port Wait', skipFirst:true},
    {id:'portWaitRegionTable', label:'Wait by Port Region', sheet:'Wait by Region'},
    {id:'callCountLaneTable', label:'Port Call Count by Lane', sheet:'Call Count by Lane'},
    {id:'callCountRegionTable', label:'Port Call Count by Region', sheet:'Call Count by Region'},
    {id:'monthlyTrendTable', label:'Monthly Port Wait Trend', sheet:'Port Wait Monthly'},
    {id:'portWaitVvdTable', label:'VVD Call Detail (every call behind the filtered ports)', sheet:'Port Wait VVD', rich:'vvd'},
  ]},
  {group:'BOA', items:[
    {id:'boaTblTrade', label:'BOA by Trade', sheet:'BOA by Trade'},
    {id:'boaTblLane', label:'BOA by Trade → Lane', sheet:'BOA by Lane'},
    {id:'boaTblRegion', label:'BOA by Port Region', sheet:'BOA by Region'},
    {id:'boaTblPort', label:'BOA by Port', sheet:'BOA by Port'},
  ]},
  {group:'Speed', items:[
    {id:'speedTable', label:'Vessel Speed', sheet:'Vessel Speed'},
  ]},
  {group:'Maintenance', items:[
    {id:'maintPortTable', label:'Maintenance by Port (aggregated)', sheet:'Maint by Port'},
    {id:'maintPlogNoTable', label:'Port Log Unmaintained Detail', sheet:'Maint PLog No'},
    {id:'maintVsNoTable', label:'Vessel Schedule Unmaintained Detail', sheet:'Maint VS No'},
    {id:'maintMonthTable', label:'Maintenance Monthly Trend', sheet:'Maint Monthly'},
    {id:'maintVvdTable', label:'VVD Call Detail (every call behind the filtered ports)', sheet:'Maint VVD', rich:'maintvvd'},
  ]},
];

function openExportTablesModal(){
  var box=document.getElementById('exportTableChecks');
  var html='';
  EXPORT_TABLES.forEach(function(g){
    html+='<div style="margin:8px 0 2px;font-weight:700;font-size:11px;color:#1F4E79;">'+g.group+'</div>';
    g.items.forEach(function(it){
      html+='<label style="display:flex;align-items:center;gap:8px;padding:3px 4px;font-size:13px;cursor:pointer;">'+
            '<input type="checkbox" class="exp-chk" data-id="'+it.id+'" checked> '+it.label+
            '<span style="color:#9aa7b6;font-size:10px;">('+it.sheet+')</span></label>';
    });
  });
  box.innerHTML=html;
  document.getElementById('exportTablesModal').classList.add('open');
}
function closeExportTablesModal(){ document.getElementById('exportTablesModal').classList.remove('open'); }
function exportSelToggleAll(on){
  document.querySelectorAll('#exportTablesModal .exp-chk').forEach(function(c){ c.checked=on; });
}

// Read a rendered table's DOM into a styled sheet (title row + header + body
// rows). Numbers are parsed to numeric so Excel can sort/filter them.
function _tabSheetFromDom(tableId, title, sheetName, wb, skipFirst){
  var tbl=document.getElementById(tableId);
  if(!tbl) return false;
  var thead=tbl.querySelector('thead'), tbody=tbl.querySelector('tbody');
  var headTr=thead?thead.querySelector('tr'):null;
  if(!headTr) return false;
  var ths=headTr.querySelectorAll('th');
  var sf=skipFirst?1:0;
  var headers=[];
  for(var c=sf;c<ths.length;c++){
    var t=(ths[c].textContent||'').replace(/[▲▼↑↓→]/g,'').replace(/\s+/g,' ').trim();
    headers.push(t);
  }
  if(!headers.length) return false;
  var numCols=headers.length;

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  function A(h,v,wrap){var o={horizontal:h,vertical:v};if(wrap)o.wrapText=true;return o;}
  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:A('center','center'),border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:A('center','center',true),border:B};

  var sheetData=[];
  var tr=[]; for(var c=0;c<numCols;c++) tr[c]={v:(c===0?title:''),s:tS};
  sheetData.push(tr);
  sheetData.push(headers.map(function(h){return{v:h,s:hS};}));

  // Only iterate DIRECT child rows (excludes nested tables inside expandable
  // detail sub-rows). Skip the Port Wait "detail-wrap" rows entirely — the user
  // wants the Port Wait export to contain the summary rows only, not the per-call detail.
  var rows=tbody?tbody.children:[];
  for(var i=0;i<rows.length;i++){
    if(rows[i].classList && rows[i].classList.contains('detail-wrap')) continue;
    var tds=rows[i].querySelectorAll('td');
    if(tds.length<=sf) continue;
    var fc=(i%2===0)?'EBF3FB':'FFFFFF';
    var nS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')};
    var cS={font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center')};
    var row=[];
    for(var c=sf;c<tds.length;c++){
      var raw=(tds[c].textContent||'').trim();
      var clean=raw.replace(/,/g,'');
      var isNum=clean!=='' && /^-?\d+(\.\d+)?$/.test(clean);
      row.push({v:isNum?Number(clean):raw, s:isNum?cS:nS});
    }
    sheetData.push(row);
  }

  // Port Wait Time Analysis: append one weighted TOTAL row to the export.
  // All other tables keep their existing export shape.
  var dataEndRow=sheetData.length;
  if(tableId==='portWaitTable' && sheetData.length>2){
    var tCalls=0,tWait=0,tMax=0,tOver=0,tBoa=0;
    var pwByPort={};
    if(typeof portWaitData!=='undefined' && portWaitData){
      portWaitData.forEach(function(pr){ pwByPort[pr.port]=pr; });
    }
    function cellNum(v){
      if(typeof v==='number' && isFinite(v)) return v;
      var m=String(v==null?'':v).match(/^\s*(\d+(?:\.\d+)?)/);
      return m?Number(m[1]):0;
    }
    for(var ri=2;ri<sheetData.length;ri++){
      var row=sheetData[ri];
      var calls=cellNum(row[3] && row[3].v);
      tCalls+=calls;
      tWait+=cellNum(row[4] && row[4].v);
      tMax=Math.max(tMax,cellNum(row[6] && row[6].v));
      tOver+=cellNum(row[7] && row[7].v);
      var rec=pwByPort[row[1] && row[1].v];
      if(rec) tBoa+=rec.berthedCalls || 0;
      else {
        var rm=String((row[8] && row[8].v)||'').match(/(\d+(?:\.\d+)?)/);
        tBoa+=(rm?Number(rm[1])/100:0)*calls;
      }
    }
    var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:9},fill:F('2E75B6'),border:B,alignment:A('center','center')};
    var tL={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:9},fill:F('2E75B6'),border:B,alignment:A('left','center')};
    var tRow=[];
    for(var c=0;c<numCols;c++) tRow.push({v:'',s:tS});
    tRow[1]={v:'TOTAL',s:tL};
    tRow[3]={v:tCalls,s:tS};
    tRow[4]={v:Math.round(tWait*10)/10,s:tS};
    tRow[5]={v:tCalls>0?Math.round(tWait/tCalls*10)/10:0,s:tS};
    tRow[6]={v:Math.round(tMax*10)/10,s:tS};
    tRow[7]={v:tOver,s:tS};
    tRow[8]={v:(tCalls>0?Math.round(tBoa/tCalls*100):0)+'%',s:tS};
    sheetData.push(tRow);
  }
  var totalRows=sheetData.length;
  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  ws['!cols']=headers.map(function(h){return{wch:Math.max(h.length+4,10)};});
  ws['!rows']=[{hpt:26},{hpt:28}]; for(var j=2;j<totalRows;j++) ws['!rows'].push({hpt:16});
  if(dataEndRow>2) ws['!autofilter']={ref:'A2:'+XLSX.utils.encode_col(numCols-1)+dataEndRow};
  XLSX.utils.book_append_sheet(wb,ws,sheetName);
  return true;
}

// ── Port Wait VVD detail sheet ────────────────────────────────────────
// The Port Wait main table only exports its aggregated rows (one row per
// port). This sheet flattens EVERY individual call behind those ports:
// one row per VVD call, so the user can drill into which vessel/voyage
// drove a port's wait / berth rate.
//   - Respects the current Port Wait filters (date range, port filter,
//     port search) because it re-runs buildPortWaitData().
//   - Calls dropped by the remark filter are kept but flagged in the
//     "Included" column, so nothing silently disappears from the export.
//   - VVD = vessel CODE + voyage with no separator (CUL HAIPHONG 2630W ->
//     CUHP2630W). A few vessels have a bad Code in Master Data (full name or
//     blank) — those are highlighted amber instead of being silently invented.
function isStdVesselCode(code){
  return /^[A-Z0-9]{2,8}$/.test((code||'').trim());
}
function exportPortWaitVvdExcel(wb){
  try{ buildPortWaitData(); }catch(e){ /* fall back to whatever is cached */ }
  var data = portWaitData || [];
  if(!data.length) return false;

  // Count how many in-denominator calls were forced to berth-on-arrival by the
  // per-category remark handling (their wait is zeroed for the rate).
  var nBoa=0;
  data.forEach(function(r){
    (r.calls||[]).forEach(function(cl){ if(cl.boaExempt) nBoa++; });
  });
  // The raw-wait column only earns its place when something was actually
  // exempted — otherwise it would just duplicate the wait column.
  var showRaw = nBoa>0;
  var headers=['Port','Region','Vessel','Voy','VVD','ETA','ETB','ETD',
               'Wait (hrs)'];
  if(showRaw) headers.push('Wait (raw hrs)');
  headers.push('Status','Included','Remark Category','Remark');
  var numCols=headers.length;
  var nIn=0, nEx=0, nGap=0;
  data.forEach(function(r){
    nIn+=(r.calls||[]).length; nEx+=(r.excludedCalls||[]).length;
    (r.calls||[]).concat(r.excludedCalls||[]).forEach(function(cl){
      if(!isStdVesselCode(cl.code)) nGap++;
    });
  });
  var titleText='CUL DAILY MOVEMENT — Port Wait VVD Call Detail  —  '+data.length+' ports · '+
                nIn+' calls'+(nEx?(' · '+nEx+' excluded by remark filter'):'')+
                (nBoa?(' · '+nBoa+' counted as BOA (wait zeroed)'):'')+
                (nGap?(' · '+nGap+' VVD code gaps (amber)'):'')+
                '  —  As of '+TODAY_DATA.date;

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  function A(h,v,wrap){var o={horizontal:h,vertical:v};if(wrap)o.wrapText=true;return o;}
  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:A('center','center'),border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:A('center','center',true),border:B};

  // Pre-build ONE style set per band (even/odd) and reuse it for every row —
  // per-row allocation would otherwise create tens of thousands of style
  // objects and slow the xlsx serialiser right down.
  function rowStyles(fc){
    return {
      txt   :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')},
      ctr   :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center')},
      wait  :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center'),numFmt:'0.0'},
      stOk  :{font:{name:'Arial',sz:9,bold:true,color:{rgb:'1E7145'}},fill:F(fc),border:B,alignment:A('center','center')},
      stOver:{font:{name:'Arial',sz:9,bold:true,color:{rgb:'C00000'}},fill:F(fc),border:B,alignment:A('center','center')},
      incYes:{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')},
      incNo :{font:{name:'Arial',sz:9},fill:F('FFF2E8'),border:B,alignment:A('left','center')},
      // Green = kept in the denominator but exempted to berth-on-arrival
      incBoa:{font:{name:'Arial',sz:9,bold:true,color:{rgb:'1E7145'}},fill:F('E8F5EC'),border:B,alignment:A('left','center')},
      vvdOk :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')},
      // Amber = vessel Code missing/non-standard in Master Data, so the VVD fell
      // back to the full name. Never silently invent an abbreviation.
      vvdGap:{font:{name:'Arial',sz:9,bold:true,color:{rgb:'9C5700'}},fill:F('FFF2CC'),border:B,alignment:A('left','center')}
    };
  }
  var SE=rowStyles('EBF3FB'), SO=rowStyles('FFFFFF');

  var sheetData=[];
  var tr=[]; for(var c=0;c<numCols;c++) tr[c]={v:(c===0?titleText:''),s:tS};
  sheetData.push(tr);
  sheetData.push(headers.map(function(h){return{v:h,s:hS};}));

  var rows=[];
  data.forEach(function(rec){
    var port=rec.port||'';
    var region=rec.region||'Unknown';
    var th=effectiveBerthThreshold(port);  // BOA window follows the Over-range selector
    (rec.calls||[]).forEach(function(cl){
      var w=parseFloat(cl.wait)||0;
      rows.push({port:port, region:region, vessel:cl.vessel||'', code:cl.code||'', voy:cl.voy||'',
                 eta:cl.eta||'', etb:cl.etb||'', etd:cl.etd||'',
                 wait:w, waitRaw:(cl.waitRaw!=null?parseFloat(cl.waitRaw):w)||0,
                 boa:!!cl.boaExempt,
                 status:(w<=th?'Berth':'Over'),
                 included:cl.boaExempt?'Yes (BOA exempt)':'Yes',
                 cat:cl.cat||'', remark:(cl.remarkDisp||cl.remark||''),
                 sortKey:cl.dateKey||''});
    });
    (rec.excludedCalls||[]).forEach(function(cl){
      var w=parseFloat(cl.wait)||0;
      rows.push({port:port, region:region, vessel:cl.vessel||'', code:cl.code||'', voy:cl.voy||'',
                 eta:cl.eta||'', etb:cl.etb||'', etd:cl.etd||'',
                 wait:w, waitRaw:w, boa:false,
                 status:(w<=th?'Berth':'Over'),
                 included:'No (excluded by remark filter)', cat:cl.cat||'', remark:(cl.remarkDisp||cl.remark||''),
                 sortKey:''});
    });
  });
  if(!rows.length) return false;

  // Deterministic order: port asc → included calls first (BOA-exempt right
  // after them) → then the remark-filtered-out calls.
  function incRank(v){ return v==='Yes'?0 : (v==='Yes (BOA exempt)'?1 : 2); }
  rows.sort(function(a,b){
    if(a.port!==b.port) return a.port.localeCompare(b.port);
    var ra=incRank(a.included), rb=incRank(b.included);
    if(ra!==rb) return ra-rb;
    if(a.sortKey!==b.sortKey) return (a.sortKey||'~').localeCompare(b.sortKey||'~');
    return a.vessel.localeCompare(b.vessel);
  });

  rows.forEach(function(r,i){
    var S=(i%2===0)?SE:SO;
    var catLabel='';
    (REMARK_CATEGORIES||[]).forEach(function(c){ if(c.key===r.cat && !catLabel) catLabel=c.label; });
    var row=[
      {v:r.port,   s:S.ctr},
      {v:r.region, s:S.ctr},
      {v:r.vessel, s:S.txt},
      {v:r.voy,    s:S.ctr},
      // VVD = vessel CODE + voyage, no separator: CUL HAIPHONG 2630W -> CUHP2630W.
      // Falls back to the full vessel name when code is empty (rare, e.g. MEDKON DON).
      {v:(r.code||r.vessel||'')+(r.voy||''), s:(isStdVesselCode(r.code)?S.vvdOk:S.vvdGap)},
      {v:r.eta,    s:S.ctr},
      {v:r.etb,    s:S.ctr},
      {v:r.etd,    s:S.ctr},
      {v:Number(r.wait.toFixed(1)), s:S.wait}
    ];
    if(showRaw) row.push({v:Number(r.waitRaw.toFixed(1)), s:S.wait});
    row.push({v:r.status, s:(r.status==='Over'?S.stOver:S.stOk)});
    row.push({v:r.included, s:(r.boa?S.incBoa:(r.included==='Yes'?S.incYes:S.incNo))});
    row.push({v:(catLabel||r.cat||''), s:S.ctr});
    row.push({v:(r.remark||''), s:S.txt});
    sheetData.push(row);
  });

  var totalRows=sheetData.length;
  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  var cols=[{wch:14},{wch:14},{wch:26},{wch:10},{wch:14},{wch:17},{wch:17},{wch:17},{wch:11}];
  if(showRaw) cols.push({wch:13});          // Wait (raw hrs)
  ws['!cols']=cols.concat([{wch:9},{wch:28},{wch:16},{wch:44}]);
  ws['!rows']=[{hpt:26},{hpt:28}]; for(var j=2;j<totalRows;j++) ws['!rows'].push({hpt:16});
  ws['!autofilter']={ref:'A2:'+XLSX.utils.encode_col(numCols-1)+totalRows};
  ws['!freeze']={xSplit:0,ySplit:2};
  XLSX.utils.book_append_sheet(wb,ws,'Port Wait VVD');
  return true;
}

// ── Maintenance VVD detail sheet ────────────────────────────────────
// Mirrors the Port Wait VVD sheet: one row per maintenance call behind the
// CURRENT Maintenance filters, so the aggregated "Maint by Port" rows can be
// drilled into. Needed because _tabSheetFromDom() skips `detail-wrap` rows —
// i.e. the on-page "All calls (N)" sub-tables were never exported before.
//
// NOTE (differs from Port Wait!): MAINT_RECORDS.vessel is ALREADY the 4-char
// vessel code (100% of 24.9k rows), and voyage + dir are SEPARATE columns, so
//   VVD = vessel + voyage + dir      e.g. BFCP + 2526 + E -> BFCP2526E
// No code lookup table and no amber gap flag is needed here.
function exportMaintVvdExcel(wb){
  var recs = [];
  try{ recs = maintFiltered() || []; }catch(e){ recs = MAINT_RECORDS || []; }
  if(!recs.length) return false;

  // Agent contact info is SPLIT into 3 columns (name+role / email / tel) —
  // previously it was one blob cell, which made it impossible to copy an
  // address list or filter by it.
  var headers=['Port','Region','Service','Vessel','Voyage','Dir','VVD','Operator','ETD',
               'Port Log','Vessel Sched','Agent / OP','Agent Email','Agent Tel / Mobile'];
  var numCols=headers.length;

  var nPlog=0, nVs=0, ports={};
  recs.forEach(function(r){
    if(r.plog==='Y') nPlog++;
    if(r.vsched===1) nVs++;
    if(r.port) ports[r.port]=true;
  });
  var titleText='CUL DAILY MOVEMENT — Maintenance VVD Call Detail  —  '+Object.keys(ports).length+
                ' ports · '+recs.length+' calls · Port Log '+maintPct(nPlog,recs.length).toFixed(1)+'% maintained'+
                (VSCHED_AVAILABLE ? (' · Vessel Sched '+maintPct(nVs,recs.length).toFixed(1)+'% maintained') : '')+
                '  —  As of '+TODAY_DATA.date;

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  function A(h,v,wrap){var o={horizontal:h,vertical:v};if(wrap)o.wrapText=true;return o;}
  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:A('center','center'),border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:A('center','center',true),border:B};

  // Pre-build ONE style set per band (even/odd) and reuse it for every row.
  // Allocating ~8 objects per row would create 200k+ style objects at the
  // 24.9k-row "operator = ALL" case and make the xlsx serialiser crawl.
  function rowStyles(fc){
    return {
      txt  :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','center')},
      ctr  :{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('center','center')},
      // Unmaintained is the actionable state — red bold on a pale red band.
      plogY:{font:{name:'Arial',sz:9,color:{rgb:'1E7145'}},fill:F(fc),border:B,alignment:A('center','center')},
      plogN:{font:{name:'Arial',sz:9,bold:true,color:{rgb:'C00000'}},fill:F('FDF2F2'),border:B,alignment:A('center','center')},
      vsOk :{font:{name:'Arial',sz:9,color:{rgb:'1E7145'}},fill:F(fc),border:B,alignment:A('center','center')},
      vsNo :{font:{name:'Arial',sz:9,bold:true,color:{rgb:'C00000'}},fill:F('FDF2F2'),border:B,alignment:A('center','center')},
      vsNA :{font:{name:'Arial',sz:9,color:{rgb:'8A9BB0'}},fill:F(fc),border:B,alignment:A('center','center')},
      agent:{font:{name:'Arial',sz:9},fill:F(fc),border:B,alignment:A('left','top',true)},
      // Email gets its own column (Leah 2026-08-31) so it can be copied straight
      // into an Outlook "To:" field — blue text to match the on-page mailto link.
      mail :{font:{name:'Arial',sz:9,color:{rgb:'1F4E79'}},fill:F(fc),border:B,alignment:A('left','top',true)}
    };
  }
  var SE=rowStyles('EBF3FB'), SO=rowStyles('FFFFFF');

  var sheetData=[];
  var tr=[]; for(var c=0;c<numCols;c++) tr[c]={v:(c===0?titleText:''),s:tS};
  sheetData.push(tr);
  sheetData.push(headers.map(function(h){return{v:h,s:hS};}));

  // Deterministic order: port asc → ETD asc → vessel → voyage
  var rows=recs.slice().sort(function(a,b){
    return String(a.port||'').localeCompare(String(b.port||''))
        || String(a.etd||'').localeCompare(String(b.etd||''))
        || String(a.vessel||'').localeCompare(String(b.vessel||''))
        || String(a.voyage||'').localeCompare(String(b.voyage||''));
  });

  rows.forEach(function(r,i){
    var S=(i%2===0)?SE:SO;
    var vsOk=(r.vsched===1);
    var ap=maintAgentParts(r.port);
    sheetData.push([
      {v:r.port||'',                        s:S.ctr},
      {v:BOA_PORT_REGION[r.port]||'Unknown',s:S.ctr},
      {v:r.service||'',                     s:S.ctr},
      {v:r.vessel||'',                      s:S.ctr},
      {v:r.voyage||'',                      s:S.ctr},
      {v:r.dir||'',                         s:S.ctr},
      {v:(r.vessel||'')+(r.voyage||'')+(r.dir||''), s:S.txt},
      {v:r.operator||'',                    s:S.ctr},
      {v:r.etd||'',                         s:S.ctr},
      {v:(r.plog==='Y'?'Y':'N'),            s:(r.plog==='Y'?S.plogY:S.plogN)},
      {v:(!VSCHED_AVAILABLE?'—':(vsOk?'Maintain timely':'Not maintained')),
       s:(!VSCHED_AVAILABLE?S.vsNA:(vsOk?S.vsOk:S.vsNo))},
      {v:ap.agent,                          s:S.agent},
      {v:ap.email,                          s:S.mail},
      {v:ap.tel,                            s:S.agent}
    ]);
  });

  var totalRows=sheetData.length;
  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  ws['!cols']=[{wch:10},{wch:15},{wch:10},{wch:10},{wch:9},{wch:6},{wch:13},{wch:10},{wch:13},
               {wch:9},{wch:16},{wch:34},{wch:30},{wch:26}];
  ws['!rows']=[{hpt:26},{hpt:28}]; for(var j=2;j<totalRows;j++) ws['!rows'].push({hpt:16});
  ws['!autofilter']={ref:'A2:'+XLSX.utils.encode_col(numCols-1)+totalRows};
  ws['!freeze']={xSplit:0,ySplit:2};
  XLSX.utils.book_append_sheet(wb,ws,'Maint VVD');
  return true;
}

// Flat text for the Maintenance VVD export — three SEPARATE cell values so the
// Excel sheet gets one column each (was one blob cell before 2026-08-31).
// Line n of `agent`, `email` and `tel` all describe the same contact.
function maintAgentParts(port){
  var empty={agent:'',email:'',tel:''};
  var list=(typeof AGENT_BY_PORT!=='undefined' && AGENT_BY_PORT[port]) || [];
  if(!list.length) return empty;
  // Line 1 = the same primary contact shown on screen (both tables + Excel agree).
  var main=primaryAgent(port);
  list=[main].concat(list.filter(function(c){ return c!==main; }));
  var a=[],e=[],t=[];
  list.forEach(function(c){
    // [Owner Rep] / [General Agent] / [Cargo Agent] tag keeps the owner's own
    // representative distinguishable from the local agent's operations staff.
    a.push((c.name||'') + (c.desig ? '  ('+c.desig+')' : '') + (c.src ? '  ['+c.src+']' : ''));
    e.push(c.email||'');
    var tt=[]; if(c.tel) tt.push('T: '+c.tel); if(c.mobile) tt.push('M: '+c.mobile);
    t.push(tt.join(' / '));
  });
  return {agent:a.join('\n'), email:e.join('\n'), tel:t.join('\n')};
}

function exportSelectedTables(){
  _loadXlsx(function(){
    var sel={};
    document.querySelectorAll('#exportTablesModal .exp-chk').forEach(function(c){ if(c.checked) sel[c.getAttribute('data-id')]=true; });
    var flat=[];
    EXPORT_TABLES.forEach(function(g){ g.items.forEach(function(it){ flat.push(it); }); });
    var wb=XLSX.utils.book_new();
    var todayStr=TODAY_DATA.date;
    var count=0;
    flat.forEach(function(it){
      if(!sel[it.id]) return;            // unselected → skip
      if(it.rich==='summary'){ exportSummaryExcel(wb); count++; }
      else if(it.rich==='full'){ exportFullScheduleExcel(wb); count++; }
      else if(it.rich==='vvd'){ if(exportPortWaitVvdExcel(wb)) count++; }
      else if(it.rich==='maintvvd'){ if(exportMaintVvdExcel(wb)) count++; }
      else { if(_tabSheetFromDom(it.id, 'CUL DAILY MOVEMENT — '+it.label+'  —  As of '+todayStr, it.sheet, wb, it.skipFirst)) count++; }
    });
    if(count===0){ alert('Please tick at least one table to export.'); return; }
    XLSX.writeFile(wb,'CUL Daily Movement '+todayStr+'.xlsx');
    closeExportTablesModal();
  });
}


/* ═══════════════════════════════════════════════════════════════════
   LANE ORDER MODAL (reorder Full Schedule lanes)
   ═══════════════════════════════════════════════════════════════════ */

// Build the full ordered lane list shown in the modal: only routes present in
// the current data, in the effective (override or ROUTE_ORDER) order, with any
// new data routes not yet in that order appended at the end (sorted by ROUTE_ORDER).
function _buildLaneList(){
  var dataRoutes = [...new Set((fullData||[]).map(function(r){ return r.route; }))].filter(Boolean);
  var present = {}; dataRoutes.forEach(function(r){ present[r]=true; });
  var order = getLaneOrder().filter(function(r){ return present[r]; });   // effective order, data routes only
  var inOrder = {}; order.forEach(function(r){ inOrder[r]=true; });
  var extra = dataRoutes.filter(function(r){ return !inOrder[r]; });
  extra.sort(function(a,b){
    var ia = ROUTE_ORDER.indexOf(a), ib = ROUTE_ORDER.indexOf(b);
    return ((ia<0?9999:ia) - (ib<0?9999:ib));
  });
  return order.concat(extra);
}

function openLaneOrderModal(){
  renderLaneOrderList();
  document.getElementById('laneOrderModal').classList.add('open');
}

function closeLaneOrderModal(){
  document.getElementById('laneOrderModal').classList.remove('open');
}

function renderLaneOrderList(){
  var list = _buildLaneList();
  var box = document.getElementById('laneOrderList');
  box.innerHTML = list.map(function(rt, idx){
    var upDisabled = idx===0 ? 'disabled' : '';
    var downDisabled = idx===list.length-1 ? 'disabled' : '';
    return '<div class="lane-row">'
      + '<span class="lane-idx">'+(idx+1)+'</span>'
      + '<span class="lane-code">'+escapeHtml(rt)+'</span>'
      + '<button class="lane-move" '+upDisabled+' onclick="moveLane('+idx+',-1)">&#9650;</button>'
      + '<button class="lane-move" '+downDisabled+' onclick="moveLane('+idx+',1)">&#9660;</button>'
      + '</div>';
  }).join('');
}

function moveLane(idx, dir){
  var list = _buildLaneList();
  var ni = idx + dir;
  if(ni < 0 || ni >= list.length) return;
  var tmp = list[idx]; list[idx] = list[ni]; list[ni] = tmp;
  LANE_ORDER_OVERRIDE = list;
  saveLaneOrder();
  refreshFullGrouping();          // lane 序变了 → 重算每艘船的主 lane + 交替底色
  renderLaneOrderList();          // re-render modal with new order
  renderFullSchedule();           // live-update the table below
}

function resetLaneOrder(){
  LANE_ORDER_OVERRIDE = null;
  saveLaneOrder();
  refreshFullGrouping();
  renderLaneOrderList();
  renderFullSchedule();
}


/* ═══════════════════════════════════════════════════════════════════
   PORT & SPEED ANALYTICS
   ═══════════════════════════════════════════════════════════════════ */

function escapeHtml(s){
  if(!s) return '';
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// Remark classification: 17 类。按顺序匹配，先命中先归 —— 越具体的类排越前。
// R1–R10 不再单独成类，而是在 classifyRemark() 开头先按 R_CODE_MAP 映射到语义类别。
// ── R1–R10 → 语义类别映射（按 reason 本质归类，用户 2026-09-01 确认）──────────
//   R1  = Force majeure: port congestion                     → congestion
//   R2  = Force majeure: port closed                         → portclosure
//   R3  = Change terminal to TCHP (CAT LAI severe congestion)→ congestion
//   R4  = Omission (CAT LAI congestion seriously)            → congestion
//   R5  = Force majeure: sea conditions & weather            → weather
//   R6  = Force majeure: terminal equipment malfunction      → equipment
//   R7  = Force majeure: terminal operation efficiency low   → berthops
//   R8  = Change terminal to NBCT P2 (P3 severe congestion)  → congestion
//   R9  = COR to call SHA then NGB, P/O RBC1                 → phase
//   R10 = NGB shift to NBCT P2 (port congestion)             → congestion
// 组合码（R1/R5、R4; R10）取第一个 R 码的映射 —— 主因通常写在前面。
var R_CODE_MAP = {
  R1:'congestion', R2:'portclosure', R3:'congestion', R4:'congestion',
  R5:'weather',    R6:'equipment',   R7:'berthops',   R8:'congestion',
  R9:'phase',      R10:'congestion'
};

/* 纯加油挂靠（Bunker Only）唯一判定 —— Leah 2026-11-09。
   只有备注/voy 明确表达「这条挂靠只为了加油」才算；其余写 BUNKER、
   BUNKER CALL、Bunkering、加油量或牌号的，一律按正常靠泊处理。
   覆盖：only for bunker / bunker only / bunker call only / only bunker call /
        ONLYBUNKER / BUNKERONLY / only for switch docs and bunkering。 */
function isBunkerOnly(s){
  var t=String(s||'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
  if(!t) return false;
  if(/^onlybunker|^bunkeronly/.test(t)) return true;
  if(/\bonly (?:for )?(?:\S+ ){0,3}bunker/.test(t)) return true;   // only ... bunker
  if(/\bbunker\w*(?: \w+)? only\b/.test(t)) return true;           // bunker ... only
  return false;
}
/* 两页共用的唯一入口：这一条挂靠是不是「纯加油挂靠」。
   Port Wait（buildPortWaitData / getFilteredCalls / buildBoaCalls / 港口下拉）
   与 Vessel Calls（vcBuild）都走这里，同一条记录两页不会各算各的。
   只看 remark / voy 有没有明确写 bunker only；port 名带 (Bunkering)、
   只写 BUNKER CALL / Bunkering / 油量的，一律是正常靠泊。 */
function isBunkerOnlyCall(sr){
  if(!sr) return false;
  return isBunkerOnly(sr.remark) || isBunkerOnly(sr.voy);
}
/* 加油「信息」识别（不含裸 supply / fuel，避免误抓 "crane power supply"
   和 "fuel supply unit heater" 这类设备故障）。命中但没写 bunker only
   的记录由 classifyCall() 直接归 noremark，按正常靠泊计入。 */
var BUNKER_INFO_RE = /bunker|加油|lsfo|mgo|ulsfo|vlsfo|hsfo|\b\d+(?:\.\d+)?\s*(?:mt|tons?)\b|\b\d{3,4}\s*cst\b|l\.o\s*supply|fresh water|淡水|\bfo\s+supply\b/i;

var REMARK_CATEGORIES = [
  // 1. 潮汐/水深（不含裸 tide —— "Strong tide make previous vessel working delay" 属塞港）
  {key:'tide',        label:'Tide / Draft',
   keywords:['潮水','tide limit','潮位','吃水','draft limit','low water','水深']},
  // 2. 节假日（纯节日；封港走 portclosure，不含 port close 关键词以免误抓天气封港）
  {key:'holiday',     label:'Holiday',
   keywords:['eid','ramadan','斋月','cny','chinese new year','春节','holiday','festival','国庆','放假']},
  // 3. 船舶自身故障（主机/舵机/备件）
  {key:'vslfault',    label:'Vessel Breakdown',
   keywords:['engine failure','malfunction','主机','main engine','me failure','备件','磨合','propulsion','steering','舵机','发电机','vessel repair','修船','dry dock','进厂']},
  // 4. 封港 / 港口关闭（R2）。keywords 留空 —— 只由 R2 映射进入，避免误抓 "Port Closed due to fog"（实为天气）
  {key:'portclosure', label:'Port Closure (Force Majeure)', keywords:[]},
  // 5. 天气/海况/不可抗力（R5）
  {key:'weather',     label:'Weather / Sea Conditions',
   keywords:['typhoon','台风','避台','大风浪','weather','storm','swell','fog','雾','monsoon','rain','暴雨','避风','shelter','cold air','wind','wave','浪']},
  // 6. 货物/中转衔接
  {key:'cargo',       label:'Cargo / Connection',
   keywords:['wait cargo','waiting for','等货','的货','备货','接箱','connection','connect','balance','t/s cargo','中转','空箱','接应','等接','同步作业']},
  // 7. 塞港/等泊（R1、R3、R4、R8、R10 均映射至此）
  {key:'congestion',  label:'Port Congestion',
   keywords:['congestion','congested','congesiton','塞港','拥堵','拥挤','压港','集中到港','前船','previous vessel','preceding','场地爆满','bunch','等泊','waiting','convoy','canal']},
  // 7. 纯加油挂靠。由 classifyRemark() 开头的 isBunkerOnly() 特判进入，
  //    这里不再放关键词，避免把只写了加油量的正常靠泊抓进来。
  {key:'bunker',      label:'Bunker Only (no cargo)',
   patterns:[], keywords:[]},
  // 7b. 换单（Document Switch）。"only for bunker + doc switch" 由 isBunkerOnly()
  //     优先归 Bunker Only，避免「Bunker 剔除」的 BOA 口径被打乱。
  {key:'docswitch',   label:'Document Switch',
   keywords:['switch doc','doc switch','document switch','switch docs','switch document','docment','switich','switchdocument','docswitch','换单']},
  // 8. 加班靠/虚拟挂靠
  {key:'adhoc',       label:'Ad Hoc / Extra Call',
   keywords:['ad hoc','adhoc','ad-hoc','add-hoc','extra call','add call','addcall','private call','privatecall','dummy','虚拟挂靠','不显示']},
  // 9. 码头设备故障（吊机/导轨/舱盖/停电）（R6 映射至此）
  {key:'equipment',   label:'Terminal Equipment Failure',
   keywords:['crane','吊机','导轨','guide rail','hatch cover','舱盖','power outage','power failure','停电','高压电','绑扎','gantry','岸桥']},
  // 10. 泊位/码头作业安排 / 作业效率低（R7 映射至此）
  {key:'berthops',    label:'Berth / Terminal Ops',
   keywords:['only discharge','only load','discharging only','单杆','一支杆','效率','协调靠泊','w17','not able to discharge']},
  // 11. 航线调整（P/I、P/O、OMIT、SLIDE、改靠、COR）（R9 映射至此）
  {key:'phase',       label:'Phase In/Out / Service Change',
   patterns:[/\bp\s*\/\s*[io]\b/i, /\bp\s*\/\s*s\b/i, /\bcor\b/i],
   keywords:['phase in','phase out','omit','slide','改靠','shift','suspension','reinstate','rotation','cycle','swap','换港序','换码头','reinstated']},
  // 12. 租船交还船
  {key:'chartering',  label:'Chartering (On/Off-hire)',
   keywords:['on hire','on-hire','off hire','off-hire','onhire','offhire','delivery','redelivery','rel-del','charter','交船','还船','租船']},
  // 13. 检查/海关/MSA/吨税
  {key:'inspection',  label:'Inspection / Customs / MSA',
   keywords:['inspection','检查','检疫','quarantine','customs','海关','pcs','吨税','船旗','船籍','registration','老鼠证','derat','msa','regulatory','审批']},
  // 14. 降速等泊
  {key:'slowsteam',   label:'Slow Steaming',
   keywords:['speed down','slow down','降速','eco speed','slowing','slow','慢速','reduce speed','减车']},
  // 15. 无备注（干净靠泊）。不靠关键词匹配 —— 由 classifyRemark() 在开头特判。
  //     单独成档是因为它占了绝大多数记录（实测 1483 条里 1065 条无备注，占 72%），
  //     混进 Other 会让「取消勾选 Other」连带排掉所有正常靠泊。
  {key:'noremark',    label:'No Remark (clean call)', keywords:[]},
  {key:'other',       label:'Other (unclassified)',   keywords:[]}  // fallback：有备注但归类不出
];

// 各分类配色（Wait Time by Remark Category 图表用）。新增分类只需在此补色，缺失回退灰色。
var REMARK_COLORS = {
  congestion:'#c0392b', weather:'#2980b9',   bunker:'#d35400',    phase:'#9b59b6',
  adhoc:'#f39c12',      cargo:'#27ae60',     berthops:'#16a085',  equipment:'#e67e22',
  docswitch:'#6c5ce7',
  vslfault:'#8e44ad',   inspection:'#7f8c8d', chartering:'#34495e', slowsteam:'#1abc9c',
  holiday:'#e74c3c',    tide:'#3498db',      portclosure:'#5dade2', other:'#bdc3c7',
  noremark:'#aab7c4'
};
function remarkColor(key){ return REMARK_COLORS[key] || '#95a5a6'; }

// 纯 R 码形式：整句只由 R# 与分隔符组成（"R1"、"R1/R5"、"R4; R10"、"R9/R1/R2"）
var PURE_RCODE_RE = /^\s*R(\d{1,2})(?:\s*[;,\/&+]\s*R\d{1,2})*\s*$/i;

/* 10 句标准 remark → 网页细分类别（Leah 2026-11-10 定稿）。
   只比对第一个逗号前的文字、整句精确匹配；未命中仍走原有关键词 / R 码逻辑，
   所以历史 remark 的归类与所有统计数字完全不变。
   cls = 规范三类（boa / excluded，供异常清单与导出用）；cat = 网页分类 key。
   留空 = COUNTED 由 classifyRemark() 开头的空值特判处理，不在此表。 */
var STANDARD_PHRASES = {
  'previous vessel etd delay':      {cls:'boa',      cat:'congestion'},
  'tide / draft':                   {cls:'boa',      cat:'tide'},
  'port closure / holiday':         {cls:'boa',      cat:'portclosure'},
  'port closure / weather':         {cls:'boa',      cat:'weather'},
  'terminal equipment / operation': {cls:'boa',      cat:'equipment'},
  'commercial / cargo / pfs':       {cls:'boa',      cat:'cargo'},
  'inspection / customs':           {cls:'boa',      cat:'inspection'},
  'vessel breakdown / repair':      {cls:'boa',      cat:'vslfault'},
  'bunker supply only':             {cls:'excluded', cat:'bunker'},
  'doc switch only':                {cls:'excluded', cat:'docswitch'}
};
function standardPhraseOf(remark){
  var r=String(remark||'').trim();
  if(!r) return null;
  return STANDARD_PHRASES[r.split(',')[0].trim().toLowerCase()] || null;
}

function classifyRemark(remark){
  // 无备注（含纯空白）→ 独立成档 'noremark'，不再混进 'other'。
  // 'other' 现在只代表「有备注但归类不出」，实测只有 12 条。
  if(!String(remark||'').trim()) return 'noremark';
  var r=String(remark);
  // ① 标准短语优先：只比对第一个逗号前的文字，整句精确匹配
  var sp=standardPhraseOf(r);
  if(sp) return sp.cat;
  // ② R 码优先：按 R_CODE_MAP 映射到语义类别（组合码取第一个 = 主因）
  var rm=r.match(PURE_RCODE_RE);
  if(rm){
    var mapped=R_CODE_MAP['R'+parseInt(rm[1],10)];
    if(mapped) return mapped;
    return 'other';           // 未知 R 码（如 R11）
  }
  // ③ 纯加油挂靠优先：明确写了 bunker only 就直接归 bunker
  if(isBunkerOnly(r)) return 'bunker';
  // ④ 否则按语义类顺序匹配，先命中先归
  var rl=r.toLowerCase();
  // 末尾两项不参与关键词匹配：'noremark' 由开头特判，'other' 是全部落空时的兜底。
  // 原先写成 length-1 只跳过最后一项，新增分类时会静默错位。
  for(var i=0;i<REMARK_CATEGORIES.length;i++){
    var cat=REMARK_CATEGORIES[i];
    if(cat.key==='noremark' || cat.key==='other') continue;
    // 先试正则（整句形态），再试关键词子串
    if(cat.patterns){
      for(var p=0;p<cat.patterns.length;p++){
        if(cat.patterns[p].test(r)) return cat.key;
      }
    }
    var kw=cat.keywords;
    for(var j=0;j<kw.length;j++){
      if(rl.indexOf(kw[j])>=0) return cat.key;
    }
  }
  return 'other';
}

/* Remark 类别的唯一入口。voy 列有时不写航次号、直接写业务语义
   （ONLYBUNKER / BUNKERONLY / BUNKER / PRIVATECALL / ADDCALL / ADHOC /
   PRIVATECALL-SWITCHDOCUMENT / OMIT），这类记录 remark 往往是空的，只看
   remark 会把它们当成干净靠泊（noremark），筛选也就永远抓不到。
   判定顺序（Leah 2026-11-04：voy 里的备注信息也要进筛选；
             Leah 2026-11-09：只有明确写 bunker only 才算纯加油挂靠）：
     ① 明确写 bunker only（remark 或 voy）→ bunker（优先级最高）
     ② 只是加油信息 / 油量 / BUNKER CALL → noremark，按正常靠泊计入
     ③ remark 能归到具体类 → 用 remark（人工写的理由最可信）
     ④ remark 为空/归不出  → 用 voy 里的其它标记
   纯航次号（2639W 之类）不命中任何关键词，仍归 noremark / other。
   voy 里只写 BUNKER / BUNKERCALL、或 remark 里只写加油量的，不再进 bunker。
   两页统一：Vessel Calls 的 vcIsBunkerOnly() 现在直接调用 isBunkerOnlyCall(sr)。
   标准短语由 classifyRemark() 内的 STANDARD_PHRASES 精确匹配优先处理。 */
function classifyCall(sr){
  var voy=String((sr&&sr.voy)||'').trim();
  var rem=String((sr&&sr.remark)||'').trim();
  if(isBunkerOnly(voy) || isBunkerOnly(rem)) return 'bunker';
  // ② 只是加油信息（没写 bunker only）→ 正常靠泊。放在具体类别之前，
  //    避免散落到 other / adhoc / docswitch 后被别的类别模式误伤。
  if(BUNKER_INFO_RE.test(rem) || BUNKER_INFO_RE.test(voy)) return 'noremark';
  // ③ 以下按原顺序：remark 优先、voy 兜底
  var cr=classifyRemark(rem);
  if(cr!=='other' && cr!=='noremark') return cr;
  var cv=voy ? classifyRemark(voy) : 'noremark';
  if(cv!=='other' && cv!=='noremark') return cv;
  return cr;
}

/* voy 里的业务标记（BUNKERONLY / PRIVATECALL / OMIT …）。没有 remark 文本时
   用它填 Remark 列，让用户看得出这条凭什么被归到该类别。 */
function voyMarkerOf(voy){
  var v=String(voy||'').trim();
  if(!v) return '';
  var c=classifyRemark(v);
  return (c==='other' || c==='noremark') ? '' : v;
}

// ── Remark handling: how each remark category feeds the berth rate ──────────
// null                      → every category counted (no filter at all)
// {cat:'exclude'|'boa', …}  → only the non-default categories are stored;
//                             anything absent is implicitly 'include'.
//   include (default) : call counted normally, berth decided by the real wait
//   exclude           : call drops out of BOTH the numerator and the denominator
//   boa               : call STAYS in the denominator AND counts as
//                       berth-on-arrival; its wait is zeroed so it also stops
//                       inflating avg / max / over-threshold figures
// Leah 2026-09-04: she needs both behaviours, and needs to switch a category
// between them from the page rather than have it hard-coded.
var remarkMode = null;
var REMARK_MODE_STORE = 'culPwRemarkMode.v1';

function remarkModeOf(cat){
  if(!remarkMode) return 'include';
  var m=remarkMode[cat];
  return (m==='exclude' || m==='boa') ? m : 'include';
}
function remarkModeActive(){
  if(!remarkMode) return false;
  for(var k in remarkMode){ if(remarkMode[k]==='exclude'||remarkMode[k]==='boa') return true; }
  return false;
}
function loadRemarkMode(){
  try{
    var raw=localStorage.getItem(REMARK_MODE_STORE);
    if(!raw) return;
    var o=JSON.parse(raw), out={};
    for(var k in (o||{})){ if(o[k]==='exclude'||o[k]==='boa') out[k]=o[k]; }
    remarkMode = Object.keys(out).length ? out : null;
  }catch(e){ remarkMode=null; }
}
function saveRemarkMode(){
  try{
    if(remarkMode) localStorage.setItem(REMARK_MODE_STORE, JSON.stringify(remarkMode));
    else localStorage.removeItem(REMARK_MODE_STORE);
  }catch(e){ /* private mode / quota — non-fatal */ }
}

function buildRemarkFilterDropdown(){
  var dd=document.getElementById('remarkFilterDropdown');
  var usedCats={}, cnt={};
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var cat=classifyCall(sr);
    if(cat){ usedCats[cat]=true; cnt[cat]=(cnt[cat]||0)+1; }
  });

  var html='<div class="rm-hint">'+
    '<b>Counted</b> as-is · <b>Excluded</b> out of both numerator &amp; denominator · '+
    '<b>BOA</b> kept in the denominator and counted as berth-on-arrival (wait &#8594; 0)'+
    '</div>'+
    '<div class="rm-hint" style="padding-top:0;">Bunker Only counts only when "bunker only" is written '+
    '(remark or voyage: ONLYBUNKER / BUNKERONLY). Bunker qty, BUNKER CALL, Bunkering, port tagged (Bunkering) = normal call. '+
    'Voyage markers PRIVATECALL / ADDCALL / SWITCHDOCUMENT / OMIT still count.</div>';
  REMARK_CATEGORIES.forEach(function(cat){
    if(!usedCats[cat.key] && cat.key!=='other') return;
    var m=remarkModeOf(cat.key);
    html+='<div class="rm-row">'+
      '<span class="rm-name" title="'+cat.label+'">'+cat.label+'</span>'+
      '<span class="rm-cnt">'+(cnt[cat.key]||0)+'</span>'+
      '<span class="rm-seg">'+
        segBtn(cat.key,'include',m,'Counted')+
        segBtn(cat.key,'exclude',m,'Excluded','rm-ex')+
        segBtn(cat.key,'boa',    m,'BOA','rm-boa')+
      '</span></div>';
  });
  html+='<div class="filter-actions" style="border-top:1px solid #e4ecf5;border-bottom:none;margin:6px 0 0;padding-top:6px;">'+
        '<button onclick="resetRemarkMode()">Reset all to Counted</button></div>';
  dd.innerHTML=html;
}
function segBtn(cat,mode,cur,label,cls){
  return '<button class="'+(cur===mode?'on ':'')+(cls||'')+'" '+
         'onclick="setRemarkMode(\''+cat+'\',\''+mode+'\')">'+label+'</button>';
}

function toggleRemarkFilter(){
  var dd=document.getElementById('remarkFilterDropdown');
  if(!dd.classList.contains('open')){ buildRemarkFilterDropdown(); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){if(d!==dd) d.classList.remove('open');});
}

function setRemarkMode(cat, mode){
  if(!remarkMode) remarkMode={};
  if(mode==='include') delete remarkMode[cat];
  else remarkMode[cat]=mode;
  if(!Object.keys(remarkMode).length) remarkMode=null;
  saveRemarkMode();
  updateRemarkFilterBtn();
  buildRemarkFilterDropdown();   // keep the open dropdown in sync
  renderPortWaitAll();
}
function resetRemarkMode(){
  remarkMode=null;
  saveRemarkMode();
  updateRemarkFilterBtn();
  buildRemarkFilterDropdown();
  renderPortWaitAll();
}
function updateRemarkFilterBtn(){
  var btn=document.getElementById('remarkFilterBtn');
  if(!btn) return;
  var nEx=0, nBoa=0;
  for(var k in (remarkMode||{})){
    if(remarkMode[k]==='exclude') nEx++;
    else if(remarkMode[k]==='boa') nBoa++;
  }
  if(!nEx && !nBoa){
    btn.textContent='All Remarks';
    btn.style.background=''; btn.style.borderColor=''; btn.style.color='';
    return;
  }
  var bits=[];
  if(nEx)  bits.push(nEx+' excluded');
  if(nBoa) bits.push(nBoa+' BOA');
  btn.textContent=bits.join(' · ');
  btn.style.background='#fff3e0';
  btn.style.borderColor='#e67e22';
  btn.style.color='#b35c00';
}
var selPortFilter = null;  // null = show all ports
var selPortSearch = '';    // free-text port name search (AND with checkbox filter)
/* The port picker is sticky: whatever was ticked last time is restored on the
   next visit. null = All Ports, [] = every port unticked, [..] = explicit picks. */
var PORT_FILTER_STORE = 'culPwPortFilterV1';
function _pfCookieWrite(v){
  try{ document.cookie='culPwPortFilter='+encodeURIComponent(v)+';path=/;max-age=31536000;SameSite=Lax'; }catch(e){}
}
function _pfCookieRead(){
  try{
    var m=document.cookie.match(/(?:^|;\s*)culPwPortFilter=([^;]*)/);
    return m ? decodeURIComponent(m[1]) : null;
  }catch(e){ return null; }
}
function savePortFilter(){
  var raw = selPortFilter===null ? '' : JSON.stringify(selPortFilter);
  try{
    if(selPortFilter===null) localStorage.removeItem(PORT_FILTER_STORE);
    else localStorage.setItem(PORT_FILTER_STORE, raw);
  }catch(e){ /* private mode / quota - non-fatal */ }
  // Mirror into a cookie: some locked-down browsers wipe or block localStorage,
  // and the cookie keeps the choice alive (and vice-versa).
  _pfCookieWrite(raw);
}
function loadPortFilter(){
  var raw=null;
  try{ raw=localStorage.getItem(PORT_FILTER_STORE); }catch(e){}
  if(raw===null) raw=_pfCookieRead();
  if(!raw){ selPortFilter=null; return; }
  try{
    var arr=JSON.parse(raw);
    selPortFilter = Array.isArray(arr) ? arr.filter(function(p){ return typeof p==='string' && p; }) : null;
  }catch(e){ selPortFilter=null; }
}

function onPortSearch(){
  selPortSearch = document.getElementById('portSearch').value.trim();
  renderPortWaitAll();
}

function buildPortFilterDropdown(){
  var dd=document.getElementById('portFilterDropdown');
  var allPorts={};
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var p=normalizePort(sr.port);
    if(p) allPorts[p]=true;   // 港口名 (Bunkering) 不再排除，见 isBunkerOnlyCall()
  });
  var sorted=Object.keys(allPorts).sort();
  var kw = (document.getElementById('portFilterSearchBox') ? document.getElementById('portFilterSearchBox').value : '').toLowerCase();
  var html='<div style="padding:2px 8px 6px;border-bottom:1px solid #e4ecf5;margin-bottom:4px;">';
  html+='<input type="text" id="portFilterSearchBox" placeholder="&#128269; Search ports..." value="'+kw+'" oninput="onPortFilterSearchBox()" style="width:100%;padding:4px 8px;border:1px solid #c9d5e2;border-radius:4px;font-size:12px;box-sizing:border-box;">';
  html+='</div>';
  html+='<label style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;">';
  html+='<input type="checkbox" value="__all__" '+(selPortFilter===null?'checked':'')+' onchange="onPortFilterAllChange(this)">';
  html+='<b>All Ports</b></label>';
  sorted.forEach(function(p){
    var checked = selPortFilter===null || selPortFilter.indexOf(p)>=0;
    var match = !kw || p.toLowerCase().indexOf(kw)>=0;
    html+='<label data-p="'+p+'" style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;'+(match?'':'display:none;')+'">';
    html+='<input type="checkbox" value="'+p+'" '+(checked?'checked':'')+' onchange="onPortFilterItemChange(this)">';
    html+=p+'</label>';
  });
  html+='<div style="padding:6px 8px 3px;border-top:1px solid #e4ecf5;margin-top:4px;font-size:10.5px;color:#8a9bb0;white-space:nowrap;">'+
    (selPortFilter===null
      ? '\u2713 All ports \u00b7 remembered on this device'
      : '\u2713 '+selPortFilter.length+' port(s) remembered from your last visit')+'</div>';
  dd.innerHTML=html;
  updatePortFilterButton();
}

function onPortFilterSearchBox(){
  var kw=document.getElementById('portFilterSearchBox').value.toLowerCase();
  document.querySelectorAll('#portFilterDropdown label[data-p]').forEach(function(lb){
    var p=lb.getAttribute('data-p');
    lb.style.display = (!kw || p.toLowerCase().indexOf(kw)>=0) ? 'flex' : 'none';
  });
}

function togglePortFilter(){
  var dd=document.getElementById('portFilterDropdown');
  if(!dd.classList.contains('open')){ buildPortFilterDropdown(); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){if(d!==dd) d.classList.remove('open');});
}

function updatePortFilterButton(){
  var checks=document.querySelectorAll('#portFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){total++; if(cb.checked) sel.push(cb.value);});
  var btn=document.getElementById('portFilterBtn');
  if(sel.length===total){
    btn.textContent='All Ports';
  } else {
    btn.textContent=sel.length+' of '+total+' ports';
  }
  btn.title='Port filter is remembered on this device \u00b7 '+
    (sel.length===total ? 'all ports' : sel.length+' of '+total+' ticked');
}

function applyPortFilterFromDOM(){
  var allCb=document.querySelector('#portFilterDropdown input[value="__all__"]');
  var checks=document.querySelectorAll('#portFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){total++; if(cb.checked) sel.push(cb.value);});
  if(sel.length===total){
    selPortFilter=null;
    if(allCb) allCb.checked=true;
  } else {
    selPortFilter=sel;
    if(allCb) allCb.checked=false;
  }
  updatePortFilterButton();
  savePortFilter();
  renderPortWaitAll();
}

function onPortFilterAllChange(allCb){
  var checks=document.querySelectorAll('#portFilterDropdown input[type=checkbox]:not([value="__all__"])');
  checks.forEach(function(cb){ cb.checked = allCb.checked; });
  if(allCb.checked){
    selPortFilter=null;
  } else {
    selPortFilter=[];
  }
  updatePortFilterButton();
  savePortFilter();
  renderPortWaitAll();
}

function onPortFilterItemChange(cb){
  applyPortFilterFromDOM();
}

// ── Lane Filter (Port Wait / BOA, same picker as Port) ───────────────
var selLaneFilter = null;   // null = show all lanes
var LANE_FILTER_STORE = 'culPwLaneFilterV1';
function _lfCookieWrite(v){
  try{ document.cookie='culPwLaneFilter='+encodeURIComponent(v)+';path=/;max-age=31536000;SameSite=Lax'; }catch(e){}
}
function _lfCookieRead(){
  try{
    var m=document.cookie.match(/(?:^|;\s*)culPwLaneFilter=([^;]*)/);
    return m ? decodeURIComponent(m[1]) : null;
  }catch(e){ return null; }
}
function laneOf(sr){ return (sr && sr.route) ? sr.route : '(blank)'; }
function saveLaneFilter(){
  var raw = selLaneFilter===null ? '' : JSON.stringify(selLaneFilter);
  try{
    if(selLaneFilter===null) localStorage.removeItem(LANE_FILTER_STORE);
    else localStorage.setItem(LANE_FILTER_STORE, raw);
  }catch(e){ /* private mode / quota - non-fatal */ }
  _lfCookieWrite(raw);
}
function loadLaneFilter(){
  var raw=null;
  try{ raw=localStorage.getItem(LANE_FILTER_STORE); }catch(e){}
  if(raw===null) raw=_lfCookieRead();
  if(!raw){ selLaneFilter=null; return; }
  try{
    var arr=JSON.parse(raw);
    selLaneFilter = Array.isArray(arr) ? arr.filter(function(p){ return typeof p==='string' && p; }) : null;
  }catch(e){ selLaneFilter=null; }
}
function buildLaneFilterDropdown(){
  var dd=document.getElementById('laneFilterDropdown');
  var allLanes={};
  TODAY_DATA.fullSchedule.forEach(function(sr){ allLanes[laneOf(sr)]=true; });
  var sorted=Object.keys(allLanes).sort(function(a,b){
    if(a==='(blank)') return 1;
    if(b==='(blank)') return -1;
    var ka=routeOrderKey(a), kb=routeOrderKey(b);
    if(ka!==kb) return ka-kb;
    return a<b?-1:(a>b?1:0);
  });
  var kw = (document.getElementById('laneFilterSearchBox') ? document.getElementById('laneFilterSearchBox').value : '').toLowerCase();
  var html='<div style="padding:2px 8px 6px;border-bottom:1px solid #e4ecf5;margin-bottom:4px;">';
  html+='<input type="text" id="laneFilterSearchBox" placeholder="&#128269; Search lanes..." value="'+kw+'" oninput="onLaneFilterSearchBox()" style="width:100%;padding:4px 8px;border:1px solid #c9d5e2;border-radius:4px;font-size:12px;box-sizing:border-box;">';
  html+='</div>';
  html+='<label style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;">';
  html+='<input type="checkbox" value="__all__" '+(selLaneFilter===null?'checked':'')+' onchange="onLaneFilterAllChange(this)">';
  html+='<b>All Lanes</b></label>';
  sorted.forEach(function(p){
    var checked = selLaneFilter===null || selLaneFilter.indexOf(p)>=0;
    var match = !kw || p.toLowerCase().indexOf(kw)>=0;
    var esc = p.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    html+='<label data-p="'+esc+'" style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;'+(match?'':'display:none;')+'">';
    html+='<input type="checkbox" value="'+esc+'" '+(checked?'checked':'')+' onchange="onLaneFilterItemChange(this)">';
    html+=esc+'</label>';
  });
  html+='<div style="padding:6px 8px 3px;border-top:1px solid #e4ecf5;margin-top:4px;font-size:10.5px;color:#8a9bb0;white-space:nowrap;">'+
    (selLaneFilter===null
      ? '\u2713 All lanes \u00b7 remembered on this device'
      : '\u2713 '+selLaneFilter.length+' lane(s) remembered from your last visit')+'</div>';
  dd.innerHTML=html;
  updateLaneFilterButton();
}
function onLaneFilterSearchBox(){
  var kw=document.getElementById('laneFilterSearchBox').value.toLowerCase();
  document.querySelectorAll('#laneFilterDropdown label[data-p]').forEach(function(lb){
    var p=lb.getAttribute('data-p');
    lb.style.display = (!kw || p.toLowerCase().indexOf(kw)>=0) ? 'flex' : 'none';
  });
}
function toggleLaneFilter(){
  var dd=document.getElementById('laneFilterDropdown');
  if(!dd.classList.contains('open')){ buildLaneFilterDropdown(); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){if(d!==dd) d.classList.remove('open');});
}
function updateLaneFilterButton(){
  var checks=document.querySelectorAll('#laneFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){total++; if(cb.checked) sel.push(cb.value);});
  var btn=document.getElementById('laneFilterBtn');
  if(sel.length===total){
    btn.textContent='All Lanes';
  } else {
    btn.textContent=sel.length+' of '+total+' lanes';
  }
  btn.title='Lane filter is remembered on this device \u00b7 '+
    (sel.length===total ? 'all lanes' : sel.length+' of '+total+' ticked');
}
function applyLaneFilterFromDOM(){
  var allCb=document.querySelector('#laneFilterDropdown input[value="__all__"]');
  var checks=document.querySelectorAll('#laneFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){total++; if(cb.checked) sel.push(cb.value);});
  if(sel.length===total){
    selLaneFilter=null;
    if(allCb) allCb.checked=true;
  } else {
    selLaneFilter=sel;
    if(allCb) allCb.checked=false;
  }
  updateLaneFilterButton();
  saveLaneFilter();
  renderPortWaitAll();
}
function onLaneFilterAllChange(allCb){
  var checks=document.querySelectorAll('#laneFilterDropdown input[type=checkbox]:not([value="__all__"])');
  checks.forEach(function(cb){ cb.checked = allCb.checked; });
  if(allCb.checked){
    selLaneFilter=null;
  } else {
    selLaneFilter=[];
  }
  updateLaneFilterButton();
  saveLaneFilter();
  renderPortWaitAll();
}
function onLaneFilterItemChange(cb){
  applyLaneFilterFromDOM();
}

// ── Date Range Filter ───────────────────────────────────────────────
var selPortDateFrom=null, selPortDateTo=null, selPortDateBasis='eta';

// Raw date string for the selected filter basis (ETA / ETB / ETD)
function portWaitDateRaw(sr){
  if(selPortDateBasis==='etb') return sr.etbRaw||'';
  if(selPortDateBasis==='etd') return sr.etdRaw||'';
  return sr.etaRaw||'';
}

function onPortDateChange(){
  selPortDateFrom=document.getElementById('portDateFrom').value||null;
  selPortDateTo=document.getElementById('portDateTo').value||null;
  selPortDateBasis=document.getElementById('portDateBasis').value||'eta';
  // renderPortWaitAll() 内部已刷新 BOA（含日期/port/remark 全部筛选）
  renderPortWaitAll();
}

// ── Speed Vessel Filter (independent filter for Speed tab) ──────────
var selVesselFilter = null;  // null = show all vessels
var selVesselSearch = '';    // free-text vessel name search (AND with checkbox filter)

function onSpeedVesselSearch(){
  selVesselSearch = document.getElementById('speedVesselSearch').value.trim();
  renderSpeedTable();
}

function buildSpeedVesselFilterDropdown(){
  var dd=document.getElementById('speedVesselFilterDropdown');
  var btn=document.getElementById('speedVesselFilterBtn');
  var html='<label><input type="checkbox" value="__all__" onchange="onSpeedVesselFilterChange()"'+(selVesselFilter===null?' checked':'')+'> All Vessels</label>';
  var vessels=[]; var seen=new Set();
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var v=sr.vessel||'';
    if(v && !seen.has(v)){ seen.add(v); vessels.push(v); }
  });
  var selArr=selVesselFilter||[];
  vessels.sort(function(a,b){return a.localeCompare(b);});
  vessels.forEach(function(v){
    html+='<label><input type="checkbox" value="'+escapeHtml(v)+'" onchange="onSpeedVesselFilterChange()"'+(selVesselFilter===null||selArr.indexOf(v)>=0?' checked':'')+'> '+escapeHtml(v)+'</label>';
  });
  dd.innerHTML=html;
  btn.textContent=selVesselFilter===null?'All Vessels':selVesselFilter.length+' of '+vessels.length+' vessels';
}

function toggleSpeedVesselFilter(){
  var dd=document.getElementById('speedVesselFilterDropdown');
  if(!dd.classList.contains('open')){ buildSpeedVesselFilterDropdown(); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){if(d!==dd) d.classList.remove('open');});
}

function onSpeedVesselFilterChange(){
  var allCb=document.querySelector('#speedVesselFilterDropdown input[value="__all__"]');
  var checks=document.querySelectorAll('#speedVesselFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var sel=[];
  var total=0;
  checks.forEach(function(cb){total++; if(cb.checked) sel.push(cb.value);});
  if(allCb && allCb.checked){
    selVesselFilter=null;
    checks.forEach(function(cb){cb.checked=true;});
  } else {
    selVesselFilter = sel.length===total ? null : sel;
  }
  if(allCb) allCb.checked = (selVesselFilter===null);
  var btn=document.getElementById('speedVesselFilterBtn');
  btn.textContent=selVesselFilter===null?'All Vessels':selVesselFilter.length+' of '+total+' vessels';
  renderSpeedTable();
}

// ── Port Wait Analysis ────────────────────────────────────────────────

var portWaitData=[];
var portWaitSortCol=-1, portWaitSortDir=1;
var remarkCatTotals={};
var monthlyTrendData=[];

// Port Wait over-range selector (4 categories, mirrors BOA):
//   all = wait > standard (≥6h, SHA/CNNGB≥12h); 12+ = wait ≥12h; 24+ = wait ≥24h; 48+ = wait ≥48h
// Berth threshold: Shanghai (CNSHA) and Ningbo (CNNGB) use 12h, all other ports 6h.
function berthThreshold(port){ return (port==='CNSHA' || port==='CNNGB') ? 12 : 6; }
var PORT_OVER_RANGE='all';
// BOA (berth-on-arrival) window — follows the Over-range selector:
//   all   → standard window (CNSHA/CNNGB 12h, others 6h)
//   12+   → 12h for every port  (wait > 12h ⇒ no BOA)
//   24+   → 24h for every port  (wait > 24h ⇒ no BOA)
//   48+   → 48h for every port  (wait > 48h ⇒ no BOA)
function effectiveBerthThreshold(port){
  if(PORT_OVER_RANGE === '12+') return 12;
  if(PORT_OVER_RANGE === '24+') return 24;
  if(PORT_OVER_RANGE === '48+') return 48;
  return berthThreshold(port);
}
function portOverInRange(wait, port){
  return wait > effectiveBerthThreshold(port);  // berth = wait ≤ window; else Over
}

// Merge port name variants: AEJEA(T1)→AEJEA, CNSHK-CCT→CNSHK, DJJIB(DMP)→DJJIB,
// MYPKG (1st CALL)→MYPKG, THLCH (ESCO)→THLCH, SGSIN(Bunkering)→SGSIN(bunker) etc.
function normalizePort(p){
  if(!p) return '';
  var s=p.trim();
  // Strip anything in parentheses/brackets: (T1), (DMP), (SGTD), (RSGT), (ESCO), (TIPS), (1st CALL), (2nd CALL), (Bunkering)
  s=s.replace(/\s*[\(\（][^)\）]*[\)\）]/g,'');
  // Strip "-suffix": -Shipyard, -CCT, -MCT, -DPW
  s=s.replace(/\s*-\s*[A-Za-z0-9]+$/,'');
  // Strip " anchorage" / "anchoage" (typo)
  s=s.replace(/\s*anchorage/i,'').replace(/\s*anchoage/i,'');
  // Strip " 1st CALL" / " 2nd CALL"
  s=s.replace(/\s*\d+st\s*CALL/i,'').replace(/\s*\d+nd\s*CALL/i,'');
  // Special: "CJK & NGB anchoage" → "CNNGB" (merge into Ningbo)
  if(/CJK.*NGB/i.test(s)) s='CNNGB';
  // ── Final UN/LOCODE aliases (AFTER all stripping, so variants like
  //    "JED-DPW"→"JED" also merge) ──────────────────────────────
  if(s==='CNNSA') s='CNNAS';      // Nansha
  if(s==='JED')  s='SAJED';       // Jeddah
  // CNCJK is the Changjiang Kou anchorage, not a port of call - the code
  // showed up once (DFMH / REX) and is dropped from every port statistic.
  if(s==='CNCJK') return '';
  return s.trim();
}

// 港口名里带 (Bunkering) 只是加油信息，不再作为排除依据（Leah 2026-11-09 口径）。
// 函数保留供展示/诊断使用；是否排除统一走 isBunkerOnlyCall(sr)。
function isBunkeringPort(p){
  return /bunker/i.test(p||'');
}

var totalExcludedByRemark=0;   // calls dropped out of both numerator & denominator
var totalBoaExemptByRemark=0;  // calls kept in the denominator but forced to BOA
function buildPortWaitData(){
  var byPort={};
  totalExcludedByRemark=0;
  totalBoaExemptByRemark=0;
  var todayStr=TODAY_DATA.date;

  // Pre-compute date range bounds
  var df=selPortDateFrom||'', dt=selPortDateTo||todayStr;

  TODAY_DATA.fullSchedule.forEach(function(sr){
    var rawPort=sr.port||'';
    if(!rawPort) return;
    // 纯加油挂靠不再按港口名跳过：统一交给 classifyCall() + remarkMode，
    // 与 Vessel Calls 同口径（只有写了 bunker only 才排除，且仍可在明细里查看）
    var port=normalizePort(rawPort);
    if(!port) return;

    // Date range filter (by selected basis: ETA / ETB / ETD)
    var era=portWaitDateRaw(sr);
    if(!era) return;
    if(df && era < df) return;
    if(dt && era > dt) return;

    // Apply port filter
    if(selPortFilter && selPortFilter.indexOf(port)<0) return;
    // Apply lane filter (same picker as Port)
    if(selLaneFilter && selLaneFilter.indexOf(laneOf(sr))<0) return;
    // Apply free-text port search (AND with checkbox filter)
    if(selPortSearch && port.toLowerCase().indexOf(selPortSearch.toLowerCase())<0) return;

    var wait=parseFloat(sr.wait)||0;
    var remark=sr.remark||'';
    var cat=classifyCall(sr)||'other';
    // voy 里写的业务标记（BUNKERONLY / PRIVATECALL / OMIT…），remark 为空时才用
    var voyMark=remark ? '' : voyMarkerOf(sr.voy);

    // ── Remark handling ────────────────────────────────────────────────────
    // Three modes, chosen per category in the Remark dropdown:
    //   exclude → out of the numerator AND the denominator (visible as struck
    //             through rows in the port detail, orange in the Excel export)
    //   boa     → stays in the denominator and counts as berth-on-arrival;
    //             wait is zeroed so it stops inflating avg / max / over counts
    //   include → counted as-is (default)
    var mode = remarkModeOf(cat);
    if(mode==='exclude'){
      // Ensure port record exists so excluded calls can still be inspected
      if(!byPort[port]){
        byPort[port]={port:port, region:BOA_PORT_REGION[port]||'Unknown',
                      calls:[], totalWait:0, maxWait:0, longWaitCalls:0, overCalls:0, berthedCalls:0,
                      remarks:{}, excludedCalls:[]};
      }
      byPort[port].excludedCalls.push({wait:wait, remark:remark, remarkDisp:(remark||voyMark), remarkFromVoy:(!remark && !!voyMark), cat:cat, vessel:sr.vessel, code:sr.code||'', voy:sr.voy, eta:sr.eta, etb:sr.etb, etd:sr.etd, rawPort:rawPort});
      totalExcludedByRemark++;
      return;  // excluded calls do not count in berth rate numerator or denominator
    }
    var exempt = (mode==='boa');
    if(exempt) totalBoaExemptByRemark++;
    var effWait = exempt ? 0 : wait;   // BOA-exempt call is treated as berthing on arrival

    // Initialize port record if needed
    if(!byPort[port]){
      byPort[port]={port:port, region:BOA_PORT_REGION[port]||'Unknown',
                    calls:[], totalWait:0, maxWait:0, longWaitCalls:0, overCalls:0, berthedCalls:0,
                    remarks:{}, excludedCalls:[]};
    }
    var rec=byPort[port];

    // Filtered call — add to stats
    rec.calls.push({wait:effWait, waitRaw:wait, boaExempt:exempt, remark:remark, remarkDisp:(remark||voyMark), remarkFromVoy:(!remark && !!voyMark), cat:cat, vessel:sr.vessel, code:sr.code||'', voy:sr.voy, eta:sr.eta, etb:sr.etb, etd:sr.etd, etbRaw:sr.etbRaw||'', dateKey:era, rawPort:rawPort, port:port});
    rec.totalWait+=effWait;
    if(effWait>rec.maxWait) rec.maxWait=effWait;
    if(effWait>=24) rec.longWaitCalls++;
    if(portOverInRange(effWait, port))     rec.overCalls++;
    if(effWait <= effectiveBerthThreshold(port)) rec.berthedCalls++;  // BOA = berthed within the selected window (follows Over-range); effWait 0 always qualifies
    if(remark || voyMark){        // voy 标记也算备注，否则该港口的分类列会是空的
      if(!rec.remarks[cat]) rec.remarks[cat]=[];
      rec.remarks[cat].push(remark || voyMark);
    }
  });

  var result=[];
  // Collect all calls for monthly aggregation
  var allFilteredCalls=[];
  for(var p in byPort){
    var rec=byPort[p];
    // Calls 列在过滤态下渲染成「计入 / 过滤前总数」。allCalls 曾因 commit 0998a62
    // 改 berth rate 口径时删掉了赋值、却漏删渲染层引用而恒为 undefined（页面显示
    // "2 / undefined"，底部统计 "NaN total calls in range"）。补回来。
    rec.allCalls=rec.calls.length + rec.excludedCalls.length;
    rec.avgWait=rec.calls.length>0 ? (rec.totalWait/rec.calls.length) : 0;
    // Berth rate = berthed calls (with ETB) / total filtered calls; remark filter applies to both
    rec.berthRate=rec.calls.length>0 ? Math.round(rec.berthedCalls/rec.calls.length*100) : 0;
    rec.catLabels=Object.keys(rec.remarks).map(function(k){
      var found=REMARK_CATEGORIES.find(function(c){return c.key===k;});
      return found ? found.label : k;
    }).join(', ');
    result.push(rec);
    // Collect for monthly trend
    rec.calls.forEach(function(cl){ allFilteredCalls.push(cl); });
  }

  // Default sort: berth rate descending (best ports first)
  if(portWaitSortCol<0){
    result.sort(function(a,b){return b.berthRate-a.berthRate || a.avgWait-b.avgWait;});
  }

  // Aggregate wait time by remark category
  var catTotals={};
  result.forEach(function(rec){
    rec.calls.forEach(function(cl){
      var c=cl.cat||'other';
      if(!catTotals[c]) catTotals[c]={wait:0, calls:0};
      catTotals[c].wait+=cl.wait;
      catTotals[c].calls++;
    });
  });

  portWaitData=result;
  remarkCatTotals=catTotals;

  // ── Monthly Trend Aggregation ──────────────────────────────────────
  // Per-month berth rate = (calls berthed within threshold) / (total filtered calls in month)
  var byMonth={};
  allFilteredCalls.forEach(function(cl){
    // dateKey is the selected date-basis raw ("YYYY-MM-DD" format)
    var dk=cl.dateKey||'';
    if(!dk || dk.length<7) return;
    var m=dk.substring(0,7); // "YYYY-MM"
    if(!byMonth[m]) byMonth[m]={month:m, totalWait:0, count:0, maxWait:0, berthedCalls:0, calls:[]};
    var mr=byMonth[m];
    mr.totalWait+=cl.wait;
    mr.count++;
    if(cl.wait>mr.maxWait) mr.maxWait=cl.wait;
    if(cl.wait <= effectiveBerthThreshold(cl.port||'')) mr.berthedCalls++;  // berthed = waited within the selected window (follows Over-range)
    mr.calls.push(cl);
  });
  // Sort months
  var months=Object.keys(byMonth).sort();
  monthlyTrendData=months.map(function(m){
    var mr=byMonth[m];
    return {month:m, totalWait:mr.totalWait, count:mr.count, avgWait:mr.totalWait/mr.count,
            maxWait:mr.maxWait, berthCalls:mr.berthedCalls,
            berthRate: mr.count>0 ? Math.round(mr.berthedCalls/mr.count*100) : 0};
  });
}

var PORT_WAIT_COLS=[
  {key:'rank',      label:'#'},
  {key:'port',      label:'Port'},
  {key:'region',    label:'Region'},
  {key:'calls',     label:'Calls'},
  {key:'totalWait', label:'Total Wait (hrs)'},
  {key:'avgWait',   label:'Avg Wait (hrs)'},
  {key:'maxWait',   label:'Max Wait (hrs)'},
  {key:'overCalls', label:'Over (range)'},
  {key:'berthRate', label:'BOA Rate'},
  {key:'catLabels', label:'Remark Categories'},
];

function berthRateColor(rate){
  if(rate>=80) return '#27ae60';  // green = good
  if(rate>=50) return '#e67e22';  // orange = medium
  return '#c0392b';               // red = bad
}

function renderPortWaitTable(){
  buildPortWaitData();
  var data=portWaitData;
  var thead=document.getElementById('portWaitThead');
  var tbody=document.getElementById('portWaitTbody');

  // Header
  var h='<th style="width:22px;"></th>';
  PORT_WAIT_COLS.forEach(function(col,i){
    var arrow='';
    if(portWaitSortCol===i) arrow=portWaitSortDir===1?' \u25B2':' \u25BC';
    h+='<th style="cursor:pointer" onclick="sortPortWait('+i+')">'+col.label+arrow+'</th>';
  });
  thead.innerHTML='<tr>'+h+'</tr>';

  // Sort
  if(portWaitSortCol>=0){
    var def=PORT_WAIT_COLS[portWaitSortCol];
    var k=def.key; var d=portWaitSortDir;
    data=data.slice().sort(function(a,b){
      if(k==='port' || k==='catLabels' || k==='region') return (a[k]||'').localeCompare(b[k]||'')*d;
      if(k==='rank') return 0;  // rank is display-only, re-sort by berthRate
      var va=a[k]||0, vb=b[k]||0;
      return (va-vb)*d;
    });
  }

  // Body
  var rows='';
  data.forEach(function(r,idx){
    var rate=r.berthRate;
    var c=berthRateColor(rate);
    var bar='<div style="display:inline-flex;align-items:center;gap:6px;">'+
      '<div style="width:80px;height:14px;background:#e8e8e8;border-radius:7px;overflow:hidden;">'+
      '<div style="width:'+rate+'%;height:100%;background:'+c+';border-radius:7px;"></div></div>'+
      '<b style="color:'+c+';min-width:36px;">'+rate+'%</b></div>';
    var cat=(r.catLabels||'') ? '<span style="color:#C00000;font-size:11px;">'+r.catLabels+'</span>' : '<span style="color:#8a9bb0;">—</span>';
    var rowBg=rate<50 ? ' style="background:#fff5f5;"' : (rate>=80 ? ' style="background:#f0faf3;"' : '');
    var pid='pw'+idx;
    // Build call detail rows (hidden by default)
    var callRows='';
    r.calls.forEach(function(cl,i2){
      var w=cl.wait;
      var wClass=w>=24?'delay':(w<6?'ontime':'');
      var wDisp=w.toFixed(1);
      if(wClass==='delay') wDisp='<b>'+wDisp+'</b>';
      if(cl.boaExempt){
        // Counted as berth-on-arrival, so the rate sees 0h. The struck-through
        // figure is the real wait — never hide the raw number.
        wClass='ontime';
        wDisp='<span style="color:#1E7145;font-weight:600;" title="Counted as berth-on-arrival — wait forced to 0 for the rate. Actual wait '+Number(cl.waitRaw||0).toFixed(1)+'h.">0.0</span>'+
              ' <span style="font-size:9.5px;color:#a0aab5;text-decoration:line-through;">'+Number(cl.waitRaw||0).toFixed(1)+'</span>';
      }
      callRows+='<tr class="detail-row" style="background:#fff;">'+
        '<td style="color:#8a9bb0;font-size:11px;">'+(i2+1)+'</td>'+
        '<td style="font-size:12px;">'+escapeHtml(cl.vessel||'')+'</td>'+
        '<td style="font-size:11px;color:#6a7b8d;">'+escapeHtml(cl.voy||'')+'</td>'+
        '<td style="font-size:11px;color:#6a7b8d;">'+escapeHtml(cl.eta||'')+'</td>'+
        '<td style="font-size:11px;color:#6a7b8d;">'+escapeHtml(cl.etb||'')+'</td>'+
        '<td style="font-size:11px;color:#6a7b8d;">'+escapeHtml(cl.etd||'')+'</td>'+
        '<td class="center '+wClass+'" style="font-size:12px;">'+wDisp+'</td>'+
        '<td style="font-size:11px;'+(cl.remark?'color:#C00000;':(cl.remarkFromVoy?'color:#b26a00;font-style:italic;':'color:#8a9bb0;'))+'"'+(cl.remarkFromVoy?' title="Written in the voyage field, not the remark column"':'')+'>'+(cl.remarkDisp?escapeHtml(cl.remarkDisp):'—')+'</td>'+
        '</tr>';
    });
    // Show excluded calls if remark handling is active
    var excludedRows='';
    if(remarkModeActive() && r.excludedCalls && r.excludedCalls.length>0){
      excludedRows='<tr><td colspan="8" style="padding:6px 8px;color:#999;font-size:11px;border-top:1px dashed #e0e0e0;">'+
        '<span style="color:#e67e22;">&#9888;</span> Filtered out ('+r.excludedCalls.length+' calls excluded by remark filter):</td></tr>';
      r.excludedCalls.forEach(function(cl){
        var catLabel='';
        var found=REMARK_CATEGORIES.find(function(c){return c.key===cl.cat;});
        if(found) catLabel=found.label;
        excludedRows+='<tr class="excluded-row" style="background:#fafafa;color:#b0b0b0;text-decoration:line-through;">'+
          '<td style="color:#ccc;font-size:11px;">—</td>'+
          '<td style="font-size:11px;">'+escapeHtml(cl.vessel||'')+'</td>'+
          '<td style="font-size:10px;">'+escapeHtml(cl.voy||'')+'</td>'+
          '<td style="font-size:10px;">'+escapeHtml(cl.eta||'')+'</td>'+
          '<td style="font-size:10px;color:#6a7b8d;">'+escapeHtml(cl.etb||'')+'</td>'+
          '<td style="font-size:10px;color:#6a7b8d;">'+escapeHtml(cl.etd||'')+'</td>'+
          '<td class="center" style="font-size:11px;">'+(cl.wait||0).toFixed(1)+'</td>'+
          '<td style="font-size:10px;"><span style="background:#f5f5f5;color:#999;padding:1px 5px;border-radius:3px;">'+catLabel+'</span> '+(cl.remarkDisp?escapeHtml(cl.remarkDisp):'—')+'</td>'+
          '</tr>';
      });
    }
    var detailHtml='';
    if(callRows || excludedRows){
      detailHtml='<tr id="'+pid+'-detail" class="detail-wrap" style="display:none;"><td></td><td colspan="10" style="padding:0;">'+
        '<div style="padding:4px 0;">'+
        '<table style="width:100%;font-size:12px;border-collapse:collapse;">'+
        '<thead><tr style="background:#eef3f7;color:#5a697a;font-size:11px;">'+
        '<th style="width:24px;padding:3px 6px;">#</th>'+
        '<th style="padding:3px 6px;text-align:left;">Vessel</th>'+
        '<th style="padding:3px 6px;text-align:left;">Voy</th>'+
        '<th style="padding:3px 6px;text-align:left;">ETA</th>'+
        '<th style="padding:3px 6px;text-align:left;">ETB</th>'+
        '<th style="padding:3px 6px;text-align:left;">ETD</th>'+
        '<th style="padding:3px 6px;text-align:center;">Wait (hrs)</th>'+
        '<th style="padding:3px 6px;text-align:left;">Remark</th>'+
        '</tr></thead>'+
        '<tbody>'+callRows+excludedRows+'</tbody>'+
        '</table></div></td></tr>';
    }
    var overCell = r.overCalls>0 ? '<b>'+r.overCalls+'</b>' : '0';
    rows+='<tr'+rowBg+' class="port-row" onclick="togglePortWaitDetail(\''+pid+'\')" style="cursor:pointer;">'+
      '<td class="center" style="font-size:12px;color:#8a9bb0;">'+(callRows?'<span id="'+pid+'-icon">&#9654;</span>':'')+'</td>'+
      '<td class="center" style="color:#8a9bb0;font-size:12px;">'+(idx+1)+'</td>'+
      '<td><strong>'+r.port+'</strong></td>'+
      '<td class="center">'+r.region+'</td>'+
      // "计入 / 总数" only says something when calls were actually dropped;
      // with BOA exemptions alone the two numbers are identical.
      '<td class="center">'+(r.excludedCalls.length?r.calls.length+' <span style="font-size:10px;color:#999;">/ '+r.allCalls+'</span>':r.calls.length)+'</td>'+
      '<td class="center">'+r.totalWait.toFixed(1)+'</td>'+
      '<td class="center">'+r.avgWait.toFixed(1)+'</td>'+
      '<td class="center">'+r.maxWait.toFixed(1)+'</td>'+
      '<td class="center'+(r.overCalls>0?' delay':'')+'">'+overCell+'</td>'+
      '<td>'+bar+'</td>'+
      '<td>'+cat+'</td>'+
      '</tr>'+detailHtml;
  });
  tbody.innerHTML=rows;
  var statText=data.length+' ports';
  // Compute total calls across all ports (unfiltered by remark)
  var totalAllCalls=0;
  data.forEach(function(r){totalAllCalls+=r.allCalls;});
  if(totalExcludedByRemark>0 || totalBoaExemptByRemark>0){
    if(totalExcludedByRemark>0)
      statText+=' · <span style="color:#e67e22;">'+totalExcludedByRemark+' filtered out</span>';
    if(totalBoaExemptByRemark>0)
      statText+=' · <span style="color:#1E7145;">'+totalBoaExemptByRemark+' counted as BOA</span>';
    statText+=' · '+totalAllCalls+' total calls in range';
  } else {
    statText+=' · '+totalAllCalls+' calls in range';
  }
  statText+=' · BOA rate = berthed within the selected window (follows Over-range: 12h+/24h+/48h+ widen the window) / total calls · Over count follows the same selector';
  document.getElementById('statPortWait').innerHTML=statText;
}

function togglePortWaitDetail(pid){
  var detail=document.getElementById(pid+'-detail');
  var icon=document.getElementById(pid+'-icon');
  if(!detail) return;
  if(detail.style.display==='none'){
    detail.style.display='';
    if(icon) icon.innerHTML='&#9660;';
    // The table scrolls INSIDE .table-wrap, so on the last ports the expanded
    // rows land below the fold and the user sees a bare header (Leah, 11-05:
    // "CNXGG has 2 calls but the detail is empty"). Pull them into view.
    var wrap=detail.closest ? detail.closest('.table-wrap') : null;
    if(wrap){
      var over=detail.getBoundingClientRect().bottom - wrap.getBoundingClientRect().bottom;
      if(over > 0) wrap.scrollTop += over + 10;
    }
  }else{
    detail.style.display='none';
    if(icon) icon.innerHTML='&#9654;';
  }
}

function sortPortWait(col){
  // col is PORT_WAIT_COLS index: 0=rank(not sortable), 1=port, 2=calls, ...
  if(col===0) return;
  if(portWaitSortCol===col) portWaitSortDir*=-1;
  else{portWaitSortCol=col;portWaitSortDir=1;}
  renderPortWaitAll();
}

// ── Wait by Port Region (Port→Region matching, mirrors BOA) ────────────────
var PORT_WAIT_REGION_COLS=[
  {key:'region',    label:'Port Region'},
  {key:'calls',     label:'Calls'},
  {key:'totalWait', label:'Total Wait (hrs)'},
  {key:'avgWait',   label:'Avg Wait (hrs)'},
  {key:'overCalls', label:'Over (range)'},
  {key:'overRate',  label:'Over Rate'},
];
function renderPortWaitByRegion(){
  var byRegion={};
  portWaitData.forEach(function(r){
    var reg=r.region||'Unknown';
    if(!byRegion[reg]) byRegion[reg]={region:reg, calls:0, totalWait:0, over:0, maxWait:0};
    var a=byRegion[reg];
    a.calls+=r.calls.length;
    a.totalWait+=r.totalWait;
    a.over+=r.overCalls;
    if(r.maxWait>a.maxWait) a.maxWait=r.maxWait;
  });
  var rows=Object.keys(byRegion).map(function(k){
    var a=byRegion[k];
    return {region:k, calls:a.calls, totalWait:a.totalWait,
            avgWait:a.calls?a.totalWait/a.calls:0,
            overCalls:a.over, overRate:a.calls?a.over/a.calls:0, maxWait:a.maxWait};
  });
  rows.sort(function(a,b){return b.calls-a.calls;});
  var thead=document.getElementById('portWaitRegionThead');
  var tbody=document.getElementById('portWaitRegionTbody');
  thead.innerHTML='<tr>'+PORT_WAIT_REGION_COLS.map(function(c){return '<th>'+c.label+'</th>';}).join('')+'</tr>';
  if(!rows.length){ tbody.innerHTML='<tr><td colspan="6" class="no-data">No data in range</td></tr>'; return; }
  var totalCalls=0,totalOver=0,totalWait=0;
  var body=rows.map(function(r){
    totalCalls+=r.calls; totalOver+=r.overCalls; totalWait+=r.totalWait;
    return '<tr>'+
      '<td><strong>'+r.region+'</strong></td>'+
      '<td class="center">'+r.calls+'</td>'+
      '<td class="center">'+r.totalWait.toFixed(1)+'</td>'+
      '<td class="center">'+r.avgWait.toFixed(1)+'</td>'+
      '<td class="center'+(r.overCalls>0?' delay':'')+'">'+(r.overCalls>0?'<b>'+r.overCalls+'</b>':'0')+'</td>'+
      '<td class="center">'+Math.round(r.overRate*100)+'%</td>'+
      '</tr>';
  }).join('');
  body+='<tr style="font-weight:700;background:#eef4fa;">'+
    '<td>Total</td>'+
    '<td class="center">'+totalCalls+'</td>'+
    '<td class="center">'+totalWait.toFixed(1)+'</td>'+
    '<td class="center">'+(totalCalls?(totalWait/totalCalls).toFixed(1):'0.0')+'</td>'+
    '<td class="center">'+totalOver+'</td>'+
    '<td class="center">'+(totalCalls?Math.round(totalOver/totalCalls*100)+'%':'0%')+'</td>'+
    '</tr>';
  tbody.innerHTML=body;
}

// ── Unified filtered call list (date+port+search+remark), port-normalized ──
function getFilteredCalls(){
  var todayStr=TODAY_DATA.date;
  var df=selPortDateFrom||'', dt=selPortDateTo||todayStr;
  var out=[];
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var rawPort=sr.port||'';
    if(!rawPort) return;
    var port=normalizePort(rawPort);
    if(!port) return;
    var era=portWaitDateRaw(sr);
    if(!era) return;
    if(df && era<df) return;
    if(dt && era>dt) return;
    if(selPortFilter && selPortFilter.indexOf(port)<0) return;
    if(selLaneFilter && selLaneFilter.indexOf(laneOf(sr))<0) return;
    if(selPortSearch && port.toLowerCase().indexOf(selPortSearch.toLowerCase())<0) return;
    var wait=parseFloat(sr.wait)||0;
    var remark=sr.remark||'';
    var cat=classifyCall(sr)||'other';
    // Same three-way remark handling as the Port Wait table: exclude drops the
    // call entirely, boa keeps it with wait 0 (see remarkModeOf).
    var mode=remarkModeOf(cat);
    if(mode==='exclude') return;
    if(mode==='boa') wait=0;
    var route=sr.route||'(blank)';
    out.push({port:port, region:BOA_PORT_REGION[port]||'Unknown', route:route, trade:BOA_LANE_TRADE[route]||'Unknown', wait:wait, d:era});
  });
  return out;
}

// ── Port Call Count by Lane (Trade→Lane), Excel summary "BOA by Lane" form ──
function renderPortCallCountByLane(){
  var calls=getFilteredCalls();
  var byTrade={};
  calls.forEach(function(c){
    if(!byTrade[c.trade]) byTrade[c.trade]={trade:c.trade, lanes:{}, total:0};
    var t=byTrade[c.trade];
    if(!t.lanes[c.route]) t.lanes[c.route]=0;
    t.lanes[c.route]++;
    t.total++;
  });
  var trades=Object.keys(byTrade).sort();
  var thead=document.getElementById('callCountLaneThead');
  var tbody=document.getElementById('callCountLaneTbody');
  thead.innerHTML='<tr><th>Lane Trade</th><th>Lane</th><th>Calls</th></tr>';
  if(!trades.length){ tbody.innerHTML='<tr><td colspan="3" class="no-data">No data in range</td></tr>'; return; }
  var html='';
  trades.forEach(function(tk){
    var t=byTrade[tk];
    var lanes=Object.keys(t.lanes).sort();
    lanes.forEach(function(lk){
      html+='<tr class="boa-subrow"><td class="boa-grp">'+t.trade+'</td><td>'+lk+'</td><td class="center">'+t.lanes[lk]+'</td></tr>';
    });
    html+='<tr class="boa-sumrow"><td class="boa-grp" colspan="2">'+t.trade+' Total</td><td class="center">'+t.total+'</td></tr>';
  });
  html+='<tr class="boa-grand"><td class="boa-grp" colspan="2">Total</td><td class="center">'+calls.length+'</td></tr>';
  tbody.innerHTML=html;
}

// ── Port Call Count by Region (Region→Port), Excel summary "BOA by Port" form ──
function renderPortCallCountByRegion(){
  var calls=getFilteredCalls();
  var byRegion={};
  calls.forEach(function(c){
    if(!byRegion[c.region]) byRegion[c.region]={region:c.region, ports:{}, total:0};
    var r=byRegion[c.region];
    if(!r.ports[c.port]) r.ports[c.port]=0;
    r.ports[c.port]++;
    r.total++;
  });
  var regions=Object.keys(byRegion).sort();
  var thead=document.getElementById('callCountRegionThead');
  var tbody=document.getElementById('callCountRegionTbody');
  thead.innerHTML='<tr><th>Port Region</th><th>Port</th><th>Calls</th></tr>';
  if(!regions.length){ tbody.innerHTML='<tr><td colspan="3" class="no-data">No data in range</td></tr>'; return; }
  var html='';
  regions.forEach(function(rk){
    var r=byRegion[rk];
    var ports=Object.keys(r.ports).sort();
    ports.forEach(function(pk){
      html+='<tr class="boa-subrow"><td class="boa-grp">'+r.region+'</td><td>'+pk+'</td><td class="center">'+r.ports[pk]+'</td></tr>';
    });
    html+='<tr class="boa-sumrow"><td class="boa-grp" colspan="2">'+r.region+' Total</td><td class="center">'+r.total+'</td></tr>';
  });
  html+='<tr class="boa-grand"><td class="boa-grp" colspan="2">Total</td><td class="center">'+calls.length+'</td></tr>';
  tbody.innerHTML=html;
}

function renderRemarkSummary(){
  var totals=remarkCatTotals;
  // 归因图只统计「有备注」的靠泊：无备注代表没有可归因的延误原因，放进来会占掉
  // 七成篇幅（实测 1065/1483），把真正的成因分类挤到看不见。
  var totalWait=0, totalCalls=0;
  for(var k in totals){
    if(k==='noremark') continue;
    totalWait+=totals[k].wait; totalCalls+=totals[k].calls;
  }

  var cont=document.getElementById('remarkSummary');
  if(totalWait===0){
    cont.innerHTML='<div style=\"color:#8a9bb0;font-size:12px;padding:12px;\">No wait data matches the selected remark filter.</div>';
    return;
  }

  // Build sorted list by wait desc
  var items=[];
  REMARK_CATEGORIES.forEach(function(cat){
    if(cat.key==='noremark') return;
    var t=totals[cat.key]||{wait:0,calls:0};
    if(t.calls>0 || cat.key==='other') items.push({key:cat.key, label:cat.label, wait:t.wait, calls:t.calls});
  });
  items.sort(function(a,b){return b.wait-a.wait;});

  // Color palette per category
  var colors=REMARK_COLORS;

  var html='';
  // Summary header
  html+='<div style="display:flex;align-items:center;gap:16px;margin-bottom:8px;font-size:12px;">';
  html+='<span style="font-weight:600;">Total Wait: <b style="color:#c00000;">'+totalWait.toFixed(1)+'h</b></span>';
  html+='<span>Avg per call: <b>'+ (totalCalls>0?(totalWait/totalCalls).toFixed(1):'0') +'h</b></span>';
  html+='<span>Calls: <b>'+totalCalls+'</b></span>';
  html+='</div>';

  // Bars
  var maxW=totalWait||1;
  items.forEach(function(it){
    var pct=Math.round(it.wait/maxW*100);
    var c=colors[it.key]||'#7f8c8d';
    if(pct===0){ html+='<div style="display:flex;align-items:center;gap:8px;font-size:12px;color:#8a9bb0;height:20px;">'+it.label+' <span>— 0h (0 calls)</span></div>'; return; }
    html+='<div style="display:flex;align-items:center;gap:8px;font-size:12px;">';
    html+='<span style="width:160px;text-align:right;font-weight:600;flex-shrink:0;">'+it.label+'</span>';
    html+='<div style="flex:1;height:20px;background:#e8e8e8;border-radius:4px;overflow:hidden;min-width:80px;">';
    html+='<div style="width:'+(pct||1)+'%;height:100%;background:'+c+';border-radius:4px;display:flex;align-items:center;justify-content:flex-end;padding-right:6px;font-size:10px;color:#fff;font-weight:600;min-width:'+(pct>0?pct*0.5:1)+'px;">'+(pct>=8?pct+'%':'')+'</div>';
    html+='</div>';
    html+='<span style="font-weight:700;color:'+c+';width:56px;text-align:right;flex-shrink:0;">'+it.wait.toFixed(1)+'h</span>';
    html+='<span style="color:#8a9bb0;width:48px;text-align:right;flex-shrink:0;">'+it.calls+' call'+(it.calls>1?'s':'')+'</span>';
    html+='</div>';
  });

  cont.innerHTML=html;
}

// ── Monthly Port Wait Trend ──────────────────────────────────────────
function buildMonthlyTrend(){
  // Called by buildPortWaitData — monthlyTrendData is already populated
  // This is a no-op since data is built inline. Re-call buildPortWaitData if needed.
}
function renderMonthlyTrend(){
  buildPortWaitData();
  var data=monthlyTrendData;
  var cont=document.getElementById('monthlyTrend');
  var trendTable=document.getElementById('monthlyTrendTable');
  var trendTbody=trendTable?trendTable.querySelector('tbody'):null;
  if(trendTbody) trendTbody.innerHTML='';
  if(!data || data.length===0){
    cont.innerHTML='<div style="color:#8a9bb0;font-size:12px;padding:12px;">No monthly data available for the selected range.</div>';
    return;
  }

  var totalCalls=0, totalBerth=0;
  data.forEach(function(m){ totalCalls+=m.count; totalBerth+=m.berthCalls; });
  var overallRate = totalCalls>0 ? Math.round(totalBerth/totalCalls*100) : 0;

  // Summary header
  var html='<div style="display:flex;align-items:center;gap:16px;margin-bottom:8px;font-size:12px;">';
  html+='<span>Months: <b>'+data.length+'</b></span>';
  html+='<span>Total Calls: <b>'+totalCalls+'</b></span>';
  html+='<span>BOA Rate: <b style="color:'+berthRateColor(overallRate)+';">'+overallRate+'%</b></span>';
  html+='<span>Total Wait: <b style="color:#c00000;">'+data.reduce(function(s,m){return s+m.totalWait;},0).toFixed(1)+'h</b></span>';
  html+='</div>';

  // Bars — width = monthly berth rate (berthed-within-threshold calls / total calls); color follows berthRateColor
  data.forEach(function(m){
    var pct=m.berthRate; // 0-100
    var avg=m.avgWait.toFixed(1);
    var c=berthRateColor(pct);
    html+='<div style="display:flex;align-items:center;gap:8px;font-size:12px;">';
    html+='<span style="width:80px;text-align:right;font-weight:600;flex-shrink:0;">'+m.month+'</span>';
    html+='<div style="flex:1;height:22px;background:#e8e8e8;border-radius:4px;overflow:hidden;min-width:80px;">';
    html+='<div style="width:'+(pct||1)+'%;height:100%;background:'+c+';border-radius:4px;display:flex;align-items:center;justify-content:flex-end;padding-right:6px;font-size:10px;color:#fff;font-weight:600;min-width:'+(pct>0?Math.max(pct*0.5,18):1)+'px;">'+pct+'%</div>';
    html+='</div>';
    html+='<span style="font-weight:700;color:'+c+';width:44px;text-align:right;flex-shrink:0;">'+pct+'%</span>';
    html+='<span style="color:#8a9bb0;width:84px;text-align:right;flex-shrink:0;">'+m.berthCalls+'/'+m.count+' BOA</span>';
    html+='<span style="color:#6a7b8d;width:64px;text-align:right;flex-shrink:0;">avg '+avg+'h</span>';
    html+='</div>';
  });

  if(trendTbody){
    var tRows='';
    data.forEach(function(m){
      tRows+='<tr>'+
        '<td>'+m.month+'</td>'+
        '<td>'+m.count+'</td>'+
        '<td>'+m.berthCalls+'</td>'+
        '<td>'+m.berthRate+'</td>'+
        '<td>'+m.totalWait.toFixed(1)+'</td>'+
        '<td>'+m.avgWait.toFixed(1)+'</td>'+
        '</tr>';
    });
    var sumWait=data.reduce(function(s,m){return s+m.totalWait;},0);
    tRows+='<tr>'+
      '<td><b>TOTAL / OVERALL</b></td>'+
      '<td><b>'+totalCalls+'</b></td>'+
      '<td><b>'+totalBerth+'</b></td>'+
      '<td><b>'+overallRate+'</b></td>'+
      '<td><b>'+sumWait.toFixed(1)+'</b></td>'+
      '<td><b>'+(totalCalls?sumWait/totalCalls:0).toFixed(1)+'</b></td>'+
      '</tr>';
    trendTbody.innerHTML=tRows;
  }

  cont.innerHTML=html;
}

// ── Vessel Speed Analysis ─────────────────────────────────────────────

var vesselSpeedData=[];
var speedSortCol=-1, speedSortDir=1;

function buildVesselSpeedData(){
  var byVessel={};
  var search=(selVesselSearch||'').toLowerCase();
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var v=sr.vessel||'';
    if(selVesselFilter && selVesselFilter.indexOf(v)<0) return;  // vessel checkbox filter
    if(search && v.toLowerCase().indexOf(search)<0) return;      // vessel name search
    var spd=parseFloat(sr.speed);
    if(!v || isNaN(spd) || spd<=0 || spd>20) return;  // exclude unrealistic: ≤0 or >20kn
    if(!byVessel[v]) byVessel[v]={vessel:v, route:sr.route, speeds:[], sum:0, min:spd, max:spd};
    var rec=byVessel[v];
    rec.speeds.push(spd);
    rec.sum+=spd;
    if(spd<rec.min) rec.min=spd;
    if(spd>rec.max) rec.max=spd;
  });
  var result=[];
  for(var v in byVessel){
    var rec=byVessel[v];
    rec.avg=rec.speeds.length>0 ? rec.sum/rec.speeds.length : 0;
    rec.legs=rec.speeds.length;
    result.push(rec);
  }
  vesselSpeedData=result;
}

var SPEED_COLS=[
  {key:'vessel', label:'Vessel'},
  {key:'route',  label:'Route'},
  {key:'legs',   label:'Legs'},
  {key:'avg',    label:'Avg Speed (kn)'},
  {key:'min',    label:'Min Speed (kn)'},
  {key:'max',    label:'Max Speed (kn)'},
];

function renderSpeedTable(){
  buildVesselSpeedData();
  var data=vesselSpeedData;
  var thead=document.getElementById('speedThead');
  var tbody=document.getElementById('speedTbody');

  var h='';
  SPEED_COLS.forEach(function(col,i){
    var arrow='';
    if(speedSortCol===i) arrow=speedSortDir===1?' \u25B2':' \u25BC';
    h+='<th style="cursor:pointer" onclick="sortSpeed('+i+')">'+col.label+arrow+'</th>';
  });
  thead.innerHTML='<tr>'+h+'</tr>';

  if(speedSortCol>=0){
    var def=SPEED_COLS[speedSortCol];
    var k=def.key; var d=speedSortDir;
    data=data.slice().sort(function(a,b){
      if(k==='vessel' || k==='route') return (a[k]||'').localeCompare(b[k]||'')*d;
      var va=a[k]||0, vb=b[k]||0;
      return (va-vb)*d;
    });
  }

  var rows='';
  data.forEach(function(r){
    rows+='<tr>'+
      '<td><strong>'+r.vessel+'</strong></td>'+
      '<td class="center">'+r.route+'</td>'+
      '<td class="center">'+r.legs+'</td>'+
      '<td class="center"><b>'+r.avg.toFixed(1)+'</b></td>'+
      '<td class="center">'+r.min.toFixed(1)+'</td>'+
      '<td class="center">'+r.max.toFixed(1)+'</td>'+
      '</tr>';
  });
  tbody.innerHTML=rows;
  document.getElementById('statSpeed').textContent=data.length+' vessels';
}

function sortSpeed(col){
  if(speedSortCol===col) speedSortDir*=-1;
  else{speedSortCol=col;speedSortDir=1;}
  renderSpeedTable();
}

function exportSpeedExcel(){
  buildVesselSpeedData();
  var data=vesselSpeedData;
  var todayStr=TODAY_DATA.date;
  var headers=SPEED_COLS.map(function(c){return c.label;});
  var numCols=headers.length;

  function thinBorder(){var s={style:'thin',color:{rgb:'BFBFBF'}};return{top:s,bottom:s,left:s,right:s};}
  var B=thinBorder();
  function F(rgb){return{patternType:'solid',fgColor:{rgb:rgb}};}
  var tS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:14},fill:F('2E75B6'),alignment:{horizontal:'center',vertical:'center'},border:B};
  var hS={font:{name:'Arial',bold:true,color:{rgb:'FFFFFF'},sz:10},fill:F('1F4E79'),alignment:{horizontal:'center',vertical:'center',wrapText:true},border:B};

  var sheetData=[];
  var tr=[];
  for(var c=0;c<numCols;c++) tr[c]={v:(c===0?'CUL VESSEL SPEED ANALYSIS  --  As of '+todayStr:''),s:tS};
  sheetData.push(tr);
  sheetData.push(headers.map(function(h){return{v:h,s:hS};}));

  data.forEach(function(r){
    var nS={font:{name:'Arial',sz:9},fill:F('FFFFFF'),border:B,alignment:{horizontal:'left',vertical:'center'}};
    var cS={font:{name:'Arial',sz:9},fill:F('FFFFFF'),border:B,alignment:{horizontal:'center',vertical:'center'}};
    var bS={font:{name:'Arial',bold:true,sz:9},fill:F('FFFFFF'),border:B,alignment:{horizontal:'left',vertical:'center'}};
    sheetData.push([
      {v:r.vessel,s:bS},
      {v:r.route,s:cS},
      {v:r.legs,s:cS},
      {v:r.avg.toFixed(1),s:{font:{name:'Arial',bold:true,sz:9},fill:F('FFFFFF'),border:B,alignment:{horizontal:'center',vertical:'center'}}},
      {v:r.min.toFixed(1),s:cS},
      {v:r.max.toFixed(1),s:cS},
    ]);
  });

  var ws=XLSX.utils.aoa_to_sheet(sheetData);
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:numCols-1}}];
  ws['!cols']=headers.map(function(h){return{wch:Math.max(h.length+4,10)};});
  var totalRows=sheetData.length;
  ws['!rows']=[{hpt:28},{hpt:30}];for(var j=2;j<totalRows;j++)ws['!rows'].push({hpt:16});

  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Vessel Speed');
  XLSX.writeFile(wb,'CUL Vessel Speed '+todayStr+'.xlsx');
}

// Render ALL Port Wait tab tables (re-run on any filter/date/range change)
function renderPortWaitAll(){
  renderPortWaitTable();
  renderRemarkSummary();
  renderMonthlyTrend();
  renderPortWaitByRegion();
  renderPortCallCountByLane();
  renderPortCallCountByRegion();
  renderPortCharts();
  // BOA 板块同样跟随 Port Wait 的 port / remark / 日期筛选。
  // 原先 BOA 只在 onPortDateChange() 里刷新 → 改 port 或 remark 时它不更新。
  // boaInit() 在 initPortView() 之后才跑，boaSortState 也还没建，
  // 这里必须用 BOA_READY 标志位兜底，否则 boaRefresh() 会在 sort
  // comparator 里抛 TypeError，阻断 init 链导致 initMaintView 不执行
  // （症状：Maintenance 数据不见 + BOA 板块空）。
  if(typeof BOA_READY!=='undefined' && BOA_READY && document.getElementById('boaChipTotal')){
    BOA_CALLS=buildBoaCalls();
    boaRefresh();
  }
}

// ── Init ──────────────────────────────────────────────────────────────

function initPortView(){
  // Set default date range: Jan 1 of current year → today
  var todayStr=TODAY_DATA.date;
  var yearStart = todayStr.slice(0,4) + '-01-01';
  document.getElementById('portDateFrom').value = selPortDateFrom || yearStart;
  document.getElementById('portDateTo').value = selPortDateTo || todayStr;
  selPortDateFrom = selPortDateFrom || yearStart;
  selPortDateTo = selPortDateTo || todayStr;
  loadPortFilter();              // restore the port ticks from the last visit
  buildPortFilterDropdown();
  loadLaneFilter();              // restore the lane ticks from the last visit
  buildLaneFilterDropdown();
  loadRemarkMode();              // restore last session's 剔除 / BOA choices
  buildRemarkFilterDropdown();
  updateRemarkFilterBtn();
  renderPortWaitAll();
}

function initSpeedView(){
  buildSpeedVesselFilterDropdown();
  renderSpeedTable();
}

/* ═══════════════════════════════════════════════════════════════════
   HISTORY MODAL
   ═══════════════════════════════════════════════════════════════════ */
function openHistory(){
  const dates=Object.keys(SNAPSHOTS).sort().reverse();
  const listEl=document.getElementById('historyDateList');
  listEl.innerHTML='';
  dates.forEach((d,i)=>{
    const btn=document.createElement('button');
    btn.className='history-date-btn'+(i===0?' active':'');
    btn.textContent=d;
    btn.onclick=function(){document.querySelectorAll('.history-date-btn').forEach(b=>b.classList.remove('active'));btn.classList.add('active');renderHistoryTable(d);};
    listEl.appendChild(btn);
  });
  if(dates.length) renderHistoryTable(dates[0]);
  document.getElementById('historyModal').classList.add('open');
}
function renderHistoryTable(date){
  const vessels=SNAPSHOTS[date]||[];
  if(!vessels.length){document.getElementById('historyTableWrap').innerHTML='<p style="color:#8a9bb0;padding:20px">No data.</p>';return;}
  const headers=['Route','Vessel','Code','Port','Wait','Voy','ETA','ETB','ETD','Port Stay','ETA Delay','ETD Delay','PIC','Remark'];
  const keys=['route','vessel','code','port','wait','voy','eta','etb','etd','portStay','etaDelay','etdDelay','pic','remark'];
  document.getElementById('historyTableWrap').innerHTML='<table><thead><tr>'+headers.map(h=>'<th style="font-size:11px;padding:7px 8px">'+h+'</th>').join('')+'</tr></thead><tbody>'+vessels.map(r=>'<tr>'+keys.map(k=>'<td style="padding:6px 8px;border-bottom:1px solid #eee;font-size:11px">'+(r[k]||'')+'</td>').join('')+'</tr>').join('')+'</tbody></table>';
}
function closeHistory(){document.getElementById('historyModal').classList.remove('open');}
document.getElementById('historyModal').addEventListener('click',function(e){if(e.target===document.getElementById('historyModal'))closeHistory();});

/* ═══════════════════════════════════════════════════════════════════
   BOA berth-on-arrival stats (merged into Port Wait tab)
   Data rows computed from TODAY_DATA.fullSchedule, following the same
   date filter as Port Wait. Lane→Trade / Port→Region from embedded maps.
   ═══════════════════════════════════════════════════════════════════ */
var BOA_LANE_TRADE  = TODAY_DATA.laneTradeMap  || {};
var BOA_PORT_REGION = TODAY_DATA.portRegionMap || {};
var BOA_CALLS = [];
var BOA_RANGE  = 'all';
function buildBoaCalls(){
  var calls=[];
  var todayStr=TODAY_DATA.date;
  var df=selPortDateFrom||'', dt=selPortDateTo||todayStr;
  TODAY_DATA.fullSchedule.forEach(function(sr){
    var rawPort=sr.port||'';
    if(!rawPort) return;
    var port=normalizePort(rawPort);
    if(!port) return;
    var era=portWaitDateRaw(sr);
    if(!era) return;
    if(df && era<df) return;
    if(dt && era>dt) return;
    // ── Port filter (same as Port Wait) ──────────────────────────────
    if(selPortFilter && selPortFilter.indexOf(port)<0) return;
    if(selLaneFilter && selLaneFilter.indexOf(laneOf(sr))<0) return;
    if(selPortSearch && port.toLowerCase().indexOf(selPortSearch.toLowerCase())<0) return;
    // ── Remark handling (same three-way rule as the Port Wait table) ──
    // exclude → dropped; boa → kept but wait forced to 0, i.e. berth on arrival
    var mode=remarkModeOf(classifyCall(sr)||'other');
    if(mode==='exclude') return;
    // Blank/invalid WAIT → 0, consistent with buildPortWaitData / getFilteredCalls.
    // (Real case 2026-09: ZHI YING HE SHUN 2631S return call at CNXMN, ETB 09-04,
    //  wait empty — dropping NaN rows here made BOA count 1 call while Port Wait
    //  counted 2 for the same port/week.)
    var rawWait=parseFloat(sr.wait)||0;
    var wait = (mode==='boa') ? 0 : rawWait;
    var route=sr.route||'';
    calls.push({
      t: BOA_LANE_TRADE[route] || 'Unknown',
      r: BOA_PORT_REGION[port] || 'Unknown',
      l: route || '(blank)',
      p: port,
      w: wait,
      etbRaw: sr.etbRaw || ''
    });
  });
  return calls;
}
var BOA_HEADERS = {
  boaTblTrade:  ['Trade', 'BOA', 'Over', 'Total', 'Rate'],
  boaTblLane:   ['Trade', 'Lane', 'BOA', 'Over', 'Total', 'Rate'],
  boaTblRegion: ['Port Region', 'BOA', 'Over', 'Total', 'Rate'],
  boaTblPort:   ['Port Region', 'Port', 'BOA', 'Over', 'Total', 'Rate']
};
function boaIsBerth(c){ return c.w <= effectiveBerthThreshold(c.p); }  // BOA = berthed within the selected window (follows Over-range)
function boaOverInRange(c){ return !boaIsBerth(c); }  // Over = waited beyond the BOA window
function boaAgg(items){
  var berth=0, over=0;
  items.forEach(function(c){
    if(boaIsBerth(c)) berth++; else if(boaOverInRange(c)) over++;
  });
  var total = items.length;  // total calls in selected range
  return {berth:berth, over:over, total:total, rate: total>0 ? berth/total : 0};
}
function boaRateCls(r){ return r>=0.8 ? 'rate-good' : (r>=0.5 ? 'rate-mid' : 'rate-bad'); }
function boaPct(r){ return (r*100).toFixed(1)+'%'; }
function boaRowHtml(cells, cls){ return '<tr'+(cls?(' class="'+cls+'"'):'')+'>'+cells.join('')+'</tr>'; }
function boaTdNum(v){ return '<td class="num">'+v+'</td>'; }
function boaTdDim(v, cls){ return '<td class="'+(cls||'')+'">'+v+'</td>'; }
function boaTdRate(r){ return '<td class="num '+boaRateCls(r)+'">'+boaPct(r)+'</td>'; }

var boaSortState = {};
function boaBuildHeader(id){
  return '<tr>'+BOA_HEADERS[id].map(function(h){return '<th>'+h+'</th>';}).join('')+'</tr>';
}
// Render thead with current sort state (active column highlighted + arrow)
function boaRenderHeader(id){
  var s = boaSortState[id] || {col:-1, dir:1};
  var html = '<tr>' + BOA_HEADERS[id].map(function(h,i){
    if(s.col===i){
      var arrow = (s.dir===1) ? ' &#9650;' : ' &#9660;';
      return '<th style="background:#d3e4f5;color:#1F4E79;cursor:pointer;">' + h + arrow + '</th>';
    }
    return '<th style="cursor:pointer;">' + h + '</th>';
  }).join('') + '</tr>';
  document.getElementById(id).querySelector('thead').innerHTML = html;
}
function boaBuildLeaf(group, dim, row){
  var cells=[];
  if(group!==null) cells.push(boaTdDim(group,'boa-grp'));
  cells.push(boaTdDim(dim,'boa-grp'));
  cells.push(boaTdNum(row.berth), boaTdNum(row.over), boaTdNum(row.total), boaTdRate(row.rate));
  return cells;
}
function boaGrandRow(grouped){
  var cells=[];
  if(grouped) cells.push(boaTdDim('Total','boa-grp'), boaTdDim('',''));
  else cells.push(boaTdDim('Total','boa-grp'));
  cells.push(boaTdNum(BOA_STAT.berth), boaTdNum(BOA_STAT.over), boaTdNum(BOA_STAT.total), boaTdRate(BOA_STAT.rate));
  return boaRowHtml(cells, 'boa-grand');
}
function boaValAt(aggRow, col, hasGroup){
  var arr=[aggRow.berth, aggRow.over, aggRow.total, aggRow.rate];
  var idx = hasGroup ? col-2 : col-1;
  return arr[idx];
}
function boaMakeSortable(tblId, renderFn){
  var rateIdx = BOA_HEADERS[tblId].indexOf('Rate');
  boaSortState[tblId] = {col: rateIdx, dir: -1};   // default: Rate descending
  var thead = document.getElementById(tblId).querySelector('thead');
  thead.onclick = function(ev){
    var th = ev.target && ev.target.closest ? ev.target.closest('th') : null;
    if(!th) return;
    var ths = Array.prototype.slice.call(thead.querySelectorAll('th'));
    var i = ths.indexOf(th);
    if(i < 0) return;
    var s = boaSortState[tblId];
    if(s.col===i) s.dir = -s.dir; else { s.col=i; s.dir=1; }
    renderFn();
  };
}
function boaRenderTrade(){
  boaRenderHeader('boaTblTrade');
  var s = boaSortState['boaTblTrade'];
  var map = {};
  BOA_CALLS.forEach(function(c){
    var k = c.t || '(blank)';
    if(!map[k]) map[k]=[];
    map[k].push(c);
  });
  var rows = Object.keys(map).map(function(k){ return {dim:k, agg:boaAgg(map[k])}; });
  rows.sort(function(a,b){
    if(s.col===0) return (a.dim<b.dim?-1:a.dim>b.dim?1:0) * s.dir;
    var va=boaValAt(a.agg,s.col,false), vb=boaValAt(b.agg,s.col,false);
    return (va<vb?-1:va>vb?1:0) * s.dir;
  });
  var tb = document.getElementById('boaTblTrade').querySelector('tbody');
  var html = rows.map(function(r){ return boaRowHtml(boaBuildLeaf(null, r.dim, r.agg)); }).join('');
  html += boaGrandRow(false);
  tb.innerHTML = html;
}
function boaRenderRegion(){
  boaRenderHeader('boaTblRegion');
  var s = boaSortState['boaTblRegion'];
  var map = {};
  BOA_CALLS.forEach(function(c){
    var k = c.r || '(blank)';
    if(!map[k]) map[k]=[];
    map[k].push(c);
  });
  var rows = Object.keys(map).map(function(k){ return {dim:k, agg:boaAgg(map[k])}; });
  rows.sort(function(a,b){
    if(s.col===0) return (a.dim<b.dim?-1:a.dim>b.dim?1:0) * s.dir;
    var va=boaValAt(a.agg,s.col,false), vb=boaValAt(b.agg,s.col,false);
    return (va<vb?-1:va>vb?1:0) * s.dir;
  });
  var tb = document.getElementById('boaTblRegion').querySelector('tbody');
  var html = rows.map(function(r){ return boaRowHtml(boaBuildLeaf(null, r.dim, r.agg)); }).join('');
  html += boaGrandRow(false);
  tb.innerHTML = html;
}
function boaRenderGrouped(tblId, groupField, dimField){
  boaRenderHeader(tblId);
  var s = boaSortState[tblId];
  var map = {};
  BOA_CALLS.forEach(function(c){
    var g = c[groupField] || '(blank)';
    var d = c[dimField]   || '(blank)';
    var k = g+'\u0001'+d;
    if(!map[k]) map[k]=[];
    map[k].push(c);
  });
  var rows = Object.keys(map).map(function(k){
    var parts = k.split('\u0001');
    return {g:parts[0], d:parts[1], agg:boaAgg(map[k])};
  });
  var groups = []; var gSet = {};
  rows.forEach(function(r){ if(!gSet[r.g]){ gSet[r.g]=1; groups.push(r.g); } });
  var gAgg = {};
  groups.forEach(function(g){
    var items=[];
    rows.forEach(function(r){ if(r.g===g) items = items.concat(map[g+'\u0001'+r.d]); });
    gAgg[g] = boaAgg(items);
  });
  groups.sort(function(a,b){
    if(s.col===0) return (a<b?-1:a>b?1:0) * s.dir;
    if(s.col===1) return (gAgg[a].total>gAgg[b].total?-1:gAgg[a].total<gAgg[b].total?1:0) * s.dir;
    var va=boaValAt(gAgg[a],s.col,true), vb=boaValAt(gAgg[b],s.col,true);
    return (va<vb?-1:va>vb?1:0) * s.dir;
  });
  var tb = document.getElementById(tblId).querySelector('tbody');
  var html = '';
  groups.forEach(function(g){
    var leaves = rows.filter(function(r){ return r.g===g; });
    leaves.sort(function(a,b){
      if(s.col<=1) return (a.d<b.d?-1:a.d>b.d?1:0) * s.dir;
      var va=boaValAt(a.agg,s.col,true), vb=boaValAt(b.agg,s.col,true);
      return (va<vb?-1:va>vb?1:0) * s.dir;
    });
    leaves.forEach(function(r){
      html += boaRowHtml(boaBuildLeaf(g, r.d, r.agg), 'boa-subrow');
    });
    var ga = gAgg[g];
    html += boaRowHtml([
      boaTdDim(g+' Total','boa-grp'), boaTdDim('',''),
      boaTdNum(ga.berth), boaTdNum(ga.over), boaTdNum(ga.total), boaTdRate(ga.rate)
    ], 'boa-sumrow');
  });
  html += boaGrandRow(true);
  tb.innerHTML = html;
}
function boaRenderLane(){ boaRenderGrouped('boaTblLane', 't', 'l'); }
function boaRenderPort(){ boaRenderGrouped('boaTblPort', 'r', 'p'); }

var BOA_STAT = {berth:0, over:0, total:0, rate:0};
var BOA_READY = false;  // boaInit() 完成时设 true；renderPortWaitAll 据此决定是否刷新 BOA
function boaRefresh(){
  // 防御性兜底：若被 renderPortWaitAll() 早于 boaInit() 触发，
  // 四个表的 sort state 可能都未建（rows>1 时 sort comparator 会抛 TypeError）。
  // 这里按默认 "Rate 降序" 补齐，确保 render 至少不崩（即便 BOA_READY 守卫漏掉）。
  if(!BOA_HEADERS) return;
  var ids = Object.keys(BOA_HEADERS);
  for(var i=0;i<ids.length;i++){
    var id=ids[i];
    if(!boaSortState[id]){
      boaSortState[id] = {col: BOA_HEADERS[id].indexOf('Rate'), dir: -1};
    }
  }
  BOA_STAT = boaAgg(BOA_CALLS);
  document.getElementById('boaChipTotal').textContent = BOA_CALLS.length;
  document.getElementById('boaChipBerth').textContent = BOA_STAT.berth;
  document.getElementById('boaChipOver').textContent  = BOA_STAT.over;
  document.getElementById('boaChipRate').textContent  = boaPct(BOA_STAT.rate);
  boaRenderTrade(); boaRenderRegion(); boaRenderLane(); boaRenderPort();
}
function boaInit(){
  BOA_CALLS = buildBoaCalls();
  var lab = document.getElementById('boaLabelSpan');
  if(lab) lab.textContent = '· computed from CUL Daily Movement (follows Port Wait date range)';
  Object.keys(BOA_HEADERS).forEach(function(id){
    boaSortState[id] = {col: BOA_HEADERS[id].indexOf('Rate'), dir: -1};
    boaRenderHeader(id);
  });
  boaMakeSortable('boaTblTrade', boaRenderTrade);
  boaMakeSortable('boaTblRegion', boaRenderRegion);
  boaMakeSortable('boaTblLane', boaRenderLane);
  boaMakeSortable('boaTblPort', boaRenderPort);
  document.querySelectorAll('input[name=boarange]').forEach(function(rb){
    rb.addEventListener('change', function(){
      setOverRange(this.value);   // drives the same shared window as the Port Wait selector
    });
  });
  // Port Wait over-range selector (4 categories)
  document.querySelectorAll('input[name=portrange]').forEach(function(rb){
    rb.addEventListener('change', function(){
      setOverRange(this.value);   // single shared window across Port Wait + BOA panels
    });
  });
  boaRefresh();
  // ★ BOA_READY 必须在 boaInit() 末尾才置 true，这样后续的 renderPortWaitAll()
  // 才会刷新 BOA；initPortView() 阶段 renderPortWaitAll 看到 BOA_READY=false
  // 就会跳过 BOA 刷新，避免 boaSortState 未建时 sort comparator 抛错。
  BOA_READY = true;
}

/* ═══════════════════════════════════════════════════════════════════
/* ═══════════════════════════════════════════════════════════════════
/* ═══════════════════════════════════════════════════════════════════
/* ═══════════════════════════════════════════════════════════════════
   OVER-RANGE SYNC  (Port Wait selector and BOA selector)
   Both selector rows now drive ONE variable: PORT_OVER_RANGE, the value
   that effectiveBerthThreshold() actually reads. Previously the BOA panel
   only stored the choice in BOA_RANGE, a variable no computation ever
   read, so picking 12h+ / 24h+ / 48h+ inside the BOA panel changed nothing.
   ═══════════════════════════════════════════════════════════════════ */
function syncOverRangeUI(val){
  document.querySelectorAll('.range-opt').forEach(function(l){
    var inp = l.querySelector('input');
    if(!inp) return;
    if(inp.name!=='portrange' && inp.name!=='boarange') return;
    inp.checked = (inp.value === val);
    l.classList.toggle('sel', inp.checked);
  });
}
function setOverRange(val){
  PORT_OVER_RANGE = val;   // single source of truth, read by effectiveBerthThreshold()
  BOA_RANGE       = val;   // both variables agree now, no dead state left
  syncOverRangeUI(val);
  renderPortWaitAll();     // refresh Port Wait tables + charts + BOA stats together
}

/* ═══════════════════════════════════════════════════════════════════
   PORT WAIT CHARTS  —  deck-template colours on white
   Every chart derives from getFilteredCalls(), so each one follows the
   Port Wait date range, port filter / search, the remark three-way mode
   (include / exclude / BOA) and the Over-range window selector.
   Width is measured from the host element, so the charts never render
   wider than the panel they sit in.
   ═══════════════════════════════════════════════════════════════════ */
var CH_C = {primary:'#156082', accent:'#E97132', navy:'#0E2841',
            grey:'#6B7A8C', grid:'#E3E8EC', light:'#EAF2F7'};

/* Red Sea / Middle East are market groups, not countries. */
var CH_RED_SEA = {SAJED:1,SAGIZ:1,EGSOK:1,EGSUE:1,EGSGA:1,EGSAF:1,SDPZU:1,YEADE:1,DJJIB:1,JOAQJ:1};
var CH_MIDEAST = {AEJEA:1,AEKLF:1,AESHJ:1,AEAUH:1,OMSOH:1,OMDQM:1,SADMM:1};

var CH_PNAME = {
  SAJED:'Jeddah', SAGIZ:'Jizan', EGSOK:'Ain Sokhna', EGSUE:'Suez', EGSGA:'Safaga',
  EGSAF:'Safaga', SDPZU:'Port Sudan', YEADE:'Aden', DJJIB:'Djibouti', JOAQJ:'Aqaba',
  AEJEA:'Jebel Ali', AEKLF:'Khor Fakkan', AESHJ:'Sharjah', AEAUH:'Abu Dhabi',
  OMSOH:'Sohar', OMDQM:'Duqm', SADMM:'Dammam',
  CNNAS:'Nansha', CNSHK:'Shekou', CNSHA:'Shanghai', CNNGB:'Ningbo', CNTAO:'Qingdao',
  CNSWA:'Shantou', CNHMN:'Humen', CNGCT:'Guangzhou', CNXMN:'Xiamen', CNDCB:'Dachan Bay',
  TWKEL:'Keelung', TWTXG:'Taichung', TWKHH:'Kaohsiung', TWTPE:'Taipei',
  HKHKG:'Hong Kong', MYPKG:'Port Klang', SGSIN:'Singapore', VNSGN:'Ho Chi Minh',
  THLCH:'Laem Chabang', THBKK:'Bangkok', THBKS:'Bangkok', THSCS:'Songkhla',
  PHMNL:'Manila', INNSA:'Nhava Sheva', INMUN:'Mundra', INKDL:'Kandla',
  PKKHI:'Karachi', TRALI:'Aliaga', TRIST:'Istanbul', TRMER:'Mersin', TRIZT:'Izmit',
  TRISK:'Iskenderun', EGALY:'Alexandria', EGSUZ:'Port Said', EGDAM:'Damietta',
  EGEDK:'El Dekheila', DZALG:'Algiers', LYMRA:'Misrata', LYBEN:'Benghazi',
  MALTA:'Malta', KRPUS:'Busan', KRKAN:'Gwangyang', TNRDS:'Rades', GRSKG:'Thessaloniki'
};
function chName(p){ return CH_PNAME[p] || p; }
function chIsFocusPort(p){ return !!(CH_RED_SEA[p] || CH_MIDEAST[p]); }

/* Named-country mapping. Anything not matched here falls back to "Others";
   the chart then prints exactly which ports landed there, so the bucket is
   never a silent black box. */
var CH_COUNTRY_CODE = {
  EGALY:'Egypt (Med.)', EGSUZ:'Egypt (Med.)', EGDAM:'Egypt (Med.)', EGEDK:'Egypt (Med.)',
  MALTA:'Malta'
};
/* Mainland China is read by coast instead of as one 738-call block:
   North = Shandong / Hebei / Tianjin / Liaoning, East = Shanghai / Jiangsu /
   Zhejiang, South = Guangdong / Fujian / Guangxi / Hainan. Taiwan and Hong
   Kong are their own buckets at the request of the ops team. A mainland code
   that has no coastal mapping yet falls into "China (Other)" and is listed
   under the chart, so nothing is folded in silently. */
var CH_CN_REGION = {
  CNTAO:'China (North)', CNQIN:'China (North)', CNTSN:'China (North)',
  CNDLC:'China (North)', CNYNT:'China (North)', CNRZH:'China (North)',
  CNYIK:'China (North)', CNJNZ:'China (North)', CNSDG:'China (North)',
  CNXGG:'China (North)',   /* Xingang / Tianjin */
  CNSHA:'China (East)',  CNNGB:'China (East)',  CNNJG:'China (East)',
  CNLYG:'China (East)',  CNTAC:'China (East)',  CNWUH:'China (East)',
  CNNTG:'China (East)',  CNHZH:'China (East)',
  CNNAS:'China (South)', CNSHK:'China (South)', CNDCB:'China (South)',
  CNHMN:'China (South)', CNGCT:'China (South)', CNSWA:'China (South)',
  CNXMN:'China (South)', CNFOC:'China (South)', CNHAK:'China (South)',
  CNQZH:'China (South)', CNSNZ:'China (South)', CNZHA:'China (South)'
};
var CH_COUNTRY_PRE = {
  SG:'Singapore', MY:'Malaysia', VN:'Vietnam', TH:'Thailand', PH:'Philippines',
  ID:'Indonesia', IN:'India', TR:'Turkey', KR:'South Korea', PK:'Pakistan',
  DZ:'Algeria', LY:'Libya', TN:'Tunisia', GR:'Greece', ES:'Spain', EG:'Egypt (Med.)',
  SA:'Saudi Arabia', AE:'Middle East (Gulf)', OM:'Middle East (Gulf)',
  QA:'Middle East (Gulf)', BH:'Middle East (Gulf)', KW:'Middle East (Gulf)',
  IL:'Middle East (Gulf)', YE:'Red Sea', SD:'Red Sea', DJ:'Red Sea', JO:'Red Sea',
  LK:'Sri Lanka', BD:'Bangladesh', JP:'Japan', IT:'Italy', MA:'Morocco'
};
function chCountry(p){
  if(CH_RED_SEA[p]) return 'Red Sea';
  if(CH_MIDEAST[p]) return 'Middle East (Gulf)';
  if(CH_COUNTRY_CODE[p]) return CH_COUNTRY_CODE[p];
  if(CH_CN_REGION[p]) return CH_CN_REGION[p];
  var pre=(p||'').slice(0,2).toUpperCase();
  if(pre==='HK') return 'China (HK)';
  if(pre==='TW') return 'China (TW)';
  if(pre==='CN') return 'China (Other)';
  if(CH_COUNTRY_PRE[pre]) return CH_COUNTRY_PRE[pre];
  return 'Others';
}

function chWindowInfo(){
  var todayStr=TODAY_DATA.date;
  var df=selPortDateFrom||'', dt=selPortDateTo||todayStr;
  if(!df) df=todayStr.slice(0,4)+'-01-01';
  if(!dt) dt=todayStr;
  var a=new Date(df+'T00:00:00'), b=new Date(dt+'T00:00:00');
  var days=1;
  if(!isNaN(a.valueOf()) && !isNaN(b.valueOf()) && b>=a) days=Math.round((b-a)/86400000)+1;
  if(days<=0) days=1;
  var y1=parseInt(df.slice(0,4),10), m1=parseInt(df.slice(5,7),10);
  var y2=parseInt(dt.slice(0,4),10), m2=parseInt(dt.slice(5,7),10);
  var months=1;
  if(y1&&m1&&y2&&m2) months=(y2*12+m2)-(y1*12+m1)+1;
  if(!(months>0)) months=1;
  return {from:df, to:dt, days:days, weeks:days/7, months:months};
}
function chWindowLabel(){
  var v=PORT_OVER_RANGE||'all';
  if(v==='12+') return '12h at every port';
  if(v==='24+') return '24h at every port';
  if(v==='48+') return '48h at every port';
  return 'standard (CNSHA & CNNGB 12h, others 6h)';
}
function chEsc(s){
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}
function chEmpty(msg){ return '<div style="padding:16px;color:#8a9bb0;font-size:12px;">'+chEsc(msg)+'</div>'; }
/* Measure the host so a chart is drawn at the width it will actually be
   shown at - text keeps its designed size instead of being blown up. */
function chFitW(hostId, cap){
  var capW = cap || 2400, w = 1200;
  var el = document.getElementById(hostId);
  if(el && el.clientWidth > 40) w = el.clientWidth - 4;
  if(!(w > 0)) w = 1200;
  return Math.max(400, Math.min(capW, w));
}
function chSvg(w,h){
  // max-width pins the drawing to the width it was measured at, so a chart in a
  // very wide panel is never scaled up (which is what made v1 look oversized).
  return '<svg viewBox="0 0 '+w+' '+h+'" style="width:100%;max-width:'+w+'px;height:auto;display:block;background:#ffffff;font-family:Segoe UI,Microsoft YaHei,Arial,sans-serif;">';
}
function chIsBoaCall(c){ return c.wait <= effectiveBerthThreshold(c.port); }

/* Round the axis top up to a value whose four quarters are readable, so a
   3.1h maximum prints 0/1/2/3/4 instead of 0.0/0.8/1.6/2.3/3.1. */
function chNiceStep(v){
  var c=[0.25,0.5,1,2,2.5,3,5,10,15,20,25,50,100,200,250,500,1000];
  for(var i=0;i<c.length;i++){ if(c[i]>=v-1e-9) return c[i]; }
  return Math.ceil(v);
}

/* ── Horizontal bars ─────────────────────────────────────────────── */
function chBarsH(rows,opt){
  if(!rows.length) return chEmpty(opt.emptyMsg||'No calls in the selected range.');
  var W=opt.w||1094, rowH=opt.rowH||(rows.length>14?22:26), padT=6, padB=opt.padB||38;
  var padL=opt.padL||196, padR=opt.padR||210;
  var H=padT+padB+rows.length*rowH, plotW=W-padL-padR;
  var dmax=0; rows.forEach(function(r){ if(r.value>dmax) dmax=r.value; });
  if(!(dmax>0)) dmax=1;
  var max=chNiceStep(dmax/4)*4;
  var s=chSvg(W,H);
  for(var t=0;t<=4;t++){
    var gx=padL+plotW*t/4;
    s+='<line x1="'+gx.toFixed(1)+'" y1="'+padT+'" x2="'+gx.toFixed(1)+'" y2="'+(H-padB)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
    s+='<text x="'+gx.toFixed(1)+'" y="'+(H-padB+15)+'" font-size="10" fill="'+CH_C.grey+'" text-anchor="middle">'+((max*t/4).toFixed(opt.dec||0))+(opt.unit||'')+'</text>';
  }
  rows.forEach(function(r,i){
    var y=padT+i*rowH, bh=Math.max(8, rowH-9);
    var bw=Math.max(1.5, plotW*(r.value/max));
    var col=r.accent?CH_C.accent:CH_C.primary;
    s+='<text x="'+(padL-9)+'" y="'+(y+bh/2+4)+'" font-size="11" fill="'+CH_C.navy+'" text-anchor="end">'+chEsc(r.label)+'</text>';
    s+='<rect x="'+padL+'" y="'+y+'" width="'+bw.toFixed(1)+'" height="'+bh+'" fill="'+col+'" rx="2"><title>'+chEsc(r.tip||r.label)+'</title></rect>';
    s+='<text x="'+(padL+bw+7).toFixed(1)+'" y="'+(y+bh/2+4)+'" font-size="10.5" font-weight="600" fill="'+col+'">'+chEsc(r.text)+'</text>';
  });
  s+='<line x1="'+padL+'" y1="'+(H-padB)+'" x2="'+(padL+plotW)+'" y2="'+(H-padB)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
  s+='<text x="'+padL+'" y="'+(H-4)+'" font-size="9.5" fill="'+CH_C.grey+'">'+chEsc(opt.xlab||'')+'</text>';
  return s+'</svg>';
}

/* ── Vertical bars (BOA rate by port) ────────────────────────────── */
function chBarsV(rows,opt){
  if(!rows.length) return chEmpty(opt.emptyMsg||'No calls in the selected range.');
  var W=opt.w||560, H=opt.h||300, padL=38, padR=10, padT=12;
  var n=rows.length, dense=n>26;
  var padB=dense?54:76;
  var plotW=W-padL-padR, plotH=H-padT-padB, max=opt.max||100;
  var s=chSvg(W,H);
  for(var t=0;t<=4;t++){
    var gy=padT+plotH*t/4;
    s+='<line x1="'+padL+'" y1="'+gy.toFixed(1)+'" x2="'+(padL+plotW)+'" y2="'+gy.toFixed(1)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
    s+='<text x="'+(padL-6)+'" y="'+(gy+4).toFixed(1)+'" font-size="9.5" fill="'+CH_C.grey+'" text-anchor="end">'+Math.round(max-max*t/4)+'%</text>';
  }
  var slot=plotW/n, bw=Math.max(2.5, Math.min(dense?15:30, slot*0.62));
  // a slot narrower than ~30px cannot hold "100%" without spilling into the
  // neighbouring bar, so the printed values step aside for the hover tooltip
  dense = dense || slot<30;
  var showNote = !dense && slot>=40;
  var fs=dense?7.2:10, rot=dense?-58:-40;
  rows.forEach(function(r,i){
    var cx=padL+slot*(i+0.5);
    var bh=Math.max(1.5, plotH*(r.value/max));
    var y=padT+plotH-bh;
    var col=r.accent?CH_C.accent:CH_C.primary;
    s+='<rect x="'+(cx-bw/2).toFixed(1)+'" y="'+y.toFixed(1)+'" width="'+bw.toFixed(1)+'" height="'+bh.toFixed(1)+'" fill="'+col+'" rx="1.5"><title>'+chEsc(r.tip||'')+'</title></rect>';
    // With few bars there is room for a printed value; a tall bar carries it
    // inside (white on colour), a short one above it in the bar colour.
    if(!dense){
      if(bh>=30){
        s+='<text x="'+cx.toFixed(1)+'" y="'+(y+14).toFixed(1)+'" font-size="10" font-weight="700" fill="#ffffff" text-anchor="middle">'+chEsc(r.text)+'</text>';
        if(r.note && showNote) s+='<text x="'+cx.toFixed(1)+'" y="'+(y+26).toFixed(1)+'" font-size="8.5" fill="#D6E3EC" text-anchor="middle">'+chEsc(r.note)+'</text>';
      } else if(bh>=17){
        s+='<text x="'+cx.toFixed(1)+'" y="'+(y+12).toFixed(1)+'" font-size="10" font-weight="700" fill="#ffffff" text-anchor="middle">'+chEsc(r.text)+'</text>';
      } else {
        s+='<text x="'+cx.toFixed(1)+'" y="'+(y-5).toFixed(1)+'" font-size="10" font-weight="700" fill="'+col+'" text-anchor="middle">'+chEsc(r.text)+'</text>';
        if(r.note && showNote) s+='<text x="'+cx.toFixed(1)+'" y="'+(y-16).toFixed(1)+'" font-size="8.5" fill="'+CH_C.grey+'" text-anchor="middle">'+chEsc(r.note)+'</text>';
      }
    }
    s+='<g transform="translate('+cx.toFixed(1)+','+(padT+plotH+8)+') rotate('+rot+')"><text x="0" y="0" font-size="'+fs+'" fill="'+CH_C.navy+'" text-anchor="end">'+chEsc(r.label)+'</text></g>';
  });
  s+='<line x1="'+padL+'" y1="'+(padT+plotH)+'" x2="'+(padL+plotW)+'" y2="'+(padT+plotH)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
  return s+'</svg>';
}

/* ── Line chart (monthly BOA trend) ──────────────────────────────── */
function chLine(rows,opt){
  if(!rows.length) return chEmpty(opt.emptyMsg||'No calls in the selected range.');
  var W=opt.w||560, H=opt.h||260, padL=40, padR=14, padT=14, padB=opt.padB||50;
  var plotW=W-padL-padR, plotH=H-padT-padB;
  var min=0, max=opt.max||100;
  var s=chSvg(W,H);
  for(var t=0;t<=4;t++){
    var gy=padT+plotH*t/4, v=max-(max-min)*t/4;
    s+='<line x1="'+padL+'" y1="'+gy.toFixed(1)+'" x2="'+(padL+plotW)+'" y2="'+gy.toFixed(1)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
    s+='<text x="'+(padL-6)+'" y="'+(gy+4).toFixed(1)+'" font-size="9.5" fill="'+CH_C.grey+'" text-anchor="end">'+Math.round(v)+'%</text>';
  }
  var den=rows.length>1 ? (rows.length-1) : 1;
  var step=plotW/den, pts=[], i;
  for(i=0;i<rows.length;i++){
    var x=padL+step*i;
    var y=padT+plotH*(1-(rows[i].value-min)/(max-min));
    pts.push([x,y]);
  }
  var pstr=pts.map(function(p){ return p[0].toFixed(1)+','+p[1].toFixed(1); }).join(' ');
  if(rows.length>1){
    s+='<polygon points="'+pstr+' '+(padL+step*(rows.length-1)).toFixed(1)+','+(padT+plotH)+' '+padL+','+(padT+plotH)+'" fill="'+CH_C.primary+'" opacity="0.08"/>';
    s+='<polyline points="'+pstr+'" fill="none" stroke="'+CH_C.primary+'" stroke-width="2.2" stroke-linejoin="round"/>';
  }
  var every=Math.max(1, Math.ceil(rows.length/8));
  for(i=0;i<rows.length;i++){
    s+='<circle cx="'+pts[i][0].toFixed(1)+'" cy="'+pts[i][1].toFixed(1)+'" r="3.4" fill="#ffffff" stroke="'+CH_C.primary+'" stroke-width="2"><title>'+chEsc(rows[i].label+'  '+Math.round(rows[i].value)+'%')+'</title></circle>';
    if(i%every===0 || i===rows.length-1){
      s+='<text x="'+pts[i][0].toFixed(1)+'" y="'+(pts[i][1]-9).toFixed(1)+'" font-size="9.5" font-weight="600" fill="'+CH_C.primary+'" text-anchor="middle">'+Math.round(rows[i].value)+'%</text>';
      s+='<g transform="translate('+pts[i][0].toFixed(1)+','+(padT+plotH+13)+') rotate(-38)"><text x="0" y="0" font-size="9" fill="'+CH_C.navy+'" text-anchor="end">'+chEsc(rows[i].label)+'</text></g>';
    }
  }
  s+='<line x1="'+padL+'" y1="'+(padT+plotH)+'" x2="'+(padL+plotW)+'" y2="'+(padT+plotH)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
  return s+'</svg>';
}

/* ── Waiting time by country / region, one series per chart ───────── */
/* One series only. The old chart drew BOA and non-BOA side by side on one
   scale, which flattened both: a 0.6h BOA bar is invisible next to an 89h
   non-BOA bar. Each series now gets its own chart and its own scale. */
function chWaitBars1(rows,opt){
  if(!rows.length) return chEmpty(opt.emptyMsg||'No waiting-time data in the selected range.');
  var dens=rows.length>14;
  var W=opt.w||1094, rowH=opt.rowH||(dens?26:34), padT=8, padB=opt.padB||42,
      padL=opt.padL||196, padR=opt.padR||150;
  var H=padT+padB+rows.length*rowH, plotW=W-padL-padR;
  var dmax=0; rows.forEach(function(r){ if(r.n>0 && r.value>dmax) dmax=r.value; });
  if(!(dmax>0)) dmax=1;
  var step=chNiceStep(dmax/4), max=step*4, dec=(step<1?1:0);
  var col=opt.color||CH_C.primary, bh=Math.max(9, Math.min(14, Math.round(rowH-12)));
  var s=chSvg(W,H);
  for(var t=0;t<=4;t++){
    var gx=padL+plotW*t/4;
    s+='<line x1="'+gx.toFixed(1)+'" y1="'+padT+'" x2="'+gx.toFixed(1)+'" y2="'+(H-padB)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
    s+='<text x="'+gx.toFixed(1)+'" y="'+(H-padB+15)+'" font-size="10" fill="'+CH_C.grey+'" text-anchor="middle">'+(max*t/4).toFixed(dec)+'h</text>';
  }
  rows.forEach(function(r,i){
    var y=padT+i*rowH, cy=y+rowH/2;
    s+='<text x="'+(padL-9)+'" y="'+(cy+4).toFixed(1)+'" font-size="11" fill="'+(r.accent?'#E97132':CH_C.navy)+'" text-anchor="end">'+chEsc(r.label)+'</text>';
    if(r.n>0 && r.value>0){
      var bw=Math.max(1.5, plotW*(r.value/max));
      s+='<rect x="'+padL+'" y="'+(cy-bh/2).toFixed(1)+'" width="'+bw.toFixed(1)+'" height="'+bh+'" fill="'+col+'" rx="2"><title>'+chEsc(r.label+'  '+r.value.toFixed(1)+'h on '+r.n+' calls')+'</title></rect>';
      s+='<text x="'+(padL+bw+7).toFixed(1)+'" y="'+(cy+4).toFixed(1)+'" font-size="10.5" font-weight="600" fill="'+col+'">'+r.value.toFixed(1)+'h'+
         '<tspan font-size="9" font-weight="400" fill="'+CH_C.grey+'">  &middot;  '+r.n+' calls</tspan></text>';
    } else {
      s+='<text x="'+padL+'" y="'+(cy+4).toFixed(1)+'" font-size="9.5" fill="'+CH_C.grey+'">'+(r.n>0?'0.0h'+'  &middot;  '+r.n+' calls':'no calls')+'</text>';
    }
  });
  s+='<line x1="'+padL+'" y1="'+(H-padB)+'" x2="'+(padL+plotW)+'" y2="'+(H-padB)+'" stroke="'+CH_C.grid+'" stroke-width="1"/>';
  s+='<text x="'+padL+'" y="'+(H-4)+'" font-size="9.5" fill="'+CH_C.grey+'">'+chEsc(opt.xlab||'Average waiting time in hours')+'</text>';
  return s+'</svg>';
}

/* Anything that lands in "Others" is listed under the chart instead of
   being hidden inside a mystery bucket. */
function chOthersNote(byPort, hostId){
  var el=document.getElementById(hostId);
  if(!el) return;
  var ops=[], cn=[];
  Object.keys(byPort).forEach(function(p){
    var k=chCountry(p);
    if(k==='Others') ops.push(p+' ('+byPort[p]+')');
    else if(k==='China (Other)') cn.push(p+' ('+byPort[p]+')');
  });
  var bits=[];
  if(ops.length) bits.push('<b>Others</b> = '+chEsc(ops.sort().join(', '))+
    '  &mdash; ports whose UN/LOCODE has no named country mapping yet.');
  if(cn.length) bits.push('<b>China (Other)</b> = '+chEsc(cn.sort().join(', '))+
    '  &mdash; mainland codes with no coastal-region mapping yet.');
  el.innerHTML = bits.length ? bits.join(' &nbsp;&middot;&nbsp; ')
    : 'Every port in this range maps to a named country / region, so there is no residual <b>Others</b> bucket.';
}

/* ── Master renderer ─────────────────────────────────────────────── */
/* ── Slide (PPT) layout ─────────────────────────────────────────────────
   One card = one slide. In slide mode the block is centred at a fixed slide
   size, the side-by-side row stacks, and each chart is drawn at slide width
   / 1.4 and then scaled up to sit inside the card - a card screenshot drops
   straight into a deck and the labels come out ~30% larger than on screen.
   'fit' keeps the full-panel behaviour from before.                        */
var CH_SLIDE_BOX = {ppt169:{w:1280,h:720}, ppt43:{w:960,h:720}};
var CH_LAYOUT = 'ppt169';
try{
  var __lv = localStorage.getItem('culPwChartLayout');
  if(__lv==='fit' || __lv==='ppt169' || __lv==='ppt43') CH_LAYOUT = __lv;
}catch(e){}
function chBox(){ return CH_SLIDE_BOX[CH_LAYOUT] || null; }
function chDrawW(hostId, cap){
  var b=chBox();
  if(!b) return chFitW(hostId, cap);
  var el=document.getElementById(hostId), w=0;
  if(el && el.clientWidth>80) w=el.clientWidth-4;
  if(!(w>0)) w=b.w;
  w=Math.min(w, b.w);
  return Math.max(300, Math.round(w/1.4));
}
function chSlideFit(hostId, box){
  var host=document.getElementById(hostId);
  if(!host) return;
  var h=host.innerHTML;
  var m=h.match(/viewBox="0 0 (\d+) (\d+)"/);
  if(!m) return;
  var W0=parseInt(m[1],10), H0=parseInt(m[2],10);
  var availH=box.availH||(box.h-150);      // card padding + title + note
  var targetW=(host.clientWidth>80)?Math.min(host.clientWidth, box.w):box.w;
  var s=Math.min(targetW/W0, availH/H0);
  if(!(s>0)) return;
  host.innerHTML=h.replace('max-width:'+W0+'px', 'max-width:'+Math.round(W0*s)+'px');
}
function applyChartLayout(){
  var host=document.getElementById('portCharts');
  if(!host) return;
  var box=chBox();
  var sel=document.getElementById('chLayout');
  if(sel) sel.value=CH_LAYOUT;
  host.classList.toggle('ch-ppt', !!box);
  host.classList.toggle('ch-split', !!box && box.w>=1100);
  if(box){
    host.style.maxWidth=box.w+'px';
    host.style.marginLeft='auto'; host.style.marginRight='auto';
  } else {
    host.style.maxWidth=''; host.style.marginLeft=''; host.style.marginRight='';
  }
  var cards=host.querySelectorAll('.ch-card');
  for(var i=0;i<cards.length;i++) cards[i].style.minHeight = box ? (box.h+'px') : '';
  if(window.__chRendered) renderPortCharts();
}
function setChartLayout(v){
  CH_LAYOUT = (CH_SLIDE_BOX[v] || v==='fit') ? v : 'ppt169';
  try{ localStorage.setItem('culPwChartLayout', CH_LAYOUT); }catch(e){}
  applyChartLayout();
}
applyChartLayout();
function renderPortCharts(){
  var host=document.getElementById('portCharts');
  if(!host) return;
  var calls=getFilteredCalls(), win=chWindowInfo();
  window.__chLastW = host.clientWidth;
  window.__chRendered = 1;

  var cntBy={}, boaBy={};
  calls.forEach(function(c){
    cntBy[c.port]=(cntBy[c.port]||0)+1;
    if(chIsBoaCall(c)) boaBy[c.port]=(boaBy[c.port]||0)+1;
  });
  var boaN=0;
  Object.keys(boaBy).forEach(function(p){ boaN+=boaBy[p]; });

  var sum=document.getElementById('portChartSummary');
  if(sum){
    var rate = calls.length ? (boaN/calls.length*100) : 0;
    sum.innerHTML='Range <b>'+chEsc(win.from)+' &rarr; '+chEsc(win.to)+'</b> &nbsp;&middot;&nbsp; '+
      '<b>'+win.days+'</b> days ('+win.weeks.toFixed(1)+' weeks, '+win.months+' months) &nbsp;&middot;&nbsp; '+
      'calls <b>'+calls.length+'</b> across <b>'+Object.keys(cntBy).length+'</b> ports &nbsp;&middot;&nbsp; '+
      'BOA window <b>'+chEsc(chWindowLabel())+'</b> &nbsp;&middot;&nbsp; '+
      'BOA <b>'+boaN+'</b> ('+rate.toFixed(1)+'%)';
  }

  // ---- Chart 1: average weekly calls by country / region
  var byCountry={};
  calls.forEach(function(c){ var k=chCountry(c.port); byCountry[k]=(byCountry[k]||0)+1; });
  var rowsA=Object.keys(byCountry).map(function(k){
    var perWk=byCountry[k]/win.weeks;
    return {label:k, value:perWk,
            text:perWk.toFixed(1)+' /wk  ('+byCountry[k]+')',
            tip:k+'  '+byCountry[k]+' calls  '+perWk.toFixed(2)+' per week'};
  });
  rowsA.sort(function(a,b){ return b.value-a.value; });
  var WA=chDrawW('chartCountryCalls', 2400);
  document.getElementById('chartCountryCalls').innerHTML=
    chBarsH(rowsA,{w:WA, rowH:(chBox()?20:undefined),
      padL:Math.min(196, Math.round(WA*0.34)),
      padR:Math.min(210, Math.round(WA*0.27)), dec:1,
      xlab:(WA<600 ? 'Calls per week' : 'Average port calls per week')});
  chOthersNote(cntBy, 'chartCountryOthers');

  // ---- Chart 2: Red Sea and Middle East (Gulf) as two separate blocks
  // Red Sea sits on top and keeps Avg / week + Avg / month; Middle East only
  // shows Calls and BOA rate - the same split as the leadership deck.
  var rsRows=[], meRows=[];
  Object.keys(cntBy).forEach(function(p){
    if(!cntBy[p]) return;                       // a port with no calls is never listed
    if(CH_RED_SEA[p]) rsRows.push({p:p, n:cntBy[p]});
    else if(CH_MIDEAST[p]) meRows.push({p:p, n:cntBy[p]});
  });
  rsRows.sort(function(a,b){ return b.n-a.n; });
  meRows.sort(function(a,b){ return b.n-a.n; });

  function chSplitBlock(title, rows, withAvg){
    var n=0, b=0;
    rows.forEach(function(r){ n+=r.n; b+=(boaBy[r.p]||0); });
    var cols = withAvg
      ? '<col style="width:13%"><col style="width:29%"><col style="width:11%">'+
        '<col style="width:16%"><col style="width:16%"><col style="width:15%">'
      : '<col style="width:17%"><col style="width:47%"><col style="width:17%"><col style="width:19%">';
    var head = '<div style="display:flex;align-items:baseline;gap:8px;margin:8px 0 4px;flex-wrap:wrap;">'+
      '<b style="font-size:11.5px;color:#0E2841;letter-spacing:.4px;">'+chEsc(title)+'</b>'+
      '<span style="font-size:10.5px;color:#8a9bb0;">'+n+' calls &nbsp;\u00b7&nbsp; '+
      (n/win.weeks).toFixed(2)+' /wk'+(n ? ' &nbsp;\u00b7&nbsp; BOA '+(b/n*100).toFixed(1)+'%' : '')+
      '</span></div>';
    var s = head+'<table class="ch-table"><colgroup>'+cols+'</colgroup>'+
      '<thead><tr><th>Port</th><th>Port name</th><th>Calls</th>'+
      (withAvg?'<th>Avg / week</th><th>Avg / month</th>':'')+'<th>BOA rate</th></tr></thead><tbody>';
    if(!rows.length){
      s+='<tr><td colspan="'+(withAvg?6:4)+'" style="color:#8a9bb0;">No calls in the selected range</td></tr>';
    }
    rows.forEach(function(r){
      s+='<tr><td><b>'+chEsc(r.p)+'</b></td><td>'+chEsc(chName(r.p))+'</td><td>'+r.n+'</td>'+
         (withAvg?'<td>'+(r.n/win.weeks).toFixed(2)+'</td><td>'+(r.n/win.months).toFixed(1)+'</td>':'')+
         '<td>'+((boaBy[r.p]||0)/r.n*100).toFixed(1)+'%</td></tr>';
    });
    s+='<tr class="ch-total"><td colspan="2">TOTAL ('+rows.length+' ports)</td><td>'+n+'</td>'+
       (withAvg?'<td>'+(n/win.weeks).toFixed(2)+'</td><td>'+(n/win.months).toFixed(1)+'</td>':'')+
       '<td>'+(n?(b/n*100).toFixed(1):'0.0')+'%</td></tr>';
    return s+'</tbody></table>';
  }

  var boxB=document.getElementById('chartMeRedSea');
  if(!rsRows.length && !meRows.length){
    boxB.innerHTML=chEmpty('No Red Sea / Middle East port calls in the selected range.');
  } else {
    boxB.innerHTML = chSplitBlock('RED SEA', rsRows, true) +
                     chSplitBlock('MIDDLE EAST (GULF)', meRows, false);
  }

  // ---- Chart 3: BOA rate by port (limit comes from the card's own picker)
  var limEl=document.getElementById('boaPortLimit');
  var lim=limEl ? parseInt(limEl.value,10) : 24;
  var allPorts=Object.keys(cntBy).filter(function(p){ return cntBy[p]>0; })
    .sort(function(a,b){ return cntBy[b]-cntBy[a]; });
  var shown=(lim>0 && allPorts.length>lim) ? allPorts.slice(0,lim) : allPorts;
  var rowsC=shown.map(function(p){
    var rate=cntBy[p] ? (boaBy[p]||0)/cntBy[p]*100 : 0;
    return {label:p, value:rate, text:rate.toFixed(0)+'%', note:(boaBy[p]||0)+'/'+cntBy[p],
            accent:chIsFocusPort(p),
            tip:chName(p)+' ('+p+')  BOA '+rate.toFixed(1)+'%  ('+(boaBy[p]||0)+' of '+cntBy[p]+' calls)'};
  });
  rowsC.sort(function(a,b){ return b.value-a.value; });
  var WC=chDrawW('chartBoaByPort', 1600);
  document.getElementById('chartBoaByPort').innerHTML=
    chBarsV(rowsC,{w:WC, h:(chBox()?(rowsC.length>26?330:342):(rowsC.length>26?272:262)), max:100});

  // ---- Chart 4: monthly BOA rate trend
  var byMonth={};
  calls.forEach(function(c){
    var k=(c.d||'').slice(0,7);
    if(!k) return;
    if(!byMonth[k]) byMonth[k]={n:0,b:0};
    byMonth[k].n++;
    if(chIsBoaCall(c)) byMonth[k].b++;
  });
  var rowsD=Object.keys(byMonth).sort().map(function(m){
    return {label:m, value:byMonth[m].n ? byMonth[m].b/byMonth[m].n*100 : 0};
  });
  document.getElementById('chartBoaTrend').innerHTML=
    chLine(rowsD,{w:chDrawW('chartBoaTrend', 1600), h:(chBox()?300:236), max:100});

  // ---- Charts 5 and 6: waiting time, one chart per series
  var grp={};
  calls.forEach(function(c){
    var k=chCountry(c.port);
    var g=grp[k]||(grp[k]={bs:0,bn:0,ns:0,nn:0});
    if(chIsBoaCall(c)){ g.bs+=c.wait; g.bn++; } else { g.ns+=c.wait; g.nn++; }
  });
  var keysE=Object.keys(grp).filter(function(k){ return grp[k].bn+grp[k].nn>0; });
  keysE.sort(function(a,b){
    var ta=grp[a].bn+grp[a].nn, tb=grp[b].bn+grp[b].nn;
    if(tb!==ta) return tb-ta;                 // identical order in both charts
    return a<b?-1:1;
  });
  var rowsBoa=[], rowsNon=[];
  keysE.forEach(function(k){
    var g=grp[k], acc=(k==='Red Sea'||k==='Middle East (Gulf)');
    rowsBoa.push({label:k, value:(g.bn?g.bs/g.bn:0), n:g.bn, accent:acc});
    rowsNon.push({label:k, value:(g.nn?g.ns/g.nn:0), n:g.nn, accent:acc});
  });
  var WBOA=chDrawW('chartWaitBoa', 1600);
  document.getElementById('chartWaitBoa').innerHTML=
    chWaitBars1(rowsBoa,{w:WBOA, color:CH_C.primary, rowH:(chBox()?21:undefined),
      padL:Math.min(196, Math.round(WBOA*0.30)), padR:Math.min(160, Math.round(WBOA*0.24)),
      xlab:'Average waiting time in hours  \u00b7  BOA calls only'});
  var WNON=chDrawW('chartWaitNon', 1600);
  document.getElementById('chartWaitNon').innerHTML=
    chWaitBars1(rowsNon,{w:WNON, color:CH_C.accent, rowH:(chBox()?21:undefined),
      padL:Math.min(196, Math.round(WNON*0.30)), padR:Math.min(160, Math.round(WNON*0.24)),
      xlab:'Average waiting time in hours  \u00b7  non-BOA calls only'});
  chOthersNote(cntBy, 'chartWaitOthers');
  var __box=chBox();
  if(__box){
    ['chartCountryCalls','chartBoaByPort','chartBoaTrend','chartWaitBoa','chartWaitNon'].forEach(function(id){
      var el=document.getElementById(id);
      var cw=(el && el.clientWidth>80)?el.clientWidth:__box.w;
      chSlideFit(id, {w:cw, h:__box.h, availH:__box.h-150});
    });
  }
}

/* Re-fit the charts when the panel width changes (window resize, or the
   Port Wait tab becoming visible for the first time). */
if(typeof window!=='undefined' && !window.__chRO){
  window.__chRO=1;
  var chRe=function(){
    var h=document.getElementById('portCharts');
    if(!h || !h.offsetParent) return;
    if(Math.abs((h.clientWidth||0)-(window.__chLastW||0))<10) return;
    renderPortCharts();
  };
  window.addEventListener('resize', function(){
    clearTimeout(window.__chTimer);
    window.__chTimer=setTimeout(chRe, 200);
  });
  if(typeof ResizeObserver!=='undefined'){
    try{
      var ro=new ResizeObserver(function(){
        clearTimeout(window.__chTimer);
        window.__chTimer=setTimeout(chRe, 150);
      });
      var h0=document.getElementById('portCharts');
      if(h0) ro.observe(h0);
    }catch(e){}
  }
}
/* ═══════════════════════════════════════════════════════════════════
   LOGIN
   ═══════════════════════════════════════════════════════════════════ */
var LOGIN_PWD='CUL1234';
var LOGIN_REMEMBER_MS = 30*24*60*60*1000;
function loginRememberOk(){
  try{
    var exp = Number(localStorage.getItem('cul_auth_exp') || 0);
    if(exp > Date.now()) return true;
    if(exp) localStorage.removeItem('cul_auth_exp');
  }catch(e){}
  return sessionStorage.getItem('cul_auth') === '1';
}
function doLogin(){
  var v=document.getElementById('loginPwd').value.trim();
  if(v===LOGIN_PWD){
    var btn=document.querySelector('#loginOverlay button');
    if(btn){ btn.disabled=true; btn.textContent='Signing in…'; }
    var err=document.getElementById('loginErr');
    if(err) err.textContent='';
    var cb=document.getElementById('loginRemember');
    try{
      if(cb && cb.checked) localStorage.setItem('cul_auth_exp', String(Date.now()+LOGIN_REMEMBER_MS));
      else localStorage.removeItem('cul_auth_exp');
    }catch(e){}
    sessionStorage.setItem('cul_auth','1');
    // 先让按钮的 Signing in… 状态绘制出来，再跑同步的 init()（约 0.5s）
    var start=function(){
      var lo=document.getElementById('loginOverlay');
      if(lo) lo.classList.add('hidden');
      runInit();
      if(btn){ btn.disabled=false; btn.textContent='Sign In'; }
    };
    if(window.requestAnimationFrame) requestAnimationFrame(function(){ setTimeout(start,0); });
    else setTimeout(start,0);
  } else {
    document.getElementById('loginErr').textContent='Incorrect password';
    document.getElementById('loginPwd').value='';
  }
}
// Check if already authenticated this session — invoked at the END of the
// script (see bottom) so all top-level data (MAINT_RECORDS, TODAY_DATA, …)
// is assigned before init() runs. Running init() too early (parse time)
// left MAINT_RECORDS undefined on reload and broke the Maintenance view.

/* ═══════════════════════════════════════════════════════════════════
   Maintenance Rate (Vessel Schedule / Port Log 维护率)
   MAINT_DATA.records[] = {service, vessel, voyage, dir, operator,
      port, etd, plog('Y'/'N'), vsched(0/1)}
   Port Log 维护率 = plog=='Y' / total
   Vessel Schedule (Actual Schedule) 维护率 = vsched==1 ("Maintain timely") / total
   ═══════════════════════════════════════════════════════════════════ */
var MAINT_RECORDS = ((typeof MAINT_DATA !== 'undefined') && MAINT_DATA && MAINT_DATA.records) || [];
// 上游是否仍导出 Vessel Schedule(Maintain timely) 列; 2026-08 起该列停供时, vsched 相关统计显示 '—'
var VSCHED_AVAILABLE = !(MAINT_DATA && MAINT_DATA.vschedAvailable === false);
  document.getElementById('maintSourceTs').textContent = (MAINT_DATA && MAINT_DATA.sourceMtime) ? MAINT_DATA.sourceMtime : '—';
var maintOpFilter = 'CUL';      // 默认 CUL（用户要求）
var selMaintFrom = '', selMaintTo = '';

// ── Maintenance Vessel / Service multi-select filters (mirror Port Wait port filter) ──
var MAINT_FILTER_DEFS = {
  service: { btn:'maintServiceFilterBtn', dd:'maintServiceFilterDropdown', search:'maintServiceFilterSearchBox', lsKey:'cul_movement_maint_service', nullText:'All Services', field:'service' },
  vessel:  { btn:'maintVesselFilterBtn',  dd:'maintVesselFilterDropdown',  search:'maintVesselFilterSearchBox',  lsKey:'cul_movement_maint_vessel',  nullText:'All Vessels',  field:'vessel' }
};
var selMaintServiceFilter = null;  // null = all services
var selMaintVesselFilter  = null;  // null = all vessels

function getMaintFilterVal(which){ return which==='service' ? selMaintServiceFilter : selMaintVesselFilter; }
function setMaintFilterVal(which, v){ if(which==='service') selMaintServiceFilter = v; else selMaintVesselFilter = v; }

function buildMaintFilterDropdown(which){
  var def = MAINT_FILTER_DEFS[which];
  var dd = document.getElementById(def.dd);
  var values = {};
  MAINT_RECORDS.forEach(function(r){ var v=(r[def.field]||'').trim(); if(v) values[v]=true; });
  var sorted = Object.keys(values).sort();
  var sel = getMaintFilterVal(which);
  var kw = (document.getElementById(def.search) ? document.getElementById(def.search).value : '').toLowerCase();
  var html = '<div style="padding:2px 8px 6px;border-bottom:1px solid #e4ecf5;margin-bottom:4px;">';
  html += '<input type="text" id="'+def.search+'" placeholder="&#128269; Search..." value="'+kw+'" oninput="onMaintFilterSearchBox(\''+which+'\')" style="width:100%;padding:4px 8px;border:1px solid #c9d5e2;border-radius:4px;font-size:12px;box-sizing:border-box;">';
  html += '</div>';
  html += '<label style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;">';
  html += '<input type="checkbox" value="__all__" '+(sel===null?'checked':'')+' onchange="onMaintFilterAllChange(\''+which+'\',this)">';
  html += '<b>'+def.nullText+'</b></label>';
  sorted.forEach(function(v){
    var checked = sel===null || sel.indexOf(v)>=0;
    var match = !kw || v.toLowerCase().indexOf(kw)>=0;
    html += '<label data-v="'+v+'" style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;'+(match?'':'display:none;')+'">';
    html += '<input type="checkbox" value="'+v+'" '+(checked?'checked':'')+' onchange="onMaintFilterItemChange(\''+which+'\',this)">';
    html += v+'</label>';
  });
  dd.innerHTML = html;
  updateMaintFilterButton(which);
}

function onMaintFilterSearchBox(which){
  var def = MAINT_FILTER_DEFS[which];
  var kw = (document.getElementById(def.search).value||'').toLowerCase();
  document.querySelectorAll('#'+def.dd+' label[data-v]').forEach(function(lb){
    var v = lb.getAttribute('data-v');
    lb.style.display = (!kw || v.toLowerCase().indexOf(kw)>=0) ? 'flex' : 'none';
  });
}

function toggleMaintFilter(which){
  var def = MAINT_FILTER_DEFS[which];
  var dd = document.getElementById(def.dd);
  if(!dd.classList.contains('open')){ buildMaintFilterDropdown(which); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){ if(d!==dd) d.classList.remove('open'); });
}
function toggleMaintServiceFilter(){ toggleMaintFilter('service'); }
function toggleMaintVesselFilter(){ toggleMaintFilter('vessel'); }

function updateMaintFilterButton(which){
  var def = MAINT_FILTER_DEFS[which];
  var checks = document.querySelectorAll('#'+def.dd+' input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){ total++; if(cb.checked) sel.push(cb.value); });
  var btn = document.getElementById(def.btn);
  if(sel.length===total){ btn.textContent = def.nullText; btn.classList.remove('has-selection'); }
  else { btn.textContent = sel.length + ' selected'; btn.classList.add('has-selection'); }
}

function applyMaintFilterFromDOM(which){
  var def = MAINT_FILTER_DEFS[which];
  var allCb = document.querySelector('#'+def.dd+' input[value="__all__"]');
  var checks = document.querySelectorAll('#'+def.dd+' input[type=checkbox]:not([value="__all__"])');
  var total=0, sel=[];
  checks.forEach(function(cb){ total++; if(cb.checked) sel.push(cb.value); });
  if(sel.length===total){ setMaintFilterVal(which, null); if(allCb) allCb.checked=true; }
  else { setMaintFilterVal(which, sel); if(allCb) allCb.checked=false; }
  updateMaintFilterButton(which);
  saveMaintFilter(which);
  renderMaint();
}

function onMaintFilterAllChange(which, allCb){
  var def = MAINT_FILTER_DEFS[which];
  var checks = document.querySelectorAll('#'+def.dd+' input[type=checkbox]:not([value="__all__"])');
  checks.forEach(function(cb){ cb.checked = allCb.checked; });
  if(allCb.checked){ setMaintFilterVal(which, null); }
  else { setMaintFilterVal(which, []); }
  updateMaintFilterButton(which);
  saveMaintFilter(which);
  renderMaint();
}

function onMaintFilterItemChange(which, cb){
  applyMaintFilterFromDOM(which);
}

// ── Maintenance Port filter (mirrors Port Wait: checkbox dropdown + free-text search) ──
var selMaintPortFilter = null;  // null = show all ports
var selMaintPortSearch = '';    // free-text port search (AND with checkbox filter)

function onMaintPortSearch(){
  selMaintPortSearch = (document.getElementById('maintPortSearch').value || '').trim();
  renderMaint();
}

function buildMaintPortFilterDropdown(){
  var dd = document.getElementById('maintPortFilterDropdown');
  var allPorts = {};
  MAINT_RECORDS.forEach(function(r){ var p = (r.port || '').trim(); if(p) allPorts[p] = true; });
  var sorted = Object.keys(allPorts).sort();
  var kw = (document.getElementById('maintPortFilterSearchBox') ? document.getElementById('maintPortFilterSearchBox').value : '').toLowerCase();
  var html = '<div style="padding:2px 8px 6px;border-bottom:1px solid #e4ecf5;margin-bottom:4px;">';
  html += '<input type="text" id="maintPortFilterSearchBox" placeholder="&#128269; Search ports..." value="'+kw+'" oninput="onMaintPortFilterSearchBox()" style="width:100%;padding:4px 8px;border:1px solid #c9d5e2;border-radius:4px;font-size:12px;box-sizing:border-box;">';
  html += '</div>';
  html += '<label style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;">';
  html += '<input type="checkbox" value="__all__" '+(selMaintPortFilter===null?'checked':'')+' onchange="onMaintPortFilterAllChange(this)">';
  html += '<b>All Ports</b></label>';
  sorted.forEach(function(p){
    var checked = selMaintPortFilter===null || selMaintPortFilter.indexOf(p)>=0;
    var match = !kw || p.toLowerCase().indexOf(kw)>=0;
    html += '<label data-p="'+p+'" style="display:flex;align-items:center;gap:6px;padding:4px 8px;cursor:pointer;white-space:nowrap;'+(match?'':'display:none;')+'">';
    html += '<input type="checkbox" value="'+p+'" '+(checked?'checked':'')+' onchange="onMaintPortFilterItemChange(this)">';
    html += p+'</label>';
  });
  dd.innerHTML = html;
  updateMaintPortFilterButton();
}

function onMaintPortFilterSearchBox(){
  var kw = (document.getElementById('maintPortFilterSearchBox').value || '').toLowerCase();
  document.querySelectorAll('#maintPortFilterDropdown label[data-p]').forEach(function(lb){
    var p = lb.getAttribute('data-p');
    lb.style.display = (!kw || p.toLowerCase().indexOf(kw)>=0) ? 'flex' : 'none';
  });
}

function toggleMaintPortFilter(){
  var dd = document.getElementById('maintPortFilterDropdown');
  if(!dd.classList.contains('open')){ buildMaintPortFilterDropdown(); dd.classList.add('open'); }
  else dd.classList.remove('open');
  document.querySelectorAll('.filter-dropdown').forEach(function(d){ if(d!==dd) d.classList.remove('open'); });
}

function updateMaintPortFilterButton(){
  var checks = document.querySelectorAll('#maintPortFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total = 0, sel = [];
  checks.forEach(function(cb){ total++; if(cb.checked) sel.push(cb.value); });
  var btn = document.getElementById('maintPortFilterBtn');
  if(sel.length === total){ btn.textContent = 'All Ports'; btn.classList.remove('has-selection'); }
  else { btn.textContent = sel.length + ' of ' + total + ' ports'; btn.classList.add('has-selection'); }
}

function applyMaintPortFilterFromDOM(){
  var allCb = document.querySelector('#maintPortFilterDropdown input[value="__all__"]');
  var checks = document.querySelectorAll('#maintPortFilterDropdown input[type=checkbox]:not([value="__all__"])');
  var total = 0, sel = [];
  checks.forEach(function(cb){ total++; if(cb.checked) sel.push(cb.value); });
  if(sel.length === total){ selMaintPortFilter = null; if(allCb) allCb.checked = true; }
  else { selMaintPortFilter = sel; if(allCb) allCb.checked = false; }
  updateMaintPortFilterButton();
  renderMaint();
}

function onMaintPortFilterAllChange(allCb){
  var checks = document.querySelectorAll('#maintPortFilterDropdown input[type=checkbox]:not([value="__all__"])');
  checks.forEach(function(cb){ cb.checked = allCb.checked; });
  selMaintPortFilter = allCb.checked ? null : [];
  updateMaintPortFilterButton();
  renderMaint();
}

function onMaintPortFilterItemChange(cb){
  applyMaintPortFilterFromDOM();
}

function saveMaintFilter(which){
  var def = MAINT_FILTER_DEFS[which];
  try { localStorage.setItem(def.lsKey, JSON.stringify(getMaintFilterVal(which))); } catch(e){}
}
function loadMaintFilter(which){
  var def = MAINT_FILTER_DEFS[which];
  if(!MAINT_RECORDS) return;
  try {
    var raw = localStorage.getItem(def.lsKey);
    if(raw === null) return;
    var v = JSON.parse(raw);
    var avail = {};
    MAINT_RECORDS.forEach(function(r){ var x=(r[def.field]||'').trim(); if(x) avail[x]=true; });
    if(v === null){ setMaintFilterVal(which, null); }
    else if(Array.isArray(v)){
      var cleaned = v.filter(function(x){ return avail[x]; });
      setMaintFilterVal(which, cleaned.length ? cleaned : []);
    } else { setMaintFilterVal(which, null); }
  } catch(e){ setMaintFilterVal(which, null); }
}
function refreshMaintFilterButtons(){
  ['service','vessel'].forEach(function(which){
    var def = MAINT_FILTER_DEFS[which];
    var sel = getMaintFilterVal(which);
    var btn = document.getElementById(def.btn);
    if(sel === null){ btn.textContent = def.nullText; btn.classList.remove('has-selection'); }
    else { btn.textContent = sel.length + ' selected'; btn.classList.add('has-selection'); }
  });
}

function maintFiltered(){
  var f = selMaintFrom || '', t = selMaintTo || '';
  return MAINT_RECORDS.filter(function(r){
    if(maintOpFilter && maintOpFilter !== 'ALL' && r.operator !== maintOpFilter) return false;
    var e = r.etd || '';
    if(f && e && e < f) return false;
    if(t && e && e > t) return false;
    if(selMaintServiceFilter && selMaintServiceFilter.indexOf((r.service||'').trim()) < 0) return false;
    if(selMaintVesselFilter && selMaintVesselFilter.indexOf((r.vessel||'').trim()) < 0) return false;
    var _mp = (r.port || '').trim();
    if(selMaintPortFilter && selMaintPortFilter.indexOf(_mp) < 0) return false;
    if(selMaintPortSearch && _mp.toLowerCase().indexOf(selMaintPortSearch.toLowerCase()) < 0) return false;
    return true;
  });
}
function maintPct(n, d){ return d > 0 ? (n / d * 100) : 0; }
function maintRateCls(r){ return r >= 80 ? 'rate-good' : (r >= 50 ? 'rate-mid' : 'rate-bad'); }
function maintRateCell(pct){ return '<td class="num ' + maintRateCls(pct) + '">' + pct.toFixed(1) + '%</td>'; }
function maintNumCell(v){ return '<td class="num">' + v + '</td>'; }

function renderMaintChips(recs){
  var total = recs.length, plog = 0, vs = 0;
  recs.forEach(function(r){ if(r.plog === 'Y') plog++; if(r.vsched === 1) vs++; });
  var plogPct = maintPct(plog, total), vsPct = maintPct(vs, total);
  var plogNo = total - plog, vsNo = total - vs;
  document.getElementById('maintChipTotal').textContent = total.toLocaleString();
  document.getElementById('maintChipPortLog').textContent = plog.toLocaleString() + ' (' + plogPct.toFixed(1) + '%)';
  document.getElementById('maintChipPortLogNo').textContent = plogNo.toLocaleString() + ' (' + maintPct(plogNo, total).toFixed(1) + '%)';
  document.getElementById('maintChipVSched').textContent = VSCHED_AVAILABLE
    ? vs.toLocaleString() + ' (' + vsPct.toFixed(1) + '%)' : '— (column discontinued)';
  document.getElementById('maintChipVSchedNo').textContent = VSCHED_AVAILABLE
    ? vsNo.toLocaleString() + ' (' + maintPct(vsNo, total).toFixed(1) + '%)' : '—';
  document.getElementById('statMaint').textContent = total.toLocaleString() + ' calls';
}

function maintPortId(port){ return 'maintPortDetail-' + String(port).replace(/[^A-Za-z0-9_-]/g,'_'); }

function buildMaintDetailBlocks(g){
  // Show ALL calls for this port, with Port Log / Vessel Sched status per row
  var arr = g.all.slice().sort(function(a,b){
    return (a.etd||'').localeCompare(b.etd||'') || (a.service||'').localeCompare(b.service||'') || (a.vessel||'').localeCompare(b.vessel||'');
  });
  var h = '<div style="font-size:11px;font-weight:600;color:#1F4E79;margin:8px 0 2px;">All calls (' + arr.length + ') &mdash; ' +
    'Port Log: <b style="color:#2E7D32;">Y</b> maintained / <b style="color:#C0392B;">N</b> not maintained; ' +
    (VSCHED_AVAILABLE
      ? 'Vessel Sched: <b style="color:#2E7D32;">Maintain timely</b> / <b style="color:#C0392B;">Not maintained</b>'
      : 'Vessel Sched: <b style="color:#8a9bb0;">&mdash; column discontinued (no longer exported upstream)</b>') + '</div>' +
    '<table style="width:100%;border-collapse:collapse;font-size:11px;margin:2px 0 8px;">' +
    '<thead><tr style="background:#e8eff6;color:#1F4E79;"><th style="padding:3px 6px;text-align:left;">Service</th><th style="padding:3px 6px;text-align:left;">Vessel</th><th style="padding:3px 6px;text-align:left;">Voyage</th><th style="padding:3px 6px;text-align:left;">Dir</th><th style="padding:3px 6px;text-align:left;">Operator</th><th style="padding:3px 6px;text-align:left;">Port</th><th style="padding:3px 6px;text-align:left;">ETD</th><th style="padding:3px 6px;text-align:left;">Port Log</th><th style="padding:3px 6px;text-align:left;">Vessel Sched</th></tr></thead><tbody>';
  arr.forEach(function(r, i){
    var bg = (i % 2 === 0) ? '' : ' style="background:#f0f6fc;"';
    var plogCls = (r.plog === 'Y') ? 'color:#2E7D32;' : 'color:#C0392B;font-weight:600;';
    var vsCls   = !VSCHED_AVAILABLE ? 'color:#8a9bb0;' : ((r.vsched === 1) ? 'color:#2E7D32;' : 'color:#C0392B;font-weight:600;');
    h += '<tr' + bg + '>' +
      '<td style="padding:3px 6px;">' + (r.service||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.vessel||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.voyage||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.dir||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.operator||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.port||'') + '</td>' +
      '<td style="padding:3px 6px;">' + (r.etd||'') + '</td>' +
      '<td style="padding:3px 6px;' + plogCls + '">' + (r.plog==='Y' ? 'Y' : 'N') + '</td>' +
      '<td style="padding:3px 6px;' + vsCls + '">' + (!VSCHED_AVAILABLE ? '—' : (r.vsched===1 ? 'Maintain timely' : 'Not maintained')) + '</td></tr>';
  });
  return h + '</tbody></table>';
}

function toggleMaintPort(port){
  var row = document.getElementById(maintPortId(port));
  if(!row) return;
  var open = (row.style.display === 'none');
  row.style.display = open ? '' : 'none';
  var tr = row.previousElementSibling;
  if(tr){ var sp = tr.querySelector('.maint-toggle-arrow'); if(sp) sp.innerHTML = open ? '&#9652;' : '&#9656;'; }
}

function expandAllMaintPort(){
  document.querySelectorAll('#maintPortTbody tr.detail-wrap').forEach(function(row){
    row.style.display = '';
    var sp = row.previousElementSibling ? row.previousElementSibling.querySelector('.maint-toggle-arrow') : null;
    if(sp) sp.innerHTML = '&#9652;';
  });
}
function collapseAllMaintPort(){
  document.querySelectorAll('#maintPortTbody tr.detail-wrap').forEach(function(row){
    row.style.display = 'none';
    var sp = row.previousElementSibling ? row.previousElementSibling.querySelector('.maint-toggle-arrow') : null;
    if(sp) sp.innerHTML = '&#9656;';
  });
}

function renderMaintByPort(){
  var recs = maintFiltered();
  var groups = {};
  recs.forEach(function(r){
    var k = r.port || '(blank)';
    if(!groups[k]) groups[k] = {key:k, calls:0, plog:0, vs:0, unmaintained:[], all:[]};
    var g = groups[k];
    g.calls++;
    g.all.push(r);
    if(r.plog === 'Y') g.plog++;
    if(r.vsched === 1) g.vs++;
    if(r.plog !== 'Y' || (VSCHED_AVAILABLE && r.vsched !== 1)) g.unmaintained.push(r);
  });
  var rows = Object.keys(groups).map(function(k){ return groups[k]; });
  rows.sort(function(a,b){ return b.calls - a.calls; });

  document.getElementById('maintPortThead').innerHTML =
    '<tr><th></th><th>Port</th><th class="num">Calls</th><th class="num">Port Log Maint</th>' +
    '<th class="num">Port Log Rate</th><th class="num">Vessel Sched Maint</th><th class="num">Vessel Sched Rate</th><th class="num">Unmaintained</th></tr>';

  var tbody = document.getElementById('maintPortTbody');
  if(!rows.length){
    tbody.innerHTML = '<tr><td colspan="8" style="text-align:center;color:#8a9bb0;padding:14px;">No data for current filters.</td></tr>';
    return;
  }
  var html = '';
  rows.forEach(function(g, i){
    var plogPct = maintPct(g.plog, g.calls), vsPct = maintPct(g.vs, g.calls);
    var styleAttr = (i % 2 === 0) ? 'background:#EBF3FB;' : '';
    var hasDetail = g.calls > 0;
    if(hasDetail) styleAttr += 'cursor:pointer;';
    var bg = styleAttr ? ' style="' + styleAttr + '"' : '';
    var arrow = hasDetail ? '<span class="maint-toggle-arrow" style="color:#1F4E79;">&#9656;</span>' : '';
    var click = hasDetail ? ' onclick="toggleMaintPort(\'' + String(g.key).replace(/'/g,"\\'") + '\')"' : '';
    html += '<tr' + bg + click + '>' +
      '<td style="text-align:center;width:24px;">' + arrow + '</td>' +
      '<td>' + g.key + '</td>' +
      maintNumCell(g.calls) + maintNumCell(g.plog) + maintRateCell(plogPct) +
      (VSCHED_AVAILABLE ? maintNumCell(g.vs) + maintRateCell(vsPct)
                        : '<td class="num" style="color:#8a9bb0;">—</td><td class="num" style="color:#8a9bb0;">—</td>') +
      maintNumCell(g.unmaintained.length) + '</tr>';
    if(hasDetail){
      html += '<tr class="detail-wrap" id="' + maintPortId(g.key) + '" style="display:none;"><td colspan="8" style="padding:4px 8px 4px 28px;background:#fafcff;">' +
        buildMaintDetailBlocks(g) + '</td></tr>';
    }
  });
  tbody.innerHTML = html;
}

// ── Per-Port Maintenance Rate (dedicated rate summary) ──────────────────
var maintRateSort = {key:'plogRate', dir:1};  // default: Port Log Rate ascending (worst first)

function maintRateBar(pct){
  var cls = maintRateCls(pct);
  var color = pct >= 80 ? '#2e8b57' : (pct >= 50 ? '#e67e22' : '#c0392b');
  var w = Math.max(1, Math.min(100, pct));
  return '<td class="num ' + cls + '">' +
    '<div style="display:inline-block;width:72px;height:8px;background:#e9eef3;border-radius:4px;vertical-align:middle;overflow:hidden;margin-right:7px;">' +
    '<div style="height:100%;width:' + w + '%;background:' + color + ';"></div></div>' +
    pct.toFixed(1) + '%</td>';
}

function maintRateSortTable(key){
  if(maintRateSort.key === key){ maintRateSort.dir = -maintRateSort.dir; }
  else { maintRateSort.key = key; maintRateSort.dir = (key === 'port') ? 1 : -1; }
  renderMaintPortRate();
}

function renderMaintPortRate(){
  var recs = maintFiltered();
  var groups = {};
  recs.forEach(function(r){
    var k = r.port || '(blank)';
    if(!groups[k]) groups[k] = {key:k, calls:0, plog:0, vs:0};
    groups[k].calls++;
    if(r.plog === 'Y') groups[k].plog++;
    if(r.vsched === 1) groups[k].vs++;
  });
  var rows = Object.keys(groups).map(function(k){
    var g = groups[k];
    return {key:k, calls:g.calls, plog:g.plog, vs:g.vs,
            plogRate: maintPct(g.plog, g.calls), vsRate: maintPct(g.vs, g.calls)};
  });
  var s = maintRateSort;
  rows.sort(function(a,b){
    if(s.key === 'port'){ var va=a.key, vb=b.key; return (va<vb?-1:va>vb?1:0)*s.dir; }
    var va = a[s.key], vb = b[s.key];
    return (va<vb?-1:va>vb?1:0)*s.dir;
  });

  var arrow = function(col){ return s.key === col ? (s.dir > 0 ? ' ▲' : ' ▼') : ''; };
  document.getElementById('maintRateThead').innerHTML =
    '<tr>' +
    '<th onclick="maintRateSortTable(\'port\')">Port' + arrow('port') + '</th>' +
    '<th class="num" onclick="maintRateSortTable(\'calls\')">Calls' + arrow('calls') + '</th>' +
    '<th class="num" onclick="maintRateSortTable(\'plogRate\')">Port Log Rate' + arrow('plogRate') + '</th>' +
    '<th class="num" onclick="maintRateSortTable(\'vsRate\')">Vessel Sched Rate' + arrow('vsRate') + '</th>' +
    '</tr>';

  var tbody = document.getElementById('maintRateTbody');
  if(!rows.length){
    tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;color:#8a9bb0;padding:14px;">No data for current filters.</td></tr>';
    return;
  }
  var html = '';
  rows.forEach(function(g, i){
    var bg = (i % 2 === 0) ? ' style="background:#EBF3FB;"' : '';
    html += '<tr' + bg + '>' +
      '<td>' + g.key + '</td>' +
      maintNumCell(g.calls) +
      maintRateBar(g.plogRate) +
      (VSCHED_AVAILABLE ? maintRateBar(g.vsRate) : '<td class="num" style="color:#8a9bb0;">—</td>') + '</tr>';
  });
  tbody.innerHTML = html;
}

/* ══════════════════════════════════════════════════════════════
   AGENT / OP DIRECTORY — one page for every port's contacts.
   The two Maintenance unmaintained tables show only the primary
   contact; "+N more" jumps here with that port pre-selected.
   ══════════════════════════════════════════════════════════════ */
var AGENT_SRC_COLOR = {'Owner Rep':'#1F4E79','General Agent':'#B26B00',
                       'Cargo Agent':'#6B3FA0','Sub Agent':'#0B6B5E'};
function agentPorts(){
  return Object.keys(typeof AGENT_BY_PORT !== 'undefined' ? AGENT_BY_PORT : {}).sort();
}
function primaryAgent(port){
  var list = (typeof AGENT_BY_PORT !== 'undefined' && AGENT_BY_PORT[port]) || [];
  if(!list.length) return null;
  for(var i=0;i<list.length;i++){ if(list[i].src === 'Owner Rep') return list[i]; }
  return list[0];
}
function agentBadge(src){
  if(!src) return '';
  return ' <span style="display:inline-block;padding:0 5px;border-radius:3px;font-size:9px;color:#fff;background:' +
         (AGENT_SRC_COLOR[src] || '#8a9bb0') + ';">' + escapeHtml(src) + '</span>';
}
function agentContactRow(c){
  var tel = [];
  if(c.tel)    tel.push('T: ' + escapeHtml(c.tel));
  if(c.mobile) tel.push('M: ' + escapeHtml(c.mobile));
  return '<tr>' +
    '<td style="text-align:left;"><b>' + escapeHtml(c.name||'') + '</b>' + agentBadge(c.src) + '</td>' +
    '<td style="text-align:left;color:#5a6b80;font-size:11px;">' + escapeHtml(c.desig||'') + '</td>' +
    '<td style="text-align:left;">' + (c.email
        ? '<a href="mailto:' + escapeHtml(c.email) + '" style="color:#1F4E79;">' + escapeHtml(c.email) + '</a>'
        : '<span style="color:#c3ccd8;">—</span>') + '</td>' +
    '<td style="text-align:left;">' + (tel.length ? tel.join('<br>') : '<span style="color:#c3ccd8;">—</span>') + '</td>' +
    '</tr>';
}
function renderAgentDirectory(){
  var box = document.getElementById('agentCards'); if(!box) return;
  var sel = document.getElementById('agentPortFilter');
  var port = sel ? sel.value : 'ALL';
  var qEl = document.getElementById('agentSearch');
  var q = ((qEl && qEl.value) || '').trim().toLowerCase();
  var all = agentPorts(), total = 0;
  all.forEach(function(p){ total += (AGENT_BY_PORT[p] || []).length; });
  var html = '', shownContacts = 0;
  all.forEach(function(p){
    if(port !== 'ALL' && p !== port) return;
    var hitPort = !!q && p.toLowerCase().indexOf(q) !== -1;
    var list = (AGENT_BY_PORT[p] || []).filter(function(c){
      if(!q || hitPort) return true;
      return [c.name,c.desig,c.src,c.email,c.tel,c.mobile].join(' ').toLowerCase().indexOf(q) !== -1;
    });
    if(!list.length) return;
    shownContacts += list.length;
    html += '<div id="agentCard-' + escapeHtml(p) + '" style="background:#fff;border:1px solid #dfe7f1;border-radius:8px;margin:14px 0;overflow:hidden;">' +
      '<div style="background:#EBF3FB;padding:8px 14px;font-weight:700;color:#1F4E79;font-size:13px;">' +
        '&#128205; ' + escapeHtml(p) +
        ' <span style="font-weight:400;color:#6B7A8C;font-size:11px;">' + list.length +
        ' contact' + (list.length === 1 ? '' : 's') + '</span></div>' +
      '<div style="overflow-x:auto;"><table style="min-width:auto;margin:0;font-size:11.5px;">' +
        '<thead><tr>' +
          '<th style="position:static;text-align:left;">Name</th>' +
          '<th style="position:static;text-align:left;">Role / Designation</th>' +
          '<th style="position:static;text-align:left;">Email</th>' +
          '<th style="position:static;text-align:left;">Tel / Mobile</th>' +
        '</tr></thead><tbody>' + list.map(agentContactRow).join('') + '</tbody></table></div></div>';
  });
  box.innerHTML = html || '<div style="padding:26px;text-align:center;color:#8a9bb0;font-size:12px;">No contacts match the current filter.</div>';
  var e;
  if((e = document.getElementById('agentChipPorts')))    e.textContent = all.length;
  if((e = document.getElementById('agentChipContacts'))) e.textContent = total;
  if((e = document.getElementById('agentChipShowing')))  e.textContent = shownContacts;
}
function initAgentView(){
  var sel = document.getElementById('agentPortFilter'); if(!sel) return;
  var all = agentPorts();
  sel.innerHTML = '<option value="ALL">All Ports (' + all.length + ')</option>' +
    all.map(function(p){
      return '<option value="' + escapeHtml(p) + '">' + escapeHtml(p) +
             ' (' + (AGENT_BY_PORT[p] || []).length + ')</option>';
    }).join('');
  renderAgentDirectory();
}
function onAgentFilterChange(){ renderAgentDirectory(); }
function clearAgentFilter(){
  var s = document.getElementById('agentPortFilter'); if(s) s.value = 'ALL';
  var q = document.getElementById('agentSearch');     if(q) q.value = '';
  renderAgentDirectory();
}
// Called by the "+N more" link in the two Maintenance tables.
function openAgentPort(port){
  var s = document.getElementById('agentPortFilter'); if(s) s.value = port;
  var q = document.getElementById('agentSearch');     if(q) q.value = '';
  var btn = document.querySelector('.tab-btn[data-tab="agentView"]');
  if(btn) switchTab('agentView', btn);
  renderAgentDirectory();
  var card = document.getElementById('agentCard-' + port);
  if(card && card.scrollIntoView) card.scrollIntoView({block:'start'});
}

var maintSort = { plogNo: {key:'etd', dir:1}, vsNo: {key:'etd', dir:1} };

function maintSortTable(which, key){
  var st = maintSort[which];
  if(st.key === key){ st.dir = -st.dir; } else { st.key = key; st.dir = 1; }
  renderMaintUnmaintained();
}

function renderMaintUnmaintained(){
  var recs = maintFiltered();
  var plogNo = [], vsNo = [];
  recs.forEach(function(r){
    if(r.plog !== 'Y') plogNo.push(r);
    if(VSCHED_AVAILABLE && r.vsched !== 1) vsNo.push(r);
  });

  // Search filters (match any text column, case-insensitive)
  var qPlog = (document.getElementById('maintPlogNoSearch').value || '').trim().toLowerCase();
  var qVs   = (document.getElementById('maintVsNoSearch').value || '').trim().toLowerCase();
  // AGENT_BY_PORT is fixed for the page's lifetime, so cache the flattened text
  // per port — sorting 24.9k rows would otherwise rebuild it ~350k times.
  var _apCache = {};
  function apOf(port){
    if(!_apCache[port]) _apCache[port] = maintAgentParts(port);
    return _apCache[port];
  }
  function match(r, q){
    if(!q) return true;
    var hit = ['service','vessel','voyage','dir','operator','port','etd'].some(function(k){
      return String(r[k]||'').toLowerCase().indexOf(q) !== -1;
    });
    if(hit) return true;
    // 也能按代理姓名/邮箱搜 —— 追 Port Log 时经常是「找某个人负责的所有港口」
    return (AGENT_BY_PORT[r.port] || []).some(function(c){
      return ((c.name||'') + ' ' + (c.desig||'') + ' ' + (c.email||'')).toLowerCase().indexOf(q) !== -1;
    });
  }
  if(qPlog) plogNo = plogNo.filter(function(r){ return match(r, qPlog); });
  if(qVs)   vsNo   = vsNo.filter(function(r){ return match(r, qVs); });

  // Sort by current column/direction. The three agent columns have no
  // counterpart on the record itself, so sort on the first contact's text.
  var AGENT_SORT_KEY = {agent:'agent', agentmail:'email', agenttel:'tel'};
  function sortArr(arr, st){
    var sk = AGENT_SORT_KEY[st.key];
    arr.sort(function(a,b){
      var va = sk ? (apOf(a.port)[sk].split('\n')[0] || '') : String(a[st.key]||'');
      var vb = sk ? (apOf(b.port)[sk].split('\n')[0] || '') : String(b[st.key]||'');
      return va.localeCompare(vb, 'zh', {numeric:true}) * st.dir;
    });
  }
  sortArr(plogNo, maintSort.plogNo);
  sortArr(vsNo, maintSort.vsNo);

  // Agent contact info is 3 separate columns (2026-08-31): name+role / email /
  // tel. Two sources are merged into one list — the owner's own representative
  // (Owner Rep) and the local agent's operations staff (General Agent /
  // Cargo Agent) — so the src badge matters.
  var COLS = [['service','Service'],['vessel','Vessel'],['voyage','Voyage'],['dir','Dir'],
              ['operator','Operator'],['port','Port'],['etd','ETD'],
              ['agent','Agent / OP'],['agentmail','Email'],['agenttel','Tel / Mobile']];
  var SRC_COLOR = {'Owner Rep':'#1F4E79','General Agent':'#B26B00',
                   'Cargo Agent':'#6B3FA0','Sub Agent':'#0B6B5E'};
  function agentLine(c){
    var badge = agentBadge(c.src || '');
    var tel = [];
    if(c.tel)    tel.push('T: ' + escapeHtml(c.tel));
    if(c.mobile) tel.push('M: ' + escapeHtml(c.mobile));
    return {
      name : '<b>' + escapeHtml(c.name||'') + '</b>' + badge +
             (c.desig ? '<div style="color:#8a9bb0;font-size:10px;line-height:1.3;">'
                        + escapeHtml(c.desig) + '</div>' : ''),
      email: c.email
               ? '<a href="mailto:' + escapeHtml(c.email) + '" style="color:#1F4E79;">'
                 + escapeHtml(c.email) + '</a>'
               : '<span style="color:#c3ccd8;">—</span>',
      tel  : tel.length ? tel.join('<br>') : '<span style="color:#c3ccd8;">—</span>'
    };
  }
  // 2026-11-12: one contact per port. The full list lives on the Agent / OP
  // tab; a "+N more" link jumps there with this port selected, so identical
  // ports show exactly one agent line in BOTH unmaintained tables.
  function agentCellHtml(port, part){
    var list = (AGENT_BY_PORT[port] || []);
    if(!list.length) return '<td style="color:#8a9bb0;font-size:11px;">—</td>';
    var line = agentLine(primaryAgent(port));
    var more = (list.length > 1 && part === 'name')
      ? '<div style="margin-top:3px;"><a href="javascript:void(0)" data-port="' + escapeHtml(port) +
        '" onclick="openAgentPort(this.dataset.port)" style="font-size:10px;color:#2E75B6;text-decoration:underline;">' +
        '+' + (list.length - 1) + ' more &#8594;</a></div>'
      : '';
    return '<td style="font-size:11px;vertical-align:top;line-height:1.35;">' + line[part] + more + '</td>';
  }
  function headHtml(which){
    var st = maintSort[which], h = '<tr>';
    COLS.forEach(function(c){
      var arrow = (st.key === c[0]) ? (st.dir === 1 ? ' &#9650;' : ' &#9660;') : '';
      h += '<th style="cursor:pointer;white-space:nowrap;user-select:none;" onclick="maintSortTable(\'' + which + '\',\'' + c[0] + '\')">' + c[1] + arrow + '</th>';
    });
    h += '<th>Status</th></tr>';
    return h;
  }
  document.getElementById('maintPlogNoThead').innerHTML = headHtml('plogNo');
  document.getElementById('maintVsNoThead').innerHTML = headHtml('vsNo');

  function rowsHtml(arr, statusTxt, isFiltered){
    if(!arr.length){
      var msg = isFiltered
        ? 'No rows match the current search filter.'
        : 'All maintained &#8212; no unmaintained calls for current filters.';
      return '<tr><td colspan="11" style="text-align:center;color:#8a9bb0;padding:12px;">' + msg + '</td></tr>';
    }
    var h = '';
    arr.forEach(function(r, i){
      var bg = (i % 2 === 0) ? ' style="background:#fdf2f2;"' : '';
      h += '<tr' + bg + '>' +
        '<td>' + (r.service||'') + '</td>' +
        '<td>' + (r.vessel||'') + '</td>' +
        '<td>' + (r.voyage||'') + '</td>' +
        '<td>' + (r.dir||'') + '</td>' +
        '<td>' + (r.operator||'') + '</td>' +
        '<td>' + (r.port||'') + '</td>' +
        '<td>' + (r.etd||'') + '</td>' +
        agentCellHtml(r.port, 'name') +
        agentCellHtml(r.port, 'email') +
        agentCellHtml(r.port, 'tel') +
        '<td style="color:#C0392B;font-weight:600;">' + statusTxt + '</td></tr>';
    });
    return h;
  }
  document.getElementById('maintPlogNoTbody').innerHTML = rowsHtml(plogNo, 'N', !!qPlog);
  document.getElementById('maintVsNoTbody').innerHTML = VSCHED_AVAILABLE
    ? rowsHtml(vsNo, 'Not maintained', !!qVs)
    : '<tr><td colspan="11" style="text-align:center;color:#8a9bb0;padding:12px;">Vessel Schedule column discontinued (no longer exported since 2026-08); “Not maintained” cannot be counted.</td></tr>';
  document.getElementById('maintPlogNoCount').textContent = '(' + plogNo.length.toLocaleString() + ' calls)';
  document.getElementById('maintVsNoCount').textContent = VSCHED_AVAILABLE ? '(' + vsNo.length.toLocaleString() + ' calls)' : '—';
}

function renderMaintMonth(){
  var recs = maintFiltered();
  var byMonth = {};
  recs.forEach(function(r){
    var m = (r.etd || '').substring(0,7);
    if(!m) return;
    if(!byMonth[m]) byMonth[m] = {month:m, calls:0, plog:0, vs:0};
    var g = byMonth[m];
    g.calls++;
    if(r.plog === 'Y') g.plog++;
    if(r.vsched === 1) g.vs++;
  });
  var months = Object.keys(byMonth).sort();

  var barsHtml = '';
  months.forEach(function(m){
    var g = byMonth[m];
    var plogPct = maintPct(g.plog, g.calls), vsPct = maintPct(g.vs, g.calls);
    barsHtml +=
      '<div style="font-size:11px;font-weight:600;color:#555;margin-top:2px;">' + m + ' <span style="color:#8a9bb0;font-weight:400;">(' + g.calls + ' calls)</span></div>' +
      '<div style="display:flex;align-items:center;gap:6px;margin:2px 0;">' +
        '<span style="display:inline-block;width:92px;font-size:10px;color:#1F4E79;text-align:right;">Port Log</span>' +
        '<div style="flex:1;background:#eef2f7;border-radius:3px;height:14px;overflow:hidden;"><div style="width:' + plogPct.toFixed(1) + '%;background:#2E75B6;height:100%;"></div></div>' +
        '<span style="width:50px;font-size:10px;color:#2E75B6;">' + plogPct.toFixed(1) + '%</span></div>' +
      (VSCHED_AVAILABLE
        ? '<div style="display:flex;align-items:center;gap:6px;margin:2px 0 6px;">' +
          '<span style="display:inline-block;width:92px;font-size:10px;color:#C55A11;text-align:right;">Vessel Sched</span>' +
          '<div style="flex:1;background:#eef2f7;border-radius:3px;height:14px;overflow:hidden;"><div style="width:' + vsPct.toFixed(1) + '%;background:#ED7D31;height:100%;"></div></div>' +
          '<span style="width:50px;font-size:10px;color:#C55A11;">' + vsPct.toFixed(1) + '%</span></div>'
        : '');
  });
  document.getElementById('maintMonthBars').innerHTML = barsHtml ||
    '<div style="color:#8a9bb0;font-size:11px;">No data for current filters.</div>';

  document.getElementById('maintMonthThead').innerHTML =
    '<tr><th>Month</th><th class="num">Calls</th><th class="num">Port Log Rate</th><th class="num">Vessel Sched Rate</th></tr>';
  var tbody = document.getElementById('maintMonthTbody');
  if(!months.length){
    tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;color:#8a9bb0;padding:14px;">No data for current filters.</td></tr>';
    return;
  }
  var html = '';
  months.forEach(function(m, i){
    var g = byMonth[m];
    var plogPct = maintPct(g.plog, g.calls), vsPct = maintPct(g.vs, g.calls);
    var bg = (i % 2 === 0) ? ' style="background:#EBF3FB;"' : '';
    html += '<tr' + bg + '><td>' + m + '</td>' + maintNumCell(g.calls) + maintRateCell(plogPct) +
      (VSCHED_AVAILABLE ? maintRateCell(vsPct) : '<td class="num" style="color:#8a9bb0;">—</td>') + '</tr>';
  });
  tbody.innerHTML = html;
}

function renderMaint(){
  renderMaintChips(maintFiltered());
  renderMaintPortRate();
  renderMaintByPort();
  renderMaintUnmaintained();
  renderMaintMonth();
}

function onMaintChange(){
  maintOpFilter = document.getElementById('maintOpFilter').value || 'ALL';
  selMaintFrom = document.getElementById('maintFrom').value || '';
  selMaintTo = document.getElementById('maintTo').value || '';
  renderMaint();
}

function initMaintView(){
  if(!MAINT_RECORDS || !MAINT_RECORDS.length){
    document.getElementById('statMaint').textContent = 'Maintenance data unavailable (' +
      (MAINT_DATA ? MAINT_DATA.source : 'no source') + ').';
    return;
  }
  // Operator dropdown: ALL + distinct operators (CUL default)
  var ops = {};
  MAINT_RECORDS.forEach(function(r){ if(r.operator) ops[r.operator] = (ops[r.operator]||0)+1; });
  var opList = Object.keys(ops).sort(function(a,b){ return ops[b]-ops[a]; });
  var sel = document.getElementById('maintOpFilter');
  sel.innerHTML = '<option value="ALL">All Operators</option>' +
    opList.map(function(o){ return '<option value="'+o+'"'+(o==='CUL'?' selected':'')+'>'+o+' ('+ops[o]+')</option>'; }).join('');
  // ETD range defaults = year-to-date (Jan 1 of current year → today)
  var _now = new Date();
  var _ymd = function(d){ var y=d.getFullYear(),m=('0'+(d.getMonth()+1)).slice(-2),dd=('0'+d.getDate()).slice(-2); return y+'-'+m+'-'+dd; };
  var lo = _now.getFullYear() + '-01-01';
  var hi = _ymd(_now);
  document.getElementById('maintFrom').value = selMaintFrom || lo;
  document.getElementById('maintTo').value = selMaintTo || hi;
  selMaintFrom = selMaintFrom || lo;
  selMaintTo = selMaintTo || hi;
  maintOpFilter = 'CUL';
  sel.value = 'CUL';
  loadMaintFilter('service');
  loadMaintFilter('vessel');
  refreshMaintFilterButtons();
  renderMaint();
}

/* ═══════════════════════════════════════════════════════════════════
   INIT
   ═══════════════════════════════════════════════════════════════════ */
// Keep sticky table headers below the pinned top bar (header+tabs) + controls
function updateCtrlH(){
  var top=document.querySelector('.top-pinned');
  var topH=top?top.offsetHeight:105;
  document.documentElement.style.setProperty('--top-h', topH+'px');
  var v=document.querySelector('.tab-content.active .controls');
  var h=v?v.offsetHeight:62;
  document.documentElement.style.setProperty('--ctrl-h', h+'px');
}
window.addEventListener('resize', updateCtrlH);

function init(){
  loadSnapshots();
  normalizeVesselLabels();          // "-已下线" suffix -> clean name + (DECOMMISSIONED) tag
  if(!window.__HIST_YEAR) saveSnapshot(TODAY_DATA);
  // 同步 "Show 已下线" 勾选框的初始视觉与状态
  document.querySelectorAll('.decom-cb').forEach(function(b){ b.checked = SHOW_DECOM; });
  document.querySelectorAll('.decom-toggle').forEach(function(lbl){
    lbl.classList.toggle('on', SHOW_DECOM);
    var d=lbl.querySelector('.decom-dot'); if(d) d.textContent = SHOW_DECOM ? '✓' : '+';
  });
  var _hdrV = (TODAY_DATA.vessels||[]).filter(function(r){return !isDecommissioned(r.vessel);});
  var _hdrF = (TODAY_DATA.fullSchedule||[]).filter(function(r){return !isDecommissioned(r.vessel);});
  document.getElementById('headerDate').textContent='Data as of '+TODAY_DATA.date+'  |  Updated '+TODAY_DATA.generatedAt+'  |  '+_hdrV.length+' vessels  |  '+_hdrF.length+' schedule rows';
  document.getElementById('footerTs').textContent='Data updated: '+TODAY_DATA.generatedAt;
  initSummary();
  initFullSchedule();
  initPortView();
  initSpeedView();
  renderVesselCalls();
  boaInit();
  initMaintView();
  initAgentView();
  updateCtrlH();
}
// init() only called after login success (see LOGIN section above)

// ── 历史年份（2019-2025）：静态 JSON，按 ?year= 按需加载，不内嵌进 HTML ──
// history_YYYY.json 随仓库静态提交；每日自动更新只重生成当年 HTML，
// 不扫描 P 盘、也不重新生成历史 JSON。
const HIST_YEARS = __HIST_YEARS__;
var _histPending = null;
var _histInited = false;
function switchYear(y){
  location.href = location.pathname + (y==='2026' ? '' : ('?year=' + encodeURIComponent(y)));
}
function _setYearSel(y){
  var _sel = document.getElementById('yearSel');
  if(_sel) _sel.value = y;
}
function _applyHistData(d, y){
  var _keep = {portRegionMap: TODAY_DATA.portRegionMap, laneTradeMap: TODAY_DATA.laneTradeMap};
  Object.keys(TODAY_DATA).forEach(function(k){ delete TODAY_DATA[k]; });
  Object.assign(TODAY_DATA, d, _keep);
  window.__HIST_YEAR = y;
}
// init() 只允许执行一次；有历史年份时等 JSON 加载完再跑
function runInit(){
  if(_histInited) return;
  var _go = function(){ if(!_histInited){ _histInited = true; init(); } };
  if(_histPending) _histPending.then(_go); else _go();
}
(function(){
  var _y = new URLSearchParams(location.search).get('year');
  if(_y && _y !== '2026' && HIST_YEARS.indexOf(_y) >= 0){
    _setYearSel(_y);
    var _h = document.getElementById('headerDate');
    if(_h) _h.textContent = 'Loading ' + _y + ' schedule…';
    _histPending = fetch('history_' + _y + '.json?v=20261217')
      .then(function(r){ if(!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
      .then(function(d){ _applyHistData(d, _y); })
      .catch(function(e){
        console.warn('hist load failed', e);
        var _h2 = document.getElementById('headerDate');
        if(_h2) _h2.textContent = 'Could not load ' + _y + ' schedule; showing 2026 YTD';
        _setYearSel('2026');
      });
  } else {
    _setYearSel('2026');
  }
})();

// ── Bootstrap: if already authenticated this session, render immediately ──
// Placed at the very end so every top-level data assignment (MAINT_RECORDS,
// TODAY_DATA, COLUMN_DEFS_*, …) has executed before init() runs.
if(loginRememberOk()){
  var _lo = document.getElementById('loginOverlay');
  if(_lo) _lo.classList.add('hidden');
  runInit();
}
</script>
</body>
</html>"""

# ── Main ──────────────────────────────────────────────────────────────────
# ── Summary 附加列: 上一方向段装载 + 上一完整航次油耗 ─────────────────────
# 数据源(每日生成时在线拉取; 失败则复用上一版 HTML 里的值, 绝不清空列):
#  * 装载: Schedule-Simulation/shipping_data/bi_vessel_departure.csv
#          方向段 = 船代码 + 航次号(含 W/E/S/N 方向字母); 段内各港 load 相加
#          (含国内最后一港, 即"国内最后一港出去"时的累计出口装载量)。
#          展示当前方向段的【上一个已完成且有装载】方向段(当前 bound 尚未跑完)。
#  * 油耗: Claw-Report/rob_oil_report.html (AES 加密页, 解密后取 DATA.voyages)
#          取航次号小于当前航次、status=completed、有 end 且有油耗数据的最近一个,
#          总油耗 = LSFO+HSFO+MGO+ULSFO (MT)。没有则 "航次未完成"。
SUMMARY_EXTRA_KEYS = ('loadVoy','loadF20','loadE20','loadF40','loadE40','loadTeu','voyFuel')
BI_CSV_URL   = 'https://leahliul.github.io/Schedule-Simulation/shipping_data/bi_vessel_departure.csv'
FUEL_HTML_URL = 'https://leahliul.github.io/Claw-Report/rob_oil_report.html'
FUEL_PASSWORD = 'CUL1234'   # 与 rob_refresh.py 一致(公开仓库中的网页解锁密码)


def _http_get(url, timeout=45):
    import urllib.request
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode('utf-8', errors='ignore')


def _fuel_decrypt(enc):
    import base64, hashlib
    from Crypto.Cipher import AES
    raw = base64.b64decode(enc)
    if raw[:8] != b'Salted__':
        raise ValueError('not CryptoJS format')
    salt, ct = raw[8:16], raw[16:]
    d, prev = b'', b''
    while len(d) < 48:
        prev = hashlib.md5(prev + FUEL_PASSWORD.encode() + salt).digest()
        d += prev
    pt = AES.new(d[:32], AES.MODE_CBC, d[32:48]).decrypt(ct)
    return json.loads(pt[:-pt[-1]].decode('utf-8'))


def _extra_num(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def _voy_num(v):
    m = re.match(r'^(\d{3,})', str(v or '').strip())
    return int(m.group(1)) if m else None


def _compute_summary_extra(vessels, today_str):
    import csv
    from collections import defaultdict
    stamp = today_str.replace('-', '')
    csv_text = _http_get(BI_CSV_URL + '?v=' + stamp)
    rows = list(csv.DictReader(io.StringIO(csv_text.lstrip('\ufeff'))))
    PV = re.compile(r'^([A-Z0-9]{4})([0-9]{3,4}[A-Z]?)$')
    LF = {'loadF20': 'load_full_20gp', 'loadE20': 'load_empty_20gp',
          'loadF40': 'load_full_40hc', 'loadE40': 'load_empty_40hc'}
    segs = defaultdict(dict)   # (code, voy) -> {(vv, port): rec}  (同航次同港 keep last)
    for r in rows:
        m = PV.match(str(r.get('vessel_voyage') or '').strip().upper())
        if not m:
            continue
        code, voy = m.group(1), m.group(2)
        port = str(r.get('terminal') or '').strip().upper()[:5]
        dep = (r.get('departure') or '')[:16] or (r.get('berth') or '')[:16]
        d = {k: _extra_num(r.get(v)) for k, v in LF.items()}
        d['teu'] = d['loadF20'] + d['loadE20'] + 2 * (d['loadF40'] + d['loadE40'])
        d['dep'] = dep
        segs[(code, voy)][(code + voy, port)] = d
    seg = {}
    for k, d in segs.items():
        g = list(d.values())
        times = sorted(z['dep'] for z in g if z['dep'])
        s = {f: sum(z[f] for z in g) for f in ('loadF20', 'loadE20', 'loadF40', 'loadE40', 'teu')}
        s['t0'] = times[0] if times else '9999'
        s['t1'] = times[-1] if times else ''
        seg[k] = s
    by_code = defaultdict(list)
    for k, s in seg.items():
        by_code[k[0]].append((k, s))
    for c in by_code:
        by_code[c].sort(key=lambda kv: kv[1]['t0'])

    def prev_bound(code, voy):
        lst = by_code.get(code, [])
        idx = next((i for i, (k, s) in enumerate(lst) if k == (code, voy)), None)
        if idx is None:
            return None
        for i in range(idx - 1, -1, -1):
            k, s = lst[i]
            if s['teu'] > 0 and s['t1'] and s['t1'][:10] <= today_str:
                return k, s
        return None

    fuel_html = _http_get(FUEL_HTML_URL + '?v=' + stamp)
    m = re.search(r'var ENC = "([^"]+)";', fuel_html)
    if not m:
        raise ValueError('ENC payload not found in fuel report')
    obj = _fuel_decrypt(m.group(1))
    by_ship = defaultdict(list)
    for z in obj.get('voyages', []):
        by_ship[str(z.get('code') or '').strip().upper()].append(z)
    for c in by_ship:
        by_ship[c].sort(key=lambda z: (_voy_num(z.get('voy')) or 0, z.get('start') or ''))

    def prev_voy(code, voy):
        vn = _voy_num(voy)
        if vn is None:
            return None
        cand = [z for z in by_ship.get(code, [])
                if (_voy_num(z.get('voy')) or 0) < vn
                and z.get('status') == 'completed' and z.get('end')
                and any(z.get(k) is not None for k in ('ls', 'hs', 'mg', 'us'))]
        return cand[-1] if cand else None

    out = {}
    for v in vessels:
        code = str(v.get('code') or '').strip().upper()
        voy = str(v.get('voy') or '').strip().upper()
        d = {}
        pb = prev_bound(code, voy)
        if pb:
            k, s = pb
            d['loadVoy'] = k[1]
            for f in ('loadF20', 'loadE20', 'loadF40', 'loadE40'):
                d[f] = str(int(round(s[f])))
            d['loadTeu'] = str(int(round(s['teu'])))
        pv = prev_voy(code, voy)
        if pv:
            tot = sum(_extra_num(pv.get(k)) for k in ('ls', 'hs', 'mg', 'us'))
            d['voyFuel'] = '%s · %.1f MT' % (pv.get('voy'), tot)
        else:
            d['voyFuel'] = '航次未完成'
        out[code] = d
    return out


def _fallback_extra(out_path):
    """从上一版 HTML 的 TODAY_DATA.vessels 读回附加列, 避免网络/解密失败时清空。"""
    try:
        s = open(out_path, encoding='utf-8', errors='ignore').read()
        i = s.find('const TODAY_DATA')
        if i < 0:
            return {}
        st = s.find('{', i)
        obj = json.JSONDecoder().raw_decode(s[st:])[0]
        out = {}
        for v in obj.get('vessels', []):
            c = str(v.get('code') or '').strip().upper()
            out[c] = {k: v[k] for k in SUMMARY_EXTRA_KEYS if k in v}
        return out
    except Exception:
        return {}


def resolve_summary_extra(out_path, vessels, today_str):
    try:
        d = _compute_summary_extra(vessels, today_str)
        if d:
            return d
    except Exception as e:
        print('  [EXTRA] fetch failed (%s) -- reusing previous values' % e,
              file=sys.stderr, flush=True)
    return _fallback_extra(out_path)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--excel', default=DEFAULT_EXCEL)
    parser.add_argument('--out',   default=DEFAULT_HTML)
    args = parser.parse_args()

    excel_path = args.excel
    out_path   = args.out

    if not os.path.exists(os.path.dirname(excel_path)):
        excel_path = os.path.join(SCRIPT_DIR, 'CUL DAILY MOVEMENT.xlsx')
    if not os.path.exists(os.path.dirname(out_path)):
        out_path = os.path.join(SCRIPT_DIR, 'cul_daily_movement.html')

    print(f'Reading: {excel_path}')
    pic_map = load_pic_code_map()
    data = extract(excel_path, pic_map)
    _extra = resolve_summary_extra(out_path, data['vessels'], data['date'])
    for _v in data['vessels']:
        _v.update(_extra.get(str(_v.get('code') or '').strip().upper(), {}))
    print(f'  -> {len(data["vessels"])} vessels (summary)')
    print(f'  -> {len(data["fullSchedule"])} schedule rows (full)')
    print(f'  -> date={data["date"]}')

    boa_lane_trade, boa_port_region = load_boa_mappings()
    data['laneTradeMap']  = boa_lane_trade
    data['portRegionMap'] = boa_port_region

    maint = resolve_maint(out_path)
    agent = resolve_agent(out_path)

    # 生成后自检：MAINT 有数据但 port 列超一半是时间戳 → 列映射错位，禁止发布
    _maint_recs = maint.get('records') or []
    if _maint_recs:
        _ports = [str(r.get('port') or '') for r in _maint_recs]
        _ts = [p for p in _ports if re.match(r'^\d{4}-\d{2}-\d{2}', p)]
        if _ts and len(_ts) / max(1, len(_ports)) >= 0.5:
            print('  [MAINT] ERROR: port column misaligned (%d/%d values are timestamps) — '
                  'aborting publish to avoid shipping a broken dashboard'
                  % (len(_ts), len(_ports)), file=sys.stderr, flush=True)
            sys.exit(1)

    # Build column defs JSON for JS
    col_defs_summary = [{"key":c[0],"label":c[1],"defaultVisible":c[2]} for c in SUMMARY_COLUMNS]
    col_defs_full    = [{"key":c[0],"label":c[1],"defaultVisible":c[3]} for c in FULL_COLUMNS]

    # 历史年份为静态 JSON 文件（history_YYYY.json 随仓库提交），
    # 由页面按 ?year= 异步按需加载；生成器不读取、不扫描、不重生成历史数据。
    hist_years = ['2019', '2020', '2021', '2022', '2023', '2024', '2025']

    html = HTML_TEMPLATE
    html = html.replace('__TODAY_DATA__',       json.dumps(data, ensure_ascii=False))
    html = html.replace('__HIST_YEARS__',       json.dumps(hist_years, ensure_ascii=False))
    html = html.replace('__COLUMN_DEFS_SUMMARY__', json.dumps(col_defs_summary, ensure_ascii=False))
    html = html.replace('__COLUMN_DEFS_FULL__',    json.dumps(col_defs_full,    ensure_ascii=False))
    html = html.replace('__MAINT_DATA__',          json.dumps(maint, ensure_ascii=False))
    html = html.replace('__AGENT_BY_PORT__',       json.dumps(agent, ensure_ascii=False))

    os.makedirs(os.path.dirname(out_path) if os.path.dirname(out_path) else '.', exist_ok=True)
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f'Saved : {out_path}')

if __name__ == '__main__':
    main()
