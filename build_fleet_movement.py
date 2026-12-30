#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_fleet_movement.py  —— 重建版 CUL DAILY MOVEMENT 大Excel
=====================================================================
按当前 2026/ 各船文件夹(=当前船队, 增删自动反映)重建大Excel。
【完全不依赖旧大Excel】——所有权威信息来自:
  - vessel.csv   (GitHub 仓库内, 船名<->代码<->显示名; 两机 git pull 同步, 用户手动维护)
  - P盘 PIC汇总.xlsx (人工维护的 PIC 对照表)

规则(用户2026-07-30确认):
  1. 港口行: 仅显示 ETB 在 今日±WINDOW天 窗口内的行 (默认±30)。
  2. 船名代码(code, 块头C9) / 显示名(C4): 从 vessel.csv 取(权威);
     仅当 vessel.csv 缺该船时, code 回退 源R1C9、显示名回退 文件夹名(并报警提示补登)。
  3. PIC(块头C16): 从 P盘 PIC汇总.xlsx 取(按文件夹名); 取不到则留空待补。
  4. 船块顺序: 按 ROUTE_ORDER 常量(固化20组, 可编辑) 分组; 组内按船名(文件夹名)排序;
     新航线追加到末尾(字母序)。
  5. Remark: 取源第一个sheet中 ETB 最接近今日 那行的 C18, 重建成 "Remark:航次 港口 原文";
     若该行为空(无remark)则【整行不写】。

重要事实(已核查):
  - 源 R1 C4(船名) 经常为空/错 -> 显示名以 vessel.csv 的 ship 列为准, 缺则文件夹名。
  - 源 R1 C1(航线码) 与规范航线码大量改名 -> 用 ROUTE_OVERRIDE / ROUTE_ALIAS 校正。
  - 源 R1 C1 可能为空(ZBM) -> 回退 ROUTE_FALLBACK。
  - 源 R1 C9(船代码) 布局不统一(ASR代码在C12) -> 以 vessel.csv 为准。


用法:
  python build_fleet_movement.py --src "P:\\...\\2026" --output "CUL DAILY MOVEMENT.rebuilt.xlsx"
  (culadmin 那台默认 Z: 盘, 直接 python build_fleet_movement.py)
"""
import argparse, os, glob, shutil, csv, re, json
from datetime import datetime, date, timedelta
import openpyxl

# 数据更新目录: 2026-12-02 起 Z 盘映射取消, 改用 UNC 直连(优先);
# P:/Z: 盘符保留在候选列表里作为其他机器/旧环境的回退。自动探测, 无需传参。
_BASES = [
    r"\\10.2.4.15\culines\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
    r"Z:\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
    r"P:\04 上海操作中心\01 船期管理科\船期管理\VSL Daily Movement\更新",
]
UPD_DIR = next((b for b in _BASES if os.path.isdir(b)), _BASES[0])
# 脚本生成的输出统一放这个子文件夹(本机P:/另一台Z: 自动切换), 与源数据 2026/ 分开。
GEN_SUBDIR = "生成结果"
GEN_DIR = os.path.join(UPD_DIR, GEN_SUBDIR)
DEFAULT_SRC = os.path.join(UPD_DIR, "2026")
DEFAULT_OUT = os.path.join(GEN_DIR, "CUL DAILY MOVEMENT.rebuilt.xlsx")
# 船名<->代码<->显示名 权威表(GitHub 仓库内, 两机 git pull 同步); 用户在此手动维护。
VESSEL_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "vessel.csv")
# PIC 权威表: 生成结果子文件夹内的 PIC汇总.xlsx (人工编辑主文件, 仅 xlsx)。两机通用。
DEFAULT_PIC = os.path.join(GEN_DIR, "PIC汇总.xlsx")

# 航线分组顺序(固化常量, 与当前网页/大Excel展示一致; 新增航线追加到末尾)。
# 组内按船名(文件夹名)排序。如要调整顺序, 改这里即可。
ROUTE_ORDER = ["ST3","CHT","HDT","CST","CCT","NP2","REX","CGS","AEM",
               "SGX","SJA","JPS","SHTG","RTS","WAT","KCI","GTS","NSX","SL1","CGX","HLX","IMR","NAX","RES","NSCT1",
               "ME3","RBC1"]   # ME3/RBC1: 用户 2026-10-28 确认为真实航线(KR CELEBES / CUL NANSHA 等)
# 注: EVHA 是船代码(EVERLASTING HARVEST), 不是航线; 已从 ROUTE_ORDER 移除并在 is_lane_code 硬拦截。
# 注: KCI(RACINE)/GTS(TB JINJIANG) 为用户确认的真实服务名, 已并入上表。
#     WAT 原为 KR CELEBES 的服务名, 2026-10-22 用户确认【lane 一律以源文件最新值为准】后改为 ME3
#     (源文件名 "KR CELEBES ME3 SCH" + 源内段标题均为 ME3); WAT 保留在排序表里仅作历史兼容。
# 未来出现的新 lane 由"段标题结构位置"(PIC 块头/含船名船代码的段头)识别并原样保留,
# 并经 build_route_order / 前端 _buildLaneList 自动追加到排序末尾。
ROUTE_FALLBACK = ""      # 源无任何段标题行时才留空(不再静默猜 RTS; 空航线由用户补)
WINDOW_DAYS = 30

# 航线修正: 文件夹 -> 规范航线码(覆盖源R1C1的改名/错误)。
# 2026-10-22 清空: 原 {"CUL NANSHA": "CCT"} 是 2026-07-30 加的(当时源R1C1误为HDT), 现已过期 ——
#   该船早已改跑 REX(源文件名 REX-CUNS-2026Y / 文件内容多段 REX / PIC汇总 登记 REX),
#   而这条文件夹级覆盖会把它所有航段强制压成 CCT。改为信任源文件段标记(REX + RBC1),
#   船以后再换航线可自动跟上, 无需再改代码。
# ⚠️ 慎用: 这里一旦写死, 船换航线后不会自动更新, 会变成下一个 "CCT"。
ROUTE_OVERRIDE = {}
# 航线合并: 源航线码 -> 规范航线码(同一条航线在源里有不同叫法)
ROUTE_ALIAS = {"AM1": "AEM"}                # AEM 与 AM1 是同一航线

# ── 已下线船舶(退租/下线) ──
# 源目录里有专门的子文件夹存放下线船船期(历史数据, 其他模块的统计需要用到)。
# 命名不统一: "CUL JAKARTA-已下线" / "已下线-CUL JAKARTA" 两种写法可能是同一艘船,
# 故按【去掉已下线标记的规范船名】去重, 保留 xlsx 修改时间最新的那份。
# 显示名统一补 "-已下线" 后缀 —— 网页端 DECOM_MARK 靠这个标记识别下线船。
RETIRED_DIR_NAME = "已下线船舶"
RETIRED_SUFFIX = "-已下线"
# 下线船代码兜底表(vessel.csv / PIC汇总 均未登记时使用);
# 表里没有的仍回退 read_source 取源 R1C9, 取不到会在扫描时 WARN 提示补登。
RETIRED_VESSEL_CODES = {
    "CULJAKARTA": "CUJK",
    "ZHONGGUCHENGDU": "ZGCD",
    "GUOFUMINQIANG": "GFMQ",
    "TBFENGZE": "TBFE",
}

# 大Excel列头(沿用旧文件标签, 与源C1..C16位置一一对应)
COL_HEADERS = ["PORT","man in","wait","Proforma","ltm eta","ltm etd","VOY. NO",
               "date","ETA","ETB","ETD","run","Port Stay(hr)","fsp distance",
               "speed","ETA Delay/Ahead","ETD Delay/Ahead"]

# ── 船名变更(vessel rename) ────────────────────────────────────────────────
# 用户 2026-11-06 确认的业务口径:
#   ① 改船名时只改【文件夹名】, 源 Excel 里的历史航段仍然写旧船名, 之后的航段写新船名;
#   ② 所以船名**不能只看文件夹名**, 要综合 "源文件段标题内容 + PIC汇总表";
#   ③ PIC汇总.xlsx 会新增一列 rename(曾用名), 登记该船用过的旧名(可多个, ; 分隔);
#   ④ 页面上: 旧航段显示旧船名, 新航段显示新船名, 但统计上算【同一条船】。
#
# 判定规则(保守): 段标题里的船名只有在【本船已知名集合】内才采用;
#   已知名集合 = PIC B列当前显示名 + PIC rename列曾用名 + 文件夹规范名。
#   不在集合内的段标题船名一律视为"源文件残留"(如 KR TASMAN 文件前几段标题仍是
#   CUL LAEMCHABANG —— 那是另一条船, 用户已确认), 按当前显示名展示并告警。
PIC_HEADER_ROW = 1
PIC_RENAME_COL_FALLBACK = 7      # 表头找不到 rename 关键字时的兜底位置
PIC_RENAME_HEADER_KEYS = ("RENAME", "RENAMED", "重命名", "曾用名", "旧船名", "原名",
                          "FORMERNAME", "OLDNAME")
RENAME_SPLIT_RE = re.compile(r"[;；,，/、|\n]+")

SEGMENT_TITLE = "CUL VESSEL DAILY MOVEMENT  "

def norm(s): return str(s or "").strip().upper().replace(" ", "")
def norm_voy(s):
    if s is None: return ""
    return str(s).strip().upper().replace(" ", "")

# ── 表头对齐: 大Excel目标列 -> 源文件表头候选(归一化名) ──
# 源文件列顺序不统一(如ASR多一列TERMINAL把VOY.NO推到C8), 故按"表头名"映射而非固定列位。
def norm_h(s):
    return (s or "").strip().upper().replace(" ", "")

def excel_serial_to_dt(v):
    try:
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    except Exception:
        return None

def norm_date_value(v):
    """真实日期 -> datetime(统一); 文本标记(OMIT/Mon/...) -> 原字符串; 空 -> None。"""
    if v is None: return None
    if isinstance(v, datetime): return v
    if isinstance(v, (int, float)):
        d = excel_serial_to_dt(v)
        return d if d else None
    s = str(v).strip()
    if s == "": return None
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%m/%d %H:%M", "%m/%d", "%d/%m %H:%M", "%d/%m"):
        try:
            return datetime.strptime(s, fmt)
        except Exception:
            pass
    return s

# 已知航线码集合(用于段标题检测: C1 或 C9 匹配已知航线码 = 段标题行, 不是数据行)
# 仅含"服务/lane 码", 不含港口码 —— 港口码见下方 PORT_CODES 黑名单。
KNOWN_LANES = set(norm(r) for r in ROUTE_ORDER) | {norm(k) for k in ROUTE_ALIAS} | {norm(v) for v in ROUTE_ALIAS.values()}

# ── 新航线自动吸收（2026-10-28 根治改动）───────────────────────────────────
# 背景: KNOWN_LANES 是静态白名单, 新开航线/换航线的码(ME3 / RBC1)不在里面 →
#       is_lane_code() 恒为 False → cur_lane 永远更新不成新航线 → 沿用上一条
#       航线而静默串台(2026-10-28 的 NSCT1 事故)。
# 机制: read_source() 在正式扫描前先跑一遍"段标题结构位置"预扫, 把按结构确认
#       为航线的码登记进 DYNAMIC_LANES; is_lane_code 随后认这些码。
#       预扫覆盖整个文件, 故同文件内"先出现新 lane、后用到"也能正确识别。
# 安全: 只登记【结构位置确认】的码(C4/C9 含本船船名或代码), 不做形态猜测;
#       港口码被 PORT_CODES 硬闸挡住, 船名/船代码被 vessel_markers 排除。
#       每吸收一个新码都会打印日志, 便于人工复核; 关掉设 AUTO_ABSORB_LANES=False。
DYNAMIC_LANES = set()
AUTO_ABSORB_LANES = True

def _lane_code_shaped(n):
    """形状闸门: 航线码都是 2~8 位 字母/数字 且必须含字母(排除纯数字与长标题/中文)。

    norm() 已在 is_lane_code 里去掉空格并转大写, 故形如 'CUL VESSEL DAILY
    MOVEMENT' 的长标题会变成 22 位, 在此被挡下 —— 防止把报表大标题误登记成航线。
    入参可能直接来自单元格原值(None/数字/日期), 故先做类型防御避免 TypeError。
    """
    if not isinstance(n, str) or not n:
        return False
    if not (2 <= len(n) <= 8):
        return False
    if not n.isascii() or not n.isalnum():
        return False
    return any(ch.isalpha() for ch in n)

def register_lane(code, where="", verbose=True):
    """登记一个由【段标题结构位置】识别到的新航线码。返回 True = 新发现。"""
    n = norm(code)
    if not n or is_port_code(code) or n in KNOWN_LANES:
        return False
    if not _lane_code_shaped(n):
        return False
    KNOWN_LANES.add(n)
    DYNAMIC_LANES.add(n)
    if verbose:
        print(f"  [新航线] 自动吸收 '{str(code).strip()}'{(' <- ' + where) if where else ''}")
    return True

# 持久化文件: build 阶段吸收到的新航线码落盘, 供 gen_html(独立进程)读取。
# 这样即便将来有全新航线, 网页端的 is_lane_code 也能认, 不会静默串台。
DYNAMIC_LANES_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                  "dynamic_lanes.json")

def load_dynamic_lanes(path=None):
    """从 dynamic_lanes.json 载入历史吸收的航线码。返回新增条数。"""
    p = path or DYNAMIC_LANES_FILE
    if not os.path.exists(p):
        return 0
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        codes = data.get("lanes", []) if isinstance(data, dict) else list(data)
    except Exception as e:
        print(f"  [WARN] 读取 {os.path.basename(p)} 失败: {e}")
        return 0
    return sum(1 for c in codes if register_lane(c, os.path.basename(p), verbose=False))

def save_dynamic_lanes(path=None):
    """把当前 DYNAMIC_LANES 合并回写 dynamic_lanes.json。返回总条数, 失败 -1。"""
    p = path or DYNAMIC_LANES_FILE
    old = set()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                d = json.load(f)
            old = {norm(x) for x in (d.get("lanes", []) if isinstance(d, dict) else d)}
        except Exception:
            pass
    allc = sorted(old | {norm(x) for x in DYNAMIC_LANES})
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump({"updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
                       "lanes": allc}, f, ensure_ascii=False, indent=2)
        return len(allc)
    except Exception as e:
        print(f"  [WARN] 写入 {os.path.basename(p)} 失败: {e}")
        return -1

# 港口码黑名单(UN/LOCODE 等): 这些码即使出现在标题样位置也【绝不】当作 lane。
# 这是"确认是 lane"的硬闸, 防止 CNNGB/CNTAO/TRALI/DJJIB 等港口被误判为航线。
PORT_CODES = {
    # 中国
    "CNNGB","CNTAO","CNNAS","CNSHA","CNNSA","CNXMN","CNXGG","CNDLC","CNTXG","CNYTN","CNHKG",
    # 新加坡/马来西亚
    "SGSIN","SGTPP","SGMAL","MYTPP","MYPGU","MYPKG",
    # 红海/中东 港口
    "EGSOK","EGSUZ","EGSPS","EGALY","SAJED","SADMM","SAUQD","AEJEA","AEDXB","AEAUH","OMSAL","OMPSS","OMKHS",
    # 斯里兰卡/印度
    "LKCMB","LKTUT","INNSA","INMAA","INRTC","INIXY","INBLR","INBOM",
    # 欧洲/地中海
    "NLRTM","BEANR","DEHAM","GBFXT","GBSOU","ESVLC","ESALG","ITGOA","ITTPS","GRPIR","TRMER","TRIST",
    # 美湾/北美
    "USNYC","USLGB","USSAV","USLAX","USLGB","USHOU","USCHS",
}

# 船代码黑名单: 这些码长得像 lane, 但其实是 vessel code, 绝不作为航线。
# EVHA = EVERLASTING HARVEST(旧名), THMY = THE HARMONY(当前名)。
VESSEL_CODE_BLOCKLIST = {"EVHA", "THMY"}

def is_port_code(code):
    """端口码硬判: 这些码即使出现在标题样位置也绝不当作 lane。"""
    return norm(code) in PORT_CODES

def is_lane_code(code):
    """确认某文本是否为【已知航线服务码】。
    接受 KNOWN_LANES(ROUTE_ORDER + 别名 + 并入的真实服务名 + DYNAMIC_LANES 运行时吸收的
    新航线码)中的码; 港口码(PORT_CODES)与任何未知/杂文本一律否决 —— 绝不把端口当 lane。
    新 lane 由"段标题结构位置"(含船名/船代码的段头)识别后经 register_lane() 登记进来,
    而非靠形态猜测, 故白名单依然只含"经确认是 lane"的码。
    """
    n = norm(code)
    if not n:
        return False
    if n in VESSEL_CODE_BLOCKLIST:
        return False
    if n in PORT_CODES:
        return False
    return n in KNOWN_LANES

def detect_route(vessel_code, c1_val, c9_val):
    """从段标题行检测真正的航线码(仅认已知 lane, 港口码与未知码一律否决)。
    源布局不统一: 有的航线在C1、代码在C9, 有的反过来(EVERLASTING HARVEST: C1=EVHA=代码, C9=REX=航线)。
    若候选等于本船代码(船名缩写)则跳过(那是代码不是航线)。
    返回航线码字符串, 或None(未检测到)。新 lane 由 read_source 的结构位置(段头含船名)兜底识别。
    """
    vcode = norm(vessel_code) if vessel_code else None
    for col, val in ((1, c1_val), (9, c9_val)):
        if val is None or isinstance(val, datetime):
            continue
        n = norm(val)
        if not is_lane_code(val):   # 仅已知 lane(白名单, 已排除港口码)
            continue
        if vcode and n == vcode:
            continue
        return str(val).strip()
    return None

TARGET_HEADERS = {
    1:  ["PORT"],
    2:  ["MANIN", "MAN IN"],
    3:  ["WAIT"],
    4:  ["PROFORMA"],
    5:  ["LTS ETB", "LTM ETB"],          # 源LTS/LTM ETB -> 大Excel C5(ltm eta位置)
    6:  ["LTS ETD", "LTM ETD"],
    7:  ["VOY.NO", "VOYNO.", "VOYNO", "VOY. NO"],
    8:  ["DATE"],
    9:  ["ETA"],
    10: ["ETB"],
    11: ["ETD"],
    12: ["RUN"],
    13: ["PORTSTAY(HR)", "PORTSTAY"],
    14: ["FSPDISTANCE", "FSP DISTANCE"],
    15: ["SPEED"],
    16: ["ETADELAY/AHEAD", "ETA DELAY/AHEAD"],
    17: ["ETDDELAY/AHEAD", "ETD DELAY/AHEAD"],   # ETD Delay/Ahead(源文件第17列)
}

def nearest_voy_upward(rows, idx):
    """ETB最近行航次号为空时, 向上(行号更小=表中更靠上)找最近的、有航次号的行。"""
    for j in range(idx - 1, -1, -1):
        if rows[j]["voy"]:
            return rows[j]["voy"]
    return ""

def latest_xlsx(folder):
    files = [f for f in glob.glob(os.path.join(folder, "*.xlsx")) if not os.path.basename(f).startswith("~$")]
    if not files: return None
    files.sort(key=lambda f: os.path.getmtime(f), reverse=True)
    return files[0]

_RET_RE = re.compile(r"[\s\-_]*已下线[\s\-_]*", re.I)

def strip_retired(name):
    """去掉船名里的下线标记: 'CUL JAKARTA-已下线' / '已下线-CUL JAKARTA' -> 'CUL JAKARTA'。
    用于查 vessel.csv / PIC汇总(权威表里的登记名不带后缀)。"""
    s = _RET_RE.sub("", str(name or "")).strip().strip("-_ ").strip()
    return s

def collect_vessel_folders(src):
    """扫描船队目录(含 "已下线船舶/" 子目录), 返回 [(folder_path, folder_name, base_name, is_retired), ...]
    - folder_name: 磁盘上的原始目录名
    - base_name  : 去掉 '已下线' 标记的规范船名(查权威表/显示名用)
    - is_retired : 是否来自 "已下线船舶/" 目录
    同一艘船存在两份目录(X-已下线 与 已下线-X)时按规范名去重, 保留 xlsx 最新的一份。
    """
    cand = []
    if os.path.isdir(src):
        for d in sorted(os.listdir(src)):
            full = os.path.join(src, d)
            if not os.path.isdir(full):
                continue
            if d == RETIRED_DIR_NAME:
                for sub in sorted(os.listdir(full)):
                    subp = os.path.join(full, sub)
                    if os.path.isdir(subp):
                        cand.append((subp, sub, True))
            else:
                cand.append((full, d, False))
    best, order = {}, []
    for path, name, ret in cand:
        xlsx = latest_xlsx(path)
        if not xlsx:
            print(f"  [WARN] 无xlsx跳过: {path}"); continue
        base = strip_retired(name)
        key = norm(base)
        mt = os.path.getmtime(xlsx)
        prev = best.get(key)
        if prev is None:
            order.append(key)
        elif mt <= prev["mt"]:
            print(f"  [去重] {base}: 保留较新副本 -> {os.path.basename(prev['xlsx'])} (跳过 {os.path.basename(xlsx)})")
            continue
        else:
            print(f"  [去重] {base}: 采用较新副本 -> {os.path.basename(xlsx)} (替代 {os.path.basename(prev['xlsx'])})")
        best[key] = {"path": path, "folder": name, "base": base, "ret": ret, "xlsx": xlsx, "mt": mt}
    return [(best[k]["path"], best[k]["folder"], best[k]["base"], best[k]["ret"]) for k in order]

def next_year_dir(src, year):
    """由主源目录(如 .../2026)推导下一年目录(.../2027)。"""
    return os.path.join(os.path.dirname(os.path.normpath(src)), str(year + 1))


def row_biz_key(r):
    """跨目录合并/去重键: 船港口 + ETA/ETB/ETD(含年份)。与 gen_html 的 Full Schedule 去重口径一致。
    三个时间全空时不参与去重, 返回 None。"""
    times = tuple(
        r.get(k).isoformat(timespec="minutes") if isinstance(r.get(k), datetime) else
        (str(r.get(k) or "").strip()[:16] or None)
        for k in ("eta", "etb", "etd")
    )
    if not any(times):
        return None
    return (norm(r.get("port")),) + times


def merge_year_rows(rows_base, rows_next, label=""):
    """合并同年与下一年同一艘船的船期行: 重复键【下一年优先】。
    输出顺序: 2026 独有行在前, 2027 行在后 —— 与 gen_html keep=last 的既有口径一致。"""
    next_keys = set()
    for r in rows_next:
        k = row_biz_key(r)
        if k is not None:
            next_keys.add(k)
    kept = [r for r in rows_base if row_biz_key(r) not in next_keys]
    overridden = len(rows_base) - len(kept)
    if overridden or rows_next:
        print(f"  [跨年优先] {label}: 下一年覆盖重复 {overridden} 行, "
              f"新增 {len(rows_next)} 行, 保留本年独有 {len(kept)} 行")
    return kept + list(rows_next), overridden


def _has_port_header(ws):
    """判断某 sheet 是否含 PORT 表头(即真正的船期数据表)。"""
    for r in range(1, min(ws.max_row, 200) + 1):
        v = ws.cell(r, 1).value
        if v and str(v).strip().upper() == "PORT":
            return True
    return False

def _pick_data_sheet(wb):
    """多 sheet 工作簿中挑选正确的船期数据表。

    规则(用户 2026-09-22 确认): 始终读取【第一个 sheet】= wb.sheetnames[0]。
    各船源文件由用户自行保证首张表即当前维护的船期数据表(如 M.MARINER 首表=MMRN SGX)。
    不再优先激活表, 也不做 simulation/PORT 表头兜底——若首表非数据表, 由用户整理目录。
    单 sheet 工作簿 sheetnames[0]==唯一表, 行为不变。
    """
    return wb[wb.sheetnames[0]]

def read_source(path, vessel_code=None, folder_name=None, alias_names=None, name_map=None):
    """读源数据表(自动挑选正确的 sheet)。按表头名(非固定列位)映射到大Excel列, 兼容源列序差异(如ASR多TERMINAL列)。
    返回 dict: route, code, rows[ {display:{col:val}, etb:datetime|None, voy, port, remark, seg_disp} ]。

    - 日期列(C5/C6/C8/C9/C10/C11)统一为 datetime(真实日期) 或 文本标记(OMIT/Mon..)。
    - Voy.No 若空, 向上就近取最近的有航次号的行。
    - 段标题检测(两层):
      1. KNOWN_LANES 匹配 C1/C9 (已知航线码 → 段标题, 港口名不会误判)
      2. 回退: C4 或 C9 匹配船代码/文件夹名 (未知航线码如 NSCT1, 但段标题行总有船名/代码)

    船名变更(2026-11-06): 每条数据行带 seg_disp = 该段标题里【本船已知的船名】
    (已知 = 当前显示名 + PIC rename 列曾用名 + 文件夹名)。段标题只写代码、或写着
    不属于本船的船名(源文件残留)时 seg_disp 为空 -> 上层用当前显示名兜底。
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = _pick_data_sheet(wb)
    # 找表头行(PORT) —— 2026-12-16: 部分船(如 NEW THINKER/ZHONG LIAN SHAN TOU)源文件
    # 在 A 列前插入了空列, PORT 表头被挤到 B 列。这里扫前若干列找 PORT, 并记录其列号,
    # 后续所有"绝对列引用"(C1/C4/C9/remark 等)按 shift 平移, 使偏移文件也能正确读取。
    # PORT 仍在 A 列时 shift=0, 对其余船完全无影响。
    hr = None
    port_col = 1
    for r in range(1, min(ws.max_row, 200) + 1):
        for pc in range(1, 6):   # 只在前 5 列找 PORT, 避免扫到数据区误判
            if norm(ws.cell(r, pc).value) == "PORT":
                hr = r; port_col = pc; break
        if hr is not None:
            break
    shift = port_col - 1
    if shift:
        print(f"  [提示] {os.path.basename(path)}: PORT 表头在 {chr(64+port_col)} 列, 已自动平移列读取(shift={shift})")
    if hr is None:
        print(f"  [WARN] 首张表 '{ws.title}' 无 PORT 表头, 该船源文件未产出数据(请确认首表是否为船期数据)")
        return {"route": "", "code": None, "rows": []}
    # 初始航线: 从 PORT 表头往上找【段标题行】(C1 非空 且 非 PORT 且 C9 非日期).
    # 段标题行的航线码严格按源文件原样采用 —— 未知码(WAT/KCI/GTS…)也保留,
    # 不再因不在白名单(KNOWN_LANES)而被丢弃/误判; 端口数据行 C9 是 ETA 日期, 自动跳过.
    # 兼容两种源布局: 有的 R1 直接是航线码; 有的是合并大标题行(真正航线码在 R2C1).
    route = ""
    code = None
    # 船名/代码归一化集合(用于段标题回退检测) —— 段头那行往往是船代码本身, 不能当航线
    vessel_markers = set()
    if vessel_code: vessel_markers.add(norm(vessel_code))
    if folder_name: vessel_markers.add(norm(folder_name))
    # 曾用名也要能认出来: 改名后旧段标题写的是旧船名, 不加入就会漏判成"数据行"
    _alias_names = [a for a in (alias_names or []) if a]
    for _a in _alias_names:
        vessel_markers.add(norm(_a))
    name_map = name_map or {}
    cur_seg_disp = ""          # 当前段采用的船名(空 = 用上层当前显示名)
    seg_names_seen = []        # 采用过的船名(用于日志)
    seg_names_ignored = []     # 段标题里出现、但不属于本船的"像船名"文本(用于告警)

    def _apply_seg_name(c4_val, c9_val):
        """段标题行 -> 更新"该段采用的船名"(闭包改 cur_seg_disp)。

        只在段标题明确写出【本船已知名】(当前显示名 / 曾用名 / 文件夹名)时才切换;
        只写船代码、或写着别船船名(源文件残留)时不切换, 沿用上一段的名字 ——
        源表按时间顺序排, 段头名字的变化点就是改名点。
        """
        nonlocal cur_seg_disp
        picked = pick_seg_name(c4_val, c9_val, name_map)
        if picked:
            if picked not in seg_names_seen:
                seg_names_seen.append(picked)
            cur_seg_disp = picked
            return
        un = find_unregistered_seg_name(c4_val, c9_val)
        if un and un not in seg_names_ignored:
            seg_names_ignored.append(un)

    # ── 预扫: 先按【段标题结构位置】把文件里出现的(未知)航线码登记进白名单 ──
    # 这样正式扫描时 is_lane_code 就能认它们, 避免"新 lane 恒假 → 沿用上一条航线"。
    # 判据与主循环的【第 2 层回退】完全一致(见下), 只是先跑一遍:
    #   C1 非空、非 PORT、非日期; C4 或 C9 含本船船名/代码; C1 非港口码、非船名/代码。
    # 仅在已知本船代码(vessel_markers 非空)时登记, 无法确认归属时保持保守不登记。
    if AUTO_ABSORB_LANES and vessel_markers:
        for _r in range(hr + 1, ws.max_row + 1):
            _c1 = ws.cell(_r, 1 + shift).value
            if _c1 is None or not isinstance(_c1, str):
                continue
            _s1 = norm(_c1)
            if not _s1 or _s1 == "PORT" or _s1 in vessel_markers:
                continue
            _c9 = ws.cell(_r, 9 + shift).value
            if isinstance(_c9, datetime):
                continue
            _c4 = ws.cell(_r, 4 + shift).value
            _c4s = norm(_c4) if isinstance(_c4, str) and not isinstance(_c4, datetime) else ""
            _c9s = norm(_c9) if isinstance(_c9, str) and not isinstance(_c9, datetime) else ""
            if (_c4s in vessel_markers or _c9s in vessel_markers) and not is_port_code(_c1):
                register_lane(_c1, os.path.basename(path))

    for r in range(hr - 1, 0, -1):
        c1v = ws.cell(r, 1 + shift).value
        c9v = ws.cell(r, 9 + shift).value
        if code is None and c9v is not None and not isinstance(c9v, datetime):
            code = c9v
        if c1v is None:
            continue
        s1 = norm(c1v)
        if s1 == "PORT":
            continue
        if isinstance(c9v, datetime):
            continue   # 港口数据行(C9=ETA日期), 非段标题
        det = detect_route(vessel_code, c1v, c9v)
        if det:
            route = det
            _apply_seg_name(ws.cell(r, 4 + shift).value, c9v)   # 首个 PORT 表头之上的段名
            break
        # 该行 C1 就是本船的船名/船代码(段头的船名单元格), 不是航线 —— 继续向上找
        if vessel_markers and s1 in vessel_markers:
            _apply_seg_name(c1v, c9v)
            continue
        # 新 lane: 段标题行(C1 非港口码)原样保留为航线; 港口码不当航线, 继续向上找
        if not is_port_code(c1v):
            route = str(c1v).strip()
            _apply_seg_name(ws.cell(r, 4 + shift).value, c9v)
            break
    if not route:
        # 兜底: R1C1 原文(仅当上方真的无任何段标题行时); 港口码会被 is_port_code 否决。
        # R1C1 若就是本船名/船代码(如 ZGCD), 也不当航线 —— 交给下面的 lanes_in_file 继承真实航线。
        c1_r1 = ws.cell(1, 1 + shift).value
        if vessel_markers and norm(c1_r1) in vessel_markers:
            route = ""
        else:
            route = str(c1_r1).strip() if (c1_r1 and not is_port_code(c1_r1)) else ""
    if code is None:
        code = ws.cell(1, 9 + shift).value
    # 源表头归一名 -> 源列号
    src_hdr = {}
    for c in range(1, ws.max_column + 1):
        h = norm_h(ws.cell(hr, c).value)
        if h and h not in src_hdr:
            src_hdr[h] = c
    # 目标列 -> 源列号
    col_map = {}
    for tcol, cands in TARGET_HEADERS.items():
        for cand in cands:
            sc = src_hdr.get(norm_h(cand))
            if sc:
                col_map[tcol] = sc; break
    # 船名/代码归一化集合已在上方定义(初始航线检测也要用)
    raw = []
    current_route = route   # 初始航线, 遇到中间段标题行会切换
    for r in range(hr + 1, ws.max_row + 1):
        c1 = ws.cell(r, 1 + shift).value
        if c1 is None: continue
        s1 = norm(c1)
        if s1 == "PORT": continue          # 多段航次表, 跳过重复列头继续读
        # ── 段标题检测(两层) ──
        # 1. KNOWN_LANES 匹配 C1/C9 (已知航线码)
        c9_val = ws.cell(r, 9 + shift).value
        seg_route = detect_route(vessel_code, c1, c9_val)
        if seg_route:
            current_route = seg_route
            _apply_seg_name(ws.cell(r, 4 + shift).value, c9_val)
            continue    # 段标题行本身不作为数据行
        # 2. 回退: C4 或 C9 匹配船代码/文件夹名 (未知航线码, 但段标题行总有船名)
        c4_val = ws.cell(r, 4 + shift).value
        c4_str = norm(c4_val) if isinstance(c4_val, str) else ""
        c9_str = norm(c9_val) if isinstance(c9_val, str) and not isinstance(c9_val, datetime) else ""
        # 该行 C1 就是本船的船名/船代码(段头的船名单元格) -> 不是航线, 也不改变当前航线。
        # 例: ZHONG GU CHENG DU 段头有一行 C1='ZGCD'(就是船代码),
        # 不排除的话会被当成独立航线 'ZGCD', 多出一个假的航线分组。
        if vessel_markers and norm(c1) in vessel_markers:
            _apply_seg_name(c1, c4_val)
            continue
        if vessel_markers and (c4_str in vessel_markers or c9_str in vessel_markers) and not is_port_code(c1):
            # 段标题行(C4/C9 含船名/代码), 更新航线为 C1; 港口码不当 lane
            current_route = str(c1).strip() if c1 else current_route
            _apply_seg_name(c4_val, c9_val)
            continue
        display = {}
        for tcol in range(1, 18):   # 1..17, 含第17列 ETD Delay/Ahead
            sc = col_map.get(tcol)
            display[tcol] = ws.cell(r, sc).value if sc else None
        etb = display.get(10)
        etb = etb if isinstance(etb, datetime) else None
        raw.append({
            "display": display,
            "etb": etb,
            "voy_raw": norm_voy(display.get(7)),
            "port": s1,
            "remark": ws.cell(r, 18 + shift).value or ws.cell(r, 19 + shift).value,
            "row_route": current_route,      # ← 该行所属的实际航线(支持一船多段)
            "seg_disp": cur_seg_disp,        # ← 该段标题里的船名(已知才采用, 空=用当前显示名)
        })
    # 未标航线的首段(段头只有船代码、无 lane): 继承本文件里第一个已知航线,
    # 避免产生空 lane / 假 lane 分组(如 ZHONG GU CHENG DU 首段 -> AEM)。
    lanes_in_file = [rr["row_route"] for rr in raw if is_lane_code(rr["row_route"])]
    if lanes_in_file:
        for rr in raw:
            if not rr["row_route"]:
                rr["row_route"] = lanes_in_file[0]
    # Voy.No 向上就近: 每行若空, 向上(表中更靠上)找最近的有航次号的行
    for i, rr in enumerate(raw):
        if rr["voy_raw"]:
            continue
        for j in range(i - 1, -1, -1):
            if raw[j]["voy_raw"]:
                rr["voy_raw"] = raw[j]["voy_raw"]; break
    # 统一日期格式 + 写入display
    for rr in raw:
        for tcol in (5, 6, 8, 9, 10, 11):
            rr["display"][tcol] = norm_date_value(rr["display"].get(tcol))
        rr["display"][7] = rr["voy_raw"]
        rr["voy"] = rr["voy_raw"]
    return {"route": route, "code": code, "rows": raw,
            "seg_names": seg_names_seen,          # 本文件采用过的段船名(按出现顺序)
            "seg_names_ignored": seg_names_ignored}  # 未登记/别船的段标题船名(仅告警)

def load_vessel_csv(path):
    """GitHub 仓库内 vessel.csv: 船名(或文件夹名)-> {code, display}。用户手动维护。
    显示名取 ship 列原始值; 代码取 code 列。两机 git pull 同步。"""
    d = {}
    if not os.path.exists(path):
        return d
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            ship = (row.get("ship") or "").strip()
            code = (row.get("code") or "").strip()
            if ship:
                d[norm(ship)] = {"code": code, "display": ship}
    return d

def load_pic(path):
    """PIC 权威表: 优先 xlsx(人工编辑主文件), 回退 csv(镜像)。按文件夹名取PIC。
    取不到返回空dict(回退旧大Excel)。"""
    if str(path).lower().endswith(".xlsx"):
        return _load_pic_col(path, "folder", "pic")
    return _load_pic_csv(path)

def _pic_cols(ws):
    """按【表头名】定位 PIC汇总 的列号 —— 不再硬编码列位。

    背景(2026-11-06): 用户在 B「船名(显示)」与原「文件夹名」之间插入了
    C「重命名」列, 原布局 1=航线 2=船名 3=文件夹名 4=船代码 5=PIC 6=状态
    整体右移一位 —— 硬编码列位会读到空值, 全船队丢代码/显示名(FATAL)。
    现按表头关键字定位, 列序再变也不会错; 表头识别不到时回退旧布局。
    返回 {'route','display','rename','folder','code','pic','status'}, 缺失的键不出现。
    """
    cols = {}
    for c in range(1, ws.max_column + 1):
        h = norm_h(ws.cell(PIC_HEADER_ROW, c).value)
        if not h:
            continue
        if 'route' not in cols and h in ("航线", "SERVICE", "ROUTE", "LANE", "服务"):
            cols['route'] = c
        elif 'rename' not in cols and any(norm_h(k) in h for k in PIC_RENAME_HEADER_KEYS):
            cols['rename'] = c
        elif 'folder' not in cols and ("文件夹" in h or h.startswith("FOLDER")):
            cols['folder'] = c
        elif 'code' not in cols and ("代码" in h or "CODE" in h):
            cols['code'] = c
        elif 'display' not in cols and ("船名" in h or "VESSEL" in h or "SHIP" in h or "DISPLAY" in h):
            cols['display'] = c
        elif 'pic' not in cols and h.startswith("PIC"):
            cols['pic'] = c
        elif 'status' not in cols and ("状态" in h or "STATUS" in h):
            cols['status'] = c
    # 兜底: 表头没认出来时用旧布局(插入"重命名"列之前的列序)
    if 'folder' not in cols and 'code' not in cols:
        cols.setdefault('display', 2); cols.setdefault('folder', 3)
        cols.setdefault('code', 4);    cols.setdefault('pic', 5)
        cols.setdefault('status', 6)
    return cols

def _load_pic_xlsx(path):
    return _load_pic_col(path, "folder", "pic")

def _load_pic_csv(path):
    d = {}
    if not os.path.exists(path):
        return d
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            fol = (row.get("文件夹名") or row.get("folder") or "").strip()
            pic = (row.get("PIC") or row.get("pic") or "").strip()
            if fol:
                d[norm(fol)] = pic
    return d

def load_pic_code_map(path):
    """PIC汇总.xlsx「船代码」列 -> {规范化文件夹名: 船代码}。
    这是 vessel code 的【唯一权威源】(2026-09-30 用户确认: 船代码与 PIC 都只认这张表,
    不再回退 vessel.csv / 硬编码兜底表)。列位置按表头定位(见 _pic_cols)。"""
    return _load_pic_col(path, "folder", "code")

def _load_pic_col(path, key_name, val_name):
    """PIC汇总.xlsx 通用取值: 以 key_name 列(如 'folder')为键, 取 val_name 列(如 'code')的值。
    列位置【按表头定位】, 见 _pic_cols() —— 用户加减列不会影响取值。"""
    d = {}
    if not os.path.exists(path):
        print(f"  [FATAL] PIC汇总.xlsx 不可读(权威源缺失): {path}")
        return d
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        print(f"  [FATAL] PIC汇总.xlsx 打开失败(权威源缺失): {e}")
        return d
    ws = wb[wb.sheetnames[0]]
    cols = _pic_cols(ws)
    kc, vc = cols.get(key_name), cols.get(val_name)
    if not kc or not vc:
        _hdr = [str(ws.cell(PIC_HEADER_ROW, c).value) for c in range(1, ws.max_column + 1)]
        print(f"  [FATAL] PIC汇总.xlsx 找不到「{key_name}」/「{val_name}」列 —— 表头={_hdr}")
        return d
    for r in range(PIC_HEADER_ROW + 1, ws.max_row + 1):
        k = ws.cell(r, kc).value
        v = ws.cell(r, vc).value
        if k and str(k).strip() and v and str(v).strip():
            d[norm(str(k).strip())] = str(v).strip()
    return d

def load_pic_display_map(path):
    """PIC汇总.xlsx「船名(显示)」列 —— 页面显示名的【唯一权威源】, key = 文件夹名列。
    列位置按表头定位(2026-11-06 用户插入"重命名"列后不再硬编码)。"""
    return _load_pic_col(path, "folder", "display")

def _find_rename_col(ws):
    """在 PIC汇总表头行里找 rename 列。用户 2026-11-06 实际用的表头是「重命名」(C列)。
    表头匹配宽松: 重命名 / RENAME / 曾用名 / 旧船名 / 原名 / Former Name 均认。"""
    return _pic_cols(ws).get("rename")

def load_pic_rename_map(path):
    """PIC汇总.xlsx「重命名」列: {规范化文件夹名: [登记名1, 登记名2, ...]}。

    用户 2026-11-06: 改船名后, 源文件旧航段仍写旧船名, 旧名必须在这里登记,
    否则会被当成"别船残留"忽略(见 pick_seg_name)。列位置按表头定位, 兜底 G 列。
    多个名字用 ; , ， 、 / 分隔。无该列/全空时返回空 dict(行为与改动前一致)。
    """
    if not os.path.exists(path):
        return {}
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        print(f"  [WARN] PIC汇总.xlsx 打开失败, 跳过曾用名(重命名)读取: {e}")
        return {}
    ws = wb[wb.sheetnames[0]]
    col = _find_rename_col(ws)
    if not col:
        return {}
    cols = _pic_cols(ws)
    fol_col = cols.get("folder") or 3
    d = {}
    for r in range(PIC_HEADER_ROW + 1, ws.max_row + 1):
        fol = ws.cell(r, fol_col).value
        val = ws.cell(r, col).value
        if not fol or val is None:
            continue
        names = [x.strip() for x in RENAME_SPLIT_RE.split(str(val)) if x.strip()]
        if names:
            d[norm(str(fol).strip())] = names
    if d:
        print(f"  [曾用名] PIC汇总「重命名」列(第{col}列) 读到 {len(d)} 艘船的名字登记")
    return d

def build_vessel_name_map(display, folder, aliases):
    """构造本船【已知名集合】: 规范化名字 -> 标准显示写法。

    - 当前显示名(display) / 文件夹规范名 -> 统一映射到 display
    - 每个曾用名(rename 列) -> 保留用户登记时的写法(旧船名原样显示)
    用于判定源文件段标题里的船名是否属于本船。
    """
    m = {}
    for n in (display, folder):
        if n:
            m[norm(n)] = display or n
    for a in aliases or []:
        if a and norm(a) not in m:
            m[norm(a)] = a
    return m

def pick_seg_name(c4_val, c9_val, name_map):
    """从段标题行的 C4/C9 里挑出【本船已知的船名】, 返回标准写法; 挑不到返回 ""。

    源里段标题布局两种: C4=船名/C9=代码, 或 C4=代码/C9=船名 —— 两个位置都看。
    只有落在本船已知名集合(当前名 + 曾用名 + 文件夹名)内才采用,
    其它文字(残留的别船船名、'DOC Switch Only'、'MON 1600 - TUE 0500' 等)一律不采。
    """
    if not name_map:
        return ""
    for v in (c4_val, c9_val):
        if isinstance(v, str):
            k = norm(v)
            if k and k in name_map:
                return name_map[k]
    return ""

def find_unregistered_seg_name(c4_val, c9_val):
    """段标题里出现、但不属于本船的"像船名的文本" —— 仅用于告警提示(不采用)。
    过滤掉代码/时间段/备注词/航线码, 减少噪音。"""
    for v in (c4_val, c9_val):
        if not isinstance(v, str):
            continue
        s = v.strip()
        if len(s) < 4 or not any(ch.isalpha() for ch in s):
            continue
        if re.fullmatch(r"[A-Z]{2,6}\d{0,3}", s):          # 纯代码(H728/CUHP/KRTM)
            continue
        if re.search(r"\d{1,2}[:.]?\d{0,2}\s*-\s*\w{2,3}\s*\d", s):   # 时间窗 TUE 1500 - TUE 2400
            continue
        if re.match(r"^(MON|TUE|WED|THU|FRI|SAT|SUN)\b", s, re.I):
            continue
        if re.search(r"(OMIS|OMIT|DOC SWITCH|BUNKER|SUPPLY|CHANGE SHIP|REMARK)", s, re.I):
            continue
        if norm(s) in KNOWN_LANES or is_port_code(s):
            continue
        return s
    return ""

def canon_route(folder, src_route):
    """算规范航线码: 先应用文件夹级覆盖, 再做同航线合并, 空则回退。"""
    if folder in ROUTE_OVERRIDE:
        r = ROUTE_OVERRIDE[folder]
    else:
        r = src_route
    r = ROUTE_ALIAS.get(norm(r), r)
    if norm(r) in ("", None):
        r = ROUTE_FALLBACK
    return r

def build_route_order(groups):
    """分组顺序: 跟随 ROUTE_ORDER 常量(固化, 可编辑); 常量里没有的新航线追加到末尾(按字母序)。"""
    seen = [r for r in ROUTE_ORDER if norm(r) in groups]
    extra = sorted([r for r in groups if norm(r) not in [norm(x) for x in ROUTE_ORDER]])
    return seen + extra

def main():
    ap = argparse.ArgumentParser(description="按当前船队重建 CUL DAILY MOVEMENT 大Excel")
    ap.add_argument("--src", default=DEFAULT_SRC)
    ap.add_argument("--vessel", default=VESSEL_CSV, help="GitHub vessel.csv (船名->代码/显示名)")
    ap.add_argument("--pic", default=DEFAULT_PIC, help="PIC 汇总.xlsx (人工编辑主文件, 文件夹名->PIC)")
    ap.add_argument("--output", default=DEFAULT_OUT)
    ap.add_argument("--today", default=None, help="基准日 YYYY-MM-DD, 默认今天(用于选最近船期行)")
    ap.add_argument("--window", type=int, default=WINDOW_DAYS, help="兼容旧参数, 已被 --year 取代")
    ap.add_argument("--year", type=int, default=2026, help="起始年份(默认2026): 从该年1/1加载, 并包含下一年的跨年船期")
    ap.add_argument("--src-next", default="", help="下一年船期目录(默认自动取 src 同级的 year+1, 如 2027)")
    ap.add_argument("--no-next-year", action="store_true", help="关闭下一年目录扫描(仅读 --src)")
    ap.add_argument("--no-backup", action="store_true")
    args = ap.parse_args()

    today = datetime.strptime(args.today, "%Y-%m-%d").date() if args.today else date.today()
    # 跨年窗口: 源文件里已有下一年船期(2026-11 扫描到 33 船/664 个 2027 日期单元格,
    # 最远 2027-05-05)。旧逻辑把 hi 卡在 {year}-12-31, 这些 2027 行被静默丢弃 ——
    # 典型症状: HONG DA XIN 728 的 2649W/2027-01-04 在网页/导出里看不到。
    # 改为加载 {year} 1/1 起、覆盖整个下一年; 不再按 today±window 截断。
    lo = date(args.year, 1, 1)
    hi = date(args.year + 1, 12, 31)

    print(f"[基准日] {today}  年份窗口 {args.year}+1 -> [{lo} ~ {hi}]")
    print("=== 1/4 读权威表(PIC汇总 = 船代码/显示名/PIC/曾用名 的唯一来源) ===")
    pic_tbl = load_pic(args.pic)                    # C文件夹名 -> E PIC
    pic_code_tbl = load_pic_code_map(args.pic)      # C文件夹名 -> D 船代码  (唯一权威)
    pic_disp_tbl = load_pic_display_map(args.pic)   # C文件夹名 -> B 显示名  (唯一权威)
    pic_rename_tbl = load_pic_rename_map(args.pic)  # C文件夹名 -> [曾用名...] (G列 rename)
    if pic_code_tbl or pic_disp_tbl:
        print(f"  [权威源] PIC汇总.xlsx: {len(pic_code_tbl)} 条代码 / {len(pic_disp_tbl)} 条显示名 / {len(pic_tbl)} 条PIC")
    else:
        print("  [FATAL] PIC汇总.xlsx 未读到任何条目 —— 船代码与显示名将缺失, 请检查该表是否可打开")

    # 载入历史自动吸收的新航线码(上一次 build 落盘的), 本次扫描即可直接认得它们
    _pre = load_dynamic_lanes()
    if _pre:
        print(f"  [新航线] 载入历史记录 {_pre} 条")

    print("=== 2/4 扫描当前船队(本年 + 下一年, 含 已下线船舶/) ===")
    fleet = collect_vessel_folders(args.src)   # [(path, folder, base, retired)]
    next_dir = "" if args.no_next_year else (args.src_next or next_year_dir(args.src, args.year))
    next_fleet = collect_vessel_folders(next_dir) if next_dir and os.path.isdir(next_dir) else []
    next_by_key = {norm(b): (p, f, b, r) for (p, f, b, r) in next_fleet}
    if next_dir:
        print(f"  下一年目录: {next_dir} -> 船目录 {len(next_fleet)} 个"
              + (" (不存在, 跳过)" if not os.path.isdir(next_dir) else ""))
    # 下一年独有的船目录追加到船队末尾(2026 船在前, 保证同船重复时 2027 后出现、优先级更高)
    _base_keys = {norm(b) for (_p, _f, b, _r) in fleet}
    fleet_ext = list(fleet) + [x for x in next_fleet if norm(x[2]) not in _base_keys]
    ships = []   # {folder, route, code, display, rows, retired}
    retired_cnt = sum(1 for _f in fleet_ext if _f[3])
    print(f"  扫描到船目录 {len(fleet_ext)} 个 (本年 {len(fleet)} + 下一年独有 {len(fleet_ext)-len(fleet)}"
          f" | 在营 {len(fleet_ext)-retired_cnt} / 已下线 {retired_cnt})")
    # 全船队目录名集合: 用于识别"改船名后旧目录没删, 同一艘船被当成两条"的情况
    _fleet_keys = {norm(b) for (_p, _f, b, _r) in fleet_ext if b}
    for folder_path, fol, base, retired in fleet_ext:
        p = latest_xlsx(folder_path)
        if not p:
            print(f"  [WARN] 无xlsx跳过: {fol}"); continue
        key = norm(base)      # 权威表按【去除下线标记的规范船名】查找
        # ── vessel code 与显示名: 只认 PIC汇总.xlsx(2026-09-30 用户确认的唯一权威源) ──
        vcode = pic_code_tbl.get(key)
        if not vcode:
            print(f"  [WARN] PIC汇总.xlsx 未登记船代码: {base} → 请在该表 D 列补登 (D=代码, keys C=文件夹名)")
        # 显示名: PIC汇总 B列唯一权威; 未登记时回退文件夹规范名
        disp = pic_disp_tbl.get(key) or base
        if not pic_disp_tbl.get(key):
            print(f"  [WARN] PIC汇总.xlsx 未登记显示名: {base} → 请在该表 B 列补登")
        # 曾用名(rename 列): 改过船名的船, 源文件旧航段仍写旧名 —— 旧名必须登记在这里,
        # 否则会被当成"别船残留"忽略掉(见 pick_seg_name)。
        aliases = pic_rename_tbl.get(key, [])
        # 自检(2026-11-06): B列显示名若等于「重命名」列里的旧名, 说明只改了文件夹名、
        # 忘了把显示名换成新船名 —— 此时新旧两个航段都会显示成旧名(详见 build_vessel_name_map)。
        _alias_keys = {norm(a) for a in aliases if a}
        if _alias_keys and key and norm(disp) in _alias_keys:
            print(f"  [WARN] {base}: PIC汇总 B列显示名「{strip_retired(disp)}」= 「重命名」列登记的旧名。"
                  f" 当前名应填新船名, 否则旧/新航段都会显示成旧名。")
        name_map = build_vessel_name_map(strip_retired(disp), base, aliases)
        d = read_source(p, vessel_code=vcode, folder_name=base,
                        alias_names=aliases, name_map=name_map)
        # ── 跨年合并: 同一条船在下一年目录也有船期时, 重复行【下一年优先】 ──
        nx = next_by_key.get(norm(base))
        if nx:
            np_ = latest_xlsx(nx[0])
            if np_:
                dn = read_source(np_, vessel_code=vcode, folder_name=base,
                                 alias_names=aliases, name_map=name_map)
                d["rows"], _ov = merge_year_rows(d["rows"], dn["rows"], f"{base} ({args.year+1})")
                for _k in ("seg_names", "seg_names_ignored"):
                    d[_k] = list(dict.fromkeys((d.get(_k) or []) + (dn.get(_k) or [])))
        route = canon_route(base, d["route"])   # 应用覆盖+合并(覆盖表按规范船名)
        # 船代码: PIC汇总唯一权威; 未登记时才回退源 R1C9(避免页面出现空代码)
        code = vcode or d["code"]
        if retired:
            disp = strip_retired(disp) + RETIRED_SUFFIX   # 网页端靠此后缀识别已下线船
        # ── 段船名诊断日志(每船一行, 便于核对改名是否被正确识别) ──
        _seen = d.get("seg_names") or []
        _ign = d.get("seg_names_ignored") or []
        if _seen or _ign:
            _s = ", ".join(_seen) if _seen else "—"
            print(f"  [{base}] 段标题船名 采用: {_s}" + (f" | 未登记忽略: {', '.join(_ign)}" if _ign else ""))
            if _ign:
                print(f"     └ 若 {', '.join(_ign)} 确为本船【改名前】的船名, 请在 PIC汇总 rename 列登记;"
                      f" 否则视为源文件残留, 已按当前名 {strip_retired(disp)} 显示")
                # 自检: 被忽略的名字若正好是另一个【仍在磁盘上】的船目录 -> 多半是改名后
                # 旧目录没删, 同一艘船会在页面上出现两次(旧名一块 + 新名一块), 且各占各的VID。
                _dup = [n for n in _ign if norm(n) in _fleet_keys and norm(n) != key]
                if _dup:
                    print(f"  [提示] {base}: 段标题里的「{', '.join(_dup)}」正好是磁盘上另一个船目录。"
                          f" 若两者实为同一艘船(改名后旧目录没删), 请移除旧目录; 否则忽略本条。")
        # ── 按 (逐行航线, 该段船名) 拆分子块(支持一船多段 + 一艘船改名前后的不同船名)
        #     但拆之前先用 ±30天窗口过滤: 只有多段同时有窗口内数据才拆;
        #     历史航次(如 CUL HUANGPU 的 CHT/SL1/CST)无窗口内数据则自动忽略。 ──
        # 当前船名: 必须带上 -已下线 后缀 —— 网页端 isDecommissioned()/Vessel Calls
        # 都靠这个标记识别下线船。早先写成 strip_retired(disp) 会让下线标记在
        # 筛选下拉与 Vessel Calls 里消失(2026-11-06 自检发现)。
        _cur_name = disp
        sub_routes = {}   # (route, seg_disp) -> [rows with row_route]
        for rr in d["rows"]:
            sr = canon_route(base, rr.get("row_route", route))
            # 段名统一去 -已下线 后缀再分组, 避免同一艘下线船拆出"带后缀/不带后缀"两块
            seg_name = strip_retired(rr.get("seg_disp") or disp)
            sub_routes.setdefault((sr, seg_name), []).append(rr)
        # 对每段检查是否有 窗口内数据
        active_segments = {}
        for seg_key, sub_rows in sub_routes.items():
            has_data = any(rr.get("etb") is not None and lo <= rr["etb"].date() <= hi for rr in sub_rows)
            if has_data:
                active_segments[seg_key] = sub_rows
        if len(active_segments) > 1:
            _desc = ", ".join(f"{r}/{n}" for (r, n) in active_segments.keys())
            print(f"  [{base}] 拆为 {len(active_segments)} 个航线段(仅窗口内有数据): {_desc}")
        elif len(active_segments) == 0:
            # 整个文件都没有窗口内数据 — 保留第一段(船仍显示, 只是无港口行)
            if not sub_routes:
                # 源文件没有任何有效数据行(如 sheet 无 PORT 表头 / 格式异常, 例 NWTR),
                # sub_routes 为空 -> next(iter()) 会抛 StopIteration 中断整条流水线。
                # 跳过该船, 让其余船照常生成; 它会在页面上暂时消失, 待源文件修复后自动回来。
                print(f"  [WARN] {base}: 源文件无有效数据行(表头/格式异常), 本次跳过该船(不影响其余船)")
                continue
            first_k = next(iter(sub_routes))
            active_segments = {first_k: sub_routes[first_k]}
        for (sub_r, seg_name), sub_rows in active_segments.items():
            # 下线船统一补后缀(网页端靠该标记识别下线船)
            _disp = strip_retired(seg_name)
            if retired and not _disp.endswith(RETIRED_SUFFIX):
                _disp += RETIRED_SUFFIX
            # vid = 船身份(同一 folder = 同一条船), 前端据此把改名前后的段合并统计
            ships.append({"folder": base, "vid": base, "route": sub_r, "code": code,
                          "display": _disp, "cur": _cur_name,
                          "rows": sub_rows, "retired": retired})
    _ret_blocks = sum(1 for s in ships if s.get("retired"))
    print(f"  写出船块数: {len(ships)} (在营 {len(ships)-_ret_blocks} / 已下线 {_ret_blocks})")

    # 落盘本次吸收到的新航线码, 供 gen_html(独立进程) 下一轮读取
    if AUTO_ABSORB_LANES and DYNAMIC_LANES:
        _n = save_dynamic_lanes()
        if _n >= 0:
            print(f"  [新航线] 已写入 {os.path.basename(DYNAMIC_LANES_FILE)} "
                  f"(累计 {_n} 条): {', '.join(sorted(DYNAMIC_LANES))}")
    elif AUTO_ABSORB_LANES:
        # 恒打印一行, 便于每轮日志确认"吸收机制确实跑了、只是本轮无新航线",
        # 而不是让人误以为代码没生效。
        _f = DYNAMIC_LANES_FILE
        _h = (json.load(open(_f, encoding="utf-8")).get("lanes", [])
              if os.path.exists(_f) else [])
        print(f"  [新航线] 本轮无新航线需吸收 (已登记 {len(_h)} 条: "
              f"{', '.join(sorted(_h)) or '无'})")
    else:
        print("  [新航线] 自动吸收已关闭 (AUTO_ABSORB_LANES=False)")

    print("=== 3/4 分组排序 + 写表 ===")
    # 分组
    groups = {}
    for s in ships:
        groups.setdefault(norm(s["route"]), []).append(s)
    # 顺序: 跟随 ROUTE_ORDER 常量(固化), 新航线追加末尾
    ordered_routes = build_route_order(groups)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CUL DAILY MOVEMENT"
    # 列宽
    widths = [10,8,7,10,11,11,10,10,16,16,16,7,11,11,8,14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    row = 1
    seg_fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E78")
    hdr_fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
    bold = openpyxl.styles.Font(bold=True)
    thin = openpyxl.styles.Side(style="thin", color="BFBFBF")
    border = openpyxl.styles.Border(left=thin, right=thin, top=thin, bottom=thin)

    def setc(r, c, v, font=None, fill=None, bd=False, merge_to=None):
        cell = ws.cell(r, c, v)
        if font: cell.font = font
        if fill: cell.fill = fill
        if bd: cell.border = border
        if merge_to:
            ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=merge_to)
        return cell

    blocks_written = 0
    for route in ordered_routes:
        grp = sorted(groups[norm(route)], key=lambda s: norm(s["folder"]))
        # 段标题(C1='#VALUE!' 与 C4=标题 为两个独立单元格, 不合并)
        setc(row, 1, "#VALUE!", font=bold, fill=seg_fill)
        setc(row, 4, SEGMENT_TITLE, font=bold, fill=seg_fill)
        row += 1
        for s in grp:
            fol = s["folder"]
            disp = s["display"]
            # PIC: P盘PIC汇总.xlsx(权威); 取不到则留空待补
            pic_raw = pic_tbl.get(norm(fol))
            pic_clean = str(pic_raw).replace("PIC:", "").replace("PIC :", "").strip() if pic_raw else ""
            # 块头
            setc(row, 1, route, font=bold)
            setc(row, 4, disp, font=bold)
            setc(row, 8, "DATE")
            setc(row, 9, s["code"])
            # C16 = 块标志行。除 "PIC:" 外附两个隐藏元数据, 供 gen_html 识别"同一条船":
            #   VID = 船身份(同一文件夹 = 同一条船, 改船名后仍是它)
            #   CUR = 当前船名(改名后 PIC/文件夹的最新名)
            # 改名前后的两个段: C4 各写当时的船名(旧名/新名), VID 相同 -> 页面合并统计。
            _vid = str(s.get("vid") or fol or "").replace("|", "/").replace("=", "-").strip()
            _cur = str(s.get("cur") or disp or "").replace("|", "/").replace("=", "-").strip()
            setc(row, 16, "PIC: " + pic_clean + " |VID=" + _vid + " |CUR=" + _cur)
            row += 1
            # 列头
            for c, h in enumerate(COL_HEADERS, 1):
                setc(row, c, h, font=bold, fill=hdr_fill, bd=True)
            row += 1
            # 港口行(窗口内)
            shown = 0
            for rr in s["rows"]:
                if rr["etb"] is None:
                    continue
                d = rr["etb"].date()
                if not (lo <= d <= hi):
                    continue
                for c in range(1, 18):   # 写 1..17, 含第17列 ETD Delay/Ahead
                    setc(row, c, rr["display"].get(c), bd=True)
                row += 1; shown += 1
            # Remark: 源文件所有行 remark, 不限于最接近今天
            # ⚠️ 2026-11-05 修 HONG DA XIN 728「12月宁波莫名出现 Bunkering」:
            #    ① port 必须用【源表原文】(display[1]), 不能用归一化后的 rr['port']
            #       —— 归一化会把 'SGSIN(Bunkering)' 变成 'SGSIN(BUNKERING)', 与网页端
            #          显示的原文大小写不一致, gen_html 全等比对必然失败;
            #    ② 追加 ETA 日期(mm/dd), 用于区分「同一 voy 同一港口」的多次挂靠
            #       (如 2647W CNNGB 有 11/21 与 12/06 两条, 只靠 voy+port 无法定位);
            #    ③ 不在窗口内的行不写 remark —— 页面上没有那一行, 写了也无处可挂,
            #       旧逻辑会把它兜底甩到块内最后一行, 造成张冠李戴。
            for i, rr in enumerate(s["rows"]):
                rem = rr["remark"]
                if not rem: continue
                if rr["etb"] is None:
                    continue
                if not (lo <= rr["etb"].date() <= hi):
                    continue
                voy = rr["voy"] or nearest_voy_upward(s["rows"], i)
                port_raw = rr["display"].get(1)
                port_raw = str(port_raw).strip() if port_raw is not None else str(rr["port"])
                eta_v = rr["display"].get(9)
                eta_txt = eta_v.strftime("%m/%d") if isinstance(eta_v, datetime) else ""
                txt = " ".join(f"Remark:{voy} {port_raw} {eta_txt} {rem}".split())
                setc(row, 1, txt)
                row += 1
            row += 1   # 块间空行
            blocks_written += 1
        row += 1   # 段间空行

    print("=== 4/4 保存 ===")
    os.makedirs(os.path.dirname(args.output), exist_ok=True)
    if os.path.exists(args.output) and not args.no_backup:
        bak = args.output + ".bak_" + datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copy2(args.output, bak)
        print(f"  已备份 -> {bak}")
    wb.save(args.output)
    print(f"  航线组数: {len(ordered_routes)}  写出船块数: {blocks_written}")
    print(f"  输出: {args.output}")

if __name__ == "__main__":
    raise SystemExit(main())
