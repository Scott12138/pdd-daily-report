# pdd_report_daily.py - 拼多多出单日报统计
# 功能：读取拼多多订单Excel，按状态过滤，提取字段并生成规范数据表

import os
import re
import sys
import csv
from typing import Optional
from tkinter import Tk, filedialog, messagebox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from datetime import datetime


# ============================
# 配置
# ============================
def get_desktop_path() -> str:
    """
    获取当前系统桌面路径。
    Windows 下通过注册表读取真实桌面路径，
    兼容桌面被迁移到非默认位置（如 D:\\桌面）的情况。
    """
    if sys.platform == "win32":
        try:
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders"
            )
            desktop, _ = winreg.QueryValueEx(key, "Desktop")
            winreg.CloseKey(key)
            return desktop
        except Exception:
            pass
    # macOS / Linux 或注册表读取失败时的兜底
    return os.path.join(os.path.expanduser("~"), "Desktop")

DESKTOP = get_desktop_path()

HEADERS = [
    "序号", "日期", "地址", "规格", "颜色", "尺寸", "总米数",
    "封口", "封口个数", "滑轮", "滑轮个数", "膨胀螺丝/套", "子母螺丝/套",
    "免钉胶/套", "安装码", "安装码数量", "连接器", "连接器数量",
    "配件", "配件数量", "备注", "订单号", "快递单号/订单编号", "异常说明"
]

OUTPUT_KEYS = [
    "序号", "日期", "地址", "规格", "颜色", "尺寸", "总米数",
    "封口", "封口个数", "滑轮", "滑轮个数", "膨胀螺丝/套", "子母螺丝/套",
    "免钉胶/套", "安装码", "安装码数量", "连接器", "连接器数量",
    "配件", "配件数量", "备注", "订单号", "快递单号/订单编号", "异常说明"
]

# 有效订单状态（只保留这些状态的行）
VALID_STATUSES = {"已发货，待收货", "已发货，退款成功", "已收货", "已收货，退款成功"}

# 无效备注关键词：备注里出现这些词的订单并未实际发单，
# 整条视为无效数据，既不进明细表，也不进配件统计表。
# 注意：不要加入"不要"（备注里常见"不要发错/不要切错"，是正常订单的叮嘱）。
INVALID_REMARK_KEYWORDS = ("废除", "作废", "废单", "暂不发货", "取消")

# 快递商家识别映射
EXPRESS_MAP = {
    "YT": "圆通",
    "JT": "极兔",
    "DPK": "德邦",
}

# 中文数字映射
CHINESE_NUMBERS = {
    "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
    "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15,
    "十六": 16, "十七": 17, "十八": 18, "十九": 19, "二十": 20,
    "三十": 30, "四十": 40, "五十": 50, "六十": 60, "七十": 70,
    "八十": 80, "九十": 90, "百": 100
}


# 配件统计表的品类顺序（与仓库配件表 1105 的大类一致）
STAT_CATEGORIES = ["轨道", "封口", "安装码", "滑轮", "连接器", "辅料", "配件"]

# 竖版明细统计表只统计"配件"，轨道不是配件（它是行标识）
VERT_CATEGORIES = ["封口", "安装码", "滑轮", "连接器", "辅料", "配件"]

# 横版透视表的大类列（辅料把膨胀螺丝/子母螺丝/免钉胶合并成一个大类）
PIVOT_CATS = ["封口", "滑轮", "安装码", "连接器", "辅料", "配件"]

# 异常行标红样式（Excel 标准"错误"配色）
RED_FILL = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
RED_FONT = Font(color="9C0006")

# 源文件行号：记录每条订单在源文件里的物理行号（表头算第 1 行），
# 表外配件要回到源表去核对时，直接按这个行号就能定位。
# 键名带下划线，避免和拼多多导出的字段重名。
SRC_LINE_KEY = "__源行号__"
# line_map 里"表外轨道"的行号用这个命名空间，跟配件大类区分开
TRACK_LINE_NS = "__表外轨道__"


# ============================
# 工具函数
# ============================

def parse_quantity(qty_str: str) -> str:
    """解析数量，支持阿拉伯数字和中文数字（含 二十三 / 一百 这类组合写法）"""
    if not qty_str:
        return "/"
    qty_str = qty_str.strip()
    # 尝试阿拉伯数字
    if qty_str.isdigit():
        return qty_str
    # 尝试中文数字
    if qty_str in CHINESE_NUMBERS:
        return str(CHINESE_NUMBERS[qty_str])
    # 组合写法：二十三、四十五、十、十五、二十、一百
    m = re.fullmatch(r"([一二三四五六七八九])?十([一二三四五六七八九])?", qty_str)
    if m:
        tens = CHINESE_NUMBERS.get(m.group(1), 1) if m.group(1) else 1
        ones = CHINESE_NUMBERS.get(m.group(2), 0) if m.group(2) else 0
        return str(tens * 10 + ones)
    m = re.fullmatch(r"([一二三四五六七八九])百", qty_str)
    if m:
        return str(CHINESE_NUMBERS[m.group(1)] * 100)
    # 无法识别，返回原值或 "/"
    return qty_str if qty_str else "/"


def detect_express_company(tracking_no: str) -> str:
    """根据快递单号前缀识别快递商家"""
    if not tracking_no:
        return ""
    tracking_no = tracking_no.strip().upper()
    for prefix, name in EXPRESS_MAP.items():
        if tracking_no.startswith(prefix):
            return name
    return ""


def format_date(date_str: str) -> str:
    """将发货时间处理为 '5月6号' 格式"""
    if not date_str:
        return ""
    try:
        # 优先匹配常见格式
        for fmt in ("%Y/%m/%d %H:%M:%S", "%Y年%m月%d日 %H:%M:%S",
                    "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M",
                    "%Y-%m-%d", "%Y年%m月%d日"):
            try:
                dt = datetime.strptime(str(date_str).strip(), fmt)
                return f"{dt.month}月{dt.day}号"
            except ValueError:
                continue
        # 无法解析时返回原值
        return str(date_str)
    except Exception:
        return str(date_str)


ACCESSORY_PATTERNS = {
    "款式/颜色": [
        "F-4", "黑色", "白色", "香槟色",
        "Z21", "Z22", "002", "004", "005", "006", "219", "骏派TS420"
    ],
    "滑轮": [
        "7字纳米大滑块", "7字纳米小滑块", "6号钢片两轮", "6号钢片四轮",
        "8号钢片两轮", "8号钢片四轮", "8号纳米两轮", "8号隐藏轮",
        "10号纳米两轮", "10号纳米两轮白色", "10钢片两轮白色",
        "15号轴承轮", "轴承轮", "合金轮", "钢片走珠"
    ],
    "封口": [
        "F-4", "Z21", "Z22", "002", "006", "219", "大方轨封口", "826封口"
    ],
    "安装码": [
        "28单侧码", "28单顶码", "20单顶码", "20单侧码",
        "20双顶码", "13单侧码", "13单顶码",
        "TP支架", "电动轨道L型支架"
    ],
    "配件": [
        # 由下方 CATALOG["配件"] 自动派生（见文件里 CATALOG_BY_NAME 之后的赋值），
        # 这里不再维护硬编码清单。
    ]
}


# ── 仓库配件标准目录 ──────────────────────────────────────────
# 来源：仓库配件(1).xls（2026-12-05 版），共 7 大类 / 117 小类。
# 统计表按这张表的标准名归类；表里没有的写法会归到「表外」。
CATALOG = {
    "轨道": [
        "219【白】", "219【黑】", "002【白】", "002【黑】", "004【白】", "004【黑】", "005【白】", "005【黑】",
        "006【白】", "006【黑】", "Z21【白】", "Z21【黑】", "Z22【白】", "Z22【黑】", "Z23【白】", "Z23【黑】",
        "Z23【香槟】", "Z27A【白】", "F-4【白】", "F-4【黑】", "F-4【香槟】", "CS846【白】", "CS847【白】",
        "C009【白】", "S-009【白】", "WR303【白】", "1001【白】", "TS420【白】", "826【白】", "HY-01",
        "纳米易拉中方", "Z27【白】", "CS847A【白】", "219【灰】",
    ],
    "封口": [
        "219封口【香槟】", "002封口【白】", "002封口【黑】", "006封口【白】", "006封口【黑】",
        "Z21封口【白】", "Z21封口【黑】", "Z22封口【白】", "Z22封口【黑】", "Z23封口【白】",
        "Z27A封口【白】", "F-4封口【白】", "F-4封口【黑】", "F-4封口【香槟】", "CS846封口【香槟】",
        "CS847封口【香槟】", "C009封口【白】", "S-009封口【香槟】", "WR303封口【白】", "1001封口【白】",
        "TS420封口【白】", "826封口【香槟】", "Z27封口【白】", "纳米易拉中方封口【白】",
        "CS847A封口【白】", "219封口【银灰】",
    ],
    "安装码": [
        "13号单侧码【白】", "13号单侧码【黑】", "13号单侧码【灰】", "13号双侧码【白】",
        "13号双侧码【黑】", "13号双侧码【灰】", "13号单顶码【白】", "13号双顶码【白】",
        "20号单顶码【白】", "20号单侧码【白】", "20号双顶码【白】", "20号双侧码【白】",
        "28号单顶码【白】", "28号双顶码【白】", "28号单侧码【白】", "28号双侧码【白】",
        "28号单侧码【黑】", "TP支架【白】", "电动轨道支架【白】",
    ],
    "滑轮": [
        "钢片走珠【白】", "7字纳米小滑块【白】", "7字纳米小滑块【黑】",
        "7字纳米大滑块【白】", "7字纳米大滑块【黑】", "6号钢片两轮【白】",
        "6号钢片两轮【黑】", "6号钢片四轮【白】", "6号钢片四轮【黑】",
        "8号钢片两轮【白】", "8号钢片两轮【黑】", "8号钢片四轮【白】",
        "8号钢片四轮【黑】", "8号隐藏轮【白】", "10号轴承轮【蓝】",
        "10号钢片两轮【白】", "10号纳米两轮【橙】", "10号纳米两轮【白】",
        "15号轴承轮【蓝】", "8号纳米两轮【白】", "8号纳米两轮【黑】",
    ],
    "连接器": [
        "F525连接器", "F630连接器", "F轨连接器",
        "Z23连接器", "1001连接器", "CS847连接器",
        "CS846连接器", "C009连接器", "219连接器",
        "WR303连接器", "826连接器",
    ],
    "辅料": [
        "膨胀螺丝", "子母螺丝", "免钉胶",
    ],
    "配件": [
        "F-4转弯器", "纳米易拉中方交叉器", "C009转弯器",
    ],
}

# 旧写法 → 仓库表新标准名（表里改了名/撤掉的叫法，仍认成新名字，不计表外）
NAME_ALIAS = {
    "F-4连接器": "F轨连接器",          # 新表把 F-4连接器 改名为 F轨连接器
    "电动轨道L型支架": "电动轨道支架",  # 新表把 电动轨道L型支架 改名为 电动轨道支架
}

CATALOG_BY_NAME = {}
for _cat, _items in CATALOG.items():
    for _name in _items:
        CATALOG_BY_NAME[_name] = _cat

# 「配件」大类的识别关键词直接从仓库表派生：以后表里多了新配件（比如这次的 C009转弯器），
# 只改上面的 CATALOG 一处就自动能识别，不会再出现"表里有、程序认不出"的情况。
ACCESSORY_PATTERNS["配件"] = sorted(
    {n.split("【")[0] for n in CATALOG["配件"]},
    key=len, reverse=True,
)

# 颜色别名：备注里的写法 → 仓库表的写法
COLOR_ALIAS = {
    "香槟色": "香槟", "白色": "白", "黑色": "黑", "灰色": "灰",
    "瓷白": "白", "雅黑": "黑", "银灰色": "银灰",
}

# 型号数字补"号"：13单侧码 → 13号单侧码、10钢片两轮 → 10号钢片两轮
# 注意"7字纳米大滑块"数字后面跟"字"，不能补
_NUMBER_PREFIX_RULES = [
    (r"^(\d{1,2})(?=(?:单|双))", r"\1号"),
    (r"^(\d{1,2})(?=(?:钢片|纳米|轴承|隐藏|合金))", r"\1号"),
]

# 规格前缀里出现这些词，说明备注没写轨道颜色、颜色标签其实属于后面的配件，
# 这时前缀不是型号（如 "CS847A 1.3米*1根 CS847A封口"），必须再收窄
_JUNK_PREFIX_RE = re.compile(
    r"米|根|个|套|封口|单侧码|双侧码|单顶码|双顶码|螺丝|支架|连接器|转弯器|滑块|轮"
)


def normalize_color_tags(text: str) -> str:
    """把【香槟色】【白色】这类写法统一成仓库表的【香槟】【白】"""
    def _rep(m):
        v = m.group(1).strip()
        return "【" + COLOR_ALIAS.get(v, v) + "】"
    return re.sub(r"【([^】]*)】", _rep, text)


def canon_name(name) -> str:
    """把一个配件名归一成仓库表的标准写法（不保证一定在表内）"""
    s = str(name or "").strip()
    s = re.sub(r"\s+", "", s)
    s = normalize_color_tags(s)
    for pat, rep in _NUMBER_PREFIX_RULES:
        s = re.sub(pat, rep, s)
    # 旧叫法归到新标准名（F-4连接器 → F轨连接器、电动轨道L型支架 → 电动轨道支架）
    for _old, _new in NAME_ALIAS.items():
        if _old in s:
            s = s.replace(_old, _new)
    return s


def lookup_catalog(name, fallback_cat: str):
    """
    查仓库表：命中返回 (标准名, 大类, True)；表外返回 (归一名, fallback_cat, False)

    备注经常省略颜色（如只写"TP支架"，仓库表里叫"TP支架【白】"）：
    若该型号在表里只有一种颜色，就认这一种；有多种颜色则判为表外，不瞎猜。

    反过来，备注多写了个颜色（如"F轨连接器【白】"）而表里该型号本身不分颜色，
    也归到表内那个名字，不算表外。
    """
    s = canon_name(name)
    cat = CATALOG_BY_NAME.get(s)
    if cat:
        return s, cat, True
    if "【" not in s and s:
        cands = [k for k in CATALOG_BY_NAME
                 if k.startswith(s) and re.fullmatch(r"【[^】]+】", k[len(s):])]
        if len(cands) == 1:
            return cands[0], CATALOG_BY_NAME[cands[0]], True
    elif "【" in s:
        base = re.sub(r"【[^】]*】", "", s)
        if base in CATALOG_BY_NAME:
            return base, CATALOG_BY_NAME[base], True
    return s, fallback_cat, False


def match_track(spec, color) -> str:
    """
    把「规格 + 颜色」拼成仓库表里的轨道小类名，如 219 + 【白】 → 219【白】。
    备注里"超薄Z21""可弯明装"这类带修饰词的写法，退化为按型号匹配。
    """
    spec = "" if str(spec).strip() in ("/", "None", "") else str(spec).strip()
    color = "" if str(color).strip() in ("/", "None", "") else str(color).strip()
    s = canon_name(f"{spec}{color}")
    if s in CATALOG_BY_NAME:
        return s
    color_tag = normalize_color_tags(color)
    # 表里轨道名大多带颜色，这里先去掉颜色再比型号（否则"超薄Z21"匹配不到 Z21【白】）
    models = sorted({n.split("【")[0] for n in CATALOG["轨道"]}, key=len, reverse=True)
    for model in models:
        if model in s:
            for cand in (model + color_tag, model):
                if cand in CATALOG_BY_NAME:
                    return cand
    return s


def _mask_spans(text: str, spans) -> str:
    """把已识别的片段等长替换成空格（索引不变，后续品类不会重复统计）"""
    for s_pos, e_pos in spans:
        text = text[:s_pos] + " " * (e_pos - s_pos) + text[e_pos:]
    return text


def load_accessory_patterns() -> dict:
    """返回硬编码固定的仓库配件关键词映射。"""
    return ACCESSORY_PATTERNS


# ============================
# 核心处理函数
# ============================

def bei_zhu_chai_jie(remark: str) -> dict:
    """
    商家备注拆解函数

    原内容大致格式为：
    "219【白】 3米*2根，1.3米*1根，1.6米*1根 1.8米*1根
     219封口 10个 13 单侧码20个 10 钢片两轮88个 膨胀螺丝 45套"

    拆解规则（对照案例表）：
      规格        → 开头型号前缀，如 "219"（不含【】）
      颜色        → 【颜色】标签，如 "【白】"（无颜色时为 /）
      尺寸        → 所有 "X米*Y根" 片段，用换行符拼接
      总米数      → 自动累加 X*Y
      封口        → "X封口 Y个" → 规格="X封口"，个数=Y
      安装码/数量 → "X 单侧码Y个" → 安装码="X 单侧码"，数量=Y
      滑轮/个数   → "X 钢片两轮Y个" → 滑轮="X 钢片两轮"，个数=Y
      膨胀螺丝/套 → "膨胀螺丝 Y套" → 数量=Y
      连接器/数量 → "连接器 Y个" → 连接器="连接器"，数量=Y
      配件/数量   → 未出现，预留
      无内容字段  → 填充 "/"

    返回字典，对应新表各列
    """
    if not remark or not remark.strip():
        return {
            "规格": "/", "颜色": "/", "尺寸": "/", "总米数": "/",
            "封口": "/", "封口个数": "/", "滑轮": "/", "滑轮个数": "/",
            "膨胀螺丝/套": "/", "子母螺丝/套": "/", "免钉胶/套": "/",
            "安装码": "/", "安装码数量": "/",
            "连接器": "/", "连接器数量": "/", "配件": "/", "配件数量": "/",
        }

    # 关键：把换行符等空白统一成空格，避免 \S 跨行匹配导致数值错位
    text = re.sub(r"\s+", " ", remark.strip())

    # --- 规格 & 颜色：拆分为两个独立字段 ---
    # 支持的型号前缀：219、Z21、Z22、002、004、005、006、大方轨、826 等
    _MODEL_HINTS = [
        "大方轨1001", "大方轨", "826", "219", "Z21", "Z22", "002", "004", "005", "006",
        "F-4", "骏派TS420", "Z23", "Z27A", "Z27", "CS846", "CS847", "CS847A",
        "C009", "S-009", "WR303", "1001", "TS420", "HY-01", "纳米易拉中方",
    ]
    color_match = re.search(r"【(.+?)】", text)
    color_value = color_match.group(1) if color_match else ""
    if color_match:
        prefix = text[:color_match.start()].strip()
        # 进一步检查前缀是否为空，如果是则尝试匹配常见型号
        if not prefix:
            for model in _MODEL_HINTS:
                if text.startswith(model + "【"):
                    prefix = model
                    break
        # 备注没写轨道颜色、颜色标签出现在配件后面时，前缀会把尺寸/配件一起吞进来
        # 例："CS847A 1.3米*1根 CS847A封口【白】4个" → 前缀 = "CS847A 1.3米*1根 CS847A封口"
        # 这类前缀不是型号，只保留其中的型号词；连型号都没有就置空，交给异常检查标红
        if prefix and _JUNK_PREFIX_RE.search(prefix):
            narrowed = ""
            for model in sorted(_MODEL_HINTS, key=len, reverse=True):
                if model in prefix:
                    narrowed = model
                    break
            prefix = narrowed
        spec = prefix  # 规格 = 前缀型号（不含颜色标签）
        color = f"【{color_value}】"  # 颜色 = 完整【颜色】
    else:
        # 没有【】时，尝试匹配型号作为规格（允许"超薄Z21"这类带修饰词的写法）
        spec = "/"
        color = "/"
        first_tok = text.split(" ")[0].strip()
        for model in sorted(_MODEL_HINTS, key=len, reverse=True):
            if model in first_tok:
                spec = model
                break
        # 首个词里带字母/数字、且不是尺寸片段 → 当作轨道型号（如 HY-01）
        if spec == "/" and first_tok and re.search(r"[A-Za-z0-9]", first_tok) \
                and "米" not in first_tok and "根" not in first_tok:
            spec = first_tok

    # --- 尺寸 & 总米数：支持 "X米*Y根" 和 "(a+b)米*Y根" 两种格式 ---
    # 支持半角() 和全角（）括号；分组1：括号表达式（如 "1.585+1.2"）；分组2：纯数字（如 "1.2"）；分组3：根数
    size_pattern = re.compile(r'(?:[()（）]([\d.+]+)[()（）]|([\d.]+))\s*米\s*\*\s*(\d+)\s*根')
    size_matches = size_pattern.findall(text)
    if size_matches:
        sizes = []
        total_m = 0.0
        for m_expr, m_simple, n_str in size_matches:
            n = int(n_str)
            if m_expr:   # (a+b+...)米 格式
                meters = sum(float(x) for x in m_expr.split('+'))
                # 括号内各项也统一保留3位小数展示
                parts = [f"{float(x):.3f}" for x in m_expr.split('+')]
                sizes.append(f"({'+'.join(parts)})米*{n}根")
            else:         # 普通 X米 格式
                meters = float(m_simple)
                sizes.append(f"{meters:.3f}米*{n}根")
            total_m += meters * n
        size_str = "，".join(sizes)
        total_m_rounded = round(total_m, 3)
        # 统一强制保留3位小数
        total_m_str = f"{total_m_rounded:.3f}"
    else:
        size_str, total_m_str = "/", "/"

    def _find_named_count(names, text):
        for name in sorted(set(names), key=len, reverse=True):
            if not name:
                continue
            if name in text:
                # 支持阿拉伯数字和中文数字
                m = re.search(re.escape(name) + r"\s*([一二三四五六七八九十\d]+)\s*个", text)
                if m:
                    qty = parse_quantity(m.group(1))
                    return name, qty
        return None, "/"

    patterns = load_accessory_patterns()

    # --- 配件（最先抓：抓完从文本里抹掉，避免"纳米易拉中方交叉器"被滑轮正则误吃） ---
    pei_items = []      # (在原文中的位置, 名称, 数量) —— 按原文顺序输出
    _pei_spans = []
    for pname in sorted(patterns.get("配件", []), key=len, reverse=True):
        for pm in re.finditer(
            re.escape(pname) + r"(?:【([^】]*)】)?\s*([一二三四五六七八九十\d]+)\s*个",
            text,
        ):
            color_tag = f"【{pm.group(1)}】" if pm.group(1) else ""
            pei_items.append((pm.start(), f"{pname}{color_tag}", parse_quantity(pm.group(2))))
            _pei_spans.append((pm.start(), pm.end()))

    # 等长替换成空格，索引不变，后续品类不会重复统计这几段
    masked = _mask_spans(text, _pei_spans)

    if pei_items:
        pei_items.sort(key=lambda x: x[0])
        pei_spec = "\n".join(n for _, n, _ in pei_items)
        pei_qty = "\n".join(q for _, _, q in pei_items)
    else:
        pei_spec, pei_qty = "/", "/"

    # --- 封口（支持多款：一条备注里可能同时有 CS846封口 和 CS847封口） ---
    # 抓完立刻抹掉，避免"纳米易拉中方封口"被滑轮正则误判
    _seal_pattern = re.compile(r"([^\s，,]+封口)(?:【([^】]*)】)?\s*([一二三四五六七八九十\d]+)\s*个")
    seal_specs, seal_qtys, _seal_spans = [], [], []
    for mm in _seal_pattern.finditer(masked):
        seal_specs.append(mm.group(1).strip() + (f"【{mm.group(2)}】" if mm.group(2) else ""))
        seal_qtys.append(parse_quantity(mm.group(3)))
        _seal_spans.append(mm.span())
    masked = _mask_spans(masked, _seal_spans)
    if seal_specs:
        seal_spec = "\n".join(seal_specs)
        seal_qty = "\n".join(seal_qtys)
    else:
        seal_spec, seal_qty = "/", "/"

    # --- 安装码（支持多款，格内换行） ---
    # 码类：group(1) 前缀, group(2) 码类型, group(3) 颜色, group(4) 数量
    _dan_pattern = re.compile(
        r"([^\s，,]+?)\s*(单侧码|双侧码|单顶码|双顶码)(?:【([^】]*)】)?\s*([一二三四五六七八九十\d]+)\s*个"
    )
    # 支架类（仓库表把 TP支架 / 电动轨道L型支架 也归在安装码下）
    _zj_pattern = re.compile(
        r"([A-Za-z\u4e00-\u9fff\-]*?支架)(?:【([^】]*)】)?\s*([一二三四五六七八九十\d]+)\s*(?:个|套)"
    )
    dan_items = []      # (位置, 名称, 数量, span)，最后按原文顺序输出
    for mm in _dan_pattern.finditer(masked):
        color_tag = f"【{mm.group(3)}】" if mm.group(3) else ""
        dan_items.append((mm.start(), f"{mm.group(1).strip()} {mm.group(2)}{color_tag}",
                          parse_quantity(mm.group(4)), mm.span()))
    for mm in _zj_pattern.finditer(masked):
        color_tag = f"【{mm.group(2)}】" if mm.group(2) else ""
        dan_items.append((mm.start(), f"{mm.group(1).strip()}{color_tag}",
                          parse_quantity(mm.group(3)), mm.span()))
    dan_items.sort(key=lambda x: x[0])
    masked = _mask_spans(masked, [x[3] for x in dan_items])
    if dan_items:
        dan_spec = "\n".join(x[1] for x in dan_items)
        dan_qty = "\n".join(x[2] for x in dan_items)
    else:
        dan_spec, dan_qty = "/", "/"

    # --- 滑轮（支持多款，格内换行） ---
    # group(1): 型号名称(含可选前缀数字), group(2): 颜色(可空), group(3): 数量
    # 前缀数字可选（如"轴承轮" / "10 钢片两轮" / "8号隐藏轮" 均可匹配）
    _wheel_pattern = re.compile(
        r"(\d*[ ]?[\w\u4e00-\u9fff]*?"
        r"(?:纳米|钢片|轴承轮|合金轮|滑块|走珠|隐藏轮)"
        r"[\w\u4e00-\u9fff]*?)"
        r"(?:【([^】]*)】)?"
        r"\s*([一二三四五六七八九十\d]+)\s*个"
    )
    wheel_all = _wheel_pattern.findall(masked)
    if wheel_all:
        lun_specs, lun_qtys = [], []
        for name, wheel_color, qty in wheel_all:
            color_tag = f"【{wheel_color}】" if wheel_color else ""
            lun_specs.append(f"{name.strip()}{color_tag}")
            lun_qtys.append(parse_quantity(qty))
        lun_spec = "\n".join(lun_specs)
        lun_qty = "\n".join(lun_qtys)
    else:
        # 兜底：从 patterns 字典里的自定义名称里找
        wheel_names = patterns.get("滑轮", []) + ["轴承轮", "合金轮", "8号纳米"]
        lun_spec, lun_qty = _find_named_count(wheel_names, masked)
        if lun_spec is None:
            lun_spec, lun_qty = "/", "/"

    # --- 膨胀螺丝 ---
    peng_match = None
    for pattern in [
        r"膨胀螺丝\s*([一二三四五六七八九十\d]+)\s*套",
        r"([一二三四五六七八九十\d]+)\s*膨胀螺丝\s*套",
        r"膨胀螺丝\s*([一二三四五六七八九十\d]+)",
        r"([一二三四五六七八九十\d]+)\s*膨胀螺丝",
    ]:
        peng_match = re.search(pattern, masked)
        if peng_match:
            break
    peng_qty = parse_quantity(peng_match.group(1)) if peng_match else "/"

    # --- 子母螺丝（仓库表 1105 新增辅料） ---
    zmu_match = re.search(r"子母螺丝\s*([一二三四五六七八九十\d]+)\s*(?:套|个|包)?", masked)
    zmu_qty = parse_quantity(zmu_match.group(1)) if zmu_match else "/"

    # --- 免钉胶 ---
    mdj_match = re.search(r"免钉胶\s*([一二三四五六七八九十\d]+)\s*(?:套|个|包)", masked)
    mdj_qty = parse_quantity(mdj_match.group(1)) if mdj_match else "/"

    # --- 连接器（保留型号，如 F-4连接器 / CS846连接器；支持一条备注多个） ---
    _lian_pattern = re.compile(
        r"([A-Za-z0-9][A-Za-z0-9\-]*连接器|大方轨1001连接器|大方轨连接器|F轨连接器|连接器)"
        r"(?:【([^】]*)】)?\s*([一二三四五六七八九十\d]+)\s*个"
    )
    lian_specs, lian_qtys = [], []
    for mm in _lian_pattern.finditer(masked):
        color_tag = f"【{mm.group(2)}】" if mm.group(2) else ""
        lian_specs.append(f"{mm.group(1)}{color_tag}")
        lian_qtys.append(parse_quantity(mm.group(3)))
    if lian_specs:
        lian_spec = "\n".join(lian_specs)
        lian_qty = "\n".join(lian_qtys)
    else:
        lian_spec, lian_qty = "/", "/"

    return {
        "规格":        spec,
        "颜色":        color,
        "尺寸":       size_str,
        "总米数":     total_m_str,
        "封口":       seal_spec,
        "封口个数":   seal_qty,
        "滑轮":       lun_spec,
        "滑轮个数":   lun_qty,
        "膨胀螺丝/套": peng_qty,
        "子母螺丝/套": zmu_qty,
        "免钉胶/套":   mdj_qty,
        "安装码":     dan_spec,
        "安装码数量": dan_qty,
        "连接器":     lian_spec,
        "连接器数量": lian_qty,
        "配件":       pei_spec,
        "配件数量":   pei_qty,
    }


def process_row(row_data: dict) -> dict:
    """
    处理单行数据，返回符合新表格式的字典

    row_data 包含原始行的各字段字典
    """
    # 提取所需字段
    order_id = str(row_data.get("订单号", "")).strip()
    order_status = str(row_data.get("订单状态", "")).strip()
    total_price = row_data.get("商品总价", "")
    remark = str(row_data.get("商家备注", "")).strip()
    tracking_no = str(row_data.get("快递单号", "")).strip()
    ship_time = str(row_data.get("发货时间", "")).strip()

    # 1. 快递单号/订单编号 = 快递公司名称 + 快递单号 + "订单号：" + 订单号
    express_company = detect_express_company(tracking_no)
    new_tracking = f"{express_company}{tracking_no}订单号：{order_id}" if tracking_no else f"订单号：{order_id}"

    # 2. 日期
    new_date = format_date(ship_time)

    # 3. 商家备注拆解
    parsed = bei_zhu_chai_jie(remark)

    def _f(v):
        """空值统一填 /"""
        return v if v not in ("", None) else "/"

    # 4. 组合新行数据（所有空值填 /）
    new_row = {
        "序号":              "",   # 序号由 main() 调用方填入
        "日期":              _f(new_date),
        "地址":              "/",
        "规格":              _f(parsed.get("规格", "")),
        "颜色":              _f(parsed.get("颜色", "")),
        "尺寸":              _f(parsed.get("尺寸", "")),
        "总米数":            _f(parsed.get("总米数", "")),
        "封口":              _f(parsed.get("封口", "")),
        "封口个数":          _f(parsed.get("封口个数", "")),
        "滑轮":              _f(parsed.get("滑轮", "")),
        "滑轮个数":          _f(parsed.get("滑轮个数", "")),
        "膨胀螺丝/套":       _f(parsed.get("膨胀螺丝/套", "")),
        "子母螺丝/套":       _f(parsed.get("子母螺丝/套", "")),
        "免钉胶/套":         _f(parsed.get("免钉胶/套", "")),
        "安装码":            _f(parsed.get("安装码", "")),
        "安装码数量":        _f(parsed.get("安装码数量", "")),
        "连接器":            _f(parsed.get("连接器", "")),
        "连接器数量":        _f(parsed.get("连接器数量", "")),
        "配件":              _f(parsed.get("配件", "")),
        "配件数量":          _f(parsed.get("配件数量", "")),
        "备注":              remark if remark else "/",
        "订单号":            _f(order_id),
        "快递单号/订单编号":  _f(new_tracking),
        "异常说明":          "",   # 由 main() 判定后填入
    }
    return new_row


def check_row_issues(processed: dict) -> list:
    """
    判断一行是否"备注不规范"：关键字段（规格/尺寸/总米数）没解析出来。
    返回问题列表，空列表表示正常。
    """
    issues = []
    if processed.get("规格") in ("", "/", None):
        issues.append("未识别轨道型号")
    if processed.get("尺寸") in ("", "/", None):
        issues.append("缺尺寸")
    if processed.get("总米数") in ("", "/", None):
        issues.append("缺总米数")
    return issues


def blank_row(row_data: dict) -> dict:
    """解析抛异常时的兜底行：只保留能确定的字段，其余填 /"""
    row = {k: "/" for k in HEADERS}
    row["规格"] = "/"
    row["备注"] = str(row_data.get("商家备注", "")).strip() or "/"
    row["订单号"] = str(row_data.get("订单号", "")).strip() or "/"
    row["日期"] = "/"
    row["快递单号/订单编号"] = "/"
    row["异常说明"] = ""
    return row


def create_output_file() -> Workbook:
    """创建输出文件，写入表头"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(HEADERS)
    return wb


# ============================
# 配件数量统计（新增功能，不影响原明细输出）
# ============================

def _to_int(qty) -> Optional[int]:
    """把数量安全转成整数，转不了（如 '/'）返回 None"""
    try:
        return int(str(qty).strip())
    except (TypeError, ValueError):
        return None


def _to_float(v) -> float:
    """把米数安全转成浮点数，转不了返回 0"""
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return 0.0


def collect_stats(vertical: dict, pivot: dict, processed: dict,
                  src_line=None, line_map: dict = None):
    """
    把一行明细的配件数量同时累加进两张统计表：

      vertical: {大类: {标准名: 使用总数}}           —— 竖版明细统计
      pivot   : {轨道小类: {大类或"米数": 数量}}      —— 横版透视
      line_map: {(大类, 标准名) / (TRACK_LINE_NS, 轨道小类): [源文件行号...]}
                只有"表外"的条目才记行号，方便回源表核对

    数据直接取自明细表的解析结果，保证统计与明细永远一致。
    名称统一归到仓库配件表（117 项版）的标准名，表里没有的加「（表外）」后缀。
    """
    track = match_track(processed.get("规格"), processed.get("颜色"))
    slot = pivot.setdefault(track, {})
    slot["米数"] = slot.get("米数", 0.0) + _to_float(processed.get("总米数"))
    # 表外轨道也记行号：回源表核对这个轨道为什么没进表时，按行号直接翻
    if line_map is not None and src_line is not None and track not in CATALOG_BY_NAME:
        line_map.setdefault((TRACK_LINE_NS, track), []).append(src_line)

    def add(cat: str, name, qty):
        n = _to_int(qty)
        if n is None or n <= 0:
            return
        if not name:
            return
        name = " ".join(str(name).split())
        if not name or name == "/":
            return
        std, real_cat, in_catalog = lookup_catalog(name, cat)
        if not in_catalog:
            std = f"{std}（表外）"
            if line_map is not None and src_line is not None:
                line_map.setdefault((real_cat, std), []).append(src_line)
        bucket = vertical.setdefault(real_cat, {})
        bucket[std] = bucket.get(std, 0) + n
        slot[real_cat] = slot.get(real_cat, 0) + n

    def add_multi(cat: str, spec_val, qty_val):
        """多条目字段（格内换行，规格与数量逐行对应）"""
        specs = str(spec_val).split("\n")
        qtys = str(qty_val).split("\n")
        if len(qtys) < len(specs):
            qtys += ["/"] * (len(specs) - len(qtys))
        for s, q in zip(specs, qtys):
            add(cat, s, q)

    add_multi("封口", processed.get("封口"), processed.get("封口个数"))
    add_multi("安装码", processed.get("安装码"), processed.get("安装码数量"))
    add_multi("滑轮", processed.get("滑轮"), processed.get("滑轮个数"))
    add_multi("连接器", processed.get("连接器"), processed.get("连接器数量"))
    add_multi("配件", processed.get("配件"), processed.get("配件数量"))
    add("辅料", "膨胀螺丝", processed.get("膨胀螺丝/套"))
    add("辅料", "子母螺丝", processed.get("子母螺丝/套"))
    add("辅料", "免钉胶", processed.get("免钉胶/套"))


def _fmt_lines(lines) -> str:
    """把行号列表整理成「2，15，37」这种文本：去重、升序、中文逗号拼接"""
    if not lines:
        return "/"
    try:
        uniq = sorted({int(x) for x in lines})
    except (TypeError, ValueError):
        return "/"
    return "，".join(str(x) for x in uniq)


def create_stats_workbook(vertical: dict, pivot: dict, title: str = "",
                          line_map: dict = None) -> Workbook:
    """
    生成配件统计表工作簿（两个 sheet）：

      Sheet1「配件统计（按轨道）」横版透视：
          行 = 轨道型号 + 颜色，列 = 各大类配件合计 + 配件合计 + 源文件行号
          行顺序先按仓库表轨道顺序，再补表外；底部有合计行
          「源文件行号」只在表外轨道行填写

      Sheet2「配件明细统计」竖版：
          品类（纵向合并）| 细分种类 | 使用总数 | 源文件行号
          组间空行，品类内按数量降序；「源文件行号」只在表外配件行填写
    """
    if line_map is None:
        line_map = {}
    wb = Workbook()

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    HDR_BG, SUB_BG = "1F4E79", "2E75B6"

    # ══════ Sheet1：横版透视 ══════
    ws = wb.active
    ws.title = "配件统计（按轨道）"
    cols = ["轨道型号", "颜色", "米数总计"] + [f"{c}总计" for c in PIVOT_CATS] \
           + ["配件合计", "源文件行号"]
    ncol = len(cols)
    line_col = ncol  # 最后一列 = 源文件行号

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    tc = ws.cell(1, 1, (title + " — " if title else "") + "配件使用统计表（按轨道 × 大类）")
    tc.font = Font(bold=True, size=13, color="FFFFFF")
    tc.fill = PatternFill("solid", start_color=HDR_BG)
    tc.alignment = center
    ws.row_dimensions[1].height = 26

    for ci, t in enumerate(cols, 1):
        c = ws.cell(2, ci, t)
        c.font = Font(bold=True, size=10, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=SUB_BG)
        c.alignment = center
        c.border = border
    ws.row_dimensions[2].height = 24
    ws.freeze_panes = "C3"

    def _part_total(k):
        return sum(v for kk, v in pivot[k].items() if kk != "米数")

    ordered, seen = [], set()
    for t in CATALOG["轨道"]:
        if t in pivot:
            ordered.append(t)
            seen.add(t)
    ordered += sorted([k for k in pivot if k not in seen], key=lambda k: (-_part_total(k), k))

    row = 3
    for idx, track in enumerate(ordered):
        d = pivot[track]
        in_cat = track in CATALOG_BY_NAME
        if "【" in track:
            name, color = track.split("【", 1)[0], "【" + track.split("【", 1)[1]
        else:
            name, color = track, "/"
        if not in_cat:
            name = f"{name}（表外）"

        vals = [name, color, round(d.get("米数", 0.0), 3)]
        vals += [d.get(c, 0) for c in PIVOT_CATS]
        vals.append(sum(d.get(c, 0) for c in PIVOT_CATS))
        # 表外轨道：列出它在源文件里出现的行号（表内轨道留 /）
        vals.append(_fmt_lines(line_map.get((TRACK_LINE_NS, track))) if not in_cat else "/")

        bg = "FFFFFF" if idx % 2 == 0 else "EBF3FB"
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=ci, value=v)
            c.border = border
            c.font = Font(size=10)
            c.fill = PatternFill("solid", start_color=bg)
            # 行号列是长文本，左对齐 + 自动换行更好读
            if ci == line_col:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                c.alignment = center if ci <= 2 else right
        row += 1

    # 合计行（行号列不参与求和）
    if row > 3:
        for ci in range(1, ncol + 1):
            c = ws.cell(row=row, column=ci)
            c.border = border
            c.fill = PatternFill("solid", start_color="D6E4F0")
            c.font = Font(bold=True, size=10)
            c.alignment = center if ci <= 2 or ci == line_col else right
        ws.cell(row=row, column=1, value="合计")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        for ci in range(3, line_col):
            total = sum(ws.cell(row=r, column=ci).value or 0 for r in range(3, row))
            ws.cell(row=row, column=ci, value=round(total, 3))
        ws.cell(row=row, column=line_col, value="/")

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 9
    for ci in range(3, line_col):
        ws.column_dimensions[chr(64 + ci)].width = 12
    ws.column_dimensions[chr(64 + line_col)].width = 26

    # ══════ Sheet2：竖版明细统计 ══════
    ws2 = wb.create_sheet("配件明细统计")
    ws2.cell(row=1, column=1).border = border
    for col, t in ((2, "细分种类"), (3, "使用总数"), (4, "源文件行号")):
        cell = ws2.cell(row=1, column=col, value=t)
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = border

    r2 = 2
    for cat in VERT_CATEGORIES:
        items = vertical.get(cat)
        if not items:
            continue
        start = r2
        for name, total in sorted(items.items(), key=lambda kv: kv[1], reverse=True):
            b = ws2.cell(row=r2, column=2, value=name)
            b.border = border
            c = ws2.cell(row=r2, column=3, value=total)
            c.border = border
            c.alignment = right
            # 表外配件列出其在源文件里出现的行号；表内配件留 /
            is_outside = "（表外）" in str(name)
            d = ws2.cell(row=r2, column=4,
                         value=_fmt_lines(line_map.get((cat, str(name)))) if is_outside else "/")
            d.border = border
            d.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            r2 += 1
        for r in range(start, r2):
            ws2.cell(row=r, column=1).border = border
        ws2.merge_cells(start_row=start, start_column=1, end_row=r2 - 1, end_column=1)
        cat_cell = ws2.cell(row=start, column=1, value=cat)
        cat_cell.alignment = center
        r2 += 1  # 品类块之间空一行

    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 26
    ws2.column_dimensions["C"].width = 12
    ws2.column_dimensions["D"].width = 26

    return wb


def scan_lzc_files() -> str:
    """让用户选择输入文件"""
    root = Tk()
    root.withdraw()  # 隐藏主窗口
    
    # 设置文件对话框
    file_path = filedialog.askopenfilename(
        title="选择拼多多订单数据文件",
        initialdir=DESKTOP,
        filetypes=[
            ("Excel文件", "*.xlsx *.xls"),
            ("CSV文件", "*.csv"),
            ("所有文件", "*.*")
        ]
    )
    
    if file_path:
        print(f"   选择文件：{file_path}")
        return file_path
    else:
        print("⚠️  未选择文件。")
        return ""


def clean_header(header: str) -> str:
    """清理表头中的BOM、制表符和前后空白字符"""
    if not header:
        return ""
    # 移除BOM字符 (\ufeff)、制表符，并去除首尾空白
    return header.replace('\ufeff', '').replace('\t', '').strip()


def read_source_file(file_path: str) -> list:
    """
    读取源Excel或CSV文件，逐行提取数据
    返回有效行的字典列表
    """
    file_ext = os.path.splitext(file_path)[1].lower()
    
    if file_ext == '.csv':
        # 处理CSV文件：拼多多导出的CSV可能是 UTF-8（带BOM）也可能是 GBK/GB18030，
        # 这里按顺序尝试，第一个能解码成功的就用（不影响原有 UTF-8 文件的行为）
        all_rows = None
        last_error = None
        for enc in ('utf-8-sig', 'gb18030'):
            try:
                rows = []
                with open(file_path, 'r', encoding=enc, newline='') as f:
                    reader = csv.DictReader(f)
                    # 清理表头中的制表符和空白字符
                    reader.fieldnames = [clean_header(h) for h in reader.fieldnames]
                    # 逐条读，顺便记下这条记录在表格软件里看到的行号
                    # 注：不能用 reader.line_num（那是对应第几个物理行）。
                    # 备注里带换行符的订单在 CSV 里会占好几个物理行，
                    # 但 Excel 仍只算一行，两者最多能差十几行；这里按记录数走，
                    # 表头算第 1 行、首条数据算第 2 行，与 Excel 完全一致。
                    for src_row, row_dict in enumerate(reader, start=2):
                        row_dict[SRC_LINE_KEY] = src_row
                        rows.append(row_dict)
                all_rows = rows
                print(f"   文件编码：{enc}")
                break
            except UnicodeDecodeError as e:
                last_error = e
                continue
        if all_rows is None:
            raise last_error if last_error else RuntimeError(f"无法读取文件：{file_path}")
    else:
        # 处理Excel文件
        wb = load_workbook(file_path)
        ws = wb.active
        
        # 获取表头行
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        headers = [clean_header(str(h)) if h is not None else "" for h in header_row]
        
        all_rows = []
        # 第 2 行开始是数据，行号 = 源文件里的真实行号
        for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            row_dict = dict(zip(headers, row))
            row_dict[SRC_LINE_KEY] = r_idx
            all_rows.append(row_dict)
    
    # 过滤有效订单状态，并丢弃备注为空的行
    valid_rows = []
    invalid_cnt = 0
    for row_dict in all_rows:
        order_status = str(row_dict.get("订单状态", "")).strip()
        remark = str(row_dict.get("商家备注", "")).strip()
        if order_status not in VALID_STATUSES or not remark:
            continue
        # 备注含"废除"等无效标记 → 该单并未实际发单，整条丢弃
        if any(kw in remark for kw in INVALID_REMARK_KEYWORDS):
            invalid_cnt += 1
            continue
        valid_rows.append(row_dict)

    if invalid_cnt:
        print(f"   已过滤无效备注（{'/'.join(INVALID_REMARK_KEYWORDS)}）：{invalid_cnt} 条")

    return valid_rows


def save_output(wb: Workbook, file_path: str):
    """保存输出文件"""
    wb.save(file_path)
    print(f"✅ 已保存至：{file_path}")


# ============================
# 主函数
# ============================

def main():
    print("=" * 40)
    print("  拼多多出单日报统计")
    print("=" * 40)

    # Step 1: 让用户选择输入文件
    print("\n📂 Step 1: 选择输入文件...")
    source_path = scan_lzc_files()
    if not source_path:
        print("程序退出。")
        return
    
    # 输出文件名在跑完后确定：有异常行时文件名里要注明"备注有异常"
    input_filename = os.path.splitext(os.path.basename(source_path))[0]
    print(f"   输入文件：{source_path}")

    # Step 2: 创建新的输出Excel文件
    print("\n📄 Step 2: 创建输出文件...")
    out_wb = create_output_file()
    out_ws = out_wb.active
    print(f"   表头数量：{len(HEADERS)} 列")

    # Step 3: 读取并过滤源数据
    print("\n📖 Step 3: 读取源文件，过滤有效订单...")
    try:
        source_rows = read_source_file(source_path)
        print(f"   有效订单行数：{len(source_rows)} 行")
    except Exception as e:
        print(f"❌ 读取文件时出错：{e}")
        return

    if not source_rows:
        print("⚠️  没有找到符合条件的订单，程序退出。")
        return

    # Step 4: 处理每行数据并写入新表
    # 单行出错不再中断：catch 住记进异常清单，继续处理后面的行
    print("\n⚙️  Step 4: 处理数据并写入新表...")
    seq = 1
    vertical = {}     # 竖版统计：{大类: {标准名: 使用总数}}
    pivot = {}        # 横版透视：{轨道小类: {大类或"米数": 数量}}
    line_map = {}     # 表外条目 → 源文件行号列表
    issue_rows = []   # 异常行清单：[(序号, 订单号, 备注, 原因)]
    for row_data in source_rows:
        src_line = row_data.get(SRC_LINE_KEY)
        try:
            processed = process_row(row_data)
            issues = check_row_issues(processed)
        except Exception as exc:
            processed = blank_row(row_data)
            issues = ["处理异常：%s" % exc]

        processed["序号"] = seq
        processed["异常说明"] = "；".join(issues) if issues else "/"
        out_ws.append([str(processed.get(key, "/")) for key in OUTPUT_KEYS])

        if issues:
            # 整行红色底，方便直接定位修改
            for ci in range(1, len(HEADERS) + 1):
                cell = out_ws.cell(row=out_ws.max_row, column=ci)
                cell.fill = RED_FILL
                cell.font = RED_FONT
            issue_rows.append((seq, processed.get("订单号"), processed.get("备注"), "；".join(issues)))
            print(f"   [{seq}] ⚠️  备注异常（{'；'.join(issues)}）："
                  f"{str(processed.get('备注', ''))[:30]}")
        else:
            collect_stats(vertical, pivot, processed, src_line, line_map)
            print(f"   [{seq}] 订单号: {row_data.get('订单号', '-')} | "
                  f"状态: {row_data.get('订单状态', '-')} | "
                  f"备注: {str(row_data.get('商家备注', '-'))[:20]}...")
        seq += 1

    total = seq - 1
    print(f"\n   共处理 {total} 行 → 正常 {total - len(issue_rows)} 行，"
          f"备注异常 {len(issue_rows)} 行")

    # Step 5: 保存明细表（有异常行时文件名注明）
    if issue_rows:
        output_filename = f"{input_filename}（已处理-备注有异常）.xlsx"
    else:
        output_filename = f"{input_filename}（已处理）.xlsx"
    output_file = os.path.join(DESKTOP, output_filename)

    print("\n💾 Step 5: 保存明细表...")
    save_output(out_wb, output_file)

    # Step 6: 配件统计表（有异常行时本次不做统计，等用户改完备注重跑）
    stats_file = ""
    if issue_rows:
        print("\n📊 Step 6: 检测到备注异常，本次不生成配件统计表。")
        print("   请按红色行修正备注后重新运行，统计表会在全量跑通时生成。")
    elif pivot:
        print("\n📊 Step 6: 生成配件统计表...")
        stats_file = os.path.join(DESKTOP, f"{input_filename}配件统计表.xlsx")
        stats_wb = create_stats_workbook(vertical, pivot, input_filename, line_map)
        stats_wb.save(stats_file)
        print(f"✅ 配件统计表已保存至：{stats_file}")
    else:
        print("⚠️  没有统计到任何配件数量，跳过统计表生成。")

    print("\n🎉 处理完成！")
    show_done_dialog(total, issue_rows, output_file, stats_file)


def show_done_dialog(total, issue_rows, output_file, stats_file):
    """跑完弹窗汇总（exe 是 --windowed，没有控制台，必须弹窗告知）"""
    lines = [f"共处理 {total} 行"]
    if issue_rows:
        lines.append(f"其中 {len(issue_rows)} 行备注异常，已在明细表里标红")
        lines.append("看「异常说明」列定位问题，改完备注重新跑一遍即可。")
        lines.append("本次未生成配件统计表。")
    elif stats_file:
        lines.append("配件统计表已生成（按轨道透视 + 明细统计 两个 sheet）")
    lines.append("")
    lines.append(f"明细表：{output_file}")
    if stats_file:
        lines.append(f"统计表：{stats_file}")
    try:
        root = Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        if issue_rows:
            messagebox.showwarning("处理完成（备注有异常）", "\n".join(lines))
        else:
            messagebox.showinfo("处理完成", "\n".join(lines))
        root.destroy()
    except Exception:
        pass


if __name__ == "__main__":
    main()
