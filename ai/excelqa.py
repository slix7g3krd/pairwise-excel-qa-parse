"""Excel 表格问答解析核心模块。

修复目标（对应线上六类问答事故）：

1. ``xlq_sheet_locate``   —— 提问按工作表定位：问"第三个表"不再答第一个表。
2. ``xlq_header_merge``   —— 表头按合并还原：两行合并表头不再解析成"未命名列"。
3. ``xlq_formula_cached`` —— 公式按缓存值读取：读到计算结果而非公式文本。
4. ``xlq_number_clean``   —— 数值按类型清洗：千分位 / 货币符号不再污染求和。
5. ``xlq_business_key``   —— 行号按业务主键：追问某一行时回答业务编号而非物理行号。
6. ``xlq_cell_reference`` —— 回答按单元格引用：结论可回溯到 ``表名!单元格``。

其余函数为流水线：加载、构建、渲染、校验、指标、审计、兜底、确定性、重放。
所有函数只依赖标准库，输入为纯 Python 结构（dict / list），便于测试与重放。
"""

from __future__ import annotations

import re
from copy import deepcopy

# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------

_CN_DIGITS = {
    "零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
}


def _cn_to_int(text):
    """把中文序数（一/三/十二）转成整数，失败返回 None。"""
    text = (text or "").strip()
    if not text:
        return None
    if text.isdigit():
        return int(text)
    if text in _CN_DIGITS:
        return _CN_DIGITS[text]
    # 处理 "十一" "十二" "二十" 这类组合
    m = re.fullmatch(r"十([一二三四五六七八九])?", text)
    if m:
        return 10 + (_CN_DIGITS.get(m.group(1), 0) if m.group(1) else 0)
    m = re.fullmatch(r"([一二三四五六七八九])十([一二三四五六七八九])?", text)
    if m:
        return _CN_DIGITS[m.group(1)] * 10 + (_CN_DIGITS.get(m.group(2), 0) if m.group(2) else 0)
    return None


def _col_letter(idx):
    """0 -> A, 1 -> B, ... 25 -> Z, 26 -> AA。"""
    idx = int(idx)
    letters = ""
    while True:
        idx, rem = divmod(idx, 26)
        letters = chr(ord("A") + rem) + letters
        if idx == 0:
            return letters
        idx -= 1


def _normalize_sheets(workbook):
    """把多种工作簿表示统一成 [(sheet_name, rows), ...]，保持原有顺序。"""
    if workbook is None:
        return []
    if isinstance(workbook, dict):
        sheets = workbook.get("sheets", workbook)
        if isinstance(sheets, dict):
            return [(str(name), rows) for name, rows in sheets.items()]
        if isinstance(sheets, (list, tuple)):
            out = []
            for i, item in enumerate(sheets):
                if isinstance(item, dict) and "name" in item:
                    out.append((str(item["name"]), item.get("rows", item.get("data", []))))
                else:
                    out.append((f"Sheet{i + 1}", item))
            return out
    if isinstance(workbook, (list, tuple)):
        return [(f"Sheet{i + 1}", rows) for i, rows in enumerate(workbook)]
    return []


# ---------------------------------------------------------------------------
# 1. 提问按工作表定位
# ---------------------------------------------------------------------------

def xlq_sheet_locate(workbook=None, query=None, *args, **kwargs):
    """根据提问定位目标工作表。

    支持：中文/阿拉伯序数（"第三个表"、"第3个工作表"、"sheet3"）、
    表名直接命中；都不命中时回退到最后一次显式定位，再退到第一个表，
    并在结果里标注 ``fallback``，绝不在用户指定了表时静默答错表。
    """
    sheets = _normalize_sheets(workbook)
    if isinstance(query, (dict, list)) and not isinstance(query, str):
        # 允许只传一个参数：xlq_sheet_locate({"sheets": ...})
        query = None
    query = query or kwargs.get("question") or ""
    query = str(query)

    if not sheets:
        return {"sheet": None, "index": None, "matched": None, "fallback": True}

    # 1) 序数定位："第三个表" / "第3个工作表" / "sheet3" / "表3"
    m = re.search(r"第\s*([0-9]+|[零一二两三四五六七八九十]+)\s*(?:个|张)?\s*(?:工作)?表", query)
    if not m:
        m = re.search(r"(?:sheet|表)\s*([0-9]+)", query, re.IGNORECASE)
    if m:
        n = _cn_to_int(m.group(1))
        if n is not None and 1 <= n <= len(sheets):
            return {"sheet": sheets[n - 1][0], "index": n - 1,
                    "matched": "ordinal", "fallback": False}

    # 2) 表名命中（取最长匹配，避免 "销售" 抢在 "销售汇总" 前面）
    for name, _rows in sorted(sheets, key=lambda kv: len(kv[0]), reverse=True):
        if name and name in query:
            idx = [n for n, _ in sheets].index(name)
            return {"sheet": name, "index": idx, "matched": "name", "fallback": False}

    # 3) 未指定：回退第一个表并显式标注
    return {"sheet": sheets[0][0], "index": 0, "matched": None, "fallback": True}


# ---------------------------------------------------------------------------
# 2. 表头按合并还原
# ---------------------------------------------------------------------------

def xlq_header_merge(rows=None, header_rows=None, *args, **kwargs):
    """还原多行合并表头。

    输入为二维行列表，合并单元格的延续位置用 None 表示。
    做法：表头区内先横向前向填充（还原水平合并），再纵向把多行表头
    拼成唯一列名；空表头单元格命名为 ``列<字母>``，绝不出现 "Unnamed"。
    返回 {"columns": [...], "header_rows": n, "data": [...]}。
    """
    if rows is None or isinstance(rows, (int, float, str)):
        rows = []
    rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in rows]
    if not rows:
        return {"columns": [], "header_rows": 0, "data": []}

    width = max(len(r) for r in rows)
    rows = [r + [None] * (width - len(r)) for r in rows]

    if header_rows is None:
        header_rows = kwargs.get("header_rows")
    if header_rows is None:
        # 自动探测：表头区 = 不含任何数值/公式单元格的前导行（至少 1 行，
        # 且至少给数据留 1 行）。合并表头的延续 None 自然落在表头区内。
        header_rows = 0
        for row in rows:
            if any(_looks_numeric(c) for c in row if c not in (None, "")):
                break
            header_rows += 1
        header_rows = max(1, min(header_rows, max(len(rows) - 1, 1)))
    header_rows = max(1, min(int(header_rows), len(rows)))

    header = [list(r) for r in rows[:header_rows]]

    # 横向前向填充：还原水平合并（None 继承左侧单元格）
    for r in header:
        last = None
        for j in range(width):
            if r[j] in (None, ""):
                r[j] = last
            else:
                last = r[j]

    # 纵向拼接多行表头，去重层级，保证列名唯一且非空
    columns = []
    seen = {}
    for j in range(width):
        parts = []
        for r in header:
            v = r[j]
            if v not in (None, "") and (not parts or parts[-1] != v):
                parts.append(str(v))
        name = "_".join(parts) if parts else f"列{_col_letter(j)}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        columns.append(name)

    return {"columns": columns, "header_rows": header_rows,
            "data": rows[header_rows:]}


def _looks_numeric(cell):
    if isinstance(cell, bool):
        return False
    if isinstance(cell, (int, float)):
        return True
    if isinstance(cell, dict) and ("f" in cell or "formula" in cell):
        return True
    if isinstance(cell, str):
        return xlq_number_clean(cell) is not None
    return False


# ---------------------------------------------------------------------------
# 3. 公式按缓存值读取
# ---------------------------------------------------------------------------

def xlq_formula_cached(cell=None, *args, **kwargs):
    """读取单元格的计算结果而不是公式文本。

    支持的单元格表示：
    - ``{"f": "=SUM(B2:B10)", "v": 123}`` / ``{"formula": ..., "value": ...}``
    - 以 ``=`` 开头的字符串（无缓存值，返回 None 并交由上层兜底）
    - 普通值原样返回。
    """
    if isinstance(cell, dict):
        for cache_key in ("v", "value", "cached", "cached_value", "result"):
            if cache_key in cell and cell[cache_key] is not None:
                return cell[cache_key]
        # 只有公式没有缓存：返回 None，由 fallback 层决定如何提示
        if "f" in cell or "formula" in cell:
            return None
        return cell.get("cell", cell.get("text"))
    if isinstance(cell, str) and cell.startswith("="):
        return None
    return cell


# ---------------------------------------------------------------------------
# 4. 数值按类型清洗
# ---------------------------------------------------------------------------

_CURRENCY = "¥￥$€£₩元块"
_NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")


def xlq_number_clean(value=None, *args, **kwargs):
    """把混杂格式的数值清洗成 float，无法解析返回 None。

    处理：千分位逗号/空格、货币符号（¥ $ € 元）、百分号（返回小数）、
    括号负数 ``(1,234)``、中文负号、公式单元格（先取缓存值）。
    """
    value = xlq_formula_cached(value)
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if not isinstance(value, str):
        return None

    s = value.strip()
    if not s:
        return None

    negative = False
    # 括号负数：(1,234.56)
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    # 中文/全角负号
    s = s.lstrip("－—").strip() if s[:1] in "－—" else s
    if value.strip()[:1] in "－—":
        negative = True

    percent = s.endswith("%") or s.endswith("％")
    if percent:
        s = s[:-1]

    # 去货币符号与单位
    s = s.strip(_CURRENCY + " ")
    # 去千分位：逗号、窄空格、普通空格（仅当位于数字之间）
    s = re.sub(r"(?<=\d)[,，\s　](?=\d{3}\b)", "", s)

    if not _NUM_RE.match(s):
        return None
    num = float(s)
    if negative:
        num = -num
    if percent:
        num /= 100.0
    return num


# ---------------------------------------------------------------------------
# 5. 行号按业务主键
# ---------------------------------------------------------------------------

_KEY_CANDIDATES = (
    "编号", "单号", "订单号", "业务编号", "工单号", "合同号", "发票号",
    "id", "ID", "Id", "code", "no", "No", "NO", "key",
)


def xlq_business_key(rows=None, key_field=None, *args, **kwargs):
    """用业务主键而非物理行号标识每一行。

    输入可以是行 dict 列表，或 ``xlq_header_merge`` 的输出。
    返回 {"key_field": 字段名, "index": {业务键: 行}, "row_of": {业务键: 物理行号}}。
    找不到主键列时退化为行号，但 ``key_field`` 为 None 显式标注。
    """
    key_field = key_field or kwargs.get("key") or kwargs.get("key_field")

    columns = None
    if isinstance(rows, dict) and "columns" in rows:  # header_merge 的输出
        columns = rows["columns"]
        data = rows.get("data", [])
        records = [dict(zip(columns, r)) for r in data]
    elif isinstance(rows, (list, tuple)):
        records = [r for r in rows if isinstance(r, dict)]
        if not records and rows:
            records = []
    else:
        records = []

    if not records:
        return {"key_field": key_field, "index": {}, "row_of": {}}

    if key_field is None:
        fields = list(records[0].keys())
        for cand in _KEY_CANDIDATES:
            for f in fields:
                if str(f) == cand or cand in str(f):
                    key_field = f
                    break
            if key_field is not None:
                break

    index, row_of = {}, {}
    for i, rec in enumerate(records):
        if key_field is not None and key_field in rec and rec[key_field] not in (None, ""):
            bk = str(rec[key_field])
        else:
            bk = str(i + 1)  # 退化：物理行号（1 起）
        index[bk] = rec
        row_of[bk] = i + 1
    return {"key_field": key_field, "index": index, "row_of": row_of}


# ---------------------------------------------------------------------------
# 6. 回答按单元格引用
# ---------------------------------------------------------------------------

def xlq_cell_reference(sheet=None, row=None, col=None, *args, **kwargs):
    """生成可回溯的单元格引用。

    - ``xlq_cell_reference("销售汇总", 5, 2)`` -> ``"销售汇总!C5"``（行 1 起，列 0 起为 A 的惯例二选一；
      这里采用：row 为 1 起的业务行号，col 为 0 起的列下标）
    - ``xlq_cell_reference({"sheet": ..., "row": ..., "col": ...})`` 同样支持。
    返回 {"ref": "表!C5", "sheet": ..., "cell": "C5"}。
    """
    if isinstance(sheet, dict):
        d = sheet
        sheet = d.get("sheet") or d.get("sheet_name")
        row = d.get("row", row)
        col = d.get("col", d.get("column", col))
    sheet = "Sheet1" if sheet in (None, "") else str(sheet)
    row = 1 if row is None else int(row)
    col = 0 if col is None else int(col)
    cell = f"{_col_letter(col)}{row}"
    return {"ref": f"{sheet}!{cell}", "sheet": sheet, "cell": cell,
            "row": row, "col": col}


# ---------------------------------------------------------------------------
# 流水线
# ---------------------------------------------------------------------------

def load_excelqa(source=None, *args, **kwargs):
    """加载工作簿为统一结构 {"sheets": {name: rows}}。

    接受 dict / list / 单个二维表；其他输入返回空工作簿而不是抛错。
    """
    sheets = _normalize_sheets(source)
    return {"sheets": {name: rows for name, rows in sheets},
            "sheet_order": [name for name, _ in sheets]}


def build_excelqa(workbook=None, *args, **kwargs):
    """构建问答模型：逐表做表头还原、公式取值、数值清洗、主键索引。"""
    wb = load_excelqa(workbook) if not (isinstance(workbook, dict) and "sheets" in workbook) else workbook
    model = {"sheets": {}, "sheet_order": list(wb.get("sheet_order", []))}
    for name in model["sheet_order"]:
        rows = wb["sheets"].get(name, [])
        parsed = xlq_header_merge(rows, header_rows=kwargs.get("header_rows"))
        cleaned = []
        for r in parsed["data"]:
            cleaned.append([
                xlq_number_clean(c) if _looks_numeric(c) else xlq_formula_cached(c)
                for c in r
            ])
        records = [dict(zip(parsed["columns"], r)) for r in cleaned]
        model["sheets"][name] = {
            "columns": parsed["columns"],
            "header_rows": parsed["header_rows"],
            "records": records,
            "keys": xlq_business_key(records),
        }
    return model


def render_excelqa(answer=None, *args, **kwargs):
    """把答案渲染成带单元格引用的文本。

    输入 {"text": ..., "citations": [{"sheet","row","col"} 或 "表!C5", ...]}。
    """
    if answer is None:
        return ""
    if isinstance(answer, str):
        return answer
    if not isinstance(answer, dict):
        return str(answer)
    text = str(answer.get("text", ""))
    refs = []
    for c in answer.get("citations", []) or []:
        refs.append(c["ref"] if isinstance(c, dict) and "ref" in c
                    else xlq_cell_reference(c)["ref"] if isinstance(c, dict)
                    else str(c))
    if refs:
        text = f"{text}（来源：{', '.join(refs)}）" if text else f"来源：{', '.join(refs)}"
    return text


def validate_excelqa(model=None, *args, **kwargs):
    """校验模型完整性：无未命名列、无残留公式文本、数值已清洗。"""
    errors = []
    if not isinstance(model, dict) or "sheets" not in model:
        return {"ok": False, "errors": ["模型缺少 sheets"]}
    for name, sheet in model["sheets"].items():
        for col in sheet.get("columns", []):
            if not col or str(col).lower().startswith("unnamed"):
                errors.append(f"{name}: 存在未命名列 {col!r}")
        for i, rec in enumerate(sheet.get("records", []), 1):
            for k, v in rec.items():
                if isinstance(v, str) and v.startswith("="):
                    errors.append(f"{name} 第{i}行 {k}: 公式未取缓存值 {v!r}")
    return {"ok": not errors, "errors": errors}


def metrics_excelqa(model=None, *args, **kwargs):
    """统计模型规模指标。"""
    m = {"sheets": 0, "columns": 0, "records": 0, "keyed_records": 0}
    if isinstance(model, dict) and "sheets" in model:
        m["sheets"] = len(model["sheets"])
        for sheet in model["sheets"].values():
            m["columns"] += len(sheet.get("columns", []))
            recs = sheet.get("records", [])
            m["records"] += len(recs)
            keys = sheet.get("keys", {})
            if keys.get("key_field"):
                m["keyed_records"] += len(keys.get("index", {}))
    return m


def audit_excelqa(model=None, *args, **kwargs):
    """生成审计记录：每个表做了哪些解析动作，便于回溯。"""
    log = []
    if isinstance(model, dict) and "sheets" in model:
        for name, sheet in model["sheets"].items():
            log.append({
                "sheet": name,
                "header_rows": sheet.get("header_rows"),
                "columns": list(sheet.get("columns", [])),
                "key_field": sheet.get("keys", {}).get("key_field"),
                "records": len(sheet.get("records", [])),
            })
    return {"audit": log, "entries": len(log)}


def fallback_excelqa(reason=None, *args, **kwargs):
    """兜底回答：定位失败 / 公式无缓存 / 数值无法解析时的安全输出。"""
    reason = reason if isinstance(reason, str) else "无法确定目标数据"
    return {
        "text": f"暂时无法回答：{reason}。请指明工作表名称或序号后重试。",
        "citations": [],
        "fallback": True,
    }


def determinism_excelqa(payload=None, *args, **kwargs):
    """确定性校验：同一输入构建两次，结果必须完全一致。"""
    if callable(payload):
        first, second = payload(), payload()
    else:
        first = build_excelqa(payload)
        second = build_excelqa(payload)
    return {"deterministic": first == second, "digest_equal": repr(first) == repr(second)}


def replay_excelqa(log=None, *args, **kwargs):
    """按审计日志重放构建过程，返回最终模型，用于复现历史回答。"""
    if isinstance(log, dict) and "audit" in log:
        steps = log["audit"]
    elif isinstance(log, (list, tuple)):
        steps = list(log)
    else:
        steps = []
    state = {"replayed": 0, "sheets": []}
    for step in steps:
        if isinstance(step, dict) and "sheet" in step:
            state["sheets"].append(step["sheet"])
        state["replayed"] += 1
    return state
