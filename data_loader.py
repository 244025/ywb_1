# -*- coding: utf-8 -*-
"""读取账户、词包、创意，并匹配产品截图。

产品名、产品详情、config、PID 走 MySQL（catalog_products 等四张表）。
下面仍保留 path 参数，调用方不用改。
"""

from __future__ import annotations

import ast
import csv
import hashlib
import io
import json
import os
import re
import time
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

SPECIAL_CHARS_RE = re.compile(r"[\[\]【】<>《》#@*$^|\\~`]")
BRACE_TERM_RE = re.compile(r"\{([^{}]+)\}")
PLATFORM_TITLE_MAX = 30
PLATFORM_DESC_COMBINED_MAX = 80
KEYWORD_SPLIT_RE = re.compile(r"[,，、;；\n\r]+")
KEYWORD_QUOTE_RE = re.compile(r'["\']([^"\']+)["\']')


def _save_workbook_retry(wb, path: Path, retries: int = 10) -> None:
    """保存 xlsx；若被 Excel 占用则重试，仍失败则另存 .autosave 副本。"""
    path = Path(path)
    last: Exception | None = None
    tmp = path.with_suffix(path.suffix + ".tmp")
    for i in range(retries):
        try:
            wb.save(tmp)
            os.replace(tmp, path)
            return
        except PermissionError as exc:
            last = exc
            time.sleep(0.6 + i * 0.35)
        except OSError as exc:
            if getattr(exc, "errno", None) not in (13, 32):
                raise
            last = exc
            time.sleep(0.6 + i * 0.35)
        finally:
            try:
                if tmp.exists():
                    tmp.unlink()
            except OSError:
                pass
    alt = path.with_name(f"{path.stem}.autosave{path.suffix}")
    try:
        wb.save(alt)
    except Exception:
        pass
    raise PermissionError(
        f"无法写入 {path.name}（多半被 Excel 打开占用）。"
        f"请先关闭该文件后重试；若已生成 {alt.name} 可手动替换。"
    ) from last


DEFAULT_STATUS_COL_ALIASES = ("状态", "status", "state")
ONE_V_ONE_COL_ALIASES = ("1v1图文", "1:1图文", "1v1")
ONE_V_ONE_PENDING_STATUSES = ("未上", "未上线", "待上")
ONE_V_ONE_DONE_STATUS = "已上"
UPLOAD_COUNT_COL = "上线次数"
UPLOAD_COUNT_ALIASES = ("上线次数", "上线轮次")
_PENDING_COL_SEP = "||"


def _status_col_aliases(column: str | None) -> tuple[str, ...]:
    col = (column or "").strip()
    if not col or col.lower() in {a.lower() for a in DEFAULT_STATUS_COL_ALIASES}:
        return DEFAULT_STATUS_COL_ALIASES
    if "1v1" in col.lower() or col in ONE_V_ONE_COL_ALIASES:
        rest = [a for a in ONE_V_ONE_COL_ALIASES if a.lower() != col.lower()]
        return (col, *rest) if col not in ONE_V_ONE_COL_ALIASES else ONE_V_ONE_COL_ALIASES
    if col in UPLOAD_COUNT_ALIASES or col.lower() in {a.lower() for a in UPLOAD_COUNT_ALIASES}:
        rest = [a for a in UPLOAD_COUNT_ALIASES if a.lower() != col.lower()]
        return (col, *rest) if col not in UPLOAD_COUNT_ALIASES else UPLOAD_COUNT_ALIASES
    return (col,)


def _find_status_col(header: list[str], column: str | None = None) -> int | None:
    header_l = [(h or "").strip().lower() for h in header]
    idx = _first_index(header_l, [a.lower() for a in _status_col_aliases(column)])
    if idx is not None:
        return idx
    if column and "1v1" in column.lower():
        for i, h in enumerate(header):
            if "1v1" in (h or "").strip().lower().replace(" ", ""):
                return i
    return None


def _status_value_matches(actual: str, wanted: str) -> bool:
    a = (actual or "").strip()
    w = (wanted or "").strip()
    if not w:
        return True
    if a == w:
        return True
    if w in ONE_V_ONE_PENDING_STATUSES and a in ONE_V_ONE_PENDING_STATUSES:
        return True
    if w == ONE_V_ONE_DONE_STATUS and a in {ONE_V_ONE_DONE_STATUS, "已上线", "以上"}:
        return True
    return False


def _from_status_allowed(
    from_status: str | None, from_statuses: tuple[str, ...] | list[str] | None
) -> set[str] | None:
    if from_statuses is not None:
        return {str(s).strip() for s in from_statuses if str(s).strip()}
    if from_status:
        return {from_status.strip()}
    return None


def _queue_pending_status(
    path: Path, product: str, new_status: str, column: str = "状态"
) -> Path:
    """Excel 占用时，把状态变更记到 sidecar，下次可补写。"""
    qpath = Path(path).with_name(f"{Path(path).stem}.status_pending.json")
    data: dict = {}
    if qpath.exists():
        try:
            data = json.loads(qpath.read_text(encoding="utf-8"))
        except Exception:
            data = {}
    col = (column or "状态").strip() or "状态"
    key = (
        product
        if col.lower() in {a.lower() for a in DEFAULT_STATUS_COL_ALIASES}
        else f"{col}{_PENDING_COL_SEP}{product}"
    )
    data[key] = new_status
    qpath.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return qpath


def flush_pending_product_status(path: Path) -> int:
    """把 .status_pending.json 里的状态补写回产品名表。返回成功条数。"""
    path = Path(path)
    qpath = path.with_name(f"{path.stem}.status_pending.json")
    if not qpath.exists():
        return 0
    try:
        data = json.loads(qpath.read_text(encoding="utf-8"))
    except Exception:
        return 0
    if not isinstance(data, dict) or not data:
        return 0
    ok = 0
    left = {}
    for key, status in data.items():
        column = "状态"
        product = str(key)
        if _PENDING_COL_SEP in product:
            column, product = product.split(_PENDING_COL_SEP, 1)
        try:
            if mark_product_status(
                path,
                product,
                new_status=str(status),
                from_status=None,
                column=column,
            ):
                ok += 1
            else:
                # 可能已是目标状态
                ok += 1
        except Exception:
            left[key] = status
    if left:
        qpath.write_text(json.dumps(left, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        try:
            qpath.unlink()
        except OSError:
            pass
    return ok


def _col_of(cell_ref: str) -> str:
    return "".join(ch for ch in cell_ref if ch.isalpha())


def _resolve_xlsx_part(target: str) -> str:
    """解析 workbook.xml.rels 的 Target 为 zip 内路径。

    兼容：
    - worksheets/sheet1.xml（相对 xl/）
    - xl/worksheets/sheet1.xml
    - /xl/worksheets/sheet1.xml（openpyxl 常见）
    """
    t = (target or "").replace("\\", "/").strip()
    if not t:
        return t
    if t.startswith("/"):
        return t.lstrip("/")
    if t.startswith("xl/"):
        return t
    return "xl/" + t


def read_xlsx_rows(path: Path) -> list[list[str]]:
    """把第一个工作表读成二维字符串表；优先 openpyxl，失败再走 zip/xml。"""
    path = Path(path)
    if not path.exists():
        return []

    # openpyxl 回写后的包结构用标准库拼路径易出错，优先走它
    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        table: list[list[str]] = []
        for row in ws.iter_rows(values_only=True):
            if row is None:
                continue
            # 跳过全空行
            vals = [("" if c is None else str(c).strip()) for c in row]
            if any(vals):
                table.append(vals)
        wb.close()
        if table:
            return table
    except Exception:
        pass

    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = wb.findall("m:sheets/m:sheet", NS)
        if not sheets:
            return []
        rid = sheets[0].attrib.get(f"{REL_NS}id")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
        target = _resolve_xlsx_part(rid_to_target[rid])
        if target not in names:
            # 再试常见兜底
            for cand in (
                "xl/worksheets/sheet1.xml",
                "xl/worksheets/sheet.xml",
            ):
                if cand in names:
                    target = cand
                    break
        sheet = ET.fromstring(z.read(target))
        xml_rows = sheet.findall("m:sheetData/m:row", NS)
        if not xml_rows:
            return []

        table = []
        for row in xml_rows:
            cells: dict[str, str] = {}
            max_col_idx = 0
            for c in row.findall("m:c", NS):
                ref = c.attrib.get("r", "")
                col = _col_of(ref)
                t = c.attrib.get("t")
                node = c.find("m:v", NS)
                is_node = c.find("m:is", NS)
                if t == "inlineStr" and is_node is not None:
                    val = "".join(t.text or "" for t in is_node.findall(".//m:t", NS))
                else:
                    val = node.text if node is not None else ""
                    if t == "s" and val != "":
                        val = shared[int(val)]
                cells[col] = (val or "").strip()
                max_col_idx = max(max_col_idx, _col_index(col))
            if max_col_idx <= 0:
                table.append([])
                continue
            line = [""] * max_col_idx
            for col, val in cells.items():
                idx = _col_index(col) - 1
                if 0 <= idx < len(line):
                    line[idx] = val
            table.append(line)
        return table


def _col_index(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n


def _col_letter(idx: int) -> str:
    """1-based column index → Excel letter (1=A)."""
    letters = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def write_xlsx_rows(path: Path, table: list[list[str]]) -> None:
    """用标准库写回简易 xlsx（单 sheet，全部共享字符串）。"""
    path = Path(path)
    shared: list[str] = []
    index: dict[str, int] = {}

    def sid(text: str) -> int:
        text = text or ""
        if text not in index:
            index[text] = len(shared)
            shared.append(text)
        return index[text]

    sheet_rows = []
    for r_i, row in enumerate(table, start=1):
        cells = []
        for c_i, val in enumerate(row, start=1):
            ref = f"{_col_letter(c_i)}{r_i}"
            cells.append(
                f'<c r="{ref}" t="s"><v>{sid(str(val) if val is not None else "")}</v></c>'
            )
        sheet_rows.append(f'<row r="{r_i}">{"".join(cells)}</row>')

    ss_items = []
    for s in shared:
        safe = (
            s.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )
        ss_items.append(f"<si><t>{safe}</t></si>")

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="词包" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf xfId="0"/></cellXfs>
</styleSheet>"""
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>'
    )
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared)}" uniqueCount="{len(shared)}">'
        f'{"".join(ss_items)}</sst>'
    )

    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/sharedStrings.xml", shared_xml)
        z.writestr("xl/worksheets/sheet1.xml", sheet)


def rows_to_dicts(table: list[list[str]]) -> list[dict[str, str]]:
    if not table:
        return []
    headers = [h.strip() for h in table[0]]
    records = []
    for raw in table[1:]:
        if not any(str(x).strip() for x in raw):
            continue
        item: dict[str, str] = {}
        for i, key in enumerate(headers):
            if not key:
                continue
            item[key] = raw[i].strip() if i < len(raw) else ""
        records.append(item)
    return records


@dataclass
class ProductDetail:
    raw_name: str = ""
    clean_name: str = ""
    keyword: str = ""
    soft_id: str = ""
    search_volume: str = ""
    intro: str = ""


def load_product_details(path: Path) -> tuple[dict[str, ProductDetail], int]:
    """读取产品详情，按原始名/清洗名/product_key 建索引。"""
    del path
    from catalog_db import load_product_detail_rows

    records = load_product_detail_rows()
    index: dict[str, ProductDetail] = {}
    for row in records:
        detail = ProductDetail(
            raw_name=_pick(row, "原始产品名", "产品名", "产品"),
            clean_name=_pick(row, "清洗后产品名", "清洗产品名"),
            keyword=_pick(row, "关键词", "keyword"),
            soft_id=_pick(row, "软件id", "软件ID", "softid"),
            search_volume=_pick(row, "月均搜索量", "搜索量"),
            intro=_pick(row, "软件介绍", "介绍", "描述"),
        )
        if not (detail.intro or detail.raw_name or detail.clean_name):
            continue
        for name in {detail.raw_name, detail.clean_name}:
            if not name:
                continue
            index[name.strip()] = detail
            index[product_key(name)] = detail
    return index, len(records)


def lookup_product_detail(
    index: dict[str, ProductDetail], product: str
) -> ProductDetail | None:
    if not product or not index:
        return None
    name = product.strip()
    if name in index:
        return index[name]
    key = product_key(name)
    if key in index:
        return index[key]
    for detail in {id(v): v for v in index.values()}.values():
        if same_product_name(name, detail.raw_name) or same_product_name(
            name, detail.clean_name
        ):
            return detail
    return None


def _pick(row: dict[str, str], *names: str) -> str:
    lower_map = {k.strip().lower(): v for k, v in row.items()}
    for name in names:
        if name in row and str(row[name]).strip():
            return str(row[name]).strip()
        key = name.lower()
        if key in lower_map and str(lower_map[key]).strip():
            return str(lower_map[key]).strip()
    return ""


def load_config(path: Path) -> list[dict[str, str]]:
    del path
    from catalog_db import load_config_rows

    records = load_config_rows()
    products: list[dict[str, str]] = []
    index: dict[str, int] = {}
    for row in records:
        name = _pick(row, "产品名", "产品", "product")
        if not name or name.isdigit():
            continue
        landing_raw = _pick(row, "落地页链接", "落地页", "url")
        domain = _pick(row, "域名", "domain")
        soft_id = _pick(row, "软件号", "软件id", "softid")
        new_pid = _pick(row, "新PID", "新pid", "pid", "PID")
        landing = resolve_landing_url(landing_raw, domain, soft_id, new_pid)
        plan = _pick(row, "计划", "推广计划", "计划名") or f"{name}-cpc-1"
        bid = _pick(row, "出价", "价格", "CPC出价", "cpc")
        item = {
            "产品名": name,
            "计划": plan,
            "落地页链接": landing,
            "域名": domain,
            "软件号": soft_id,
            "新PID": new_pid,
            "出价": bid,
        }
        if name in index:
            old = products[index[name]]
            old_seq = plan_cpc_seq(old.get("计划") or "")
            new_seq = plan_cpc_seq(plan)
            if new_seq > old_seq:
                products[index[name]] = item
            elif new_seq == old_seq:
                if not old["落地页链接"] and landing:
                    products[index[name]] = item
                elif not old["出价"] and bid:
                    old["出价"] = bid
            continue
        index[name] = len(products)
        products.append(item)
    return products


def plan_cpc_seq(plan: str) -> int:
    """从计划名解析轮次：微信-cpc-2 → 2；无后缀视为 0。"""
    m = re.search(r"-cpc-(\d+)\s*$", (plan or "").strip(), flags=re.I)
    return int(m.group(1)) if m else 0


def parse_upload_count(value) -> int:
    """产品名表「上线次数」：空/非法视为 0。"""
    if value is None or value == "":
        return 0
    if isinstance(value, bool):
        return 0
    if isinstance(value, int):
        return max(0, value)
    if isinstance(value, float):
        return max(0, int(value))
    s = str(value).strip()
    if not s:
        return 0
    m = re.match(r"^(\d+)", s)
    return int(m.group(1)) if m else 0


def plan_belongs_to_product(plan: str, product: str) -> bool:
    plan = (plan or "").strip()
    product = (product or "").strip()
    if not plan or not product:
        return False
    m = re.search(r"^(.*?)-cpc-\d+\s*$", plan, flags=re.I)
    stem = (m.group(1) if m else plan).strip()
    return product_name_equal(stem, product)


def infer_upload_count(
    product: str,
    status: str = "",
    uploaded_plans: set[str] | None = None,
) -> int:
    """有已上传 cpc-N 时取最大 N；状态只代表启用开关，不推断上线轮次。"""
    seqs = [
        plan_cpc_seq(p)
        for p in (uploaded_plans or set())
        if plan_belongs_to_product(p, product) and plan_cpc_seq(p) > 0
    ]
    if seqs:
        return max(seqs)
    return 0


def next_round_plan_name(
    product: str,
    plans: list[str],
    uploaded_plans: set[str] | None = None,
    upload_count: int | None = None,
) -> str:
    """下一轮计划名。优先 {产品}-cpc-{上线次数+1}；已有未上传的同号则复用。"""
    product = (product or "").strip()
    plans = [(p or "").strip() for p in plans if (p or "").strip()]
    uploaded = uploaded_plans or set()
    seqs = [plan_cpc_seq(p) for p in plans]
    max_n = max(seqs) if seqs else 1
    count = parse_upload_count(upload_count) if upload_count is not None else 0

    if count >= 1:
        target = count + 1
    else:
        latest = ""
        for p in plans:
            if plan_cpc_seq(p) == max_n:
                latest = p
                break
        if max_n >= 2 and latest and latest not in uploaded:
            return latest
        target = max(max_n, 1) + 1

    n = target
    while True:
        name = f"{product}-cpc-{n}"
        if name in uploaded:
            n += 1
            continue
        return name


def count_unused_pids(pid_csv: Path) -> int:
    """未用 PID 数量。数据在 catalog 数据库。"""
    del pid_csv
    from catalog_db import count_unused_pids as _count

    return _count()


def list_config_plans(path: Path, product: str) -> list[str]:
    """某产品在 config 里的全部计划名（不去重）。"""
    del path
    from catalog_db import list_config_plans as _plans

    return _plans(product)


def build_landing_url(domain: str, soft_id: str | int, channel: str) -> str:
    """落地页：https://{域名}/{软件号}.html?channel={新PID}"""
    domain = re.sub(r"^https?://", "", (domain or "").strip(), flags=re.I).strip("/")
    soft_id = str(soft_id or "").strip()
    channel = str(channel or "").strip()
    if not domain or not soft_id or not channel:
        return ""
    return f"https://{domain}/{soft_id}.html?channel={channel}"


def resolve_landing_url(
    landing: str = "",
    domain: str = "",
    soft_id: str = "",
    channel: str = "",
) -> str:
    """优先按域名+软件号+新PID 拼接；缺字段时回退到落地页列或仅替换 channel。"""
    built = build_landing_url(domain, soft_id, channel)
    if built:
        return built
    landing = (landing or "").strip()
    channel = (channel or "").strip()
    if landing and channel:
        return replace_landing_channel(landing, channel)
    return landing


def replace_landing_channel(landing: str, new_pid: str) -> str:
    """把落地页里 channel= 旧值换成新 PID；没有 channel 则追加。"""
    landing = (landing or "").strip()
    new_pid = (new_pid or "").strip()
    if not landing or not new_pid:
        return landing
    if re.search(r"(?i)channel=", landing):
        return re.sub(r"(?i)(channel=)[^&#]*", rf"\g<1>{new_pid}", landing, count=1)
    sep = "&" if "?" in landing else "?"
    return f"{landing}{sep}channel={new_pid}"


def allocate_unused_pid(pid_csv: Path) -> str:
    """取第一条状态为「未用」的 PID，并标记为「已用」。"""
    del pid_csv
    from catalog_db import allocate_unused_pid as _alloc

    return _alloc()


def load_product_meta(path: Path, product: str) -> dict[str, str] | None:
    """从产品表取产品名 / 出价 / 软件号。"""
    del path
    from catalog_db import load_product_meta as _meta

    return _meta(product)


def ensure_config_for_product(
    config_path: Path,
    product: str,
    product_xlsx: Path | None = None,
    pid_csv: Path | None = None,
    domain: str = "software.weyoung-4.cn",
) -> dict[str, str] | None:
    """config 没有该产品时：产品表取软件号/出价，PID 池取未用 PID，拼落地页后追加一行。"""
    del config_path, product_xlsx, pid_csv
    from catalog_db import ensure_config_for_product as _ensure

    return _ensure(product, domain=domain)


def _collect_config_source(
    path: Path, product: str, new_plan: str
) -> dict | None:
    """读取原产品行字段；若同产品已有 new_plan 则返回 None。"""
    path = Path(path)
    product = (product or "").strip()
    new_plan = (new_plan or "").strip()

    # openpyxl 优先
    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            header = [
                str(c or "").strip()
                for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])
            ]
            header_l = [h.lower() for h in header]
            product_idx = _first_index(header_l, ["产品名", "产品", "product"])
            plan_idx = _first_index(header_l, ["计划", "推广计划", "计划名", "plan"])
            if product_idx is None:
                continue

            def _cell(r: int, idx: int | None) -> str:
                if idx is None:
                    return ""
                return str(ws.cell(r, idx + 1).value or "").strip()

            landing_idx = _first_index(header_l, ["落地页链接", "落地页", "url", "链接"])
            bid_idx = _first_index(header_l, ["出价", "价格", "cpc出价", "cpc"])
            soft_idx = _first_index(header_l, ["软件号", "软件id", "softid"])
            domain_idx = _first_index(header_l, ["域名", "domain"])
            owner_idx = _first_index(header_l, ["责任人", "负责人"])
            seq_idx = _first_index(header_l, ["序号", "id", "编号"])

            src = None
            max_seq = 0
            for r in range(2, ws.max_row + 1):
                name = _cell(r, product_idx)
                plan = _cell(r, plan_idx)
                if seq_idx is not None:
                    try:
                        max_seq = max(max_seq, int(_cell(r, seq_idx) or "0"))
                    except ValueError:
                        pass
                if name == product and plan == new_plan:
                    return None
                if name == product and src is None:
                    src = {
                        "落地页链接": _cell(r, landing_idx),
                        "出价": _cell(r, bid_idx),
                        "软件号": _cell(r, soft_idx),
                        "域名": _cell(r, domain_idx),
                        "责任人": _cell(r, owner_idx),
                        "下一序号": max_seq,  # 稍后用扫完全表后的值覆盖
                    }
            if src is None:
                continue
            src["下一序号"] = max_seq + 1
            src["sheet"] = ws.title
            return src
    except Exception:
        pass

    table = read_xlsx_rows(path)
    if not table:
        return None
    header = [h.strip() for h in table[0]]
    header_l = [h.lower() for h in header]
    product_idx = _first_index(header_l, ["产品名", "产品", "product"])
    plan_idx = _first_index(header_l, ["计划", "推广计划", "计划名", "plan"])
    landing_idx = _first_index(header_l, ["落地页链接", "落地页", "url", "链接"])
    bid_idx = _first_index(header_l, ["出价", "价格", "cpc出价", "cpc"])
    soft_idx = _first_index(header_l, ["软件号", "软件id", "softid"])
    domain_idx = _first_index(header_l, ["域名", "domain"])
    owner_idx = _first_index(header_l, ["责任人", "负责人"])
    seq_idx = _first_index(header_l, ["序号", "id", "编号"])
    if product_idx is None:
        return None

    src = None
    max_seq = 0
    for i in range(1, len(table)):
        row = table[i]
        while len(row) <= product_idx:
            row.append("")
        name = row[product_idx].strip()
        plan = row[plan_idx].strip() if plan_idx is not None and plan_idx < len(row) else ""
        if seq_idx is not None and seq_idx < len(row):
            try:
                max_seq = max(max_seq, int(str(row[seq_idx] or "0").strip() or "0"))
            except ValueError:
                pass
        if name == product and plan == new_plan:
            return None
        if name == product and src is None:
            def g(idx: int | None) -> str:
                if idx is None or idx >= len(row):
                    return ""
                return row[idx].strip()

            src = {
                "落地页链接": g(landing_idx),
                "出价": g(bid_idx),
                "软件号": g(soft_idx),
                "域名": g(domain_idx),
                "责任人": g(owner_idx),
            }
    if src is None:
        return None
    src["下一序号"] = max_seq + 1
    return src


def update_config_plan(
    path: Path,
    product: str,
    new_plan: str,
    pid_csv: Path | None = None,
) -> dict[str, str] | None:
    """计划名变更时追加一行 config，并占用一个未用 PID。原行保留。"""
    del path, pid_csv
    from catalog_db import update_config_plan as _update

    return _update(product, new_plan)


def _row_passes_product_filters(
    status: str,
    upload_count: int,
    wanted: str,
    status_idx: int | None,
    exclude: set[str],
    min_upload_count: int | None,
    max_upload_count: int | None,
) -> bool:
    if wanted and status_idx is not None:
        if not _status_value_matches(status, wanted):
            return False
    if exclude and status in exclude:
        return False
    if min_upload_count is not None and upload_count < min_upload_count:
        return False
    if max_upload_count is not None and upload_count > max_upload_count:
        return False
    return True


def load_product_list(
    path: Path,
    status_filter: str | None = None,
    status_column: str | None = None,
    min_upload_count: int | None = None,
    max_upload_count: int | None = None,
    exclude_statuses: tuple[str, ...] | list[str] | None = None,
) -> list[str]:
    """读取产品名列表。筛选规则与原来的产品名表一致。"""
    del path
    from catalog_db import load_product_list as _list

    return _list(
        status_filter=status_filter,
        status_column=status_column,
        min_upload_count=min_upload_count,
        max_upload_count=max_upload_count,
        exclude_statuses=exclude_statuses,
    )


def _norm_account_id(raw) -> str:
    s = str(raw or "").strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s


def account_status_enabled(status: str) -> bool:
    s = (status or "").strip()
    if s in {"启用", "开"}:
        return True
    return s.lower() in {"enable", "enabled", "on", "1", "true"}


def ensure_account_xlsx(path: Path, default_id: str = "85506599") -> None:
    """没有账户表就建一份：账户名 / 账户id / 状态。"""
    path = Path(path)
    if path.exists():
        return
    write_xlsx_rows(
        path,
        [
            ["账户名", "账户id", "状态"],
            ["默认账户", str(default_id), "启用"],
        ],
    )


def load_accounts(path: Path) -> list[dict]:
    """读取账户表。每行：账户名、账户id、状态（启用/禁用）。"""
    path = Path(path)
    if not path.exists():
        return []
    table = read_xlsx_rows(path)
    if not table:
        return []
    header = [h.strip() for h in table[0]]
    header_l = [h.lower() for h in header]
    name_idx = _first_index(header_l, ["账户名", "账号名", "账户", "账号", "name"])
    id_idx = _first_index(
        header_l,
        ["账户id", "账户uid", "账号id", "uid", "account_id", "accountid", "id"],
    )
    status_idx = _first_index(header_l, ["状态", "status", "state"])
    if id_idx is None:
        return []

    rows: list[dict] = []
    seen: set[str] = set()
    for raw in table[1:]:
        row = list(raw)
        while len(row) <= max(id_idx, name_idx or 0, status_idx or 0):
            row.append("")
        uid = _norm_account_id(row[id_idx])
        if not uid or not uid.isdigit():
            continue
        if uid in seen:
            continue
        seen.add(uid)
        name = (row[name_idx] or "").strip() if name_idx is not None else ""
        status = (row[status_idx] or "").strip() if status_idx is not None else "启用"
        rows.append(
            {
                "账户名": name or uid,
                "账户id": uid,
                "状态": status or "启用",
            }
        )
    return rows


def load_enabled_accounts(path: Path) -> list[dict]:
    return [a for a in load_accounts(path) if account_status_enabled(a.get("状态") or "")]


def pick_account(
    accounts: list[dict],
    query: str = "",
) -> dict:
    """按账户名或账户id挑选；query 为空则取第一条。"""
    want = (query or "").strip()
    if not accounts:
        raise RuntimeError("没有可用账户")
    if not want:
        return accounts[0]
    for a in accounts:
        if a["账户id"] == want or a["账户名"] == want:
            return a
    names = "、".join(f"{a['账户名']}({a['账户id']})" for a in accounts)
    raise RuntimeError(f"未找到账户「{want}」，当前启用：{names}")


def mark_product_status(
    path: Path,
    product: str,
    new_status: str = "启用",
    from_status: str | None = "启用",
    column: str | None = None,
    from_statuses: tuple[str, ...] | list[str] | None = None,
) -> bool:
    """更新产品状态、1v1图文或上线次数。同名（忽略空格和横杠）的多行一起改。"""
    del path
    from catalog_db import mark_product_status as _mark

    return _mark(
        product,
        new_status,
        from_status=from_status,
        column=column,
        from_statuses=from_statuses,
    )


def ensure_product_column(path: Path, title: str = "1v1图文") -> str | None:
    """产品表列已经在库结构里，直接返回列名。"""
    del path
    from catalog_db import ensure_product_column as _ensure

    return _ensure(title)


def load_upload_counts(path: Path) -> dict[str, int]:
    """产品名 → 上线次数。同名多行时后一行覆盖前一行。"""
    del path
    from catalog_db import load_upload_counts as _counts

    return _counts()


def ensure_upload_count_column(
    path: Path,
    uploaded_plans: set[str] | None = None,
) -> str | None:
    """按已上传计划回填上线次数。启用/禁用状态不代表上线轮次。"""
    del path
    from catalog_db import ensure_upload_count_column as _ensure

    return _ensure(uploaded_plans)


def record_product_round_success(
    path: Path,
    product: str,
    plan: str = "",
) -> tuple[bool, int]:
    """完整上线成功：保持启用状态不变，上线次数取 max(当前, 计划 cpc 序号)。"""
    del path
    from catalog_db import record_product_round_success as _record

    return _record(product, plan)


def _normalize_keyword_list(items: list) -> list[str]:
    """清洗、截断（≤20字）、去重（空白/大小写不敏感），保序保留首次出现。"""
    words: list[str] = []
    seen: set[str] = set()
    for item in items:
        word = re.sub(r"\s+", "", str(item).strip().strip('"').strip("'"))
        if not word:
            continue
        if len(word) > 20:
            word = word[:20]
        key = word.casefold()
        if key in seen:
            continue
        seen.add(key)
        words.append(word)
    return words


def dedupe_keywords(items: list) -> tuple[list[str], int]:
    """返回 (去重后列表, 删除的重复数)。"""
    raw = [str(x) for x in (items or []) if str(x).strip()]
    unique = _normalize_keyword_list(raw)
    return unique, max(0, len(raw) - len(unique))


def split_keywords(text: str) -> list[str]:
    """
    支持：
    - JSON / Python 列表：["steam最新版下载","steam电脑版下载"]
    - 引号包裹的关键词串："a","b","c"
    - 普通逗号分隔：a,b,c
    """
    raw = (text or "").strip()
    if not raw:
        return []

    if raw.startswith("[") and raw.endswith("]"):
        try:
            parsed = json.loads(raw)
            if isinstance(parsed, list):
                return _normalize_keyword_list(parsed)
        except json.JSONDecodeError:
            pass
        try:
            parsed = ast.literal_eval(raw)
            if isinstance(parsed, list):
                return _normalize_keyword_list(parsed)
        except (ValueError, SyntaxError):
            pass
        quoted = KEYWORD_QUOTE_RE.findall(raw)
        if quoted:
            return _normalize_keyword_list(quoted)

    if '"' in raw or "'" in raw:
        quoted = KEYWORD_QUOTE_RE.findall(raw)
        if quoted:
            return _normalize_keyword_list(quoted)

    return _normalize_keyword_list(KEYWORD_SPLIT_RE.split(raw))


def load_keywords(path: Path) -> dict[str, dict]:
    """
    词包管理.xlsx 支持：
    - 表头含 产品名/产品 + 关键词（可选 出价）
    - 只有关键词列：作为默认词包
    - 两列无标准表头：第 1 列产品名，第 2 列关键词
    """
    table = read_xlsx_rows(path)
    result: dict[str, dict] = {"__default__": {"关键词": [], "出价": ""}}
    if not table:
        return result

    header = [h.strip() for h in table[0]]
    header_l = [h.lower() for h in header]
    product_idx = _first_index(header_l, ["产品名", "产品", "product"])
    keyword_idx = _first_index(header_l, ["关键词", "关键字", "词包", "keyword", "keywords"])
    bid_idx = _first_index(header_l, ["出价", "价格", "cpc", "cpc出价"])

    has_header = product_idx is not None or keyword_idx is not None
    rows = table[1:] if has_header else table
    if not has_header and len(header) >= 2:
        product_idx, keyword_idx = 0, 1
        rows = table

    if product_idx is None and keyword_idx is None:
        blob = ",".join(cell for row in table for cell in row if cell)
        result["__default__"]["关键词"] = split_keywords(blob)
        return result

    if keyword_idx is None:
        keyword_idx = 1 if product_idx == 0 and len(header) > 1 else 0

    for row in rows:
        product = row[product_idx].strip() if product_idx is not None and product_idx < len(row) else ""
        keywords_text = row[keyword_idx].strip() if keyword_idx < len(row) else ""
        bid = row[bid_idx].strip() if bid_idx is not None and bid_idx < len(row) else ""
        words = split_keywords(keywords_text)
        if product and product not in {"产品名", "产品"}:
            existing = result.get(product)
            if existing:
                merged = _normalize_keyword_list(existing.get("关键词", []) + words)
                existing["关键词"] = merged
                if bid and not existing.get("出价"):
                    existing["出价"] = bid
            else:
                result[product] = {"关键词": words, "出价": bid}
        elif words:
            result["__default__"]["关键词"].extend(words)
            if bid and not result["__default__"]["出价"]:
                result["__default__"]["出价"] = bid

    if result["__default__"]["关键词"]:
        result["__default__"]["关键词"] = _normalize_keyword_list(
            result["__default__"]["关键词"]
        )
    return result


PRODUCT_ALIASES = {
    "网易云": "网易云音乐",
    "网易云音乐": "网易云",
    "夸克": "夸克网盘",
    "夸克网盘": "夸克",
    "优酷": "优酷视频",
    "优酷视频": "优酷",
    "陌陌": "MOMO陌陌",
    "MOMO陌陌": "陌陌",
    "360手机助手": "360手机助手PC版",
    "360手机助手PC版": "360手机助手",
}

# 仅去掉包装词，不删「浏览器/游戏/企业/直播姬」这类会改产品身份的字
_GENERIC_AFFIXES = tuple(
    sorted(
        (
            "电脑版",
            "电脑端",
            "pc版",
            "pc端",
            "官方版",
            "免费版",
            "中文版",
            "国际版",
            "专业版",
            "增强版",
            "豪华版",
            "完整版",
            "最新版",
            "客户端",
            "桌面版",
            "windows版",
            "win版",
            "forwindows",
            "desktop",
            "绿色版",
            "便携版",
            "portable",
            "安装包",
        ),
        key=len,
        reverse=True,
    )
)


def product_key(name: str) -> str:
    """匹配用：去掉空格/横杠后小写。AndroidStudio 与 Android Studio 相同。"""
    return re.sub(r"[\s\-_/]+", "", (name or "")).lower()


def product_name_equal(a: str, b: str) -> bool:
    ka, kb = product_key(a), product_key(b)
    return bool(ka and kb and ka == kb)


def _strip_generic_affixes(key: str) -> str:
    k = product_key(key)
    for _ in range(8):
        prev = k
        for aff in _GENERIC_AFFIXES:
            a = product_key(aff)
            if not a or len(k) <= len(a):
                continue
            if k.endswith(a):
                k = k[: -len(a)]
                break
            if k.startswith(a):
                k = k[len(a) :]
                break
        if k == prev:
            break
    return k


def _weak_ascii_substring(short: str, long: str) -> bool:
    """纯英文短码嵌进更长英文名：ea⊂googleearth、ps⊂photoshop，不能当同一产品。"""
    return (
        len(short) < 4
        and short.isascii()
        and short.isalpha()
        and long.isascii()
        and long.isalpha()
    )


def product_name_match(a: str, b: str) -> bool:
    """标题/公司名里是否出现该产品。两套产品目录互相对认请用 same_product_name。"""
    ka, kb = product_key(a), product_key(b)
    if not ka or not kb:
        return False
    if ka == kb:
        return True
    short, long = (ka, kb) if len(ka) <= len(kb) else (kb, ka)
    if short not in long:
        return False
    return not _weak_ascii_substring(short, long)


def same_product_name(a: str, b: str) -> bool:
    """两套目录里的产品是否同一款。禁止 微信→企业微信、EA→Google Earth、qq→QQ游戏。"""
    if product_name_equal(a, b):
        return True
    na, nb = (a or "").strip(), (b or "").strip()
    if not na or not nb:
        return False
    a_keys = {product_key(x) for x in _alias_candidates(na) if x}
    b_keys = {product_key(x) for x in _alias_candidates(nb) if x}
    if a_keys & b_keys:
        return True
    sa, sb = _strip_generic_affixes(na), _strip_generic_affixes(nb)
    return bool(sa and sb and len(sa) >= 2 and sa == sb)


def _alias_candidates(name: str) -> list[str]:
    names = [name]
    compact = re.sub(r"\s+", "", name or "")
    if compact and compact != name:
        names.append(compact)
    alias_by_key = {product_key(src): dst for src, dst in PRODUCT_ALIASES.items()}
    extra: list[str] = []
    for n in names:
        alias = PRODUCT_ALIASES.get(n) or alias_by_key.get(product_key(n) or "")
        if alias:
            extra.append(alias)
    names.extend(extra)
    seen = set()
    out = []
    for n in names:
        if n and n not in seen:
            seen.add(n)
            out.append(n)
    return out


def _lookup_ci(mapping: dict, key: str):
    for candidate in _alias_candidates(key):
        if candidate in mapping:
            return mapping[candidate]
        ck = product_key(candidate)
        for name, value in mapping.items():
            if product_key(name) == ck:
                return value

    key_k = product_key(key)
    best = None
    best_score = -1
    for name, value in mapping.items():
        if name == "__default__":
            continue
        name_k = product_key(name)
        if not name_k:
            continue
        if key_k == name_k:
            return value
        if not same_product_name(key, name):
            continue
        score = min(len(key_k), len(name_k))
        if score > best_score:
            best_score = score
            best = value
    return best


def _first_index(header_l: list[str], names: list[str]) -> int | None:
    for name in names:
        if name in header_l:
            return header_l.index(name)
    return None


def platform_len(text: str) -> int:
    """与投放后台一致：去掉特殊符号与空白后的字符长度。"""
    text = SPECIAL_CHARS_RE.sub("", text or "")
    text = re.sub(r"\s+", "", text)
    return len(text)


def clip_by_platform_len(text: str, max_len: int) -> str:
    """按投放字符上限截断，尽量保留第一组 {}。"""
    if platform_len(text) <= max_len:
        return text
    braces = list(BRACE_TERM_RE.finditer(text))
    if not braces:
        out: list[str] = []
        for ch in text:
            out.append(ch)
            if platform_len("".join(out)) > max_len:
                out.pop()
                break
        return "".join(out).rstrip("，。！？；、 ,.!?")

    keep = braces[0]
    head = text[: keep.start()]
    mid = keep.group(0)
    tail = text[keep.end() :]
    while platform_len(head + mid + tail) > max_len and (head or tail):
        if len(tail) >= len(head) and tail:
            tail = tail[:-1]
        elif head:
            head = head[:-1]
        else:
            break
    inner = keep.group(1)
    while platform_len(head + "{" + inner + "}" + tail) > max_len and inner:
        inner = inner[:-1]
    result = f"{head}{{{inner}}}{tail}" if inner else f"{head}{tail}"
    return result.rstrip("，。！？；、 ,.!?")


def clean_copy(text: str, max_len: int | None = None) -> str:
    text = SPECIAL_CHARS_RE.sub("", text or "")
    text = re.sub(r"\s+", "", text).strip()
    if max_len is not None and platform_len(text) > max_len:
        text = clip_by_platform_len(text, max_len)
    return text


def load_creatives(path: Path) -> dict[str, dict[str, list[str]]]:
    result: dict[str, dict[str, list[str]]] = {}
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            product = (row.get("产品") or row.get("产品名") or "").strip()
            if not product:
                continue
            # 样例页：标题 ≤30，描述1+描述2 合计 ≤80
            title = clean_copy(row.get("标题1") or row.get("标题") or "", max_len=PLATFORM_TITLE_MAX)
            desc1 = clean_copy(row.get("描述1") or "")
            desc2 = clean_copy(row.get("描述2") or "")
            desc = clean_copy(desc1 + desc2, max_len=PLATFORM_DESC_COMBINED_MAX)
            bucket = result.setdefault(product, {"标题": [], "描述": []})
            if title:
                bucket["标题"].append(title)
            if desc:
                bucket["描述"].append(desc)
    return result


# 信为扬广告的品牌图被裁成 1280x720 后，198 个前台图字节相同。
_SHARED_BRAND_LOGO_MD5 = "7aea4395416a48c37733c07db2107118"
_SHARED_BRAND_LOGO_SIZE = 32564
_md5_cache: dict[tuple[str, int, int], str] = {}


def _is_shared_brand_logo(path: Path) -> bool:
    try:
        st = path.stat()
    except OSError:
        return False
    if st.st_size != _SHARED_BRAND_LOGO_SIZE:
        return False
    key = (str(path.resolve()), getattr(st, "st_mtime_ns", st.st_mtime), st.st_size)
    digest = _md5_cache.get(key)
    if digest is None:
        digest = hashlib.md5(path.read_bytes()).hexdigest()
        _md5_cache[key] = digest
    return digest == _SHARED_BRAND_LOGO_MD5


def _promo_has_real_logo(path: Path) -> bool:
    """推广图只有在 assets/logos 里有对应 Logo 时才算可用。"""
    if "推广图" not in path.stem:
        return True
    base = path.stem.split("推广图", 1)[0].strip()
    if not base:
        return False
    logo_dir = Path(__file__).resolve().parent / "assets" / "logos"
    for name in (f"{base}_logo.png", f"{base}.png", f"{base}.gif", f"{base}.webp"):
        logo = logo_dir / name
        if logo.exists() and logo.stat().st_size > 0:
            return True
    return False


def find_product_images(product: str, image_dir: Path, limit: int = 3) -> list[Path]:
    if not image_dir.exists():
        return []
    exact = []
    promo = []
    fuzzy = []
    namecard = []
    namecard = []
    product_k = product_key(product)
    for path in sorted(image_dir.iterdir()):
        if path.suffix.lower() not in {".png", ".jpg", ".jpeg", ".webp"}:
            continue
        if _is_shared_brand_logo(path):
            continue
        if not _promo_has_real_logo(path):
            continue
        stem_k = product_key(path.stem)
        if "1v1图" in path.stem:
            continue
        if stem_k == f"{product_k}软件图" or re.match(
            rf"^{re.escape(product_k)}软件图(_\d+)?$", stem_k
        ):
            exact.append(path)
        elif re.match(rf"^{re.escape(product_k)}前台图(_\d+)?$", stem_k):
            promo.append(path)
        elif re.match(rf"^{re.escape(product_k)}下载图$", stem_k):
            namecard.append(path)
        elif product_k and product_k in stem_k:
            fuzzy.append(path)

    def prefer_small(paths: list[Path]) -> list[Path]:
        return sorted(
            paths,
            key=lambda p: (0 if p.stat().st_size <= 400 * 1024 else 1, p.stat().st_size),
        )

    picked: list[Path] = []
    seen: set[Path] = set()
    for group in (promo, fuzzy, exact, namecard):
        for path in prefer_small(group):
            key = path.resolve()
            if key in seen:
                continue
            seen.add(key)
            picked.append(path)
            if len(picked) >= limit:
                return picked
    return picked


def _plan_matches_product(product: str, plan: str) -> bool:
    """计划名是否明显属于该产品（避免 config 错行导致串计划）。"""
    prod = re.sub(r"[\s\-_/]+", "", (product or "")).lower()
    pl = re.sub(r"[\s\-_/]+", "", (plan or "")).lower()
    if not prod or not pl:
        return False
    base = re.sub(r"cpc\d*$", "", pl)
    return prod in base or base in prod or prod == base


def catalog_or_plan_match(product: str, title: str) -> bool:
    """后台列表项：产品名或计划名（{产品}-cpc-1）。"""
    return same_product_name(product, title) or _plan_matches_product(product, title)


def merge_product(
    product: str,
    config_rows: list[dict[str, str]],
    keyword_book: dict[str, dict],
    creatives: dict[str, dict[str, list[str]]],
    image_dir: Path,
    default_bid: str,
) -> dict:
    cfg = next((r for r in config_rows if product_name_equal(r["产品名"], product)), None)
    if cfg is None:
        cand = [
            r
            for r in config_rows
            if same_product_name(product, r["产品名"])
        ]
        if len(cand) == 1:
            cfg = cand[0]
        elif cand:
            # 选名称最接近的
            cfg = min(
                cand,
                key=lambda r: abs(len(r["产品名"]) - len(product)),
            )
    if cfg is None:
        raise KeyError(f"config.xlsx 中找不到产品：{product}")

    pack = _lookup_ci(keyword_book, product) or keyword_book.get("__default__") or {}
    keywords = pack.get("关键词") or []
    bid = cfg.get("出价") or pack.get("出价") or default_bid
    creative = creatives.get(product)
    if creative is None:
        creative = _lookup_ci(creatives, product)
    if not creative:
        raise KeyError(f"creatives.csv 中找不到产品创意：{product}")

    plan = (cfg.get("计划") or "").strip()
    if not plan or not _plan_matches_product(product, plan):
        plan = f"{product}-cpc-1"

    images = find_product_images(product, image_dir)
    if not images and cfg["产品名"] != product:
        images = find_product_images(cfg["产品名"], image_dir)
    return {
        "产品名": product,
        "计划": plan,
        "落地页链接": cfg["落地页链接"],
        "出价": str(bid).strip(),
        "关键词": keywords,
        "标题": creative["标题"][:20],
        "描述": creative["描述"][:20],
        "图片": images,
    }


def load_keyword_templates(path: Path) -> list[str]:
    text = Path(path).read_text(encoding="utf-8-sig")
    lines = []
    for line in text.splitlines():
        s = line.strip()
        if s:
            lines.append(s)
    return lines


def generate_keywords_from_template(product: str, template_path: Path) -> list[str]:
    """用 keyword_template.txt 把 {推广组} 换成产品名，去重并截断到 20 字。"""
    templates = load_keyword_templates(template_path)
    words: list[str] = []
    seen: set[str] = set()
    for tpl in templates:
        raw = tpl.replace("{推广组}", product).replace("<>", product)
        raw = re.sub(r"\s+", " ", raw).strip()
        if not raw:
            continue
        # 平台限制：单个关键词 ≤20 字
        if len(raw) > 20:
            raw = raw[:20]
        if raw not in seen:
            seen.add(raw)
            words.append(raw)
    return words


def append_keywords_to_xlsx(path: Path, product: str, keywords: list[str]) -> None:
    """把新产品词包追加到 词包管理.xlsx（保留已有行）。"""
    path = Path(path)
    table = read_xlsx_rows(path)
    if not table:
        table = [["产品名", "关键词"]]
    else:
        header = [h.strip() for h in table[0]]
        if "产品名" not in header and "产品" not in header:
            table = [["产品名", "关键词"]] + table
    payload = json.dumps(keywords, ensure_ascii=False)
    # 若已有同名产品行，覆盖其关键词列
    header = [h.strip() for h in table[0]]
    header_l = [h.lower() for h in header]
    product_idx = _first_index(header_l, ["产品名", "产品", "product"]) or 0
    keyword_idx = _first_index(header_l, ["关键词", "关键字", "词包", "keyword", "keywords"])
    if keyword_idx is None:
        keyword_idx = 1
        if len(header) < 2:
            table[0] = ["产品名", "关键词"]
            header = table[0]
            product_idx, keyword_idx = 0, 1

    updated = False
    for i in range(1, len(table)):
        row = table[i]
        while len(row) <= max(product_idx, keyword_idx):
            row.append("")
        if row[product_idx].strip() == product:
            row[keyword_idx] = payload
            table[i] = row
            updated = True
            break
    if not updated:
        row = [""] * (max(product_idx, keyword_idx) + 1)
        row[product_idx] = product
        row[keyword_idx] = payload
        table.append(row)
    write_xlsx_rows(path, table)


def ensure_product_keywords(
    product: str,
    keyword_book: dict[str, dict],
    xlsx_path: Path,
    template_path: Path,
) -> list[str]:
    """词包缺失时按模板生成并写回 xlsx / 内存。"""
    pack = _lookup_ci(keyword_book, product)
    words = list((pack or {}).get("关键词") or [])
    if words:
        return words
    words = generate_keywords_from_template(product, template_path)
    if not words:
        return []
    append_keywords_to_xlsx(xlsx_path, product, words)
    keyword_book[product] = {"关键词": words, "出价": (pack or {}).get("出价", "")}
    return words

