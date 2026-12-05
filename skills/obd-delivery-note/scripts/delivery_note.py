#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""onbaordingland 补货单 / 送货单生成器。

输入一份补货信息（飞书 Base 链接、xlsx/csv、json/ndjson、或「品名 数量」文本），
按「品牌 × 合作模式（寄售/采购）」拆成一张张进货单 xlsx（套 onbaordingland 模板），
并导出预览 PNG。价格、分成、商品图全部从飞书「货品清单」里查。

用法见 SKILL.md；脚本无第三方服务依赖，只调 lark-cli 读飞书。
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation

import argparse
import collections
import csv
import datetime
import difflib
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from copy import copy

from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import range_boundaries
from openpyxl.utils.units import pixels_to_EMU

from PIL import Image, ImageOps

from deposit import deposit_for_order
from partner import PartnerResolver, history_order_ids, partner_input

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_PATH = os.path.join(SKILL_DIR, "config.json")
LOCAL_CONFIG_PATH = os.path.expanduser("~/.config/obd-delivery-note/config.json")

TEMPLATE_ROWS = 5          # 模板数据行 5~9
IMG_PX = 96                # 表里图片显示尺寸
IMG_SRC_PX = 360           # 嵌入图片文件尺寸
MODES = ("寄售", "采购")

NAME_KEYS = ("产品名", "品名", "商品名", "名称", "产品", "货品")
SHIPPED_KEYS = ("实际发货数量", "实发数量", "实发量", "发货数量", "发货量", "实发", "shipped_qty", "actual_qty",
                "实收数量", "实收量", "实到数量", "实到量", "到货数量")
QUANTITY_KEYS = ("数量", "补货数量", "订购数量", "下单数量", "采购数量", "qty")
UNSHIPPED = {"未发货", "未发", "尚未发货", "不发货", "没有发货", "缺货"}
SUMMARY_LABELS = {"小计", "合计", "总计", "其他费用", "其他一次性费用", "订单金额", "数量", "总数量"}


# ---------------------------------------------------------------- 基础设施
def die(msg, code=1):
    print(f"错误：{msg}", file=sys.stderr)
    sys.exit(code)


def warn(msg):
    print(f"提醒：{msg}", file=sys.stderr)


def load_config(path=CONFIG_PATH):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def cfg_path(value, base=SKILL_DIR):
    if not value:
        return value
    value = os.path.expanduser(value)
    if os.path.isabs(value):
        return value
    return os.path.normpath(os.path.join(base, value))


_STATE_FALLBACK_DIR = None


def resolve_template(cfg, mode):
    """模板优先用 template_dirs 里第一个包含所需模板的目录。"""
    filename = (cfg.get("templates") or {}).get(mode)
    if not filename:
        die(f"config.templates 没配 {mode} 模板")
    looked = []
    directories = list(cfg.get("template_dirs") or [])
    if "assets/templates" not in directories:
        directories.append("assets/templates")
    for directory in directories:
        path = cfg_path(os.path.join(directory, filename))
        looked.append(path)
        if os.path.isfile(path):
            wb = load_workbook(path, read_only=True)
            try:
                if wb.active["A2"].value == "品牌" and wb.active["C2"].value == "合作方":
                    return path
            finally:
                wb.close()
    die(f"找不到含品牌和合作方的新版 {mode} 模板：{'；'.join(looked)}")


def state_dir(cfg, override=None):
    """状态目录：放货品清单缓存和预处理过的商品图。不可写时退到临时目录。"""
    global _STATE_FALLBACK_DIR
    d = cfg_path(override or cfg.get("state_dir") or "~/.dsh/skills-state/obd-delivery-note")
    try:
        os.makedirs(d, exist_ok=True)
        os.makedirs(os.path.join(d, "images"), exist_ok=True)
        return d
    except OSError:
        if not _STATE_FALLBACK_DIR:
            _STATE_FALLBACK_DIR = os.path.join(tempfile.gettempdir(), "obd-delivery-note-state")
            warn(f"状态目录 {d} 不可写，改用 {_STATE_FALLBACK_DIR}（缓存不持久）")
        os.makedirs(os.path.join(_STATE_FALLBACK_DIR, "images"), exist_ok=True)
        return _STATE_FALLBACK_DIR


def today_str():
    try:
        from zoneinfo import ZoneInfo
        now = datetime.datetime.now(ZoneInfo("Asia/Shanghai"))
    except Exception:
        now = datetime.datetime.now()
    return now.strftime("%Y%m%d")


def first(value):
    if isinstance(value, (list, tuple)):
        return value[0] if value else None
    return value


def norm_name(text):
    """名称归一化：去空格、统一括号和分隔符，用于匹配。"""
    s = (text or "").strip()
    s = s.replace("｜", "|")
    s = s.replace("（", "(").replace("）", ")").replace("，", ",")
    s = re.sub(r"\s+", "", s)
    return s.lower()


def strip_brand(name, brand):
    """从「品牌 · 品名」里去掉品牌前缀。"""
    name = (name or "").strip()
    if not brand:
        return name
    for sep in (" · ", "·", " - ", "-", " ", "｜", "|"):
        prefix = brand + sep
        if name.startswith(prefix):
            return name[len(prefix):].strip()
    return name


# ---------------------------------------------------------------- lark-cli
def run_lark(cfg, args, timeout=180):
    exe = cfg.get("lark_cli") or "lark-cli"
    cmd = [exe]
    profile = cfg.get("profile")
    if profile:
        cmd += ["--profile", profile]
    cmd += args
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except FileNotFoundError as exc:
        raise RuntimeError(f"找不到 {exe}，无法读取飞书") from exc
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f"读取飞书超时（{timeout} 秒）") from exc
    out, err = proc.stdout.strip(), proc.stderr.strip()
    payload = None
    for blob in (out, err):
        if not blob:
            continue
        try:
            payload = json.loads(blob)
            break
        except ValueError:
            continue
    if proc.returncode != 0 or (isinstance(payload, dict) and payload.get("ok") is False):
        error = (payload or {}).get("error") if isinstance(payload, dict) else None
        if error:
            msg = f"{error.get('type', '')}/{error.get('subtype', '')} {error.get('message', '')}".strip()
            hint = error.get("hint")
            if hint:
                msg += f"\n  hint: {hint}"
        else:
            msg = (err or out or f"exit {proc.returncode}")[-800:]
        raise RuntimeError(f"lark-cli 失败：{msg}")
    return payload if payload is not None else {"raw": out}


def _lark_tmpdir():
    """lark-cli 的 --output 只允许 cwd / /tmp / ~/files，挑一个可写的。"""
    for d in ("/tmp", os.getcwd()):
        if os.path.isdir(d) and os.access(d, os.W_OK):
            return d
    return tempfile.gettempdir()


def plan_location(cfg, location):
    """Resolve the Base while retaining the selected subtable and view."""
    from urllib.parse import parse_qs, urlparse
    if not location or "://" not in location:
        return location, None, None
    url = urlparse(location)
    path = url.path.strip("/").split("/")
    if len(path) != 2 or path[0] not in ("base", "wiki") or not path[1]:
        raise ValueError("请提供飞书多维表格的 Base 链接或知识库链接")
    query = parse_qs(url.query, keep_blank_values=True)
    for key in ("table", "view"):
        if key in query and (len(query[key]) != 1 or not query[key][0]):
            raise ValueError(f"链接里的 {key} 参数为空或重复")
    base = path[1]
    if path[0] == "wiki":
        node = run_lark(cfg, ["wiki", "+node-get", "--node-token", base, "--as", "user"])["data"]
        if node.get("obj_type") != "bitable":
            raise ValueError("知识库链接没有指向多维表格")
        base = node["obj_token"]
    return base, query.get("table", [None])[0], query.get("view", [None])[0]


def resolve_plan_sources(cfg, args):
    from intent import PRICE_TABLE
    settings = cfg.get("intent") or {}
    base, table, view = plan_location(cfg, args.base)
    if args.input:
        if view or (table and table != (settings.get("history_table_id") or PRICE_TABLE)):
            raise ValueError("指定 --input 时，--base 仅用于历史查价，请用 Base 根链接或历史进货单的表链接")
        if "://" not in args.input:
            if args.table_id or args.view_id:
                raise ValueError("本地明细与飞书需求子表或视图不能同时作为本次输入")
            args.base = base or settings.get("base_token")
            return
        demand_base, table, view = plan_location(cfg, args.input)
        history_base = base or settings.get("base_token") or demand_base
        args.input = None
    else:
        demand_base = base or settings.get("base_token")
        history_base = settings.get("base_token") or demand_base
    for key, linked, given, prefix in (("table", table, args.table_id, "tbl"), ("view", view, args.view_id, "vew")):
        if linked and given and linked != given:
            raise ValueError(f"需求链接中的 {key} 与命令参数不一致")
        if (linked or given) and not re.fullmatch(prefix + r"[A-Za-z0-9]+", linked or given):
            raise ValueError(f"无效的飞书 {key} ID")
    args.demand_base = demand_base
    args.table_id = args.table_id or table
    args.view_id = args.view_id or view
    args.base = history_base


def pull_base_records(cfg, base_token, table_id, view_id=None, out_path=None, *, field_ids=None):
    """用 lark-cli 拉整表记录到 ndjson（先写文件再解析，数据不经过模型上下文）。"""
    fd, tmp = tempfile.mkstemp(suffix=".ndjson", dir=_lark_tmpdir())
    os.close(fd)
    args = ["base", "+record-list", "--base-token", base_token, "--table-id", table_id,
            "--limit", "2000", "--format", "ndjson", "--output", tmp, "--as", "user", "--overwrite"]
    if field_ids:
        for key in field_ids:
            args += ["--field-id", key]
    if view_id:
        args += ["--view-id", view_id]
    try:
        rows = []
        offset = 0
        while True:
            manifest = run_lark(cfg, args + ["--offset", str(offset)])
            if manifest.get("table_id") != table_id or manifest.get("base_token") != base_token:
                raise ValueError("飞书返回的表格 ID 与请求不一致")
            if view_id and (manifest.get("query_context") or {}).get("record_scope") != "view_filtered_records":
                raise ValueError("飞书未确认导出使用了指定视图")
            page = read_ndjson(tmp)
            if len(page) != manifest.get("records_count"):
                raise ValueError("飞书导出的行数与清单不符")
            rows.extend(page)
            if not manifest["has_more"]:
                break
            next_offset = manifest["next_offset"]
            if not isinstance(next_offset, int) or next_offset <= offset:
                raise ValueError("飞书分页未前进")
            offset = next_offset
    finally:
        for artifact in (tmp, os.path.splitext(tmp)[0] + ".manifest.json"):
            try:
                os.unlink(artifact)
            except FileNotFoundError:
                pass
    if out_path:
        write_ndjson(out_path, rows)
    return rows


def read_ndjson(path):
    rows = []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                rows.append(json.loads(line))
            except ValueError:
                raise ValueError(f"{path} 包含无效 JSON 记录")
    return rows


def write_ndjson(path, rows):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        for row in rows:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")


# ---------------------------------------------------------------- 补货信息读入
def load_items(cfg, source, final=False):
    """支持：飞书 Base 链接 / ndjson / json / xlsx / csv / 文本（- 为 stdin）。"""
    def read_text(text):
        if final:
            from intent import text_rows
            return rows_to_items(text_rows(text, source), final=True)
        return parse_text_lines(text)
    if source == "-":
        return read_text(sys.stdin.read())
    if re.match(r"^https?://", source):
        return load_items_from_url(cfg, source, final)
    ext = os.path.splitext(source)[1].lower()
    if ext in (".ndjson", ".jsonl"):
        return rows_to_items(read_ndjson(source), final)
    if ext == ".json":
        with open(source, encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            items = rows_to_items(data.get("items") or data.get("records") or data.get("rows") or [], final)
            deposits = data.get("deposits", {})
            if not isinstance(deposits, dict):
                die("JSON 的 deposits 须按品牌填写，例如 {\"品牌名\": {\"rate\": \"30%\", \"base\": 400}}", 2)
            for brand, terms in deposits.items():
                if not str(brand).strip():
                    die("deposits 中的押金约定缺少品牌名", 2)
                apply_deposit(items, brand, parse_deposit_object(terms, brand), source)
            return items
        return rows_to_items(data, final)
    if ext in (".xlsx", ".xlsm"):
        return load_items_from_xlsx(source, final)
    if ext == ".csv":
        return load_items_from_csv(source, final)
    if ext in (".txt", ".md", ".text"):
        with open(source, encoding="utf-8") as fh:
            return read_text(fh.read())
    die(f"不认识的输入：{source}（支持 Base 链接 / .ndjson / .json / .xlsx / .csv / .txt）")


def load_items_from_url(cfg, url, final=False):
    base = re.search(r"/base/([A-Za-z0-9]+)", url)
    table = re.search(r"[?&]table=([A-Za-z0-9]+)", url)
    view = re.search(r"[?&]view=([A-Za-z0-9]+)", url)
    if not base:
        die(f"链接里找不到 base_token：{url}")
    base_token = base.group(1)
    table_id = table.group(1) if table else None
    if final and not table_id:
        die("归档需要本次明确的飞书子表链接", 2)
    if not table_id:
        conf = cfg.get("restock", {})
        if base_token == conf.get("base_token"):
            table_id = conf.get("table_id")
        else:
            die("此 Base 链接需要明确的 table 参数，请复制目标数据表的链接", 2)
    view_id = view.group(1) if view else None
    print(f"读飞书：base={base_token} table={table_id}" + (f" view={view_id}" if view_id else ""), file=sys.stderr)
    rows = pull_base_records(cfg, base_token, table_id, view_id)
    items = rows_to_items(rows, final)
    from intent import PRICE_TABLE
    intent_cfg = cfg.get("intent") or {}
    if table_id == (intent_cfg.get("history_table_id") or PRICE_TABLE):
        for item in items:
            record_id = item["raw"].get("record_id")
            if record_id:
                item["source_order_ref"] = (base_token, record_id)
    return items


DEPOSIT_COLUMNS = {
    "押金": "deposit", "本单押金": "deposit", "寄售押金": "deposit", "履约押金": "deposit", "保证金": "deposit",
    "押金金额": "amount", "保证金金额": "amount", "deposit_amount": "amount",
    "押金比例": "rate", "押金率": "rate", "保证金比例": "rate", "deposit_rate": "rate",
    "押金基数": "base", "押金计提基数": "base", "保证金基数": "base", "deposit_base": "base",
    "押金范围": "scope_note", "押金适用范围": "scope_note", "押金协议号": "scope_note",
    "deposit_scope": "scope_note", "deposit_scope_note": "scope_note",
    "deposit_terms": "terms",
}
WAIVED_DEPOSIT = re.compile(
    r"(?:(?:押金|保证金)(?:此前|之前|上次|上批)?已(?:经)?(?:缴纳|交过|交|付清|付|支付|收取|收)"
    r"[，,；;。\s]*(?:本次|本单|本批)?(?:补货)?(?:不再收|不另收|无需再付|无需另付)(?:押金|保证金)?"
    r"|(?:免(?:收|付)?|无|没有|不涉及|不收|无需(?:另行)?(?:收取|支付)?|不另收|不再收)(?:押金|保证金)(?:操作|流程)?|免押)"
)


def deposit_key(label):
    raw = str(label or "").strip()
    key = DEPOSIT_COLUMNS.get(column_key(raw))
    if key in ("amount", "deposit", "rate") and re.search(r"[（(]\s*[%％]\s*[）)]$", raw):
        return "percent_points"
    return key


def waived_deposit(text):
    return WAIVED_DEPOSIT.search(text) and not re.search(r"不免|非免|能否|是否|待核|待确认|不确定|视情况|如果|若|[?？]", text)


def deposit_error(where, message):
    die(f"{where}：{message}。请用押金金额（元），或分别填写押金比例和押金基数；混合单请注明所属品牌", 2)


def merge_deposit(terms, extra, where):
    for k, v in extra.items():
        if k in terms and terms[k] != v:
            deposit_error(where, f"同一来源出现冲突的押金约定 {k}（{terms[k]} / {v}）")
        terms[k] = v


def deposit_value(kind, raw, where):
    from decimal import Decimal

    if raw is None or raw == "":
        return {}
    if kind == "terms":
        return parse_deposit_object(raw, where)
    value = str(raw).strip().replace("％", "%")
    if not value:
        return {}
    if kind == "scope_note":
        return {kind: value}
    if kind == "base" and value in ("实发零售货值", "实发结算货值"):
        return {kind: value}
    if kind in ("deposit", "amount") and (waived_deposit(value) or value in ("本次不另收", "不另收")):
        if re.search(r"\d", value) or re.search("押金|保证金", WAIVED_DEPOSIT.sub("", value)):
            deposit_error(where, f"免押约定中还包含其他金额或条款“{value}”")
        return {"amount": 0}
    percent = value.endswith("%")
    if percent and kind == "base":
        deposit_error(where, f"押金基数不能是比例“{value}”")
    rate = percent or kind in ("rate", "percent_points")
    numeric = value[:-1].strip() if percent else value
    if not rate:
        numeric = re.sub(r"^(?:人民币|[¥￥])\s*|\s*元$", "", numeric)
    if not re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?|\.\d+", numeric):
        deposit_error(where, f"无法读取押金约定“{value}”")
    number = Decimal(numeric.replace(",", ""))
    if rate:
        number = number / 100 if percent or kind == "percent_points" else number
        if number > 1:
            deposit_error(where, f"押金比例“{value}”超出范围；百分数请带 %")
        return {"rate": f"{(number * 100).normalize():f}%"}
    return {"amount" if kind == "deposit" else kind: number}


def parse_deposit_object(raw, where):
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except ValueError:
            deposit_error(where, "deposit_terms 不是有效的 JSON 对象")
    if not isinstance(raw, dict) or not raw or set(raw) - {"amount", "rate", "base", "scope_note"}:
        deposit_error(where, "押金对象仅接受 amount、rate、base、scope_note")
    terms = {}
    for key, value in raw.items():
        merge_deposit(terms, deposit_value(key, value, where), where)
    return terms


def deposit_note(note, where):
    """仅解释整句明确的约定；不从含运费、分成等多个数字的备注中猜金额。"""
    text = str(note or "").strip().strip("。；;").strip()
    if waived_deposit(text):
        remaining = WAIVED_DEPOSIT.sub("", text)
        if re.search("押金|保证金", remaining):
            deposit_error(where, f"免押备注同时提及其他收费约定“{text}”")
        return {"amount": 0}
    if not re.search("押金|保证金|免押", text):
        return {}
    basis = r"(实发零售货值|实发结算货值)"
    percentage = r"(\d+(?:\.\d+)?\s*[%％])"
    clause = re.fullmatch(r"(?:寄售押金|押金|保证金)[：:\s]*(?:按|为)?" + basis + r"的?" + percentage, text)
    if not clause:
        clause = re.fullmatch(r"按" + basis + r"的?" + percentage + r"(?:收取|计收|计提)(?:寄售)?(?:押金|保证金)", text)
    if clause:
        return {"base": clause[1], **deposit_value("rate", clause[2], where)}
    match = re.fullmatch(r"(?:本单|本次)?(?:寄售押金|押金|保证金)\s*[：:=]?\s*(.+)", text)
    if match:
        return deposit_value("deposit", match[1], where)
    deposit_error(where, f"备注包含待确认的押金约定“{text}”")


def apply_deposit(items, brand, terms, where):
    matches = [item for item in items if item.get("brand") == brand and item.get("mode") != "采购"]
    if not matches or not terms:
        deposit_error(where, f"品牌“{brand}”的押金缺少约定内容或对应的寄售商品")
    for item in matches:
        item["brand_deposit"] = True
        merge_deposit(item.setdefault("deposit_terms", {}), terms, where)


FINAL_QTY_KEYS = ("最终数量", "确认数量", "最终补货量", "归档数量")
PLAN_QTY_KEYS = ("需求补货量", "计划数量")
FINAL_UNIT_KEYS = ("进货价", "采购单价", "单价", "单位采购成本", "unit")
FINAL_RETAIL_KEYS = ("建议零售价", "零售价", "retail")
FINAL_SHARE_KEYS = ("我方分成", "我方分成率", "门店分成率", "share")


def final_column(key):
    label = str(key or "").strip()
    if label == "品牌（检索）":
        return label
    if "分成" in label or "分账" in label:
        if re.search(r"我方|门店|obd", label, re.I):
            return "我方分成"
        # Preserve whose percentage this is instead of stripping its parenthetical label.
        return label
    return column_key(key)


def final_values(row):
    """保留等义列的冲突；同值允许不同表头拼写。"""
    result = {}
    for key, value in row.items():
        name = final_column(key)
        if name in result and value not in (None, "") and result[name] not in (None, "", value):
            raise ValueError(f"列名归一后 {key} 的值冲突，请核实")
        if value not in (None, "") or name not in result:
            result[name] = value
    return result


def rows_to_items(rows, final=False):
    items = []
    qty_keys = (*SHIPPED_KEYS, *QUANTITY_KEYS, *(FINAL_QTY_KEYS + PLAN_QTY_KEYS if final else ()))
    for row in rows:
        values = final_values(row) if final else {column_key(key): value for key, value in row.items()}
        name = next((values[k] for k in (*NAME_KEYS, "商品", "商品名称", "货品|系列", "name") if values.get(k)), None)
        if not name and any(values.get(k) not in (None, "") for k in qty_keys):
            die("数量行缺少商品名称，请核对输入", 2)
        if not name or column_key(name) in SUMMARY_LABELS:
            continue
        actual_key = next((k for k in SHIPPED_KEYS if k in values), None)
        qty_key = actual_key or next((k for k in QUANTITY_KEYS if k in values), None)
        qty_raw = values.get(qty_key)
        qty = parse_shipped_qty(qty_raw)
        note = first(values.get("备注") or values.get("note")) or ""
        status = first(values.get("发货状态"))
        if str(status or "").strip() in UNSHIPPED or str(note).strip() in UNSHIPPED:
            qty = None if actual_key and qty else 0
            actual_key = actual_key or "状态"
        from intent import brand_id, text_brand
        brand = text_brand(row)
        brand_link = brand_id(row)
        mode = first(values.get("合作模式") or values.get("合作方式") or values.get("mode"))
        if final:
            from intent import numeric_alias, text_alias, text_brand, variants
            unclear_share = [k for k, v in values.items() if ("分成" in k or "分账" in k) and
                             k not in FINAL_SHARE_KEYS and v not in (None, "")]
            if unclear_share and numeric_alias(values, FINAL_SHARE_KEYS, "分成") is None:
                raise ValueError(f"{name} 只有{'、'.join(unclear_share)}，请明确本批我方分成")
            # Only compare equivalent quantities. An explicitly confirmed count supersedes the old plan.
            for keys in (FINAL_QTY_KEYS, SHIPPED_KEYS, QUANTITY_KEYS, PLAN_QTY_KEYS):
                if any(values.get(k) not in (None, "") for k in keys):
                    qty = numeric_alias(values, keys, "数量")
                    break
            if qty is None:
                raise ValueError(f"{name} 缺少最终数量")
            if (status in UNSHIPPED or note in UNSHIPPED) and qty > 0:
                raise ValueError(f"{name} 正数量与未发货标注冲突，请核实")
            qty = int(qty)
            actual_key = "最终数量"
            mode = text_alias(values, ("合作模式", "合作方式", "mode"))
            if mode and mode not in MODES:
                raise ValueError(f"{name} 的合作模式“{mode}”待明确")
            brand = text_brand(values)
            name = text_alias(values, (*NAME_KEYS, "商品", "商品名称", "货品|系列", "name"))
            dims = variants(row)
            values_for_final = {
                "confirmed_unit": numeric_alias(values, FINAL_UNIT_KEYS, "金额"),
                "confirmed_retail": numeric_alias(values, FINAL_RETAIL_KEYS, "金额"),
                "confirmed_share": numeric_alias(values, FINAL_SHARE_KEYS, "分成"),
                "variants": dims,
            }
        terms = {}
        if mode != "采购":
            for label, val in row.items():
                key = deposit_key(label)
                if key:
                    merge_deposit(terms, deposit_value(key, val, str(name)), str(name))
                elif re.search(r"押金|保证金", str(label)) and val not in (None, ""):
                    deposit_error(str(name), f"未识别押金列“{label}”")
            from_note = deposit_note(note, str(name))
            merge_deposit(terms, from_note, str(name))
            # 已完整解析的比例条款会另写为整单金额，避免在商品备注再出现一次待计提的比例。
            note = "" if "rate" in from_note else WAIVED_DEPOSIT.sub("无需押金", str(note))
        items.append({
            "name": str(name).strip(),
            "qty": qty,
            "qty_confirmed": actual_key is not None,
            "qty_note": str(note).strip(),
            "brand_record_id": brand_link,
            "partner_input": partner_input(row),
            "history_order_ids": history_order_ids(row),
            "brand": brand,
            "mode": mode if mode in MODES else None,
            "shipment_id": values.get("发货单号") or values.get("shipment_id"),
            "raw": row,
            **(values_for_final if final else {}),
            **({"deposit_terms": terms} if terms else {}),
        })
    return items


def column_key(value):
    return re.sub(r"[（(][^）)]*[）)]$", "", str(value or "").strip()).strip().lower()


def parse_shipped_qty(value):
    if isinstance(value, bool) or value is None:
        return None
    text = str(value).strip()
    if text in UNSHIPPED:
        return 0
    match = re.fullmatch(r"(\d+(?:,\d{3})*(?:\.0+)?)\s*(?:件|个|只|支|本|套|盒|pcs)?", text, re.I)
    if not match:
        return None
    return int(match.group(1).replace(",", "").split(".")[0])


def find_header(rows, final=False):
    qty_keys = (*SHIPPED_KEYS, *QUANTITY_KEYS, *(FINAL_QTY_KEYS + PLAN_QTY_KEYS if final else ()))
    for i, values in enumerate(rows):
        keys = tuple(column_key(value) for value in values)
        if any(k in (*NAME_KEYS, "商品", "商品名称", "name") for k in keys) and any(
            k in qty_keys for k in keys
        ):
            return i, keys
    return None


def summary_deposit(row, where):
    terms = {}
    cells = [v for v in row if v is not None and str(v).strip()]
    i = 0
    while i < len(cells):
        label = cells[i]
        key = deposit_key(label)
        if key and i + 1 < len(cells) and not deposit_key(cells[i + 1]):
            merge_deposit(terms, deposit_value(key, cells[i + 1], where), where)
            if i == 0 and len(cells) == 3 and key in ("deposit", "amount", "rate") and isinstance(cells[2], str) and not deposit_key(cells[2]):
                merge_deposit(terms, {"scope_note": cells[2].strip()}, where)
                break
            i += 2
            continue
        if not key and isinstance(label, str) and re.search("押金|保证金|免押|不另收", label):
            merge_deposit(terms, deposit_note(label, where), where)
        i += 1
    return terms


def parse_item_table(rows, header, where, sheet_source=None, final=False):
    header_row, keys = header
    original = rows[header_row]
    # 保留押金列标题的 % 等单位，商品列沿用既有的表头归一化。
    columns = [raw if deposit_key(raw) else final_column(raw) if final else key for raw, key in zip(original, keys)]
    brand = next((str(r[1]).strip() for r in rows[:header_row] if len(r) > 1 and column_key(r[0]) == "品牌" and r[1]), None)
    if brand and re.search(r"[/／、]", brand):
        brand = None
    mode = next((r[3] for r in rows[:header_row] if len(r) > 3 and r[2] == "合作模式" and r[3] in MODES), None)
    header_partner = None
    for meta in rows[:header_row]:
        for label, value in zip(meta, meta[1:]):
            if label in ("合作方", "供货方", "供货商") and value:
                if header_partner and header_partner != value:
                    raise ValueError(f"{where} 表头合作方冲突")
                header_partner = value
    if final:
        from intent import check_headers
        check_headers(columns, where)
        for row in rows[:header_row]:
            if len(row) >= 3 and row[0] == "意向补货单":
                brand, mode = row[1], row[2]
            for label, value in zip(row, row[1:]):
                if label in ("合作模式", "合作方式") and value in MODES:
                    if mode and mode != value:
                        raise ValueError(f"{where} 表头合作模式冲突")
                    mode = value
    qty_keys = (*SHIPPED_KEYS, *QUANTITY_KEYS, *(FINAL_QTY_KEYS + PLAN_QTY_KEYS if final else ()))
    summaries = []
    items = []
    named_brands = set()
    for i, row in enumerate(rows):
        if i == header_row:
            continue
        location = f"{where} 第 {i + 1} 行"
        record = {k: v for k, v in zip(columns, row) if k} if i > header_row else {}
        # CSV 短行的已声明实发列也应视作空白；不能转取计划数量。
        if record:
            for k in columns[len(row):]:
                if k:
                    record[k] = None
        name = next((record[k] for k in (*NAME_KEYS, "商品", "商品名称", "name") if record.get(k)), None)
        # 押金合计行可在商品列中占一行，本身不是商品。
        deposit_memo = name and re.search("押金|保证金|免押", str(name)) and not any(
            record.get(key) not in (None, "") for key in (*SHIPPED_KEYS, *QUANTITY_KEYS)
        )
        if not name and any(record.get(k) not in (None, "") for k in qty_keys):
            die(f"{location} 有数量但缺少品名", 2)
        if not name or column_key(name) in SUMMARY_LABELS or deposit_key(name) or deposit_memo:
            summaries.append((row, location))
            continue
        if brand and not record.get("品牌"):
            record["品牌"] = brand
        if header_partner:
            if partner_input(record) not in (None, header_partner):
                raise ValueError(f"{location} 明细与表头的合作方冲突")
            record["合作方"] = header_partner
        if mode and not record.get("合作模式") and not record.get("合作方式"):
            record["合作模式"] = mode
        if final and header_row and rows[0][0] == "意向补货单":
            # Our intent form renders separate variant columns in the name for readability.
            from intent import VARIANT_KEYS
            suffix = re.fullmatch(r"(.+)（([^（）]+)）", str(name))
            if suffix:
                parts = [v.partition("=") for v in suffix[2].split("，")]
                if all(k in VARIANT_KEYS and eq and v for k, eq, v in parts):
                    record["商品名称"] = suffix[1]
                    for k, _, v in parts:
                        if k in record and record[k] not in (None, "", v):
                            raise ValueError(f"{location} 商品名中的{k}与独立列冲突")
                        record[k] = v
        parsed = rows_to_items([record], final)
        if parsed and parsed[0]["mode"] != "采购":
            named_brands.add(first(record.get("品牌") or record.get("brand")))
        for item in parsed:
            if sheet_source:
                item["source"] = f"{sheet_source} 第 {i + 1} 行"
            items.append(item)
    terms = {}
    if not items or any(it["mode"] != "采购" for it in items):
        for row, location in summaries:
            merge_deposit(terms, summary_deposit(row, location), where)
    if terms:
        if len(named_brands) != 1 or None in named_brands:
            deposit_error(where, "表头或合计区的押金无法唯一归到一个商品品牌")
        apply_deposit(items, next(iter(named_brands)), terms, where)
    return items


def load_items_from_xlsx(path, final=False):
    from decimal import Decimal

    wb = load_workbook(path, read_only=True, data_only=False)
    cached = None
    items = []
    found_header = False
    try:
        for ws in wb:
            cells = list(ws.iter_rows())
            rows = [[c.value for c in row] for row in cells]
            header = find_header(rows[:30], final)
            if header is None:
                if any(summary_deposit(row, ws.title) for row in rows):
                    deposit_error(ws.title, "条款工作表与商品行未建立对应，请将该约定放在相应品牌商品同页或 deposits 对象")
                if final and any(any(v not in (None, "") for v in row) for row in rows):
                    die(f"{ws.title} 有内容但无法识别归档明细表头，请明确哪些行属于本单", 2)
                continue
            found_header = True
            deposit_cols = {j for j, label in enumerate(rows[header[0]]) if deposit_key(label)}
            cached_rows = None
            for i, row in enumerate(cells):
                after_label = False
                for j, cell in enumerate(row):
                    value = cell.value
                    if value is None:
                        continue
                    deposit_cell = after_label or (i > header[0] and j in deposit_cols)
                    after_label = bool(deposit_key(value))
                    if cell.data_type == "f":
                        if cached_rows is None:
                            if cached is None:
                                cached = load_workbook(path, read_only=True, data_only=True)
                            cached_rows = list(cached[ws.title].values)
                        value = cached_rows[i][j]
                        if final and value is None:
                            raise ValueError(f"{ws.title} {cell.coordinate} 公式没有计算值，请重算后保存")
                        if deposit_cell and value is None:
                            deposit_error(f"{ws.title} {cell.coordinate}", "押金公式没有已计算的值，请在 Excel 中重算并保存")
                    if deposit_cell and isinstance(value, (float, int)) and "%" in (cell.number_format or ""):
                        value = f"{Decimal(str(value)) * 100:f}%"
                    rows[i][j] = value
            items.extend(parse_item_table(rows, header, ws.title, sheet_source=ws.title, final=final))
    finally:
        wb.close()
        if cached is not None:
            cached.close()
    if not found_header:
        die(f"{path} 里没找到「品名 + 数量」表头")
    return items


def load_items_from_csv(path, final=False):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    header = find_header(rows[:30], final)
    if header is None:
        die(f"{path} 里没找到「品名 + 数量」表头")
    return parse_item_table(rows, header, str(path), final=final)


def parse_text_lines(text):
    items = []
    for line in (text or "").splitlines():
        line = line.strip().lstrip("-*+ ").strip()
        if not line or line.startswith("#"):
            continue
        m = re.match(r"^(?P<name>.+?)[\s,，\t]+(?:[×xX*]\s*)?(?P<qty>\d+)\s*(?:件|个|只|pcs)?$", line, re.I)
        if not m:
            m = re.match(r"^(?P<name>.+?)\s*[×xX*]\s*(?P<qty>\d+)\s*$", line)
        if not m:
            die(f"无法识别商品行，请核对：{line}", 2)
        items.append({"name": m.group("name").strip(), "qty": int(m.group("qty")), "qty_note": "",
                      "brand": None, "mode": None})
    return items


# ---------------------------------------------------------------- 货品清单
def load_stock(cfg, args):
    if args.stock_ndjson:
        print(f"货品清单用本地文件：{args.stock_ndjson}", file=sys.stderr)
        return read_ndjson(args.stock_ndjson)
    conf = dict(cfg.get("stock") or {})
    if args.stock_base:
        conf["base_token"] = args.stock_base
    if args.stock_table:
        conf["table_id"] = args.stock_table
    if not conf.get("base_token") or not conf.get("table_id"):
        die("config.json 里缺 stock.base_token / stock.table_id，或用 --stock-base/--stock-table 指定")
    cfg["_download_base"] = conf["base_token"]
    cfg["_download_table"] = conf["table_id"]
    sd = state_dir(cfg, args.state_dir)
    cache = os.path.join(sd, "stock.ndjson")
    meta_path = os.path.join(sd, "stock.meta.json")
    ttl = float(cfg.get("stock_cache_ttl_hours") or 12)
    cache_matches = False
    fresh = False
    if os.path.exists(cache) and os.path.exists(meta_path):
        try:
            meta = json.load(open(meta_path, encoding="utf-8"))
            age = (datetime.datetime.now() - datetime.datetime.fromisoformat(meta["pulled_at"])).total_seconds()
            cache_matches = all(meta.get(k) == conf[k] for k in ("base_token", "table_id"))
            fresh = cache_matches and age < ttl * 3600
        except Exception:
            fresh = False
    if fresh and not args.refresh_stock:
        print(f"货品清单用缓存（{cache}，12h 内），要最新加 --refresh-stock", file=sys.stderr)
        return read_ndjson(cache)
    try:
        print("从飞书拉货品清单…", file=sys.stderr)
        rows = pull_base_records(cfg, conf["base_token"], conf["table_id"], out_path=cache)
        json.dump({"pulled_at": datetime.datetime.now().isoformat(timespec="seconds"),
                   "base_token": conf["base_token"], "table_id": conf["table_id"],
                   "count": len(rows)}, open(meta_path, "w", encoding="utf-8"), ensure_ascii=False)
        return rows
    except Exception as exc:  # 拉失败时尽量用旧缓存
        if cache_matches and os.path.exists(cache):
            warn(f"拉货品清单失败（{exc}），改用旧缓存 {cache}")
            return read_ndjson(cache)
        raise


def build_stock_index(rows):
    by_key = collections.defaultdict(list)
    for row in rows:
        brand = first(row.get("品牌"))
        series = row.get("货品|系列") or row.get("产品名") or row.get("品名")
        if not brand or not series:
            continue
        by_key[(str(brand).strip(), norm_name(strip_brand(series, brand)))].append(row)
    return by_key


def stock_value(row, key, kind):
    from intent import numeric
    value = row.get(key)
    parsed = numeric(value, kind) if value not in (None, "") else None
    return float(parsed) if parsed is not None else None


def pick_stock_row(rows, mode):
    """同款多批（寄售/采购可能混批）：优先挑该合作模式那批，再按进货时间取最新。"""
    candidates = [r for r in rows if not mode or first(r.get("合作方式")) == mode]
    if not candidates:
        die(f"{rows[0].get('货品|系列')} 没有对应合作模式的档案", 2)
    newest = max(str(row.get("进货时间") or "") for row in candidates)
    batch = [row for row in candidates if str(row.get("进货时间") or "") == newest]
    if len(batch) == 1:
        return batch[0]
    prices = set()
    for row in batch:
        row_mode = first(row.get("合作方式"))
        retail = stock_value(row, "零售价（元）", "金额")
        if row_mode == "采购":
            prices.add((row_mode, retail, stock_value(row, "单位采购成本（元）", "金额")))
        else:
            prices.add((row_mode, retail, stock_value(row, "采购折扣率", "分成"),
                        stock_value(row, "门店分成率", "分成")))
    if len(prices) > 1:
        die(f"{batch[0].get('货品|系列')} 同期有多个价格或合作条款，请核实", 2)
    return batch[0]


def match_item(item, stock_index, all_series):
    """返回 (brand, series, rows, score)；对不上返回 None。"""
    name = item["name"]
    brand = item.get("brand")

    if brand:
        series = strip_brand(name, brand)
        rows = stock_index.get((brand, norm_name(strip_brand(series, brand))))
        if rows:
            return brand, series, rows, 1.0
        # 品牌对齐后做模糊
        candidates = [(b, s) for (b, s) in stock_index if b == brand]
        best = (0.0, None)
        for b, s in candidates:
            ratio = difflib.SequenceMatcher(None, norm_name(series), s).ratio()
            if ratio > best[0]:
                best = (ratio, (b, s))
        if best[0] >= 0.80:
            return best[1][0], best[1][1], stock_index[best[1]], best[0]
        return None

    # 没给品牌：先用「品牌 · 品名」整名匹配，再按品名 + 模糊
    for (b, s), rows in stock_index.items():
        if norm_name(f"{b} · {s}") == norm_name(name):
            return b, s, rows, 1.0
    if "·" in name:
        b_cand, s_cand = [x.strip() for x in name.split("·", 1)]
        rows = stock_index.get((b_cand, norm_name(s_cand)))
        if rows:
            return b_cand, s_cand, rows, 1.0
    series = name
    direct = all_series.get(norm_name(series))
    if direct:
        if len(direct) == 1:
            b, s = direct[0]
            return b, s, stock_index[(b, s)], 1.0
        return None  # 同款名出现在多个品牌，必须先核实品牌
    best = []
    target = norm_name(series)
    for (b, s) in stock_index:
        ratio = max(difflib.SequenceMatcher(None, target, s).ratio(),
                    difflib.SequenceMatcher(None, target, norm_name(f"{b} · {s}")).ratio())
        best.append((ratio, b, s))
    best.sort(reverse=True)
    if best and best[0][0] >= 0.84:
        score, b, s = best[0]
        if any(other_brand != b and score - other_score < 0.03 for other_score, other_brand, _ in best[1:]):
            return None
        return b, s, stock_index[(b, s)], score
    return None


# ---------------------------------------------------------------- 商品图
def _image_files_in(directory, patterns):
    if not directory or not os.path.isdir(directory):
        return []
    hits = []
    for pattern in patterns:
        for path in sorted(glob.glob(os.path.join(directory, pattern))):
            if os.path.isfile(path):
                hits.append(path)
    return hits


def _attachment_names(rows):
    names = []
    for row in rows:
        for att in row.get("实物图") or []:
            name = att.get("name") if isinstance(att, dict) else None
            if name:
                names.append(name)
    return names


def image_candidates(cfg, rows, brand, series, extra_dirs):
    """按「覆盖配置 → 手工目录 → 本地缓存目录」找图，命中任意一批的图即可。"""
    record_ids = [r.get("record_id") for r in rows if r.get("record_id")]
    patterns = []
    for rid in record_ids:
        patterns += [f"{rid}-1.*", f"{rid}.*"]
    patterns += _attachment_names(rows)
    if series:
        patterns += [f"{series}.*", f"{series}-*.*"]
    if brand and series:
        patterns += [f"{brand}_{series}.*", f"{brand}·{series}.*", f"{brand} {series}.*"]

    out = []
    overrides = cfg.get("image_overrides") or {}
    for key in [f"{brand} · {series}"] + record_ids + [series]:
        if key and key in overrides:
            path = cfg_path(overrides[key])
            if os.path.exists(path):
                out.append(path)

    dirs = list(extra_dirs or [])
    for d in cfg.get("image_cache_dirs") or []:
        dirs.append(cfg_path(d))
    for d in cfg.get("extra_image_dirs") or []:
        dirs.append(cfg_path(d))
    for d in dirs:
        out.extend(_image_files_in(d, patterns))
    seen, uniq = set(), []
    for path in out:
        if path not in seen:
            seen.add(path)
            uniq.append(path)
    return uniq


def _download_feishu_images(cfg, rows, dst_dir):
    """用 lark-cli 把飞书实物图下载到本地；没授权 docs:document.media:download 时提醒一次。"""
    if _DOWNLOAD_STATE.get("disabled"):
        return []
    saved = []
    for row in rows:
        rid = row.get("record_id")
        for att in row.get("实物图") or []:
            if not isinstance(att, dict):
                continue
            token = att.get("file_token")
            name = att.get("name") or (token or "image") + ".png"
            target = os.path.join(dst_dir, name)
            if os.path.exists(target):
                saved.append(target)
                continue
            fd, tmp = tempfile.mkstemp(suffix=os.path.splitext(name)[1] or ".bin", dir=_lark_tmpdir())
            os.close(fd)
            try:
                run_lark(cfg, ["base", "+record-download-attachment", "--base-token", cfg["_download_base"],
                               "--table-id", cfg["_download_table"], "--record-id", rid,
                               "--file-token", token, "--output", tmp, "--overwrite", "--as", "user"])
                if os.path.exists(tmp) and os.path.getsize(tmp) > 0:
                    os.makedirs(dst_dir, exist_ok=True)
                    shutil.move(tmp, target)
                    saved.append(target)
            except RuntimeError as exc:
                text = str(exc)
                if "missing_scope" in text or "missing required scope" in text:
                    _DOWNLOAD_STATE["disabled"] = True
                    warn("没有 docs:document.media:download 授权，实物图不自动下载（用本地缓存图；"
                         "要开启：lark-cli auth login --profile=<profile> --scope \"docs:document.media:download\"）")
                else:
                    warn(f"飞书实物图下载失败（{name}）：{exc}")
            finally:
                if os.path.exists(tmp):
                    try:
                        os.unlink(tmp)
                    except OSError:
                        pass
    return saved


_DOWNLOAD_STATE = {}


def prepare_image(src, dst):
    """统一成正方形白底 JPEG。HEIC/MPO 用 macOS sips 先转。"""
    path = src
    ext = os.path.splitext(src)[1].lower()
    tmp = None
    if ext in (".heic", ".heif", ".mpo"):
        fd, tmp = tempfile.mkstemp(suffix=".jpg")
        os.close(fd)
        subprocess.run(["sips", "-s", "format", "jpeg", "-s", "formatOptions", "90", src, "--out", tmp],
                       capture_output=True)
        path = tmp
    try:
        try:
            im = Image.open(path)
        except Exception:
            # 有些飞书附件名字是 .png 实际是 HEIC/其他格式；用 macOS sips 再转一次
            fd, tmp2 = tempfile.mkstemp(suffix=".jpg")
            os.close(fd)
            subprocess.run(["sips", "-s", "format", "jpeg", "-s", "formatOptions", "90", src, "--out", tmp2],
                           capture_output=True)
            if not os.path.exists(tmp2) or os.path.getsize(tmp2) == 0:
                raise
            im = Image.open(tmp2)
        try:
            im = ImageOps.exif_transpose(im)
        except Exception:
            pass
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[-1])
            im = bg
        else:
            im = im.convert("RGB")
        side = max(im.size)
        im = ImageOps.pad(im, (side, side), color=(255, 255, 255), centering=(0.5, 0.5))
        im = im.resize((IMG_SRC_PX, IMG_SRC_PX), Image.LANCZOS)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        im.save(dst, "JPEG", quality=88, optimize=True)
        return dst
    finally:
        if tmp:
            try:
                os.unlink(tmp)
            except OSError:
                pass


def resolve_image(cfg, rows, brand, series, extra_dirs):
    sd = state_dir(cfg)
    record_id = rows[0].get("record_id") if rows else None
    cached = os.path.join(sd, "images", f"{record_id or norm_name(series)}.jpg")
    candidates = image_candidates(cfg, rows, brand, series, extra_dirs)
    if candidates and os.path.exists(cached) and os.path.getmtime(cached) >= os.path.getmtime(candidates[0]):
        return cached
    for raw in candidates:
        try:
            return prepare_image(raw, cached)
        except Exception:
            continue
    if cfg.get("download_images", True) and cfg.get("_download_base"):
        saved = _download_feishu_images(cfg, rows, os.path.join(sd, "feishu"))
        for raw in saved:
            try:
                return prepare_image(raw, cached)
            except Exception:
                continue
    if os.path.exists(cached):
        return cached
    return None


# ---------------------------------------------------------------- 生成 xlsx
def _col_px(ws, col_idx):
    dimension = next((d for d in ws.column_dimensions.values() if d.min <= col_idx <= d.max), None)
    width = (dimension.width if dimension else ws.sheet_format.defaultColWidth) or 8.43
    return int(round(width * 7)) + 5


def build_workbook(template, out_path, brand, partner, date_str, mode, items, image_paths, deposit=None):
    if not brand or not partner or re.search(r"[/／、]", brand) or any(
        item.get("brand") != brand or item.get("partner") != partner or item.get("mode") != mode or (item.get("qty") or 0) <= 0
        for item in items
    ):
        die("一张进货单只允许一个品牌、一个合作方和一种合作模式，且每行数量必须大于 0")
    wb = load_workbook(template)
    if len(wb.worksheets) != 1:
        die(f"模板必须只有一个工作表：{template}")
    ws = wb.active
    if any(cell.value is not None for row in ws.iter_rows(min_col=7) for cell in row):
        die(f"模板明细只允许 A:F，请移除右侧的附加数据：{template}")
    if deposit is not None:
        amount = deposit["amount"]
        if mode != "寄售" or not isinstance(amount, Decimal) or not amount.is_finite() or amount < 0:
            die("押金只接受寄售单人民币金额")
        if amount == 0:
            deposit = None

    n = len(items)
    delta = n + int(deposit is not None) - TEMPLATE_ROWS
    if n != TEMPLATE_ROWS or deposit is not None:
        # 商品和可选押金行一起移动表尾；商品边框仍只按实际商品行计算。
        data_styles = {r: [copy(ws.cell(r, c)._style) for c in range(1, 7)] for r in (5, 6, 9)}
        row_dimensions = {r: copy(dim) for r, dim in ws.row_dimensions.items() if r >= 5}
        footers = []
        for ref in list(ws.merged_cells.ranges):
            left, top, right, bottom = range_boundaries(str(ref))
            if top >= 10:
                styles = {(r, c): copy(ws.cell(r, c)._style)
                          for r in range(top, bottom + 1) for c in range(left, right + 1)}
                footers.append((left, top, right, bottom, styles))
                ws.unmerge_cells(str(ref))
        if delta > 0:
            ws.insert_rows(10, delta)
        elif delta < 0:
            ws.delete_rows(10 + delta, -delta)
        for row in row_dimensions:
            del ws.row_dimensions[row]
        for r in range(5, 5 + n):
            role = 5 if r == 5 else 9 if r == 4 + n else 6
            for c, style in enumerate(data_styles[role], start=1):
                ws.cell(r, c)._style = copy(style)
            if role in row_dimensions:
                dim = copy(row_dimensions[role]); dim.index = r
                ws.row_dimensions[r] = dim
        for row, dim in row_dimensions.items():
            if row >= 10:
                dim.index = row + delta
                ws.row_dimensions[row + delta] = dim
        for left, top, right, bottom, styles in footers:
            ws.merge_cells(start_row=top + delta, start_column=left, end_row=bottom + delta, end_column=right)
            for (r, c), style in styles.items():
                ws.cell(r + delta, c)._style = style

    if deposit is not None:
        fee_row = 10 + delta
        deposit_row = fee_row - 1
        for column in range(1, 7):
            cell = ws.cell(deposit_row, column)
            cell.value = None
            cell._style = copy(ws.cell(fee_row, column)._style)
        ws.cell(deposit_row, 1).value = "押金（元）"
        amount_cell = ws.cell(deposit_row, 2)
        amount_cell.value = deposit["amount"]
        amount_cell.number_format = '#,##0.00" 元"'
        if fee_row in ws.row_dimensions:
            dim = copy(ws.row_dimensions[fee_row])
            dim.index = deposit_row
            ws.row_dimensions[deposit_row] = dim

        scope_note = deposit.get("scope_note") or ""
        if scope_note:
            ws.merge_cells(start_row=deposit_row, start_column=3, end_row=deposit_row, end_column=6)
            note_cell = ws.cell(deposit_row, 3)
            note_cell._style = copy(ws.cell(fee_row, 2)._style)
            note_cell.number_format = "General"
            note_cell.value = scope_note
            note_cell.data_type = "s"
            alignment = copy(note_cell.alignment)
            alignment.horizontal, alignment.wrap_text = "left", True
            note_cell.alignment = alignment
            # 合并单元格无法自动调整行高，给较长的协议编号保留换行空间。
            font_size = note_cell.font.sz or 10
            width = sum(_col_px(ws, col) for col in range(3, 7)) - 10
            chars_per_line = max(1, int(width / (font_size * 1.33)))
            lines = sum(max(1, (len(line) + chars_per_line - 1) // chars_per_line)
                        for line in scope_note.splitlines())
            height = ws.row_dimensions[deposit_row].height or ws.sheet_format.defaultRowHeight or 16
            ws.row_dimensions[deposit_row].height = max(height, lines * font_size * 1.5)
        else:
            ws.merge_cells(start_row=deposit_row, start_column=2, end_row=deposit_row, end_column=6)

    qty = sum(it["qty"] for it in items)
    summary = (0, qty) if mode == "寄售" else (
        0, sum(Decimal(str(it["unit"])) * it["qty"] for it in items), qty)
    for row, value in enumerate(summary, start=10 + delta):
        ws.cell(row, 2).value = value

    # 单据信息
    if ws["A2"].value != "品牌" or ws["C2"].value != "合作方":
        raise ValueError(f"模板缺少新版品牌／合作方表头：{template}")
    ws["B2"] = brand
    ws["D2"] = partner
    ws["B2"].data_type = ws["D2"].data_type = "s"
    ws["B3"] = date_str
    ws["D3"] = mode

    # 明细
    for i, item in enumerate(items):
        r = 5 + i
        ws.cell(r, 1).value = item["name"]
        ws.cell(r, 1).data_type = "s"
        ws.cell(r, 3).value = item["retail"]
        ws.cell(r, 4).value = item["share"] if mode == "寄售" else item["unit"]
        ws.cell(r, 5).value = item["qty"]
        ws.cell(r, 6).value = item.get("note") or None
        if item.get("note"):
            ws.cell(r, 6).data_type = "s"

    # 商品图（B 列，单元格内居中）
    col_b_px = _col_px(ws, 2)
    for i, img_path in enumerate(image_paths):
        if not img_path:
            continue
        r = 5 + i
        dimension = ws.row_dimensions.get(r)
        height = dimension.height if dimension and dimension.height else ws.sheet_format.defaultRowHeight
        row_px = int((height or 16) * 96 / 72)
        size = max(1, min(IMG_PX, col_b_px - 4, row_px - 4))
        off_x, off_y = (col_b_px - size) // 2, (row_px - size) // 2
        img = XLImage(img_path)
        img.anchor = OneCellAnchor(
            _from=AnchorMarker(col=1, colOff=pixels_to_EMU(off_x), row=r - 1, rowOff=pixels_to_EMU(off_y)),
            ext=XDRPositiveSize2D(pixels_to_EMU(size), pixels_to_EMU(size)),
        )
        ws.add_image(img)

    from intent import COUNT, MONEY, RATE
    for r in range(5, 5 + n):
        ws.cell(r, 3).number_format = MONEY
        ws.cell(r, 4).number_format = RATE if mode == "寄售" else MONEY
        ws.cell(r, 5).number_format = COUNT
    for idx in range(len(summary)):
        ws.cell(10 + delta + idx, 2).number_format = COUNT if idx == len(summary) - 1 else MONEY
    wb.save(out_path)
    wb.close()
    verify_workbook(out_path, brand, partner, mode, items, deposit)
    return out_path


def verify_workbook(path, brand, partner, mode, items, deposit):
    from intent import COUNT, MONEY, RATE, numeric
    book = load_workbook(path, read_only=True)
    try:
        ws = book.active
        cells = list(ws.iter_rows())
        records = [[c.value for c in row] for row in cells]
        if records[1][:4] != ["品牌", brand, "合作方", partner] or records[2][3] != mode:
            raise ValueError(f"{path} 品牌、合作方或合作模式不符")
        def check(cell, raw, kind, fmt):
            expected = numeric(raw, kind)
            if expected is None or cell.data_type != "n" or cell.number_format != fmt or Decimal(str(cell.value)) != expected:
                raise ValueError(f"{brand} {cell.coordinate} {kind}或显示格式与原始明细不符")
        for i, item in enumerate(items, 5):
            if records[i-1][0] != item["name"]:
                raise ValueError(f"{brand} 商品行 {i} 不一致")
            check(cells[i - 1][2], item["retail"], "金额", MONEY)
            if mode == "寄售":
                check(cells[i - 1][3], item["share"], "分成", RATE)
            else:
                check(cells[i - 1][3], item["unit"], "金额", MONEY)
            check(cells[i - 1][4], item["qty"], "数量", COUNT)
        r = 5 + len(items)
        if deposit:
            check(cells[r - 1][1], deposit["amount"], "金额", MONEY)
            r += 1
        check(cells[r - 1][1], 0, "金额", MONEY)
        r += 1
        if mode == "采购":
            total = sum(Decimal(str(it["unit"])) * it["qty"] for it in items)
            check(cells[r - 1][1], total, "金额", MONEY)
            r += 1
        check(cells[r - 1][1], sum(it["qty"] for it in items), "数量", COUNT)
        if any(any(v is not None for v in row) for row in records[r:]):
            raise ValueError(f"{brand} 合计区之后出现额外数据")
    finally:
        book.close()


# ---------------------------------------------------------------- 主流程
def resolve_item_partner(resolver, row, brand, mode, context_partner):
    from intent import variants
    explicit = row.get("partner_input")
    original = row.get("input_row", row.get("raw", {}))
    if context_partner and isinstance(explicit, str) and explicit != context_partner:
        raise ValueError(f"{row['name']} 的行内合作方与 --partner 不符")
    name = resolver.resolve(brand, mode, row.get("input_name", row["name"]),
                            explicit=explicit or context_partner, brand_record_id=row.get("brand_record_id"),
                            order_ids=row.get("history_order_ids", ()), dimensions=variants(original))
    if context_partner and name != context_partner:
        raise ValueError(f"{row['name']} 的档案合作方与 --partner 不符")
    return name


def partner_stock_rows(rows, resolver, item, brand, mode, context_partner):
    """When the stock data distinguishes suppliers, only use this supplier's values."""
    candidates = [r for r in rows if not mode or first(r.get("合作方式")) == mode]
    tagged = [r for r in candidates if partner_input(r)]
    if not tagged:
        return rows
    if not mode and not (item.get("partner_input") or context_partner):
        latest = max(str(r.get("进货时间") or "") for r in candidates)
        modes = {first(r.get("合作方式")) for r in candidates if str(r.get("进货时间") or "") == latest}
        if len(modes) != 1 or not modes <= set(MODES):
            raise ValueError(f"{brand} · {item['name']} 请明确本批采购／寄售模式")
        mode = modes.pop()
    name = resolve_item_partner(resolver, item, brand, mode, context_partner)
    return [r for r in tagged if (not mode or first(r.get("合作方式")) == mode) and resolver.matches_partner(r, name)]


def enrich(items, stock_index, all_series, cfg, resolver, context_partner):
    """匹配 + 查价格/分成/图；返回 (rows, problems)。"""
    problems = {"unmatched": [], "low_confidence": [], "no_image": [], "no_price": []}
    out = []
    for item in items:
        found = match_item(item, stock_index, all_series)
        if not found:
            problems["unmatched"].append(item)
            continue
        brand, series, rows, score = found
        series_display = next((r.get("货品|系列") for r in rows if r.get("货品|系列")), series)
        if score < 1.0:
            die(f"{item['name']} 只有近似匹配（{brand} · {series_display}），请核实规格", 2)
        rows = partner_stock_rows(rows, resolver, item, brand, item.get("mode"), context_partner)
        if not rows:
            raise ValueError(f"{brand} · {item['name']} 没有本批合作方对应的货品档案，请核实")
        row = pick_stock_row(rows, item.get("mode"))
        stock_mode = first(row.get("合作方式"))
        inferred_mode = not item.get("mode")
        mode = item.get("mode") or stock_mode
        if mode not in MODES:
            mode = stock_mode if stock_mode in MODES else "寄售"
            warn(f"{item['name']} 没有合作模式，按 {mode} 处理")
        retail = stock_value(row, "零售价（元）", "金额")
        if mode == "寄售":
            rate = stock_value(row, "采购折扣率", "分成")
            share = stock_value(row, "门店分成率", "分成")
            if share is None and rate is not None:
                share = round(1 - rate, 4)
            unit = round(retail * (rate if rate is not None else 0.7), 2) if retail else None
        else:
            rate = share = None
            unit = stock_value(row, "单位采购成本（元）", "金额")
            if unit is None:
                die(f"{item['name']} 缺少有效单位采购成本，请核实", 2)
        display_name = item["name"] if item["name"].startswith(brand) else f"{brand} · {strip_brand(series_display, brand)}"
        if retail is None or (mode == "寄售" and share is None):
            die(f"{display_name} 的零售价或寄售分成待核实", 2)
        ordered_rows = [row] + [r for r in rows if r is not row]
        img = resolve_image(cfg, ordered_rows, brand, series_display, item.get("imgs_dir"))
        if not img:
            problems["no_image"].append(display_name)
        if inferred_mode:
            problems.setdefault("inferred_mode", []).append(f"{display_name} → {mode}")
        out.append({
            "name": display_name,
            "brand": brand,
            "series": series,
            "brand_record_id": item.get("brand_record_id"),
            "partner_input": item.get("partner_input"),
            "input_name": item["name"],
            "input_row": item.get("raw", {}),
            "history_order_ids": item.get("history_order_ids", ()),
            "brand_deposit": item.get("brand_deposit", False),
            "mode": mode,
            "qty": item["qty"],
            "retail": retail,
            "share": share,
            "rate": rate,
            "unit": unit,
            "amount": round((unit or 0) * item["qty"], 2),
            "image": img,
            "note": item.get("qty_note") or "",
            **({"deposit_terms": item["deposit_terms"]} if item.get("deposit_terms") is not None else {}),
            "shipment_id": item.get("shipment_id"),
            "record_id": row.get("record_id"),
            "raw": row,
        })
    return out, problems


def archive_lines(cfg, args, items, resolver):
    from intent import product_names, same_item, variants
    from decimal import ROUND_HALF_UP

    prepared, issues = [], []
    ignored = 0
    for item in items:
        if item["qty"] is None:
            issues.append(f"{item['name']} 缺少有效的最终数量")
            continue
        if item["qty"] == 0:
            ignored += 1
            continue
        mode = item.get("mode") or args.mode
        if mode not in MODES:
            issues.append(f"{item['name']} 缺少本批采购／寄售模式")
            continue
        if not item.get("brand"):
            issues.append(f"{item['name']} 缺少本批品牌")
            continue
        item["mode"] = mode
        prepared.append(item)
    if issues:
        raise ValueError("归档待核实：" + "；".join(issues))
    if not prepared:
        raise ValueError("没有大于零的最终数量")

    def incomplete(it):
        term = "confirmed_share" if it["mode"] == "寄售" else "confirmed_unit"
        return it.get("confirmed_retail") is None or it.get(term) is None

    stock = load_stock(cfg, args) if args.stock_ndjson or any(incomplete(it) for it in prepared) else []
    rows = []
    problems = {"no_image": [], "stock_fields": []}
    for item in prepared:
        brand, mode, name = item["brand"], item["mode"], item["name"]
        dims = item.get("variants", {})
        names = product_names(name, [brand])
        matches = []
        for row in stock:
            if first(row.get("品牌")) != brand or first(row.get("合作方式")) != mode:
                continue
            sku = row.get("货品|系列") or row.get("产品名") or row.get("品名")
            if sku and same_item(names, dims, product_names(sku, [brand]), variants(row)):
                matches.append(row)
        matches = partner_stock_rows(matches, resolver, item, brand, mode, args.partner)
        newest = max((str(r.get("进货时间") or "") for r in matches), default="")
        batch = [r for r in matches if str(r.get("进货时间") or "") == newest]
        def confirmed_or_stock(label, key, kind):
            value = item.get(label)
            if value is not None:
                return value
            values = {Decimal(str(v)) for r in batch if (v := stock_value(r, key, kind)) is not None}
            if len(values) != 1:
                reason = "未查到" if not values else "发现相互冲突的"
                raise ValueError(f"{brand} · {name} {mode}：{reason} {key}，请提供本批确认值")
            problems["stock_fields"].append(f"{brand} · {name} / {key} / {newest or '无日期'}")
            return values.pop()
        retail = confirmed_or_stock("confirmed_retail", "零售价（元）", "金额")
        if mode == "寄售":
            share = confirmed_or_stock("confirmed_share", "门店分成率", "分成")
            rate = 1 - share
            unit = item.get("confirmed_unit")
            if unit is None:
                unit = (retail * rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            share = rate = None
            unit = confirmed_or_stock("confirmed_unit", "单位采购成本（元）", "金额")
        details = "，".join(f"{k}={v}" for k, v in dims.items())
        series = f"{name}（{details}）" if details else name
        display = series if series.startswith(brand + " · ") else f"{brand} · {series}"
        image = resolve_image(cfg, matches, brand, series, args.imgs_dir)
        if not image:
            problems["no_image"].append(display)
        rows.append({**item, "input_name": name, "name": display, "series": series, "retail": retail, "unit": unit,
                     "share": share, "rate": rate, "image": image, "note": item.get("qty_note") or "",
                     "amount": unit * item["qty"]})
    print(f"本批归档 {len(rows)} 行，零数量排除 {ignored} 行", file=sys.stderr)
    return rows, problems


def sanitize(name):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "")).strip("_")


def plan_groups(rows):
    groups = collections.OrderedDict()
    for item in rows:
        key = (item["brand"], item["partner"], item["mode"])
        groups.setdefault(key, []).append(item)
    return groups


def deduplicate(rows):
    seen = collections.defaultdict(dict)
    kept, duplicates = [], []
    for row in rows:
        key = (row["brand"], row["partner"], row["mode"], norm_name(row["series"]))
        shipment = str(row.get("shipment_id") or "").strip()
        existing = seen[key]
        if shipment in existing:
            prev = existing[shipment]
            if prev["qty"] != row["qty"]:
                die(f"{row['name']} 的同一发货记录数量冲突，请核对实发与发货单号", 2)
            if row["note"] and row["note"] != prev["note"]:
                prev["note"] = "；".join(filter(None, [prev["note"], row["note"]]))
            duplicates.append(row["name"])
            continue
        if existing and (not shipment or "" in existing):
            die(f"{row['name']} 的重复行缺少发货单号，请核对是否为同一批", 2)
        existing[shipment] = row
        kept.append(row)
    return kept, duplicates


def print_report(report):
    files = report["files"]
    total_qty = sum(f["qty"] for f in files)
    total_amt = round(sum(f["amount"] for f in files), 2)
    print(f"\n生成 {len(files)} 张单：{report['date']}，共 {total_qty} 件，货值 {total_amt} 元\n")
    print("| 品牌 | 合作方 | 合作模式 | 品数 | 数量（件） | 货值（元） | 文件 |")
    print("|---|---|---|---|---|---|---|")
    for f in files:
        print(f"| {f['brand']} | {f['partner']} | {f['mode']} | {len(f['items'])} | {f['qty']} | {f['amount']:.2f} | {os.path.basename(f['file'])} |")
    for f in files:
        print(f"\n### {os.path.basename(f['file'])}（{f['brand']} · {f['partner']} · {f['mode']}，{f['qty']} 件）\n")
        if f.get("deposit"):
            print(f"本单押金：{f['deposit']['amount']:.2f} 元\n")
        head = "| 产品名 | 建议零售价（元） | 分成 | 单价（元） | 数量（件） |"
        sep = "|---|---|---|---|---|"
        if f["mode"] != "寄售":
            head = "| 产品名 | 建议零售价（元） | 单价（元） | 数量（件） |"
            sep = "|---|---|---|---|"
        print(head)
        print(sep)
        for it in f["items"]:
            share = f"{it['share'] * 100:.2f}%" if it.get("share") is not None else "—"
            retail = f"{it['retail']:.2f}" if it["retail"] is not None else "—"
            unit = f"{it['unit']:.2f}" if it["unit"] is not None else "—"
            if f["mode"] == "寄售":
                print(f"| {it['name']} | {retail} | {share} | {unit} | {it['qty']} |")
            else:
                print(f"| {it['name']} | {retail} | {unit} | {it['qty']} |")
        if f.get("preview"):
            print(f"\n预览：{f['preview']}")
    problems = report.get("problems") or {}
    if problems.get("unmatched"):
        print("\n**没对上的品（需要补货品清单或手工指定品牌）**")
        for it in problems["unmatched"]:
            print(f"- {it['name']} × {it['qty']}")
    if problems.get("low_confidence"):
        print("\n**低置信度匹配（请核对）**")
        for name, matched, score in problems["low_confidence"]:
            print(f"- {name} → {matched}（{score}）")
    if problems.get("inferred_mode"):
        print("\n**合作模式是查货品清单推断的（输入里没写；要准就在输入里带「合作模式」列）**")
        for row in problems["inferred_mode"]:
            print(f"- {row}")
    if problems.get("stock_fields"):
        print("\n**从货品清单补入的字段**")
        for row in problems["stock_fields"]:
            print(f"- {row}")
    if problems.get("no_image"):
        print("\n**没有商品图（模板里 B 列会空着）**")
        for name in problems["no_image"]:
            print(f"- {name}")
    if problems.get("no_price"):
        print("\n**货品清单里没有零售价**")
        for name in problems["no_price"]:
            print(f"- {name}")
    for key, title in (("unconfirmed_qty", "待核实实发数量，未列入进货单"),
                       ("duplicate", "重复行已合并")):
        if problems.get(key):
            print(f"\n**{title}**")
            for name in problems[key]:
                print(f"- {name}")
    if report.get("warnings"):
        print("\n**其他提醒**")
        for w in report["warnings"]:
            print(f"- {w}")


def default_input_url(cfg):
    conf = cfg.get("restock") or {}
    if conf.get("url"):
        return conf["url"]
    if not conf.get("base_token"):
        return None
    url = f"https://obd4onboarding.feishu.cn/base/{conf['base_token']}"
    if conf.get("table_id"):
        url += f"?table={conf['table_id']}"
        if conf.get("view_id"):
            url += f"&view={conf['view_id']}"
    return url


def shipment_lines(cfg, args, items, resolver):
    # 同批已有实发反馈时，不能用其他无实发证明的行补齐 0 或空值。
    allow_confirmed_generic = args.confirmed_quantity and not any(it.get("qty_confirmed") for it in items)
    for item in items:
        item["imgs_dir"] = args.imgs_dir

    if args.brand:
        brands = {b.strip() for b in args.brand.split(",") if b.strip()}
        items = [it for it in items if it.get("brand") in brands]
        if not items:
            die(f"输入里没有这些品牌：{', '.join(sorted(brands))}")
    if args.mode:
        keep = []
        for it in items:
            if it.get("mode") == args.mode:
                keep.append(it)
            elif it.get("mode") is None:
                keep.append(it)  # 模式未知的先留着，匹配后按货品清单判断
        items = keep
    known_quantities = collections.defaultdict(set)
    def input_key(it):
        return (norm_name(it.get("brand")), norm_name(it["name"]), it.get("mode"),
                json.dumps(it.get("partner_input"), sort_keys=True), str(it.get("shipment_id") or ""))

    for it in items:
        if (it.get("qty_confirmed") or allow_confirmed_generic) and it["qty"] is not None:
            known_quantities[input_key(it)].add(it["qty"])
    min_qty = max(1, args.min_qty)
    pending, ready, zero_count = [], [], 0
    for it in items:
        quantities = known_quantities[input_key(it)]
        if len(quantities) > 1 or it["qty"] is None or not (it.get("qty_confirmed") or allow_confirmed_generic):
            pending.append(it["name"] + (f"（{it['source']}）" if it.get("source") else ""))
        elif it["qty"] >= min_qty:
            ready.append(it)
        elif it["qty"] == 0:
            zero_count += 1
    items = ready
    if not items:
        for name in pending:
            warn(f"待核实实发数量：{name}")
        die("没有已确认实发且大于 0 的商品行；普通数量列仅在人已核实实发时可用 --confirmed-quantity", 2)

    stock_rows = load_stock(cfg, args)
    stock_index = build_stock_index(stock_rows)
    all_series = collections.defaultdict(list)
    for brand, series in stock_index:
        all_series[series].append((brand, series))
    print(f"货品清单 {len(stock_rows)} 行 / {len(stock_index)} 款；本次实发 {len(items)} 行"
          + (f"（另有 {zero_count} 行实发为 0 未列入）" if zero_count else ""), file=sys.stderr)

    rows, problems = enrich(items, stock_index, all_series, cfg, resolver, args.partner)
    if problems["unmatched"] and not args.skip_unmatched:
        die("以下商品未匹配，暂缓生成：" + "、".join(it["name"] for it in problems["unmatched"]), 2)
    if not rows:
        die("没有匹配的商品", 2)
    if args.mode:
        rows = [r for r in rows if r["mode"] == args.mode]
    if not rows:
        die("过滤后没有可出单商品", 2)
    problems["unconfirmed_qty"] = list(dict.fromkeys(pending))
    return rows, problems


def cmd_build(cfg, args):
    date_str = args.date or today_str()
    outdir = os.path.abspath(os.path.expanduser(args.outdir or cfg.get("default_outdir") or "."))
    if args.final and not args.input:
        raise ValueError("归档请提供本批最终表或已确认的明细")
    source = args.input or default_input_url(cfg)
    if not source:
        die("没给 --input，config.restock 里也没配 base_token")
    items = load_items(cfg, source, final=args.final)
    partner_base = plan_location(cfg, args.base)[0] if args.base else None
    resolver = PartnerResolver(cfg, pull_base_records, partner_base)
    for item in items:
        ref = item.pop("source_order_ref", None)
        if ref and ref[0] == resolver.base:
            item["history_order_ids"] = history_order_ids(item["raw"], ref[1])
        if not item.get("brand"):
            if item.get("brand_record_id"):
                item["brand"] = resolver.brand_for_id(item["brand_record_id"])
            elif args.final and item.get("qty"):
                supplier = item.get("partner_input") or args.partner
                mode = item.get("mode") or args.mode
                if supplier and mode:
                    item["brand"] = resolver.brand_for_partner(
                        supplier, mode, item["name"], dimensions=item.get("variants"),
                        order_ids=item.get("history_order_ids", ()),
                    )
                elif not supplier and " · " in item["name"]:
                    item["brand"] = item["name"].split(" · ", 1)[0].strip()
    if args.final:
        if args.brand:
            brands = {b.strip() for b in args.brand.split(",") if b.strip()}
            items = [it for it in items if it.get("brand") in brands]
        rows, problems = archive_lines(cfg, args, items, resolver)
    else:
        rows, problems = shipment_lines(cfg, args, items, resolver)
    terms = collections.defaultdict(list)
    for row in rows:
        row["partner"] = resolve_item_partner(resolver, row, row["brand"], row["mode"], args.partner)
        if row["mode"] == "寄售" and row.get("deposit_terms"):
            terms[row["brand"], row["partner"], row["mode"]].append(row["deposit_terms"])
    groups = plan_groups(rows)
    for brand in {r["brand"] for r in rows if r.get("brand_deposit")}:
        if sum(b == brand and m == "寄售" for b, _, m in groups) > 1:
            raise ValueError(f"{brand} 涉及多个寄售合作方，请将本批押金归到具体合作方")
    if not args.final:
        rows, problems["duplicate"] = deduplicate(rows)
        groups = plan_groups(rows)
    deposits = {}
    for key, clauses in terms.items():
        try:
            deposit = deposit_for_order(clauses, groups[key])
        except ValueError as exc:
            die(f"{key[0]} · {key[1]}：{exc}", 2)
        if deposit:
            deposits[key] = deposit
    if args.dry_run:
        report = {"date": date_str, "outdir": outdir, "files": [], "problems": problems, "dry_run": True}
        for (brand, partner, mode), group in groups.items():
            report["files"].append({"brand": brand, "partner": partner, "mode": mode, "qty": sum(g["qty"] for g in group),
                                    "amount": round(sum(g["amount"] for g in group), 2),
                                    "deposit": deposits.get((brand, partner, mode)), "items": group, "file": "", "preview": ""})
        print_report(report)
        print("\n（--dry-run 演练，没有写文件）")
        return report

    os.makedirs(outdir, exist_ok=True)
    preview_dir = os.path.join(outdir, "预览")
    if not args.no_preview:
        os.makedirs(preview_dir, exist_ok=True)
    prefix = args.prefix or cfg.get("filename_prefix") or "onbaordingland"
    stems = {}
    for brand, partner, mode in groups:
        label = sanitize(brand) if partner == brand else f"{sanitize(brand)}_{sanitize(partner)}"
        stems[brand, partner, mode] = f"{prefix}_{label}_{date_str}_{mode}清单"
    if len({stem.casefold() for stem in stems.values()}) != len(stems):
        die("拆单文件名重复，请核对品牌名称", 2)
    report = {"date": date_str, "outdir": outdir, "files": [], "problems": problems, "warnings": []}
    with tempfile.TemporaryDirectory(dir=outdir) as stage:
        for (brand, partner, mode), group in groups.items():
            template = resolve_template(cfg, mode)
            stem = stems[(brand, partner, mode)]
            out_path = os.path.join(outdir, stem + ".xlsx")
            image_paths = [it["image"] for it in group]
            staged = os.path.join(stage, stem + ".xlsx")
            build_workbook(template, staged, brand, partner, date_str, mode, group, image_paths, deposits.get((brand, partner, mode)))
            preview_path = ""
            if not args.no_preview:
                preview_path = os.path.join(preview_dir, stem + ".png")
                try:
                    from preview import render
                    render(staged, os.path.join(stage, stem + ".png"))
                except Exception as exc:
                    warn(f"预览导出失败（{out_path}）：{exc}")
                    preview_path = ""
            report["files"].append({
                "brand": brand, "partner": partner, "mode": mode,
                "qty": sum(it["qty"] for it in group),
                "amount": round(sum(it["amount"] for it in group), 2),
                "deposit": deposits.get((brand, partner, mode)), "items": group, "file": out_path, "preview": preview_path,
            })


        for f in report["files"]:
            for key in ("file", "preview"):
                if f[key]:
                    os.replace(os.path.join(stage, os.path.basename(f[key])), f[key])
            print(f"✓ {f['file']}", file=sys.stderr)

    if args.json_out:
        with open(args.json_out, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1, default=str)
        print(f"json 结果：{args.json_out}", file=sys.stderr)
    print_report(report)
    return report


def cmd_render(cfg, args):
    from preview import render
    out = args.png or (os.path.splitext(args.xlsx)[0] + ".png")
    render(args.xlsx, out)
    print(out)


def cmd_doctor(cfg, args):
    ok = True
    print("配置：", args.config)
    for mode in (cfg.get("templates") or {}):
        try:
            path = resolve_template(cfg, mode)
            print(f"  模板[{mode}] {path} ✓")
        except SystemExit:
            ok = False
            print(f"  模板[{mode}] ✗ 找不到")
    try:
        out = run_lark(cfg, ["auth", "status"])
        data = out.get("data") or out
        print("  lark-cli 授权：", json.dumps({k: data.get(k) for k in ("appId", "defaultAs")}, ensure_ascii=False))
    except Exception as exc:
        ok = False
        print("  lark-cli 授权：✗", exc)
    sd = state_dir(cfg, getattr(args, "state_dir", None))
    print(f"  状态目录：{sd}")
    stock = cfg.get("stock") or {}
    try:
        rows = pull_base_records(cfg, stock["base_token"], stock["table_id"])
        print(f"  货品清单：✓ {len(rows)} 行")
    except Exception as exc:
        ok = False
        print(f"  货品清单：✗ {exc}")
    print("doctor：", "通过" if ok else "有问题")
    return 0 if ok else 2


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    parser = argparse.ArgumentParser(description="onbaordingland 补货单生成器")
    parser.add_argument("--config", help="配置文件路径，默认优先读取 ~/.config/obd-delivery-note/config.json")
    sub = parser.add_subparsers(dest="cmd")

    p_build = sub.add_parser("build", help="从补货信息生成进货单")
    p_build.add_argument("--input", "-i",
                         help="飞书 Base 链接 / .ndjson / .json / .xlsx / .csv / .txt / -（stdin）；"
                              "省略则读 config.restock 里的补货表")
    p_build.add_argument("--outdir", "-o", help="输出目录（默认取 config.default_outdir）")
    p_build.add_argument("--date", help="单据日期 YYYYMMDD（默认今天）")
    p_build.add_argument("--base", help="合作方关联档案所在的货盘管理 Base token、Base 链接或 Wiki 链接")
    p_build.add_argument("--partner", help="用户已确认的本批合作方，须与行内信息一致")
    p_build.add_argument("--brand", help="只做这些品牌（逗号分隔）")
    p_build.add_argument("--mode", choices=MODES, help="只做某一合作模式")
    p_build.add_argument("--min-qty", type=int, default=1, help="小于这个数量的行跳过（默认 1）")
    p_build.add_argument("--final", action="store_true", help="按用户已确认的本批数量、价格和模式归档")
    p_build.add_argument("--confirmed-quantity", action="store_true", help="没有实发字段时，显式确认输入中的数量是已核实的实发数量")
    p_build.add_argument("--prefix", help="文件名前缀（默认 config.filename_prefix）")
    p_build.add_argument("--skip-unmatched", action="store_true", help="对不上的品先跳过（默认报错退出）")
    p_build.add_argument("--no-preview", action="store_true", help="不导出预览 PNG")
    p_build.add_argument("--imgs-dir", help="手工商品图目录（文件名可用 record_id / 品名 / 品牌_品名）")
    p_build.add_argument("--stock-ndjson", help="直接读本地货品清单 ndjson（离线/测试用）")
    p_build.add_argument("--stock-base", help="覆盖货品清单 base_token")
    p_build.add_argument("--stock-table", help="覆盖货品清单 table_id")
    p_build.add_argument("--refresh-stock", action="store_true", help="强制重新拉货品清单")
    p_build.add_argument("--dry-run", action="store_true", help="只匹配+出表，不写文件")
    p_build.add_argument("--state-dir", help="缓存/预处理图目录（默认 config.state_dir）")
    p_build.add_argument("--json-out", help="把完整结果写成 JSON")

    plan = sub.add_parser("plan", help="按需求数量生成意向补货单并回读审核")
    plan.add_argument("--input", "-i", help="本次明细文件、标签文本、标准输入（-）或飞书需求子表链接")
    plan.add_argument("--base", help="历史进货单所属 Base；无 --input 时可提供本次需求子表链接")
    plan.add_argument("--table-id", help="本次飞书需求子表 ID")
    plan.add_argument("--view-id", help="本次飞书需求视图 ID")
    plan.add_argument("--partner", help="用户本次明确说明的合作方，用于缺少该字段的行")
    plan.add_argument("--allow-missing-price", action="store_true",
                      help="用户已同意本批列出的无历史进价商品留空，保留商品与件数")
    plan.add_argument("--dry-run", action="store_true", help="回读审核后输出文字明细")
    plan.add_argument("--outdir", "-o", help="审核通过后输出批次目录的位置")

    p_render = sub.add_parser("render", help="把 xlsx 渲染成预览 PNG")
    p_render.add_argument("xlsx")
    p_render.add_argument("--png", help="输出 PNG 路径")

    p_doctor = sub.add_parser("doctor", help="自检配置/授权/表可读性")
    p_doctor.add_argument("--state-dir", help="缓存目录")

    args = parser.parse_args(argv)
    if not args.cmd:
        parser.print_help()
        return 1
    if args.config:
        args.config = os.path.expanduser(args.config)
    else:
        args.config = LOCAL_CONFIG_PATH if os.path.isfile(LOCAL_CONFIG_PATH) else CONFIG_PATH
    try:
        cfg = load_config(args.config)
    except (OSError, ValueError) as exc:
        die(f"无法读取配置 {args.config}：{exc}")
    if args.cmd == "plan":
        from intent import run
        try:
            resolve_plan_sources(cfg, args)
            run(cfg, args, pull_base_records, sanitize)
        except (OSError, KeyError, TypeError, ValueError, RuntimeError, InvalidOperation) as exc:
            die(str(exc), 2)
    elif args.cmd == "build":
        try:
            cmd_build(cfg, args)
        except (OSError, RuntimeError, ValueError, InvalidOperation) as exc:
            die(str(exc), 2)
    elif args.cmd == "render":
        cmd_render(cfg, args)
    elif args.cmd == "doctor":
        return cmd_doctor(cfg, args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
