"""意向补货单。计划数量、历史进价与实发单据分开处理。"""
import csv
import json
import re
import sys
import tempfile
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BRAND_TABLE = "tblyKL6HgmII6k28"
PRICE_TABLE = "tbl2PpDcX1fQSIY6"
MONEY = '#,##0.00" 元"'
RATE = '0.00%'
COUNT = '#,##0" 件"'
HEAD = ("商品名称", "建议零售价", "进货价", "我方分成", "需求补货量", "预计金额", "进货价来源", "输入来源")


def field(row, *keys):
    for key in keys:
        value = row.get(key)
        if value not in (None, "", []):
            if isinstance(value, list):
                if len(value) != 1 or not isinstance(value[0], str):
                    raise ValueError(f"{key} 须为唯一的文本值")
                return value[0]
            return value
    return None


def numeric(value, kind):
    if value is None:
        return None
    text = str(value).strip()
    if kind == "金额":
        text = re.sub(r"^(人民币|[¥￥])\s*|\s*元$", "", text).strip()
    elif kind == "数量":
        text = re.sub(r"\s*(件|个|本|支|套|盒)$", "", text)
    else:
        text = text.replace("％", "%")
    percent = text.endswith("%") and kind == "分成"
    number = text[:-1] if percent else text
    if not re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?", number):
        raise ValueError(f"{kind} 数字无效：{value}")
    n = Decimal(number.replace(",", ""))
    if percent:
        n /= 100
    places = {"分成": 4, "数量": 0, "金额": 2}[kind]
    if n != n.quantize(Decimal(1).scaleb(-places)) or (kind == "分成" and n > 1):
        raise ValueError(f"{kind} 精度或比例异常：{value}")
    return n


NEW_KEYS = ("新品", "是否新品", "is_new")
UNIT_KEYS = ("进货价", "进货价（元）", "采购单价", "unit")
NAME_KEYS = ("商品名称", "商品名", "产品名", "品名", "商品", "名称", "name")
VARIANT_KEYS = {
    "颜色": ("颜色", "color"), "色号": ("色号",), "规格": ("规格", "商品规格", "spec"),
    "型号": ("型号", "model"), "尺码": ("尺码", "size"), "尺寸": ("尺寸",),
    "条码": ("条码", "商品条码", "barcode"),
    "商品编码": ("商品编码", "原单商品编码", "SKU编码", "sku_code"),
}


def aliases(row, keys, convert):
    found = {}
    for key in keys:
        value = field(row, key)
        if value is not None:
            found[key] = convert(value)
    if len(set(found.values())) > 1:
        raise ValueError("字段冲突：" + "，".join(f"{key}={value}" for key, value in found.items()))
    return next(iter(found.values()), None)


def numeric_alias(row, keys, kind):
    return aliases(row, keys, lambda value: numeric(value, kind))


def text_alias(row, keys):
    return aliases(row, keys, lambda value: str(value).strip())


def marked_new(row):
    return any(str(field(row, key)).strip().casefold() in ("true", "1", "是", "新品", "是新品", "yes")
               for key in NEW_KEYS)


def variants(row):
    result = {}
    for label, keys in VARIANT_KEYS.items():
        value = text_alias(row, keys)
        if value:
            result[label] = value
    return result


def normalized(text):
    return " ".join(text.split()).casefold()


def brand_id(row):
    link = row.get("品牌")
    if isinstance(link, list) and len(link) == 1 and isinstance(link[0], dict):
        return link[0].get("id")
    return None


def text_brand(row):
    names = ["品牌（检索）", "brand"]
    value = row.get("品牌")
    if isinstance(value, str) or isinstance(value, list) and all(isinstance(x, str) for x in value):
        names.append("品牌")
    return text_alias(row, names)


def product_names(raw, brand_labels):
    """An exact SKU can be recorded with or without its verified brand prefix."""
    name = normalized(raw)
    names = {name}
    for label in brand_labels:
        for sep in (" · ", " "):
            prefix = normalized(label) + sep
            if name.startswith(prefix):
                stripped = name[len(prefix):]
                if stripped and not stripped.startswith("· "):
                    names.add(stripped)
    return names


def history_index(records, brand_names):
    index = defaultdict(list)
    for row in records:
        sku = field(row, "SKU-品名") or field(row, "原单品名")
        if not sku:
            continue
        prefix, separator, _ = sku.partition(" · ")
        brand = brand_names.get(brand_id(row)) or text_brand(row)
        labels = {brand} if brand else set()
        if separator:
            labels.add(prefix)
        mode = field(row, "合作模式")
        names = product_names(sku, labels)
        # The SKU prefix is usable in product names. The archive identifies the brand.
        owner = brand or (prefix if separator else None)
        if owner:
            index[normalized(owner), mode].append((row, names))
    return index


def input_identity(row):
    name = text_alias(row, NAME_KEYS)
    brand = text_brand(row)
    if not brand and name and " · " in name:
        brand = name.split(" · ", 1)[0]
    mode = text_alias(row, ("合作方式", "合作模式", "mode"))
    if not name or not brand:
        raise ValueError("缺少商品名称或品牌")
    if mode not in ("采购", "寄售"):
        raise ValueError(f"请确认本次合作模式（采购或寄售），输入为{mode or '空'}")
    details = "，".join(f"{key}={value}" for key, value in variants(row).items())
    return brand, mode, f"{name}（{details}）" if details else name


def variant_name_matches(short, full, extra):
    """Allow explicit variant columns to match whole suffixes in the other SKU."""
    if not full.startswith(short):
        return False
    separators = " -_/·|（）()【】[]"
    if full == short:
        tokens = re.split(r"[\s\-_/·|（）()【】\[\]]+", full)
        return all(value in tokens for value in extra)
    tail = full[len(short):]
    if tail[0] not in separators:
        return False
    pending = sorted(extra, key=len, reverse=True)
    while pending:
        tail = tail.lstrip(separators)
        for i, value in enumerate(pending):
            if tail.startswith(value) and (len(tail) == len(value) or tail[len(value)] in separators):
                tail = tail[len(value):]
                pending.pop(i)
                break
        else:
            return False
    return not tail.strip(separators)


def same_item(left_names, left, right_names, right):
    if any(normalized(left[k]) != normalized(right[k]) for k in left.keys() & right.keys()):
        return False
    if left.keys() == right.keys():
        return bool(left_names & right_names)
    if not left.keys() >= right.keys():
        if not right.keys() >= left.keys():
            return False
        left_names, right_names, left, right = right_names, left_names, right, left
    extra_keys = left.keys() - right.keys()
    # A barcode or item code is an identifier, not a descriptive name suffix.
    if extra_keys & {"条码", "商品编码"}:
        return False
    extra = [normalized(left[k]) for k in extra_keys]
    return any(variant_name_matches(short, full, extra) for short in left_names for full in right_names)


def latest_field(matches, key, kind):
    batches = defaultdict(list)
    for record in matches:
        raw = field(record, key)
        if raw is None:
            continue
        try:
            day = datetime.fromisoformat(str(record.get("单据日期") or "")).date()
        except ValueError:
            raise ValueError(f"历史{key}的单据日期不明，无法判断先后")
        batches[day].append((record, raw))
    if not batches:
        return None, None, []
    day = max(batches)
    records = batches[day]
    values = {numeric(raw, kind) for _, raw in records}
    if len(values) != 1:
        raise ValueError(f"{day} 同日历史{key}有多个值：{', '.join(map(str, sorted(values)))}")
    return values.pop(), day, sorted({r["record_id"] for r, _ in records})


def prepare(row, index, table, *, allow_missing_price=False, partner_matches=None):
    brand, mode, name = input_identity(row)
    base_name = text_alias(row, NAME_KEYS)
    names = product_names(base_name, [brand])
    dims = variants(row)
    new = marked_new(row)
    matches = []
    missing_specs = set()
    possible_variants = set()
    candidates = [] if new else index.get((normalized(brand), mode), [])
    for record, history_names in candidates:
        if brand_id(row) and brand_id(row) != brand_id(record):
            continue
        old_dims = variants(record)
        exact = same_item(names, dims, history_names, old_dims)
        partial = names & history_names and not any(normalized(dims[k]) != normalized(old_dims[k])
                                                     for k in dims.keys() & old_dims.keys())
        possible = not dims and any(full.startswith(short) and full[len(short):][:1] in ("-", " ", "（", "(", "/", "【")
                                    for short in names for full in history_names)
        if not (exact or partial or possible) or (partner_matches is not None and not partner_matches(record)):
            continue
        if exact:
            matches.append(record)
        elif partial:
            missing_specs.update(old_dims.keys() - dims.keys())
        else:
            possible_variants.add(field(record, "SKU-品名") or field(record, "原单品名"))
    if len({brand_id(r) for r in matches if brand_id(r)}) > 1:
        raise ValueError("同名商品涉及多个品牌档案，请核实品牌")
    src = "本次输入"
    unit = numeric_alias(row, UNIT_KEYS, "金额")
    if unit is None:
        unit, day, ids = latest_field(matches, "进货价", "金额")
        if not matches and len(possible_variants) > 1:
            raise ValueError("历史记录有多个可能的款式，进货价缺失；请核实具体商品：" + "、".join(sorted(possible_variants)))
        if missing_specs:
            raise ValueError(f"历史记录另有规格，无法确认对应款式的进货价；请核实{'、'.join(sorted(missing_specs))}（该款进货价缺失）")
        if unit is None:
            src = "本次标注新品，未提供进货价" if new else f"历史进货价缺失（{table}）"
            if not allow_missing_price:
                raise ValueError(f"{src}，请提供本次单价或确认留空")
        else:
            if unit == 0:
                raise ValueError(f"{day} 历史进价为零，请确认是否赠品，并在本次输入明确填写进货价")
            chosen = {r["record_id"]: r.get("收货确认") for r in matches if r["record_id"] in ids}
            sources = []
            for rid in ids:
                received = chosen[rid]
                status = "已确认收货" if received is True else "未勾选收货确认" if received is False else "收货状态未知"
                sources.append(f"{rid}（{status}）")
            src = f"{day} / {table} / {', '.join(sources)}"
    if new and unit is not None:
        src += "；本次标注新品"
    retail = numeric_alias(row, ("建议零售价", "建议零售价（元）"), "金额")
    share = numeric_alias(row, ("我方分成", "寄售分成", "寄售分成（obd方百分比）"), "分成")
    if retail is None:
        retail, _, _ = latest_field(matches, "建议零售价", "金额")
    if share is None and mode == "寄售":
        share, _, _ = latest_field(matches, "我方分成", "分成")
    return str(brand).strip(), mode, name.strip(), retail, unit, share, src


class SourceRow(dict):
    def __init__(self, fields, location):
        if not isinstance(fields, dict):
            raise ValueError(f"{location}：需要一行商品对象")
        super().__init__(fields)
        self.location = location


QTY_KEYS = ("需求补货量", "计划数量", "数量", "qty")


def text_rows(text, source):
    from partner import HISTORY_ORDER_KEYS
    rows, context, item = [], {}, None
    pending = None
    attributes = {*QTY_KEYS, *UNIT_KEYS, *NEW_KEYS, "建议零售价", "建议零售价（元）", "我方分成",
                  "寄售分成", "寄售分成（obd方百分比）"}
    for keys in VARIANT_KEYS.values():
        attributes.update(keys)
    # Blank placeholders occur in the supplier's printed form.
    placeholders = {"寄售日期", "采购日期", "商品图", "备注", "其他一次性费用", "小计（件）"}
    for line_no, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        location = f"{source} 第 {line_no} 行"
        parts = re.split("[:：]", line, maxsplit=1)
        if len(parts) != 2:
            raise ValueError(f"{location} 无法识别：{line}")
        key, value = (p.strip() for p in parts)
        if key in ("品牌", "合作模式", "合作方式", "合作方", "合作方名称", "供货方", "供货商", "供应商"):
            if item is not None:
                rows.append(item)
                item = None
            if not value:
                raise ValueError(f"{location} 缺少{key}")
            if key == "品牌":
                if pending is not None and "品牌" in context:
                    raise ValueError(f"{pending} 所在的分组没有商品")
                context = {**context, "品牌": value} if pending is not None else {"品牌": value}
            else:
                label = "合作模式" if key in ("合作模式", "合作方式") else "合作方"
                if pending is not None and label in context and context[label] != value:
                    raise ValueError(f"{location} 分组{label}冲突")
                context[label] = value
            pending = pending or location
        elif key in NAME_KEYS:
            if not value:
                raise ValueError(f"{location} 商品名称为空")
            if item is not None:
                rows.append(item)
            item = SourceRow({**context, "商品名称": value}, location)
            pending = None
        elif key in attributes or key.casefold() in HISTORY_ORDER_KEYS:
            if item is None:
                raise ValueError(f"{location} {key}没有对应商品")
            if key in item and item[key] != value:
                raise ValueError(f"{location} 同一商品出现冲突字段：{key}")
            item[key] = value
        elif key not in placeholders or value:
            raise ValueError(f"{location} 未识别或不支持的输入字段：{key}")
    if pending is not None:
        raise ValueError(f"{pending} 所在的分组没有商品")
    if item is not None:
        rows.append(item)
    return rows


def check_headers(cells, source):
    names = [str(c).strip() if c is not None else "" for c in cells]
    repeated = [key for key, count in Counter(names).items() if key and count > 1]
    if repeated:
        raise ValueError(f"{source} 重复表头：{', '.join(repeated)}")
    return names


def table_row(header, values, location):
    fields = {}
    for i, value in enumerate(values):
        key = header[i] if i < len(header) else None
        if key:
            fields[key] = value
        elif value not in (None, ""):
            raise ValueError(f"{location} 第 {i + 1} 列有值但没有表头")
    return SourceRow(fields, location)


def unique_json_fields(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"JSON 字段重复：{key}")
        result[key] = value
    return result


def local_rows(path):
    if path == "-":
        return text_rows(sys.stdin.read(), "标准输入")
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".txt":
        return text_rows(path.read_text(encoding="utf-8-sig"), path.name)
    if suffix == ".csv":
        rows = []
        with path.open(encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh)
            header = check_headers(next(reader, ()), path.name)
            for values in reader:
                if any(v != "" for v in values):
                    rows.append(table_row(header, values, f"{path.name} 第 {reader.line_num} 行"))
        return rows
    if suffix == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=False)
        rows = []
        try:
            for sheet in wb:
                source = f"{path.name} / {sheet.title}"
                values = iter(sheet.values)
                header = check_headers(next(values, ()), source)
                for i, cells in enumerate(values, 2):
                    if any(v not in (None, "") for v in cells):
                        rows.append(table_row(header, cells, f"{source} 第 {i} 行"))
        finally:
            wb.close()
        return rows
    text = path.read_text(encoding="utf-8-sig")
    if suffix in (".jsonl", ".ndjson"):
        rows = []
        for i, line in enumerate(text.splitlines(), 1):
            if line.strip():
                location = f"{path.name} 第 {i} 行"
                try:
                    fields = json.loads(line, object_pairs_hook=unique_json_fields)
                except ValueError as e:
                    raise ValueError(f"{location}：{e}") from e
                rows.append(SourceRow(fields, location))
        return rows
    data = json.loads(text, object_pairs_hook=unique_json_fields)
    items = data.get("items") if isinstance(data, dict) else data
    if not isinstance(items, list):
        raise ValueError(f"{path.name} 需要商品数组或带有 items 数组的对象")
    return [SourceRow(row, f"{path.name} 第 {i} 项") for i, row in enumerate(items, 1)]


def order_totals(lines):
    quantity = sum(line[4] for line in lines)
    amounts = [line[5] for line in lines if line[5] is not None]
    missing = len(lines) - len(amounts)
    if not missing:
        return quantity, sum(amounts), None
    note = f"{missing} 行未定价，整单预计金额留空"
    if amounts:
        note += f"；已知金额小计 {sum(amounts):,.2f} 元"
    return quantity, None, note


def write_sheet(path, brand, mode, lines, partner):
    wb = Workbook()
    ws = wb.active
    ws.title = "意向补货单"
    ws.append(["意向补货单", brand, mode, "合作方", partner])
    ws.append(HEAD)
    for cells in lines:
        ws.append(cells)
        for col, fmt in enumerate((MONEY, MONEY, RATE, COUNT, MONEY), 2):
            ws.cell(ws.max_row, col).number_format = fmt
    quantity, amount, note = order_totals(lines)
    ws.append(["合计", None, None, None, quantity, amount, note])
    ws.cell(ws.max_row, 5).number_format = COUNT
    ws.cell(ws.max_row, 6).number_format = MONEY
    ws.freeze_panes = "B3"
    for col, width in zip("ABCDEFGH", (46, 17, 17, 15, 17, 18, 50, 40)):
        ws.column_dimensions[col].width = width
    for cell in ws[2]:
        cell.fill = PatternFill("solid", fgColor="254B46")
        cell.font = Font(color="FFFFFF", bold=True)
    for row in range(3, ws.max_row):
        ws.cell(row, 1).data_type = ws.cell(row, 7).data_type = ws.cell(row, 8).data_type = "s"
        ws.cell(row, 7).alignment = Alignment(wrap_text=True, vertical="center")
    ws["B1"].data_type = ws["E1"].data_type = "s"
    wb.save(path)
    wb.close()


def audit_sheet(path, brand, mode, lines, partner):
    wb = load_workbook(path, read_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows())
        if ([c.value for c in rows[0][:5]] != ["意向补货单", brand, mode, "合作方", partner]
                or tuple(c.value for c in rows[1]) != HEAD or len(rows) != len(lines) + 3):
            raise ValueError(f"{path.name} 品牌、合作模式、表头或行数不符")
        actual = Counter()
        for cells, expected in zip(rows[2:-1], lines):
            for c, val, fmt in zip(cells, expected, (None, MONEY, MONEY, RATE, COUNT, MONEY, None, None)):
                if fmt and val is not None:
                    if c.data_type != "n" or c.number_format != fmt or Decimal(str(c.value)) != val:
                        raise ValueError(f"{path.name} {c.coordinate} 金额、数量或格式不符")
                elif c.value != val:
                    raise ValueError(f"{path.name} {c.coordinate} 商品明细不符")
            actual[(brand, mode, cells[0].value, int(cells[4].value), cells[7].value)] += 1
        quantity, amount, note = order_totals(lines)
        for col, expected, fmt in ((4, quantity, COUNT), (5, amount, MONEY)):
            c = rows[-1][col]
            if c.number_format != fmt or (c.value is None) != (expected is None):
                raise ValueError(f"{path.name} 合计不符")
            if expected is not None and (c.data_type != "n" or Decimal(str(c.value)) != expected):
                raise ValueError(f"{path.name} 合计不符")
        if rows[-1][6].value != note:
            raise ValueError(f"{path.name} 未定价合计说明不符")
        return actual
    finally:
        wb.close()


def run(cfg, args, pull, sanitize):
    from partner import PartnerResolver, history_order_ids, partner_input
    settings = cfg.get("intent") or {}
    base = args.base or settings.get("base_token")
    history_table = settings.get("history_table_id") or PRICE_TABLE
    plan_table = getattr(args, "table_id", None)
    plan_view = getattr(args, "view_id", None)
    def fetch(table):
        if not base:
            raise ValueError("查历史进价需要指定 --base 或本机配置 intent.base_token")
        return pull(cfg, base, table)
    if args.input:
        inputs = local_rows(args.input)
    else:
        if not plan_table:
            raise ValueError("请提供本次补货明细，或指定本次需求的飞书子表链接（含 table）或 --table-id")
        demand_base = getattr(args, "demand_base", None) or base
        if not demand_base:
            raise ValueError("请提供本次需求所属的飞书 Base")
        print(f"本次需求表 {plan_table}" + (f"，视图 {plan_view}" if plan_view else "，读取整表"))
        inputs = pull(cfg, demand_base, plan_table, plan_view) if plan_view else pull(cfg, demand_base, plan_table)
    if not isinstance(inputs, list):
        raise ValueError("输入需要商品行列表")
    selected, issues = [], []
    expected = Counter()
    omitted = Counter()
    feishu_input = not args.input
    same_base = not feishu_input or not getattr(args, "demand_base", None) or args.demand_base == base
    resolver = PartnerResolver(cfg, pull, base)
    if feishu_input and inputs and not any(isinstance(r, dict) and any(k in r for k in QTY_KEYS) for r in inputs):
        raise ValueError("指定需求表没有需求数量字段，请核对本次表格和表头")
    for i, row in enumerate(inputs, 1):
        if not isinstance(row, dict):
            issues.append(f"第 {i} 行不是商品对象")
            continue
        if feishu_input:
            ref = row.get("record_id") or f"第 {i} 行"
            location = f"{plan_table} / {ref}"
        else:
            location = getattr(row, "location", f"第 {i} 行")
        try:
            amounts = [field(row, k) for k in QTY_KEYS]
            provided = [v for v in amounts if v is not None]
            if provided and all(v == "退货" for v in provided):
                omitted["退货"] += 1
                continue
            qty = numeric_alias(row, QTY_KEYS, "数量")
            if qty is None:
                if feishu_input:
                    omitted["无需求"] += 1
                    continue
                raise ValueError("缺需求数量")
            if qty == 0:
                omitted["零需求"] += 1
                continue
            if brand_id(row) and not same_base:
                row = {key: value for key, value in row.items() if key != "品牌"}
            if not text_brand(row):
                if brand_id(row):
                    row = dict(row, **{"品牌（检索）": resolver.brand_for_id(brand_id(row))})
                else:
                    supplied = partner_input(row) or getattr(args, "partner", None)
                    if isinstance(supplied, list) and not same_base:
                        supplied = supplied[0].get("name")
                    if supplied:
                        mode = text_alias(row, ("合作方式", "合作模式", "mode"))
                        if mode not in ("采购", "寄售"):
                            raise ValueError("请确认本次合作模式（采购或寄售）")
                        brand = resolver.brand_for_partner(supplied, mode, text_alias(row, NAME_KEYS),
                                                           dimensions=variants(row), order_ids=history_order_ids(row))
                        row = dict(row, **{"品牌（检索）": brand})
            explicit_price = numeric_alias(row, UNIT_KEYS, "金额")
            expected[(*input_identity(row), int(qty), location)] += 1
            selected.append((location, row, int(qty), explicit_price))
        except (OSError, RuntimeError, ValueError, InvalidOperation) as e:
            label = next((row[k] for k in NAME_KEYS if row.get(k)), "")
            issues.append(f"{location} {label}：{e}")
    need_history = any(price is None and not marked_new(row) for _, row, _, price in selected)
    index = {}
    history_error = None
    if need_history:
        if not base:
            history_error = "未配置历史进货单所属 Base"
        else:
            try:
                history = fetch(history_table)
                brand_names = {}
                brand_records = None
                if any(brand_id(r) for r in history):
                    brand_records = fetch(settings.get("brand_table_id") or BRAND_TABLE)
                    for record in brand_records:
                        if record.get("品牌名称"):
                            brand_names[record["record_id"]] = record["品牌名称"]
            except (OSError, RuntimeError) as exc:
                history_error = str(exc)
            else:
                index = history_index(history, brand_names)
                resolver = PartnerResolver(cfg, pull, base, brands=brand_records, orders=history)
    groups = defaultdict(list)
    unpriced = []
    priced_new = []
    for location, row, qty, explicit_price in selected:
        try:
            brand, mode, name = input_identity(row)
            explicit_partner = partner_input(row)
            if isinstance(explicit_partner, list) and not same_base:
                # Linked record IDs are local to the source Base. Resolve afresh using the
                # authoritative brand archive unless the row also supplies a partner name.
                explicit_partner = explicit_partner[0].get("name")
            batch_partner = getattr(args, "partner", None)
            if batch_partner and isinstance(explicit_partner, str) and batch_partner != explicit_partner:
                raise ValueError("本批确认的合作方与明细中的合作方冲突，请核实")
            source_id = row.get("record_id") if feishu_input and same_base and plan_table == history_table else None
            order_ids = history_order_ids(row, source_id)
            partner = resolver.resolve(brand, mode, text_alias(row, NAME_KEYS),
                                       explicit=explicit_partner or batch_partner, brand_record_id=brand_id(row),
                                       order_ids=order_ids, dimensions=variants(row))
            if batch_partner and batch_partner != partner:
                raise ValueError(f"合作方档案「{partner}」与本批确认的「{batch_partner}」不符")
            brand, mode, name, retail, unit, share, src = prepare(
                row, index, history_table, allow_missing_price=True,
                partner_matches=lambda record: resolver.matches_partner(record, partner))
            if explicit_price is not None and explicit_price != unit:
                raise ValueError("生成单价与本次输入不符")
            if unit is None:
                if history_error and not marked_new(row):
                    src = f"历史价未能核实（{history_table}）"
                unpriced.append(f"{location} {brand} · {name}（{mode}）：{src}")
                src += "；已确认留空"
            elif marked_new(row):
                priced_new.append(f"{brand} · {name}（{mode}，进货价 {unit:.2f} 元）")
            amount = unit * qty if unit is not None else None
            groups[brand, mode, partner].append((name, retail, unit, share, qty, amount, src, location))
        except (OSError, RuntimeError, ValueError, InvalidOperation) as e:
            label = next((row[k] for k in NAME_KEYS if row.get(k)), "")
            issues.append(f"{location} {label}：{e}")
    print(f"输入 {len(inputs)} 行，正需求 {len(selected)} 行，排除 {dict(omitted)}")
    if priced_new:
        print("本次有明确价格的新品：" + "、".join(priced_new))
    if unpriced:
        listing = "\n".join(unpriced)
        if history_error:
            listing = f"历史进货单查询未完成：{history_error}\n{listing}"
        if not getattr(args, "allow_missing_price", False):
            issues.append(f"{listing}\n这些商品可以补充本次单价，也可以确认本次留空。")
        else:
            print("本次确认留空的进货价：\n" + listing)
    if issues:
        raise ValueError("待核实，整批暂缓输出：\n" + "\n".join(issues))
    if not selected:
        raise ValueError("没有正需求的商品")
    out = Path(args.outdir or cfg.get("default_outdir") or ".").expanduser()
    if not args.dry_run:
        out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=None if args.dry_run else out) as tmp:
        batch = Path(tmp) / "batch"
        batch.mkdir()
        actual = Counter()
        for number, ((brand, mode, partner), lines) in enumerate(groups.items(), 1):
            path = batch / f"{number:02d}_{sanitize(brand)}_{sanitize(partner)}_{mode}_意向补货单.xlsx"
            write_sheet(path, brand, mode, lines, partner)
            actual.update(audit_sheet(path, brand, mode, lines, partner))
        if actual != expected or sum(expected.values()) != len(selected):
            raise ValueError("全批输入与 Excel 回读的来源行、品牌、商品或件数不一致")
        destination = out / ("意向补货单_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
        if args.dry_run:
            for (brand, mode, partner), lines in groups.items():
                print(f"\n{brand} · {mode}（合作方：{partner}）")
                print("品名 | 建议零售价（元） | 进货价（元） | 我方分成 | 需求量（件） | 预计金额（元） | 进价来源 | 输入来源")
                for name, retail, unit, share, qty, amount, source, location in lines:
                    price = f"{retail:.2f}" if retail is not None else "—"
                    rate = f"{share:.2%}" if share is not None else "—"
                    unit_text = f"{unit:.2f}" if unit is not None else "—"
                    amount_text = f"{amount:.2f}" if amount is not None else "—"
                    print(f"{name} | {price} | {unit_text} | {rate} | {qty} | {amount_text} | {source} | {location}")
            destination = "文字预览"
        else:
            batch.rename(destination)
    for (brand, mode, partner), lines in groups.items():
        qty, total, note = order_totals(lines)
        amount_text = note if note else f"预计金额 {total:,.2f} 元"
        print(f"{brand} · {mode}（合作方：{partner}）：{len({r[0] for r in lines})} 款，{qty} 件，{amount_text}")
    print(f"审核通过：{len({k[0] for k in groups})} 个品牌，{len(groups)} 张单，{len(selected)} 行，{sum(q for _, _, q, _ in selected)} 件。\n{destination}")
