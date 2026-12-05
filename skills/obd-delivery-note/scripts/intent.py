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

PLAN_TABLE = "tblNdHnIWu74mEIz"
BRAND_TABLE = "tblyKL6HgmII6k28"
PRICE_TABLE = "tbl2PpDcX1fQSIY6"
MONEY = '#,##0.00" 元"'
RATE = '0.00%'
COUNT = '#,##0" 件"'
HEAD = ("商品名称", "建议零售价", "进货价", "我方分成", "需求补货量", "预计金额", "进货价来源")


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


def identity(brand, name):
    # Keep variant punctuation and colour names; allow an explicit brand prefix.
    brand, name = str(brand).strip(), str(name).strip()
    if " · " in name:
        prefix, name = name.split(" · ", 1)
        if prefix.casefold() != brand.casefold():
            raise ValueError(f"品名前缀 {prefix} 与品牌 {brand} 不一致")
    if name.casefold().startswith(brand.casefold() + " "):
        name = name[len(brand):].strip()
    return (brand.casefold(), " ".join(name.split()).casefold())


def brand_id(row):
    link = row.get("品牌")
    if isinstance(link, list) and len(link) == 1 and isinstance(link[0], dict):
        return link[0].get("id")
    return None


def history_index(records, brand_names):
    index = defaultdict(list)
    for row in records:
        sku = str(row.get("SKU-品名") or "")
        prefix, sep, series = sku.partition(" · ")
        if not sep:
            continue
        mode = field(row, "合作模式")
        brand = brand_names.get(brand_id(row)) or prefix
        keys = {(*identity(prefix, sku), mode), (brand.casefold(), sku.casefold(), mode),
                (brand.casefold(), identity(prefix, sku)[1], mode)}
        for key in keys:
            index[key].append(row)
    return index


def input_identity(row):
    name = field(row, "商品名称", "产品名", "品名", "name")
    brand = field(row, "品牌（检索）", "brand")
    if not brand and isinstance(row.get("品牌"), (str, list)):
        value = row["品牌"]
        if isinstance(value, str) or all(isinstance(i, str) for i in value):
            brand = field(row, "品牌")
    if not brand and name and " · " in name:
        brand = name.split(" · ", 1)[0]
    mode = field(row, "合作方式", "合作模式", "mode")
    if not isinstance(name, str) or not name.strip() or not brand or mode not in ("采购", "寄售"):
        raise ValueError("需要明确商品名称、品牌和合作模式")
    return str(brand).strip(), mode, name.strip()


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


def prepare(row, index, table):
    brand, mode, name = input_identity(row)
    matches = index.get((brand.casefold(), name.casefold(), mode), [])
    if not matches:
        matches = index.get((*identity(brand, name), mode), [])
    if brand_id(row):
        matches = [r for r in matches if brand_id(r) == brand_id(row)]
    src = "本次输入"
    unit = numeric(field(row, "进货价", "进货价（元）", "采购单价", "unit"), "金额")
    if unit is None:
        unit, day, ids = latest_field(matches, "进货价", "金额")
        if unit is None:
            raise ValueError("历史进货价缺失，无法确定进货价，请提供本次单价")
        if unit == 0:
            raise ValueError(f"{day} 历史进价为零，请确认是否赠品，并在本次输入明确填写进货价")
        src = f"{day} / {table} / {', '.join(ids)}"
    retail = numeric(field(row, "建议零售价", "建议零售价（元）"), "金额")
    share = numeric(field(row, "我方分成", "寄售分成", "寄售分成（obd方百分比）"), "分成")
    if retail is None:
        retail, _, _ = latest_field(matches, "建议零售价", "金额")
    if share is None and mode == "寄售":
        share, _, _ = latest_field(matches, "我方分成", "分成")
    return str(brand).strip(), mode, name.strip(), retail, unit, share, src


def local_rows(path):
    if path == "-" or Path(path).suffix.lower() == ".txt":
        text = sys.stdin.read() if path == "-" else Path(path).read_text(encoding="utf-8-sig")
        rows, context, item = [], {}, {}
        for line in text.splitlines():
            if not line.strip():
                continue
            parts = re.split("[:：]", line, maxsplit=1)
            if len(parts) != 2:
                raise ValueError(f"无法识别输入行：{line}")
            key, value = (p.strip() for p in parts)
            if key in ("品牌", "合作模式", "合作方式"):
                if item:
                    rows.append(item)
                    item = {}
                if key == "品牌":
                    context = {}
                context[key] = value
            elif key in ("产品名", "商品名称", "品名"):
                if item:
                    rows.append(item)
                item = {**context, "商品名称": value}
            elif item and value:
                if key in item and item[key] != value:
                    raise ValueError(f"同一商品出现冲突字段：{key}")
                item[key] = value
        return rows + ([item] if item else [])
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as fh:
            return list(csv.DictReader(fh))
    if path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=False)
        rows = []
        try:
            for sheet in wb:
                values = iter(sheet.values)
                header = next(values, ())
                for cells in values:
                    if any(v is not None for v in cells):
                        rows.append(dict(zip(header, cells)))
        finally:
            wb.close()
        return rows
    if path.suffix.lower() in (".jsonl", ".ndjson"):
        return [json.loads(line) for line in path.read_text().splitlines() if line.strip()]
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    return data["items"] if isinstance(data, dict) else data


def write_sheet(path, brand, mode, lines):
    wb = Workbook()
    ws = wb.active
    ws.title = "意向补货单"
    ws.append(["意向补货单", brand, mode])
    ws.append(HEAD)
    for cells in lines:
        ws.append(cells)
        for col, fmt in enumerate((MONEY, MONEY, RATE, COUNT, MONEY), 2):
            ws.cell(ws.max_row, col).number_format = fmt
    ws.append(["合计", None, None, None, sum(r[4] for r in lines), sum(r[5] for r in lines)])
    ws.cell(ws.max_row, 5).number_format = COUNT
    ws.cell(ws.max_row, 6).number_format = MONEY
    ws.freeze_panes = "B3"
    for col, width in zip("ABCDEFG", (46, 17, 17, 15, 17, 18, 50)):
        ws.column_dimensions[col].width = width
    for cell in ws[2]:
        cell.fill = PatternFill("solid", fgColor="254B46")
        cell.font = Font(color="FFFFFF", bold=True)
    for row in range(3, ws.max_row):
        ws.cell(row, 1).data_type = ws.cell(row, 7).data_type = "s"
        ws.cell(row, 7).alignment = Alignment(wrap_text=True, vertical="center")
    ws["B1"].data_type = "s"
    wb.save(path)
    wb.close()


def audit_sheet(path, brand, mode, lines):
    wb = load_workbook(path, read_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows())
        if ([c.value for c in rows[0][:3]] != ["意向补货单", brand, mode]
                or tuple(c.value for c in rows[1]) != HEAD or len(rows) != len(lines) + 3):
            raise ValueError(f"{path.name} 品牌、合作模式、表头或行数不符")
        actual = Counter()
        for cells, expected in zip(rows[2:-1], lines):
            for c, val, fmt in zip(cells, expected, (None, MONEY, MONEY, RATE, COUNT, MONEY, None)):
                if fmt and val is not None:
                    if c.data_type != "n" or c.number_format != fmt or Decimal(str(c.value)) != val:
                        raise ValueError(f"{path.name} {c.coordinate} 金额、数量或格式不符")
                elif c.value != val:
                    raise ValueError(f"{path.name} {c.coordinate} 商品明细不符")
            actual[(brand, mode, cells[0].value, int(cells[4].value))] += 1
        for col, fmt in ((4, COUNT), (5, MONEY)):
            c = rows[-1][col]
            if c.data_type != "n" or c.number_format != fmt or Decimal(str(c.value)) != sum(r[col] for r in lines):
                raise ValueError(f"{path.name} 合计不符")
        return actual
    finally:
        wb.close()


def run(cfg, args, pull, sanitize):
    settings = cfg.get("intent") or {}
    base = args.base or settings.get("base_token")
    history_table = settings.get("history_table_id") or PRICE_TABLE
    plan_table = settings.get("plan_table_id") or PLAN_TABLE
    def fetch(table):
        if not base:
            raise ValueError("请指定 --base <货盘管理的 Base token> 或本机配置 intent.base_token")
        return pull(cfg, base, table)
    inputs = local_rows(args.input) if args.input else fetch(plan_table)
    if not isinstance(inputs, list):
        raise ValueError("输入需要商品行列表")
    selected, issues = [], []
    expected = Counter()
    omitted = Counter()
    for i, row in enumerate(inputs, 1):
        try:
            raw = next((row[k] for k in ("需求补货量", "计划数量", "数量", "qty") if k in row), None)
            if raw in (None, "") and not args.input:
                omitted["无需求"] += 1
                continue
            if raw == "退货":
                omitted["退货"] += 1
                continue
            qty = numeric(raw, "数量")
            if qty is None:
                raise ValueError("缺需求数量")
            if qty:
                expected[(*input_identity(row), int(qty))] += 1
                selected.append((i, row, int(qty)))
            else:
                omitted["零需求"] += 1
        except (ValueError, InvalidOperation) as e:
            issues.append(f"第 {i} 行 {row.get('商品名称', '')}：{e}")
    need_history = any(field(r, "进货价", "进货价（元）", "采购单价", "unit") is None for _, r, _ in selected)
    history = fetch(history_table) if need_history else []
    brand_names = {}
    if any(brand_id(r) for r in history):
        for record in fetch(settings.get("brand_table_id") or BRAND_TABLE):
            if record.get("品牌名称"):
                brand_names[record["record_id"]] = record["品牌名称"]
    index = history_index(history, brand_names)
    groups = defaultdict(list)
    for i, row, qty in selected:
        try:
            brand, mode, name, retail, unit, share, src = prepare(row, index, history_table)
            groups[brand, mode].append((name, retail, unit, share, qty, unit * qty, src))
        except (ValueError, InvalidOperation) as e:
            issues.append(f"第 {i} 行 {row.get('商品名称') or row.get('产品名') or row.get('name') or ''}：{e}")
    print(f"输入 {len(inputs)} 行，正需求 {len(selected)} 行，排除 {dict(omitted)}")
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
        for number, ((brand, mode), lines) in enumerate(groups.items(), 1):
            path = batch / f"{number:02d}_{sanitize(brand)}_{mode}_意向补货单.xlsx"
            write_sheet(path, brand, mode, lines)
            actual.update(audit_sheet(path, brand, mode, lines))
        if actual != expected or sum(expected.values()) != len(selected):
            raise ValueError("全批输入与 Excel 回读的品牌、商品行或件数不一致")
        destination = out / ("意向补货单_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
        if args.dry_run:
            for (brand, mode), lines in groups.items():
                print(f"\n{brand} · {mode}")
                print("品名 | 建议零售价（元） | 进货价（元） | 我方分成 | 需求量（件） | 预计金额（元） | 进价来源")
                for name, retail, unit, share, qty, amount, source in lines:
                    price = f"{retail:.2f}" if retail is not None else "—"
                    rate = f"{share:.2%}" if share is not None else "—"
                    print(f"{name} | {price} | {unit:.2f} | {rate} | {qty} | {amount:.2f} | {source}")
            destination = "文字预览"
        else:
            batch.rename(destination)
    print(f"审核通过：{len({k[0] for k in groups})} 个品牌，{len(groups)} 张单，{len(selected)} 行，{sum(q for _, _, q in selected)} 件。\n{destination}")
