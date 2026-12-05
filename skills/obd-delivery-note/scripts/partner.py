"""Resolve the brand and the actual supplier through the linked purchase records."""
from intent import field, normalized, product_names, same_item, variants


PARTNER_TABLE = "tblkl17qH7TmtHPd"
PARTNER_KEYS = ("合作方", "合作方名称", "供货方", "供货商", "供应商", "partner")


def link_ids(values):
    if not values:
        return []
    if isinstance(values, (str, dict)):
        values = [values]
    result = []
    for value in values:
        record_id = value.get("id") if isinstance(value, dict) else value
        if not isinstance(record_id, str) or not record_id.strip():
            raise ValueError("飞书关联记录缺少有效 ID，请核实原记录")
        result.append(record_id.strip())
    return list(dict.fromkeys(result))


HISTORY_ORDER_KEYS = {"进货单记录id", "历史进货单记录id", "history_order_ids"}


def history_order_ids(row, source_id=None):
    """Only explicit purchase-record references constrain the archive lookup."""
    supplied = set()
    for key, value in row.items():
        if str(key).strip().casefold() in HISTORY_ORDER_KEYS and value:
            supplied.add(tuple(sorted(link_ids(value))))
    if source_id:
        supplied.add((source_id,))
    if len(supplied) > 1:
        raise ValueError("本次指定的进货单记录 ID 冲突，请核实原单")
    return next(iter(supplied), ())


def partner_input(row):
    """Return a confirmed name or one Feishu supplier link, retaining a supplied name to verify."""
    ids, names = set(), set()
    for key in PARTNER_KEYS:
        value = row.get(key)
        if value in (None, "", []):
            continue
        for part in value if isinstance(value, list) else [value]:
            if isinstance(part, dict):
                ids.update(link_ids(part))
                if isinstance(part.get("name"), str) and part["name"].strip():
                    names.add(part["name"].strip())
            elif isinstance(part, str) and part.strip():
                names.add(part.strip())
            else:
                raise ValueError(f"{key} 需要合作方名称或供货方档案关联")
    if len(ids) > 1 or len(names) > 1:
        raise ValueError("同一行有多个合作方，请核实本次供货方")
    name = next(iter(names), None)
    if ids:
        link = {"id": ids.pop()}
        if name:
            link["name"] = name
        return [link]
    return name


class PartnerResolver:
    """Load each table at most once per invocation; never project financial/contact columns."""
    def __init__(self, cfg, pull, base=None, *, brands=None, orders=None, partners=None):
        from intent import BRAND_TABLE, PRICE_TABLE
        settings = cfg.get("intent") or {}
        self.cfg = cfg
        self.pull = pull
        self.base = base or settings.get("base_token")
        self.tables = {
            "brands": (settings.get("brand_table_id") or BRAND_TABLE, ("品牌名称", "进货单")),
            "orders": (settings.get("history_table_id") or PRICE_TABLE,
                       ("品牌", "合作模式", "SKU-品名", "原单商品编码", "供货方")),
            "partners": (settings.get("partner_table_id") or PARTNER_TABLE, ("合作方名称",)),
        }
        self.preloaded = {"brands": brands, "orders": orders, "partners": partners}
        self.cache = {}
        self.read_errors = {}

    def _records(self, kind):
        if kind in self.read_errors:
            raise ValueError(self.read_errors[kind])
        if kind not in self.cache:
            rows = self.preloaded[kind]
            if rows is None:
                if not self.base:
                    raise ValueError("请指定货盘管理 Base 以查关联档案，或提供本次确认的合作方名称")
                table, columns = self.tables[kind]
                try:
                    rows = self.pull(self.cfg, self.base, table, field_ids=columns)
                except (RuntimeError, OSError) as exc:
                    self.read_errors[kind] = f"无法读取关联档案 {table}，请核实飞书权限或提供本次确认的合作方：{exc}"
                    raise ValueError(self.read_errors[kind]) from exc
            by_id = {}
            for row in rows:
                rec_id = row.get("record_id")
                if not rec_id or rec_id in by_id:
                    raise ValueError("关联档案中有缺失或重复的记录 ID")
                by_id[rec_id] = row
            self.cache[kind] = by_id
        return self.cache[kind]

    def brand_for_id(self, record_id):
        row = self._records("brands").get(record_id)
        if not row or not row.get("品牌名称"):
            raise ValueError("关联的品牌档案缺少品牌名称，请核实品牌")
        return row["品牌名称"]

    def _brand_record(self, brand, brand_record_id):
        rows = self._records("brands")
        if brand_record_id:
            if normalized(self.brand_for_id(brand_record_id)) != normalized(brand):
                raise ValueError(f"{brand} 与所关联的品牌档案名称不符")
            return rows[brand_record_id]
        found = [r for r in rows.values() if r.get("品牌名称") and normalized(r["品牌名称"]) == normalized(brand)]
        if len(found) != 1:
            raise ValueError(f"{brand} 未能唯一匹配品牌档案，请确认本次品牌和合作方")
        return found[0]

    def _partner_name(self, explicit):
        if isinstance(explicit, str):
            return explicit.strip()
        ids = link_ids(explicit)
        if len(ids) != 1:
            raise ValueError("合作方关联不唯一，请确认本批实际供货方")
        rows = self._records("partners")
        partner = rows.get(ids[0])
        if not partner or not partner.get("合作方名称"):
            raise ValueError("关联的供货方档案不存在或未填合作方名称，请核实")
        name = partner["合作方名称"].strip()
        if isinstance(explicit, list) and isinstance(explicit[0], dict) and explicit[0].get("name") not in (None, name):
            raise ValueError("本次填写的合作方名称与供货方档案不符，请核实")
        if sum((r.get("合作方名称") or "").strip() == name for r in rows.values()) > 1:
            raise ValueError(f"供货方档案存在多个同名的「{name}」，请核实后再出单")
        return name

    @staticmethod
    def _same_sku(order, brand, name, dimensions):
        sku = field(order, "SKU-品名") or field(order, "原单品名")
        if not sku:
            return False
        prefix, sep, _ = sku.partition(" · ")
        labels = [brand, prefix] if sep else [brand]
        return same_item(product_names(name, [brand]), dimensions or {}, product_names(sku, labels), variants(order))

    def brand_for_partner(self, explicit_partner, mode, name, *, dimensions=None, order_ids=()):
        if not explicit_partner or mode not in ("采购", "寄售") or not name:
            raise ValueError("反查品牌需要明确的合作方、本批合作模式和具体商品")
        partner = self._partner_name(explicit_partner)
        ids = [k for k, r in self._records("partners").items()
               if (r.get("合作方名称") or "").strip() == partner]
        if len(ids) != 1:
            raise ValueError(f"合作方「{partner}」无法唯一对应供货方档案，请确认本批品牌")
        orders = self._records("orders")
        pinned = link_ids(order_ids)
        found = set()
        for oid in pinned or orders:
            order = orders.get(oid)
            if not order:
                raise ValueError("指定的进货单不存在，请核实品牌")
            if link_ids(order.get("供货方")) != ids or field(order, "合作模式") != mode:
                if pinned:
                    raise ValueError("指定进货单的合作方或合作模式与本批不符")
                continue
            brands = link_ids(order.get("品牌"))
            if len(brands) != 1:
                raise ValueError("该合作方的进货单缺少唯一的品牌关联，请核实本批品牌")
            bid = brands[0]
            brand = self.brand_for_id(bid)
            if not self._same_sku(order, brand, name, dimensions):
                if pinned:
                    raise ValueError("指定进货单的商品或规格与本批不符")
                continue
            if oid not in link_ids(self._records("brands")[bid].get("进货单")):
                raise ValueError("商品的品牌档案与进货单反向关联不一致，请确认品牌")
            found.add(bid)
        if len(found) != 1:
            raise ValueError(f"合作方「{partner}」的{mode}商品「{name}」未能唯一确定品牌，请确认")
        return self.brand_for_id(found.pop())

    def matches_partner(self, order, resolved_name):
        reference = partner_input(order)
        return bool(reference and self._partner_name(reference) == resolved_name)

    def resolve(self, brand, mode, name=None, *, explicit=None, brand_record_id=None,
                order_ids=(), dimensions=None):
        pinned = link_ids(order_ids)
        confirmed = self._partner_name(explicit) if explicit else None
        # Current, explicit supply arrangements can differ from earlier orders.
        if confirmed and not pinned:
            if brand_record_id and (self.base or self.preloaded["brands"] is not None):
                self._brand_record(brand, brand_record_id)
            return confirmed
        b = self._brand_record(brand, brand_record_id)
        linked = link_ids(b.get("进货单"))
        if pinned and not set(pinned) <= set(linked):
            raise ValueError(f"{brand} 的品牌档案未关联所指定的进货单，请核实")
        if not linked:
            raise ValueError(f"{brand} 暂无关联进货单，请提供本次合作方名称")
        orders = self._records("orders")
        candidates = []
        for oid in pinned or linked:
            order = orders.get(oid)
            if not order or link_ids(order.get("品牌")) != [b["record_id"]]:
                raise ValueError(f"{brand} 的品牌与进货单关联缺失或不一致，请核实")
            if field(order, "合作模式") == mode:
                candidates.append(order)
            elif pinned:
                raise ValueError(f"{brand} 所指定进货单的合作模式与本次不符")
        if not candidates:
            raise ValueError(f"{brand} 暂无已核实的{mode}进货单，请确认本次合作方")
        if name:
            exact = [order for order in candidates if self._same_sku(order, brand, name, dimensions)]
            if pinned and len(exact) != len(candidates):
                raise ValueError(f"{brand} · {name} 与指定进货单商品或规格不符")
            if exact:
                candidates = exact
        names = set()
        for order in candidates:
            ref = partner_input(order)
            if not ref:
                raise ValueError(f"{brand} 的相关进货单缺少实际供货方，请确认")
            names.add(self._partner_name(ref))
        if len(names) != 1:
            raise ValueError(f"{brand} 对应多个合作方（{'、'.join(sorted(names))}），请确认本次供货方")
        linked_name = names.pop()
        if confirmed and confirmed != linked_name:
            raise ValueError(f"本次填写合作方「{confirmed}」与指定进货单的「{linked_name}」不符，请核实")
        return linked_name
