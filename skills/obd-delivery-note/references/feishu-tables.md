# 飞书表 & 字段

## 两张表

| 用途 | base_token | table_id | 说明 |
|---|---|---|---|
| 补货数量（输入） | `GfcZbKSgaaY0oMsaWVmcxVIXnvg` | `tblTLgFjxN5cUn4h` | 名字「按供货商补货」，视图 `vewZqV4Jgw` 是「最后确定的补货数量」；239 行 / 32 个供货商 |
| 货品清单（查价格和图） | `SkEfbhhp6a5loXsl2tHcmKRJn4g` | `tbl4DiRumMVORRJX` | 285 行左右，一款多批时一行一批 |

补货表常用字段为 `供货商`（本次合作方）、`产品`（「品牌 · 品名」全名）、`合作模式`（寄售/采购）、`数量`。若有 `发货数量` 或 `实发数量`，按实发字段生成。普通补货数量只在人工核实等于实发后可加 `--confirmed-quantity` 使用。

## 货品清单字段（脚本实际用到的）

| 字段 | 用法 |
|---|---|
| `品牌` | 核对商品所属品牌；供货商另填「合作方」 |
| `货品\|系列` | 去掉品牌前缀后的品名，用来和补货表的 `产品` 拼回「品牌 · 品名」匹配 |
| `零售价（元）` | 建议零售价 |
| `采购折扣率` | 0.7 = 7 折（寄售结算价 = 零售价 × 该值；也用来反推分成 = 1 − 折扣率） |
| `门店分成率` | obd（门店）方分成，寄售单的「寄售分成」写这个（0.3 → 30%） |
| `单位采购成本（元）` | 采购单的「单价」（文本数字，如 `"3.95"`） |
| `合作方式` | 数组，取第一个：`寄售` / `采购`；同款多批可能不一样 |
| `实物图` | 数组 `[{file_token,name,size}]`；下载需 `docs:document.media:download`，本地缓存按记录 id 存 |
| `进货时间` | 同款多批排序用（空 = 最早一批） |
| `record_id` | 本地图片缓存文件名：`{record_id}-1.png` 或 `{record_id}.jpg` |

同名多批的选法：先挑 `合作方式` 等于本批模式的行，再按 `进货时间` 取最新；价格取这批，图可以跨批找。

## 常用命令

示例使用当前 profile。如要指定个人 profile，在 `lark-cli` 后加 `--profile <名称>`。

```bash
# 看表还在不在
lark-cli base +table-list --base-token GfcZbKSgaaY0oMsaWVmcxVIXnvg --as user

# 拉补货表（整表 ndjson，带视图筛选）
lark-cli base +record-list \
  --base-token GfcZbKSgaaY0oMsaWVmcxVIXnvg --table-id tblTLgFjxN5cUn4h \
  --view-id vewZqV4Jgw --limit 2000 --format ndjson --output /tmp/restock.ndjson --as user

# 拉货品清单
lark-cli base +record-list \
  --base-token SkEfbhhp6a5loXsl2tHcmKRJn4g --table-id tbl4DiRumMVORRJX \
  --limit 2000 --format ndjson --output /tmp/stock.ndjson --as user

# 下载某条记录的实物图（需 scope）
lark-cli base +record-download-attachment \
  --base-token SkEfbhhp6a5loXsl2tHcmKRJn4g --table-id tbl4DiRumMVORRJX \
  --record-id recxxxx --output /tmp/img.png --as user
```

用 `lark-cli auth status` 查看当前 profile 的授权。缺图片下载权限时，使用者可用 `lark-cli auth login --scope "docs:document.media:download"` 补充授权。
