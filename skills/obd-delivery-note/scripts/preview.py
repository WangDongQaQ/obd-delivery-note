#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把进货单 xlsx 粗略渲染成 PNG 预览（自检 / 发给用户看的截图）。

只依赖 openpyxl + Pillow：按列宽行高、填充、细边框、合并单元格、文字换行和 B 列嵌入图
还原个大概，不追求跟 Excel 像素级一致。
"""
import colorsys
import os
import re
from xml.etree import ElementTree

from PIL import Image, ImageDraw, ImageFont
import openpyxl
from openpyxl.utils import range_boundaries

from delivery_note import _col_px

SCALE = 2
BORDER_RGB = (150, 150, 150)
FONT_CANDIDATES = [
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
]


def _font(size_pt):
    px = max(10, int(round((size_pt or 10) * 1.33 * SCALE)))
    for path in FONT_CANDIDATES:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, px)
            except Exception:
                continue
    return ImageFont.load_default()


def _pt2px(pt):
    return pt * 96.0 / 72.0


def _argb_to_rgb(argb):
    if not argb or not isinstance(argb, str) or len(argb) < 6:
        return None
    try:
        return tuple(int(argb[-6:][i:i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return None


def _theme_palette(workbook):
    if not workbook.loaded_theme:
        return []
    scheme = ElementTree.fromstring(workbook.loaded_theme).find(".//{*}clrScheme")
    if scheme is None:
        return []
    by_name = {color.tag.split("}")[-1]: color[0].get("lastClr") or color[0].get("val")
               for color in scheme if len(color)}
    order = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
             "accent5", "accent6", "hlink", "folHlink")
    return [_argb_to_rgb(by_name.get(key)) for key in order]


def _color_rgb(color, palette):
    if color is None:
        return None
    if color.type == "rgb":
        return _argb_to_rgb(color.rgb)
    if color.type != "theme" or not 0 <= color.theme < len(palette):
        return None
    rgb = palette[color.theme]
    if rgb is None or not color.tint:
        return rgb
    hue, light, saturation = colorsys.rgb_to_hls(*(v / 255 for v in rgb))
    tint = color.tint
    light = light * (1 + tint) if tint < 0 else light * (1 - tint) + tint
    return tuple(round(255 * v) for v in colorsys.hls_to_rgb(hue, light, saturation))


def _cell_text(cell):
    v = cell.value
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    nf = cell.number_format or "General"
    if isinstance(v, (int, float)):
        if "%" in nf:
            return f"{v * 100:.2f}%" if ".00%" in nf else f"{v * 100:.0f}%"
        # 自定义数字格式里的字面量（如 #,##0.##" 元" → 后缀「 元」）
        literal = ""
        m = re.search(r'"([^"]*)"', nf)
        if m:
            literal = m.group(1)
        code = nf.split(";")[0]
        if literal or "#" in code or "0" in code:
            decimals = 2 if "." in code else 0
            text = f"{v:,.{decimals}f}"
            if decimals and ".00" not in code:
                text = text.rstrip("0").rstrip(".")
            return text + literal if literal else text
    return str(v)


def render(xlsx_path, png_path, max_width=1700):
    global SCALE
    SCALE = 2
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]
    ncols = min(ws.max_column, 8)

    palette = _theme_palette(wb)
    widths = [_col_px(ws, col) for col in range(1, ncols + 1)]
    heights = []
    for r in range(1, ws.max_row + 1):
        h = ws.row_dimensions[r].height
        heights.append(_pt2px(h) if h else _pt2px(ws.sheet_format.defaultRowHeight or 14.5))

    total_w = sum(widths)
    if total_w * SCALE > max_width:
        SCALE = max(1, int(max_width / total_w))
    img_w = int(total_w * SCALE) + 40
    img_h = int(sum(heights) * SCALE) + 40
    img = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    merged = {}
    covered = set()
    for ref in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(ref))
        merged[(min_row, min_col)] = (min_row, min_col, max_row, max_col)
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if (r, c) != (min_row, min_col):
                    covered.add((r, c))

    xs = [20]
    for w in widths:
        xs.append(xs[-1] + int(w * SCALE))
    ys = [20]
    for h in heights:
        ys.append(ys[-1] + int(h * SCALE))

    font_cache = {}

    def get_font(cell):
        sz = (cell.font.sz if cell.font and cell.font.sz else 10)
        key = (sz, bool(cell.font and cell.font.b))
        if key not in font_cache:
            font_cache[key] = _font(sz * (1.08 if key[1] else 1.0))
        return font_cache[key]

    for r in range(1, ws.max_row + 1):
        for c in range(1, ncols + 1):
            if (r, c) in covered:
                continue
            cell = ws.cell(row=r, column=c)
            r2, c2 = r, c
            if (r, c) in merged:
                _, _, r2, c2 = merged[(r, c)]
            x0, y0 = xs[c - 1], ys[r - 1]
            x1 = xs[c2 - 1] + int(widths[c2 - 1] * SCALE)
            y1 = ys[r2 - 1] + int(heights[r2 - 1] * SCALE)

            fill = cell.fill
            if fill is not None and fill.fill_type == "solid":
                rgb = _color_rgb(fill.fgColor, palette)
                if rgb is not None:
                    draw.rectangle([x0, y0, x1 - 1, y1 - 1], fill=rgb)

            b = cell.border
            for side, coords in (
                ("left", (x0, y0, x0, y1)),
                ("right", (x1 - 1, y0, x1 - 1, y1)),
                ("top", (x0, y0, x1, y0)),
                ("bottom", (x0, y1 - 1, x1, y1 - 1)),
            ):
                st = getattr(b, side)
                if st is not None and st.style:
                    draw.line(coords, fill=BORDER_RGB, width=SCALE)

            txt = _cell_text(cell)
            if not txt:
                continue
            f = get_font(cell)
            max_w = max(10, x1 - x0 - 8 * SCALE)
            lines, cur = [], ""
            for ch in txt:
                if draw.textlength(cur + ch, font=f) > max_w and cur:
                    lines.append(cur)
                    cur = ch
                else:
                    cur += ch
            lines.append(cur)
            line_h = f.size * 1.35
            ty = y0 + (y1 - y0 - line_h * len(lines)) / 2
            for line in lines:
                tw = draw.textlength(line, font=f)
                ha = cell.alignment.horizontal if cell.alignment else None
                numeric = isinstance(cell.value, (int, float))
                if ha == "center":
                    tx = x0 + (x1 - x0 - tw) / 2
                elif ha == "right" or (numeric and ha != "center"):
                    tx = x1 - tw - 4 * SCALE
                else:
                    tx = x0 + 4 * SCALE
                ink = _color_rgb(cell.font.color, palette) or (30, 30, 30)
                draw.text((tx, ty), line, fill=ink, font=f)
                ty += line_h

    # B 列等嵌入图
    for im_obj in getattr(ws, "_images", []):
        anchor = im_obj.anchor
        frm = anchor._from
        col_off = frm.colOff / 914400 * 96
        row_off = frm.rowOff / 914400 * 96
        w_px = anchor.ext.cx / 914400 * 96
        h_px = anchor.ext.cy / 914400 * 96
        x = xs[frm.col] + int(col_off * SCALE)
        y = ys[frm.row] + int(row_off * SCALE)
        try:
            src = getattr(im_obj, "ref", None)
            if isinstance(src, str) and os.path.exists(src):
                pic = Image.open(src).convert("RGB")
            else:
                from io import BytesIO
                pic = Image.open(BytesIO(im_obj._data())).convert("RGB")
        except Exception:
            pic = Image.new("RGB", (int(w_px), int(h_px)), (235, 235, 235))
        pic = pic.resize((max(1, int(w_px * SCALE)), max(1, int(h_px * SCALE))), Image.LANCZOS)
        img.paste(pic, (x, y))

    wb.close()
    img.save(png_path)
    return png_path


if __name__ == "__main__":
    import sys
    print(render(sys.argv[1], sys.argv[2]))
