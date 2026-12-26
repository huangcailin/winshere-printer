"""
Office 文档 (docx / xlsx / pptx) -> HTML 预览。

不依赖本机安装 Office / WPS: 直接解析 OOXML 结构并渲染成网页,
供内网浏览器查看内容。打印仍走系统关联程序 (ShellExecute printto)。

旧版二进制格式 (.doc / .xls / .ppt) 无法用 OOXML 库解析,
会给出明确提示, 建议另存为 docx / xlsx / pptx。
"""

from __future__ import annotations

import base64
import datetime
import io
import os
from html import escape

OFFICE_EXTS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"}
# 可直接解析的 OOXML 格式
OOXML_EXTS = {".docx", ".xlsx", ".pptx"}

MAX_IMG_WIDTH = 1400      # 内嵌图片最大宽度 (px)
MAX_SHEET_ROWS = 300      # 单个 sheet 最多渲染行数
MAX_SHEET_COLS = 30       # 单个 sheet 最多渲染列数
MAX_SLIDES = 50           # 最多渲染幻灯片数


class OfficePreviewError(Exception):
    """Office 文档预览失败 (面向用户可读的原因)。"""


# ---------------------------------------------------------------- 公共工具

def _data_uri(blob: bytes, max_w: int = MAX_IMG_WIDTH) -> str | None:
    """把图片字节转成 data URI; 超大图先缩放, 失败返回 None。"""
    try:
        from PIL import Image

        im = Image.open(io.BytesIO(blob))
        im.load()
        if im.width > max_w:
            h = max(1, round(im.height * max_w / im.width))
            im = im.resize((max_w, h), Image.LANCZOS)
        buf = io.BytesIO()
        if im.mode in ("RGBA", "LA", "P"):
            im.convert("RGBA").save(buf, "PNG", optimize=True)
            mime = "image/png"
        else:
            im.convert("RGB").save(buf, "JPEG", quality=85, optimize=True)
            mime = "image/jpeg"
        return "data:%s;base64,%s" % (mime, base64.b64encode(buf.getvalue()).decode())
    except Exception:  # noqa: BLE001 - 图片损坏时忽略
        return None


def _color(value) -> str:
    """把 python-docx / openpyxl 的颜色对象转成 #rrggbb; 失败返回空串。

    注意 openpyxl 的 rgb 是 8 位 ARGB（如 '00FFFFFF'），python-docx 是 6 位。
    """
    try:
        # 既接受颜色对象（python-docx / openpyxl），也接受已取出的 rgb 字符串
        rgb = value if isinstance(value, str) else getattr(value, "rgb", None)
        if isinstance(rgb, str):
            rgb = rgb.strip()
            if len(rgb) == 8:      # openpyxl ARGB -> 去掉 alpha
                rgb = rgb[2:]
            if len(rgb) == 6:
                int(rgb, 16)       # 校验是合法十六进制
                return "#" + rgb.lower()
    except Exception:  # noqa: BLE001
        pass
    return ""


def _pt_size(size) -> str:
    try:
        pt = float(size.pt)
        return "%gpt" % pt
    except Exception:  # noqa: BLE001
        return ""


_BASE_CSS = """
* { box-sizing: border-box; }
html, body { margin:0; padding:0; }
body { padding:14px; background:#e5e7eb; color:#111827;
  font-family:"Segoe UI","Microsoft YaHei","PingFang SC",sans-serif;
  font-size:11pt; line-height:1.55; -webkit-text-size-adjust:100%; }
.doc { width:210mm; max-width:100%; margin:0 auto; background:#fff;
  padding:16mm 15mm; box-shadow:0 1px 4px rgba(0,0,0,.16); }
.doc p { margin:0 0 6px; }
.doc h1, .doc h2, .doc h3, .doc h4 { margin:14px 0 8px; line-height:1.3; }
.doc h1 { font-size:20pt; } .doc h2 { font-size:16pt; } .doc h3 { font-size:13pt; }
.doc h4 { font-size:11.5pt; }
.doc table { border-collapse:collapse; width:100%; margin:8px 0; }
.doc td, .doc th { border:1px solid #9ca3af; padding:4px 6px; vertical-align:top; }
.doc img { max-width:100%; height:auto; }
.doc .empty-tip { color:#9ca3af; font-style:italic; }
.sheet { width:210mm; max-width:100%; margin:0 auto 14px; background:#fff;
  padding:10mm; box-shadow:0 1px 4px rgba(0,0,0,.16); overflow:auto; }
.sheet-title { font-size:13pt; font-weight:700; margin:0 0 8px; }
.sheet table { border-collapse:collapse; table-layout:fixed; }
.sheet td { border:1px solid #d1d5db; padding:2px 4px; font-size:9pt;
  overflow:hidden; white-space:nowrap; text-overflow:ellipsis; }
.sheet .trunc { color:#b45309; font-size:9pt; margin-top:6px; }
.slide-wrap { width:100%; max-width:1000px; margin:0 auto 16px; }
.slide { position:relative; width:100%; background:#fff; overflow:hidden;
  box-shadow:0 1px 4px rgba(0,0,0,.18); }
.slide .shp { position:absolute; overflow:hidden; }
.slide .shp p { margin:0; }
.slide .shp table { border-collapse:collapse; width:100%; height:100%; }
.slide .shp td { border:1px solid #9ca3af; padding:2px 4px; }
.slide .shp img { max-width:100%; max-height:100%; }
.slide-label { font-size:11pt; color:#4b5563; margin:0 0 6px; font-weight:600; }
.tip { max-width:1000px; margin:0 auto 12px; padding:8px 12px; border-radius:8px;
  background:#fffbeb; color:#b45309; font-size:10.5pt; }
"""


def _html(title: str, body: str) -> str:
    return (
        "<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
        "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">"
        "<title>%s</title><style>%s</style></head><body>%s</body></html>"
        % (escape(title), _BASE_CSS, body)
    )


# ---------------------------------------------------------------- DOCX

def _docx_run_html(run) -> str:
    text = run.text or ""
    if not text:
        return ""
    styles = []
    if run.bold:
        styles.append("font-weight:700")
    if run.italic:
        styles.append("font-style:italic")
    if run.underline:
        styles.append("text-decoration:underline")
    size = _pt_size(run.font.size)
    if size:
        styles.append("font-size:" + size)
    if run.font.name:
        styles.append("font-family:%s" % escape(run.font.name))
    color = _color(run.font.color.rgb) if run.font.color and run.font.color.type is not None else ""
    if color:
        styles.append("color:" + color)
    style = ' style="%s"' % ";".join(styles) if styles else ""
    return "<span%s>%s</span>" % (style, escape(text).replace("\n", "<br>"))


def _docx_para_html(p, doc) -> str:
    from docx.oxml.ns import qn

    # 图片 (一个段落可能有多张)
    imgs = []
    for blip in p._p.xpath(".//a:blip"):
        rid = blip.get(qn("r:embed"))
        if not rid:
            continue
        try:
            part = doc.part.related_parts[rid]
            uri = _data_uri(part.blob)
        except Exception:  # noqa: BLE001
            uri = None
        if uri:
            imgs.append('<img src="%s" alt="">' % uri)

    runs = "".join(_docx_run_html(r) for r in p.runs)
    if not runs and not imgs:
        return "<p>&nbsp;</p>"

    align = ""
    try:
        if p.alignment is not None:
            name = str(p.alignment).split(".")[-1].lower()
            if name in ("center", "right", "justify", "distribute"):
                align = "text-align:%s;" % ("justify" if name == "distribute" else name)
    except Exception:  # noqa: BLE001
        pass

    style_name = ""
    try:
        style_name = (p.style.name or "") if p.style is not None else ""
    except Exception:  # noqa: BLE001
        pass
    tag = "p"
    if style_name.lower().startswith("heading"):
        try:
            level = int(style_name.split()[-1])
        except (ValueError, IndexError):
            level = 1
        tag = "h%d" % max(1, min(level, 4))

    return '<%s style="%s">%s%s</%s>' % (tag, align, runs, "".join(imgs), tag)


def _docx_table_html(table, doc) -> str:
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            texts = []
            for p in cell.paragraphs:
                texts.append(_docx_para_html(p, doc))
            for nested in cell.tables:
                texts.append(_docx_table_html(nested, doc))
            cells.append("<td>%s</td>" % "".join(texts))
        rows.append("<tr>%s</tr>" % "".join(cells))
    return "<table>%s</table>" % "".join(rows)


def _docx_html(path: str) -> str:
    import docx
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    try:
        doc = docx.Document(path)
    except Exception as exc:  # noqa: BLE001
        raise OfficePreviewError("无法读取该 Word 文档: %s" % exc) from exc

    out = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            out.append(_docx_para_html(Paragraph(child, doc), doc))
        elif child.tag == qn("w:tbl"):
            out.append(_docx_table_html(Table(child, doc), doc))
    if not out:
        out.append('<p class="empty-tip">（文档内容为空）</p>')
    return _html("Word 预览", '<div class="doc">%s</div>' % "".join(out))


# ---------------------------------------------------------------- XLSX

def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        try:
            if isinstance(value, datetime.datetime):
                # 时间为 00:00 时只显示日期, 避免 "2026-12-01 00:00" 这类噪音
                if value.hour == 0 and value.minute == 0 and value.second == 0:
                    return value.strftime("%Y-%m-%d")
                return value.strftime("%Y-%m-%d %H:%M")
            if isinstance(value, datetime.date):
                return value.strftime("%Y-%m-%d")
            return value.strftime("%H:%M:%S")
        except Exception:  # noqa: BLE001
            return str(value)
    if isinstance(value, float):
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return ("%g" % value)
    return str(value)


def _xlsx_html(path: str) -> str:
    import openpyxl
    from openpyxl.utils import get_column_letter

    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:  # noqa: BLE001
        raise OfficePreviewError("无法读取该 Excel 文件: %s" % exc) from exc

    sheets = []
    for ws in wb.worksheets:
        max_row = min(ws.max_row or 1, MAX_SHEET_ROWS)
        max_col = min(ws.max_column or 1, MAX_SHEET_COLS)
        truncated = (ws.max_row or 1) > max_row or (ws.max_column or 1) > max_col

        # 合并单元格 -> (rowspan, colspan)
        span: dict[tuple[int, int], tuple[int, int]] = {}
        hidden: set[tuple[int, int]] = set()
        try:
            for rng in ws.merged_cells.ranges:
                r0, r1 = int(rng.min_row), int(rng.max_row)
                c0, c1 = int(rng.min_col), int(rng.max_col)
                span[(r0, c0)] = (r1 - r0 + 1, c1 - c0 + 1)
                for r in range(r0, r1 + 1):
                    for c in range(c0, c1 + 1):
                        if (r, c) != (r0, c0):
                            hidden.add((r, c))
        except Exception:  # noqa: BLE001
            pass

        # 列宽 (Excel 宽度单位 -> px)
        col_px = []
        for c in range(1, max_col + 1):
            letter = get_column_letter(c)
            w = None
            try:
                w = ws.column_dimensions[letter].width
            except Exception:  # noqa: BLE001
                w = None
            col_px.append(max(38, min(520, round((w or 8.43) * 7 + 5))))

        rows_html = []
        for r in range(1, max_row + 1):
            height = ""
            try:
                h = ws.row_dimensions[r].height
                if h:
                    height = ' style="height:%gpx"' % (float(h) * 4 / 3)
            except Exception:  # noqa: BLE001
                pass
            tds = []
            for c in range(1, max_col + 1):
                if (r, c) in hidden:
                    continue
                cell = ws.cell(row=r, column=c)
                attrs = []
                if (r, c) in span:
                    rs, cs = span[(r, c)]
                    if rs > 1:
                        attrs.append('rowspan="%d"' % rs)
                    if cs > 1:
                        attrs.append('colspan="%d"' % cs)
                styles = []
                try:
                    if cell.font and cell.font.bold:
                        styles.append("font-weight:700")
                    if cell.font and cell.font.italic:
                        styles.append("font-style:italic")
                    fs = _pt_size(cell.font.size) if cell.font else ""
                    if fs:
                        styles.append("font-size:" + fs)
                    fc = _color(cell.font.color.rgb) if cell.font and cell.font.color else ""
                    if fc:
                        styles.append("color:" + fc)
                    fill = cell.fill
                    if fill is not None and getattr(fill, "fill_type", None) == "solid":
                        bg = _color(fill.fgColor.rgb)
                        if bg:
                            styles.append("background:" + bg)
                    al = cell.alignment
                    if al is not None and al.horizontal in ("center", "right", "justify"):
                        styles.append("text-align:" + al.horizontal)
                except Exception:  # noqa: BLE001
                    pass
                if styles:
                    attrs.append('style="%s"' % ";".join(styles))
                a = (" " + " ".join(attrs)) if attrs else ""
                tds.append("<td%s>%s</td>" % (a, escape(_cell_text(cell.value))))
            rows_html.append("<tr%s>%s</tr>" % (height, "".join(tds)))

        colgroup = "<colgroup>%s</colgroup>" % "".join(
            '<col style="width:%dpx">' % w for w in col_px
        )
        tip = ('<div class="trunc">⚠️ 表格较大, 仅显示前 %d 行 × %d 列'
               % (max_row, max_col)) if truncated else ""
        sheets.append(
            '<div class="sheet"><div class="sheet-title">%s</div>'
            "<table>%s<tbody>%s</tbody></table>%s</div>"
            % (escape(ws.title or "Sheet"), colgroup, "".join(rows_html), tip)
        )

    if not sheets:
        sheets.append('<div class="sheet"><div class="empty-tip">（工作簿为空）</div></div>')
    return _html("Excel 预览", "".join(sheets))


# ---------------------------------------------------------------- PPTX

def _pptx_run_html(run) -> str:
    text = run.text or ""
    if not text:
        return ""
    styles = []
    if run.font.bold:
        styles.append("font-weight:700")
    if run.font.italic:
        styles.append("font-style:italic")
    size = _pt_size(run.font.size)
    if size:
        styles.append("font-size:" + size)
    try:
        if run.font.color and run.font.color.type is not None:
            c = _color(run.font.color.rgb)
            if c:
                styles.append("color:" + c)
    except Exception:  # noqa: BLE001
        pass
    style = ' style="%s"' % ";".join(styles) if styles else ""
    return "<span%s>%s</span>" % (style, escape(text).replace("\n", "<br>"))


def _pptx_shape_html(shape, slide_w: int, slide_h: int) -> str:
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def pct(v, total):
        try:
            return round(float(v) / float(total) * 100, 3)
        except Exception:  # noqa: BLE001
            return 0.0

    left = pct(shape.left or 0, slide_w)
    top = pct(shape.top or 0, slide_h)
    width = pct(shape.width or 0, slide_w)
    height = pct(shape.height or 0, slide_h)
    if width <= 0 or height <= 0:
        return ""
    box = "left:%s%%;top:%s%%;width:%s%%;height:%s%%;" % (left, top, width, height)

    try:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            uri = _data_uri(shape.image.blob)
            if uri:
                return '<div class="shp" style="%s"><img src="%s" alt=""></div>' % (box, uri)
            return ""
    except Exception:  # noqa: BLE001
        pass

    inner = []
    try:
        if getattr(shape, "has_table", False) and shape.has_table:
            rows = []
            for row in shape.table.rows:
                tds = []
                for cell in row.cells:
                    tds.append("<td>%s</td>" % escape(cell.text or ""))
                rows.append("<tr>%s</tr>" % "".join(tds))
            inner.append("<table>%s</table>" % "".join(rows))
        elif getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                align = ""
                try:
                    if p.alignment is not None:
                        name = str(p.alignment).split(".")[-1].lower()
                        if name in ("center", "right", "justify"):
                            align = "text-align:%s;" % name
                except Exception:  # noqa: BLE001
                    pass
                runs = "".join(_pptx_run_html(r) for r in p.runs)
                if runs:
                    inner.append('<p style="%s">%s</p>' % (align, runs))
    except Exception:  # noqa: BLE001
        pass

    if not inner:
        return ""
    return '<div class="shp" style="%s">%s</div>' % (box, "".join(inner))


def _pptx_html(path: str) -> str:
    from pptx import Presentation

    try:
        prs = Presentation(path)
    except Exception as exc:  # noqa: BLE001
        raise OfficePreviewError("无法读取该 PowerPoint 文件: %s" % exc) from exc

    slide_w, slide_h = int(prs.slide_width or 9144000), int(prs.slide_height or 6858000)
    ratio = round(slide_h / slide_w * 100, 3) if slide_w else 56.25

    slides = []
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides, 1):
        if idx > MAX_SLIDES:
            slides.append('<div class="tip">⚠️ 幻灯片较多, 仅预览前 %d 页</div>' % MAX_SLIDES)
            break
        bg = ""
        try:
            fill = slide.background.fill
            if fill.type is not None and str(fill.type).endswith("SOLID"):
                c = _color(fill.fore_color.rgb)
                if c:
                    bg = "background:%s;" % c
        except Exception:  # noqa: BLE001
            pass
        shapes = []
        for shape in slide.shapes:
            try:
                shapes.append(_pptx_shape_html(shape, slide_w, slide_h))
            except Exception:  # noqa: BLE001
                continue
        slides.append(
            '<div class="slide-wrap"><div class="slide-label">第 %d / %d 页</div>'
            '<div class="slide" style="%spadding-top:%s%%">%s</div></div>'
            % (idx, total, bg, ratio, "".join(shapes))
        )

    if not slides:
        slides.append('<div class="tip">（演示文稿为空）</div>')
    return _html("PowerPoint 预览", "".join(slides))


# ---------------------------------------------------------------- 入口

def render_html(path: str) -> str:
    """把 Office 文档渲染成 HTML 字符串; 失败抛 OfficePreviewError。"""
    ext = os.path.splitext(path)[1].lower()
    if ext not in OFFICE_EXTS:
        raise OfficePreviewError("不支持的文档类型: %s" % (ext or "(无扩展名)"))
    if ext not in OOXML_EXTS:
        raise OfficePreviewError(
            "旧版 .%s 格式需要本机安装 Office/WPS 才能预览，"
            "可另存为 %s 后重试，或直接点击「开始打印」" % (ext[1:], ext.replace(".doc", "docx").replace(".xls", "xlsx").replace(".ppt", "pptx"))
        )
    if not os.path.isfile(path):
        raise OfficePreviewError("文件不存在或已过期")
    if ext == ".docx":
        return _docx_html(path)
    if ext == ".xlsx":
        return _xlsx_html(path)
    return _pptx_html(path)