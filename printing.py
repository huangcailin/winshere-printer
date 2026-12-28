"""
Windows 打印后端。

设计目标:把内网设备上传的文件真正打印到 Windows 上的物理/虚拟打印机。
- PDF / 图片: 使用便携版 SumatraPDF 静默打印 (不弹窗、可指定打印机)。
- 其它文档 (Office / txt 等): 回退到 Windows ShellExecute 的 "printto" 动作,
  借助系统已关联的应用程序打印。

在非 Windows 平台 (例如开发机) 导入 pywin32 会失败,这里做了优雅降级,
以便代码在任何平台都能 import 并运行单元测试。
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import urllib.request
from dataclasses import dataclass

# ---- 平台相关依赖的优雅降级 -------------------------------------------------
IS_WINDOWS = sys.platform.startswith("win")

# pypdf 用于 PDF 规范化(自动旋转 / 自动居中 / 按纸张缩放); 缺失时跳过规范化
try:
    from pypdf import PdfReader, PdfWriter, Transformation  # type: ignore

    HAVE_PYPDF = True
except Exception:  # noqa: BLE001
    HAVE_PYPDF = False

# PyMuPDF 用于把 PDF 渲染成 PNG: 移动端浏览器 (iOS Safari / 部分安卓 WebView)
# 不支持 iframe 内嵌 PDF 会显示空白, 因此预览改为服务端渲染成图片返回。
try:  # pragma: no cover - 取决于运行环境
    import pymupdf  # type: ignore

    HAVE_PYMUPDF = True
except Exception:  # noqa: BLE001
    try:
        import fitz as pymupdf  # type: ignore

        HAVE_PYMUPDF = True
    except Exception:  # noqa: BLE001
        HAVE_PYMUPDF = False

try:  # pragma: no cover - 仅 Windows
    import win32api  # type: ignore
    import win32print  # type: ignore

    HAVE_PYWIN32 = True
except Exception:  # noqa: BLE001
    HAVE_PYWIN32 = False


# SumatraPDF 可静默打印 PDF 与常见图片格式
SUMATRA_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
# 这些交给系统关联程序的 printto 动作
SHELL_PRINT_EXTS = {
    ".txt", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".rtf", ".csv", ".html", ".htm",
}

ALLOWED_EXTS = SUMATRA_EXTS | SHELL_PRINT_EXTS

# SumatraPDF 便携版下载地址 (64 位)。如内网无法访问外网, 可手动放置 exe。
SUMATRA_URL = (
    "https://www.sumatrapdfreader.org/dl/rel/3.5.2/"
    "SumatraPDF-3.5.2-64.exe"
)


@dataclass
class Printer:
    name: str
    is_default: bool


def _here(*parts: str) -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), *parts)


def list_printers() -> list[Printer]:
    """枚举本机可用打印机。非 Windows 或无 pywin32 时返回空列表。"""
    if not (IS_WINDOWS and HAVE_PYWIN32):
        return []
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:  # noqa: BLE001
        default = ""
    printers: list[Printer] = []
    for p in win32print.EnumPrinters(flags):
        # EnumPrinters 返回元组, 索引 2 是打印机名称
        name = p[2]
        printers.append(Printer(name=name, is_default=(name == default)))
    # 默认打印机排在最前
    printers.sort(key=lambda x: (not x.is_default, x.name.lower()))
    return printers


def default_printer() -> str | None:
    if not (IS_WINDOWS and HAVE_PYWIN32):
        return None
    try:
        return win32print.GetDefaultPrinter()
    except Exception:  # noqa: BLE001
        return None


def find_sumatra() -> str | None:
    """定位 SumatraPDF: 先看项目目录, 再看 PATH, 再看常见安装路径。"""
    candidates = [
        _here("bin", "SumatraPDF.exe"),
        _here("SumatraPDF.exe"),
    ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    found = shutil.which("SumatraPDF") or shutil.which("SumatraPDF.exe")
    if found:
        return found
    if IS_WINDOWS:
        for env in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            base = os.environ.get(env)
            if not base:
                continue
            for sub in ("SumatraPDF\\SumatraPDF.exe",
                        "SumatraPDF.exe"):
                p = os.path.join(base, sub)
                if os.path.isfile(p):
                    return p
    return None


def ensure_sumatra(download: bool = True) -> str | None:
    """返回 SumatraPDF 路径; 找不到且允许下载时尝试下载便携版到 bin/。"""
    existing = find_sumatra()
    if existing:
        return existing
    if not (download and IS_WINDOWS):
        return None
    target = _here("bin", "SumatraPDF.exe")
    os.makedirs(os.path.dirname(target), exist_ok=True)
    try:
        print(f"[printing] 正在下载 SumatraPDF 便携版 ... {SUMATRA_URL}")
        urllib.request.urlretrieve(SUMATRA_URL, target)
        return target if os.path.isfile(target) else None
    except Exception as exc:  # noqa: BLE001
        print(f"[printing] SumatraPDF 下载失败: {exc}")
        return None


def is_allowed(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTS


PAPER_CHOICES = ("A4", "A3", "A5", "A6", "letter", "legal")

# 缩放百分比允许范围
SCALE_MIN, SCALE_MAX = 10, 400

# 各纸张的尺寸(单位: PDF point, 1pt=1/72 英寸), 纵向 (宽, 高)
PAPER_POINTS: dict[str, tuple[float, float]] = {
    "A4": (595.2756, 841.8898),
    "A3": (841.8898, 1190.5512),
    "A5": (419.5276, 595.2756),
    "A6": (297.6378, 419.5276),
    "letter": (612.0, 792.0),
    "legal": (612.0, 1008.0),
}


def clamp_scale(percent) -> int:
    """把缩放百分比限制到合法范围, 非法时回退 100。"""
    try:
        p = int(round(float(percent)))
    except (TypeError, ValueError):
        return 100
    return max(SCALE_MIN, min(p, SCALE_MAX))


# ---- 图片排版 -------------------------------------------------------------

# 图片格式 (与 SUMATRA_EXTS 中的图片部分保持一致)
IMG_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}

# 排版方式: fit=适应整页 / fill=铺满裁切 / actual=实际大小 / grid=多张拼版
IMG_LAYOUT_MODES = ("fit", "fill", "actual", "grid")
IMG_ALIGNS = ("center", "top-left", "top-right", "bottom-left", "bottom-right")
IMG_PER_PAGE_CHOICES = (1, 2, 4, 6, 9)
# 每页张数 -> (行, 列)
_GRID_ROWS_COLS = {1: (1, 1), 2: (2, 1), 4: (2, 2), 6: (3, 2), 9: (3, 3)}


def _paper_px(paper: str, orientation: str, dpi: int) -> tuple[int, int]:
    """把纸张换算成指定 dpi 下的像素尺寸; orientation=landscape 时横置。"""
    pw, ph = PAPER_POINTS.get(paper, PAPER_POINTS["A4"])
    w = int(round(pw / 72.0 * dpi))
    h = int(round(ph / 72.0 * dpi))
    if orientation == "landscape":
        w, h = h, w
    return max(w, 1), max(h, 1)


def natural_key(name: str) -> list:
    """文件名自然排序: scan2 排在 scan10 之前。"""
    import re as _re

    return [int(t) if t.isdigit() else t.lower() for t in _re.split(r"(\d+)", name)]


def _align_offset(free_x: float, free_y: float, align: str) -> tuple[float, float]:
    """按对齐方式计算图片在剩余空间里的偏移。"""
    if align.endswith("left"):
        ox = 0.0
    elif align.endswith("right"):
        ox = free_x
    else:
        ox = free_x / 2.0
    if align.startswith("top"):
        oy = 0.0
    elif align.startswith("bottom"):
        oy = free_y
    else:
        oy = free_y / 2.0
    return ox, oy


def _to_rgb(im):
    """把图片转成可粘贴到白底画布的 RGB 图, 透明部分填白。"""
    from PIL import Image, ImageOps

    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA", "P"):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, "white")
        bg.paste(rgba, mask=rgba.split()[-1])
        return bg
    if im.mode != "RGB":
        return im.convert("RGB")
    return im


def _paste_image(canvas, im, box, mode: str, align: str, dpi: int,
                 rotate_landscape: bool, scale_percent: int) -> bool:
    """把一张图片按排版方式贴到画布的 box=(x, y, w, h) 内, 返回是否成功。"""
    from PIL import Image

    bx, by, bw, bh = box
    bx, by = int(round(bx)), int(round(by))
    bw, bh = max(1, int(round(bw))), max(1, int(round(bh)))
    try:
        im = _to_rgb(im)
    except Exception:  # noqa: BLE001 - 单张图片损坏时跳过
        return False
    if im.width <= 0 or im.height <= 0:
        return False
    if rotate_landscape and im.width > im.height and bh > bw:
        im = im.rotate(90, expand=True)

    if mode == "fill":
        # 铺满格子: 按比例放大到覆盖, 再按对齐方式裁掉多余部分
        scale = max(bw / im.width, bh / im.height)
        nw, nh = max(1, round(im.width * scale)), max(1, round(im.height * scale))
        im = im.resize((nw, nh), Image.LANCZOS)
        ox, oy = _align_offset(nw - bw, nh - bh, align)
        ox = max(0, min(int(round(ox)), nw - bw))
        oy = max(0, min(int(round(oy)), nh - bh))
        im = im.crop((ox, oy, ox + bw, oy + bh))
        canvas.paste(im, (bx, by))
        return True

    if mode == "actual":
        # 实际大小: 依据图片 DPI (缺省 300) 换算物理尺寸
        eff = 300.0
        try:
            info = im.info.get("dpi")
            if info:
                dx = float(info[0])
                if 50 <= dx <= 2400:
                    eff = dx
        except (TypeError, ValueError, IndexError):
            pass
        scale = (dpi / eff) * (scale_percent / 100.0)
    elif mode == "grid":
        scale = min(bw / im.width, bh / im.height)
    else:  # fit
        scale = min(bw / im.width, bh / im.height) * (scale_percent / 100.0)

    nw = max(1, round(im.width * scale))
    nh = max(1, round(im.height * scale))
    if (nw, nh) != im.size:
        im = im.resize((nw, nh), Image.LANCZOS)
    if nw > bw or nh > bh:
        # 超出格子时按对齐方式裁切
        ox, oy = _align_offset(nw - bw, nh - bh, align)
        ox = max(0, min(int(round(ox)), nw - bw))
        oy = max(0, min(int(round(oy)), nh - bh))
        im = im.crop((ox, oy, ox + bw, oy + bh))
        nw, nh = im.size
    ox, oy = _align_offset(bw - nw, bh - nh, align)
    canvas.paste(im, (bx + int(round(ox)), by + int(round(oy))))
    return True


def compose_images_pdf(
    paths: list[str],
    dst: str,
    paper: str = "A4",
    orientation: str = "portrait",
    mode: str = "fit",
    per_page: int = 1,
    margin_mm: float = 0.0,
    gap_mm: float = 0.0,
    align: str = "center",
    dpi: int = 300,
    rotate_landscape: bool = False,
    scale_percent: int = 100,
    sort_by_name: bool = True,
) -> int:
    """把一张或多张图片按排版设置生成整页 PDF, 返回页数。

    预览与打印共用此函数, 保证「所见即所得」。
    """
    from PIL import Image

    if not paths:
        raise PrintError("没有可排版的图片")
    if orientation not in ("portrait", "landscape"):
        orientation = "portrait"
    if mode not in IMG_LAYOUT_MODES:
        mode = "fit"
    if align not in IMG_ALIGNS:
        align = "center"
    per_page = per_page if per_page in _GRID_ROWS_COLS else 1
    rows, cols = _GRID_ROWS_COLS[per_page]
    dpi = max(72, min(int(dpi), 600))
    scale_percent = clamp_scale(scale_percent)

    items = [p for p in paths if os.path.isfile(p)]
    if not items:
        raise PrintError("图片文件不存在或已过期")
    if sort_by_name:
        items.sort(key=lambda p: natural_key(os.path.basename(p)))

    width, height = _paper_px(paper, orientation, dpi)
    margin = max(0.0, min(float(margin_mm), 50.0)) / 25.4 * dpi
    gap = max(0.0, min(float(gap_mm), 50.0)) / 25.4 * dpi
    cell_w = (width - 2 * margin - (cols - 1) * gap) / cols
    cell_h = (height - 2 * margin - (rows - 1) * gap) / rows
    if cell_w < 10 or cell_h < 10:
        raise PrintError("页边距过大, 已超出版面可用区域")

    tmp_dir = os.path.dirname(os.path.abspath(dst)) or None
    page_files: list[str] = []
    pages: list = []
    keep_pages = not HAVE_PYPDF  # 无 pypdf 时退化为一次性多页保存
    any_pasted = False
    try:
        for start in range(0, len(items), per_page):
            canvas = Image.new("RGB", (width, height), "white")
            page_ok = False
            for slot, path in enumerate(items[start:start + per_page]):
                r, c = divmod(slot, cols)
                box = (
                    margin + c * (cell_w + gap),
                    margin + r * (cell_h + gap),
                    cell_w,
                    cell_h,
                )
                try:
                    with Image.open(path) as im:
                        if mode != "actual":
                            # 超大图先按格子尺寸做快速解码 (JPEG DCT 缩放),
                            # 避免对全尺寸图做 LANCZOS 导致预览卡顿
                            try:
                                im.draft("RGB", (max(1, int(cell_w)), max(1, int(cell_h))))
                            except Exception:  # noqa: BLE001 - 非 JPEG 等格式不支持 draft
                                pass
                        im.load()
                        if _paste_image(canvas, im, box, mode, align, dpi,
                                        rotate_landscape, scale_percent):
                            any_pasted = True
                            page_ok = True
                except Exception:  # noqa: BLE001 - 单张损坏不影响其它图片
                    continue
            if not page_ok:
                continue  # 整页图片都无法读取时不输出空白页
            if keep_pages:
                pages.append(canvas)
            else:
                fd, tmp = tempfile.mkstemp(suffix=".pdf", dir=tmp_dir)
                os.close(fd)
                canvas.save(tmp, "PDF", resolution=float(dpi), quality=92)
                page_files.append(tmp)

        if not any_pasted:
            raise PrintError("图片均无法读取, 请确认文件格式")

        if keep_pages:
            pages[0].save(
                dst, "PDF", resolution=float(dpi), save_all=True,
                append_images=pages[1:], quality=92,
            )
        else:
            writer = PdfWriter()
            for p in page_files:
                writer.add_page(PdfReader(p).pages[0])
            with open(dst, "wb") as fh:
                writer.write(fh)
        return len(pages) if keep_pages else len(page_files)
    finally:
        for p in page_files:
            try:
                os.remove(p)
            except OSError:
                pass


def _parse_pages(pages: str, total: int) -> list[int]:
    """解析 "1-5,8" 这样的页码范围为 0 基索引列表; 空或非法返回全部页。"""
    pages = (pages or "").strip().replace(" ", "")
    if not pages:
        return list(range(total))
    result: list[int] = []
    for part in pages.split(","):
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            try:
                start = int(a) if a else 1
                end = int(b) if b else total
            except ValueError:
                continue
            for n in range(start, end + 1):
                if 1 <= n <= total:
                    result.append(n - 1)
        else:
            try:
                n = int(part)
            except ValueError:
                continue
            if 1 <= n <= total:
                result.append(n - 1)
    return result or list(range(total))


def _should_rotate(sw: float, sh: float, pw: float, ph: float) -> bool:
    """页面方向与纸张方向不一致时需要旋转 90° (自动旋转)。"""
    return (sw > sh) != (pw > ph)


def normalize_pdf(
    src: str,
    dst: str,
    paper: str = "A4",
    auto_rotate: bool = True,
    auto_center: bool = True,
    scale_mode: str = "percent",
    scale_percent: int = 100,
    pages: str = "",
    margin_mm: float = 0.0,
) -> None:
    """把 PDF 每页重排到指定纸张上, 应用自动旋转/自动居中/缩放/页码, 输出到 dst。

    scale_mode: "percent"=按百分比 / "fit"=缩放铺满 / "shrink"=过大才缩小。
    scale_percent: 当 scale_mode="percent" 时使用的百分比 (100=实际大小)。
    pages: 页码范围(如 "1-5,8"), 为空表示全部; 输出仅含所选页。
    margin_mm: 页边距(毫米), 内容整体收缩到 (纸张 - 2*边距) 的可打印区内。
    生成的每页尺寸都精确等于纸张大小, 内容已按设置摆放; 之后用 SumatraPDF
    以 noscale 1:1 打印即可, 不会再被二次旋转或缩放。
    """
    pw, ph = PAPER_POINTS.get(paper, PAPER_POINTS["A4"])
    pct = clamp_scale(scale_percent) / 100.0
    # 页边距转点(1mm = 72/25.4pt); 可用区过小则忽略边距, 避免除零/负数
    m = max(0.0, min(float(margin_mm), 50.0)) / 25.4 * 72.0
    aw, ah = pw - 2.0 * m, ph - 2.0 * m
    if aw < 10 or ah < 10:
        m, aw, ah = 0.0, pw, ph
    reader = PdfReader(src)
    writer = PdfWriter()
    indices = _parse_pages(pages, len(reader.pages))

    for idx in indices:
        page = reader.pages[idx]
        # 先把页面自带的 /Rotate 烘焙进内容, 这样 mediabox 反映的就是可视尺寸
        try:
            page.transfer_rotation_to_content()
        except Exception:  # noqa: BLE001
            pass

        box = page.mediabox
        left, bottom = float(box.left), float(box.bottom)
        sw, sh = float(box.width), float(box.height)

        rotate = auto_rotate and _should_rotate(sw, sh, pw, ph)
        ew, eh = (sh, sw) if rotate else (sw, sh)  # 旋转后的可视宽高

        if ew <= 0 or eh <= 0:
            scale = pct
        elif scale_mode == "fit":
            scale = min(aw / ew, ah / eh)
        elif scale_mode == "shrink":
            scale = min(1.0, aw / ew, ah / eh)
        else:  # percent
            scale = pct
        sew, seh = ew * scale, eh * scale

        if auto_center:
            tx = m + (aw - sew) / 2.0
            ty = m + (ah - seh) / 2.0
        else:
            tx, ty = m, ph - m - seh  # 不居中则左上对齐(留边距)

        op = Transformation().translate(-left, -bottom)
        if rotate:
            # 旋转 90° 后内容落到第一象限, 占据 (sh, sw)
            op = op.rotate(90).translate(sh, 0)
        op = op.scale(scale).translate(tx, ty)

        new_page = writer.add_blank_page(width=pw, height=ph)
        new_page.merge_transformed_page(page, op)

    with open(dst, "wb") as fh:
        writer.write(fh)


# 预览最多渲染的页数 (避免几十页 PDF 一次渲染过慢 / 响应过大)
PREVIEW_MAX_PAGES = 10
# 预览渲染分辨率 (dpi); 100 兼顾清晰度与体积
PREVIEW_DPI = 100


def render_pdf_pages(
    pdf_path: str,
    dpi: int = PREVIEW_DPI,
    max_pages: int = PREVIEW_MAX_PAGES,
) -> tuple[int, list[bytes]]:
    """把 PDF 逐页渲染成 PNG, 返回 (总页数, 前 max_pages 页的 PNG 字节)。

    移动端浏览器不支持 iframe 内嵌 PDF (显示空白), 因此预览统一改为
    服务端渲染成图片返回, 桌面与手机显示效果一致。
    """
    if not HAVE_PYMUPDF:
        raise PrintError("服务器未安装 PDF 渲染组件(PyMuPDF), 无法生成图片预览")
    try:
        doc = pymupdf.open(pdf_path)
    except Exception as exc:  # noqa: BLE001
        raise PrintError(f"PDF 渲染失败: {exc}") from exc
    try:
        total = int(doc.page_count)
        pngs: list[bytes] = []
        for i in range(min(total, max_pages)):
            pix = doc.load_page(i).get_pixmap(dpi=dpi)
            pngs.append(pix.tobytes("png"))
        return total, pngs
    except Exception as exc:  # noqa: BLE001
        raise PrintError(f"PDF 渲染失败: {exc}") from exc
    finally:
        doc.close()


def _build_sumatra_settings(
    color: str,
    duplex: bool,
    scale: str = "noscale",
    paper: str = "A4",
    pages: str = "",
    orientation: str = "",
) -> str:
    """构造 SumatraPDF -print-settings 字符串。

    scale: noscale=100% 实际大小 / fit=缩放铺满 / shrink=过大才缩小。
    paper: 纸张大小, 默认 A4。
    pages: 页面范围, 如 "1-5,8"; 为空表示全部。
    SumatraPDF 打印时默认会按页面方向"自动旋转"并"自动居中", 无需额外参数,
    因此横向 PDF 会自动转正并铺在 A4 上居中打印。
    """
    tokens: list[str] = []
    pages = (pages or "").strip().replace(" ", "")
    if pages:
        tokens.append(pages)  # 如 "1-5,8", 各段以逗号并入整体设置
    tokens.append(scale)
    if paper:
        tokens.append(f"paper={paper}")
    if orientation in ("landscape", "portrait"):
        tokens.append(orientation)
    if color == "mono":
        tokens.append("monochrome")
    elif color == "color":
        tokens.append("color")
    if duplex:
        tokens.append("duplex")
    else:
        tokens.append("simplex")
    return ",".join(tokens)


class PrintError(Exception):
    pass


def print_file(
    path: str,
    printer: str | None = None,
    copies: int = 1,
    color: str = "auto",
    duplex: bool = False,
    scale_mode: str = "percent",
    scale_percent: int = 100,
    paper: str = "A4",
    pages: str = "",
    auto_rotate: bool = True,
    auto_center: bool = True,
    margin_mm: float = 0.0,
    orientation: str = "",
    preformatted: bool = False,
) -> str:
    """打印一个文件, 返回所用打印方式的描述。失败抛 PrintError。

    preformatted=True 表示页面几何已烘焙好 (如图片排版生成的 PDF), 不再做
    normalize_pdf 二次重排, 以免把横向页面裁成纵向。
    """
    if not os.path.isfile(path):
        raise PrintError(f"文件不存在: {path}")
    if not (IS_WINDOWS and HAVE_PYWIN32):
        raise PrintError("当前环境不是 Windows 或缺少 pywin32, 无法打印。")

    copies = max(1, min(int(copies), 99))
    scale_percent = clamp_scale(scale_percent)
    ext = os.path.splitext(path)[1].lower()
    target_printer = printer or default_printer()
    if not target_printer:
        raise PrintError("未找到可用的打印机。")

    if ext in SUMATRA_EXTS:
        sumatra = ensure_sumatra()
        if not sumatra:
            raise PrintError(
                "需要 SumatraPDF 才能静默打印 PDF/图片, 但未找到也无法下载。"
                "请手动下载便携版放到程序目录的 bin/SumatraPDF.exe。"
            )
        if paper not in PAPER_CHOICES:
            paper = "A4"

        # PDF: 用 pypdf 规范化, 把自动旋转/自动居中/缩放/页码烘焙进页面,
        # 之后用 noscale 让 SumatraPDF 1:1 打印, 避免二次旋转/缩放。
        print_path = path
        normalized: str | None = None
        # 图片用 fit 铺满纸张; 无 pypdf 时 PDF 回退到对应的 SumatraPDF 缩放令牌
        if ext != ".pdf":
            print_scale = "fit"
        elif scale_mode in ("fit", "shrink"):
            print_scale = scale_mode
        else:
            print_scale = "noscale"
        print_pages = pages
        if ext == ".pdf" and HAVE_PYPDF and not preformatted:
            try:
                fd, normalized = tempfile.mkstemp(
                    suffix=".pdf", dir=os.path.dirname(path) or None
                )
                os.close(fd)
                normalize_pdf(
                    path, normalized, paper=paper,
                    auto_rotate=auto_rotate, auto_center=auto_center,
                    scale_mode=scale_mode, scale_percent=scale_percent, pages=pages,
                    margin_mm=margin_mm,
                )
                print_path = normalized
                print_scale = "noscale"  # 几何已烘焙, 不再缩放
                print_pages = ""          # 页码已在规范化时筛选
            except Exception:  # noqa: BLE001 - 规范化失败则回退原文件
                if normalized and os.path.exists(normalized):
                    os.remove(normalized)
                normalized = None
                print_path = path

        settings = _build_sumatra_settings(
            color, duplex, scale=print_scale, paper=paper, pages=print_pages,
            orientation=orientation,
        )
        try:
            # SumatraPDF 不直接支持份数, 通过多次提交实现
            for _ in range(copies):
                cmd = [
                    sumatra,
                    "-print-to", target_printer,
                    "-print-settings", settings,
                    "-silent",
                    "-exit-when-done",
                    print_path,
                ]
                proc = subprocess.run(cmd, capture_output=True, text=True)
                if proc.returncode != 0:
                    raise PrintError(
                        f"SumatraPDF 打印失败 (code {proc.returncode}): "
                        f"{proc.stderr or proc.stdout}"
                    )
        finally:
            if normalized and os.path.exists(normalized):
                try:
                    os.remove(normalized)
                except OSError:
                    pass
        return f"已通过 SumatraPDF 发送到打印机 [{target_printer}] x{copies} 份"

    # 其它文档: 用系统关联程序的 printto 动作
    for _ in range(copies):
        try:
            # "printto" 动作的参数是目标打印机名称
            win32api.ShellExecute(0, "printto", path, f'"{target_printer}"', ".", 0)
        except Exception as exc:  # noqa: BLE001
            # 部分类型只支持 "print" (打到默认打印机)
            try:
                win32api.ShellExecute(0, "print", path, None, ".", 0)
            except Exception as exc2:  # noqa: BLE001
                raise PrintError(f"系统打印失败: {exc2}") from exc
    return f"已通过系统关联程序发送到打印机 [{target_printer}] x{copies} 份"
