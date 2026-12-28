"""
Windows 扫描后端 (WIA)。

通过 Windows 内置的 WIA (Windows Image Acquisition) COM 接口,
调用本机 USB 直连的扫描仪 (如兄弟 DCP-1608 平板) 逐页扫描。
仅 Windows 可用; 非 Windows 平台优雅降级为空实现, 便于开发机导入。

注意: WIA 是本机 API, 只能扫描与运行本程序的电脑直连的扫描仪,
      无法跨电脑/跨网络调用 (DCP-1608 本身也不具备网络扫描功能)。
"""

from __future__ import annotations

import os
import sys
import tempfile
from dataclasses import dataclass

IS_WINDOWS = sys.platform.startswith("win")

# ---- WIA COM 依赖 (仅 Windows 有 pywin32) ------------------------------------
try:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    HAVE_WIA = IS_WINDOWS
except Exception:  # noqa: BLE001
    HAVE_WIA = False

# ---- WIA 常量 -----------------------------------------------------------------
# DeviceInfo.Type: 1 = 扫描仪
WIA_TYPE_SCANNER = 1

# WIA 属性 ID (WIA_IPS_*), 以十进制字符串形式传给 Properties.Item
PROP_CUR_INTENT = "6146"    # WIA_IPS_CUR_INTENT  色彩模式/用途
PROP_XRES = "6147"          # WIA_IPS_XRES        水平分辨率
PROP_YRES = "6148"          # WIA_IPS_YRES        垂直分辨率
PROP_BRIGHTNESS = "6154"    # WIA_IPS_BRIGHTNESS
PROP_CONTRAST = "6155"      # WIA_IPS_CONTRAST

# WIA_IPS_CUR_INTENT 取值
INTENT_COLOR = 1    # 彩色
INTENT_GRAY = 2     # 灰度
INTENT_TEXT = 4     # 黑白(文本)

# 扫描图像格式 GUID (WiaImgFmt_*)
FMT_BMP = "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}"
FMT_JPEG = "{B96B3CAC-0728-11D3-9D7B-0000F81EF32E}"
FMT_PNG = "{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}"

# 前端色彩模式 -> WIA intent
MODE_INTENTS = {"color": INTENT_COLOR, "gray": INTENT_GRAY, "text": INTENT_TEXT}

# 支持的输出图片格式
IMAGE_FORMATS = ("png", "jpg")


@dataclass
class Scanner:
    id: str
    name: str


class ScanError(Exception):
    pass


def _device_manager():
    return win32com.client.Dispatch("WIA.DeviceManager")


def list_scanners() -> list[Scanner]:
    """枚举本机 WIA 扫描仪。非 Windows / 无 pywin32 / 无设备时返回空列表。"""
    if not HAVE_WIA:
        return []
    pythoncom.CoInitialize()
    try:
        dmgr = _device_manager()
        out: list[Scanner] = []
        try:
            count = int(dmgr.DeviceInfos.Count)
        except Exception:  # noqa: BLE001
            return out
        for i in range(1, count + 1):
            try:
                info = dmgr.DeviceInfos.Item(i)
            except Exception:  # noqa: BLE001
                continue
            # 仅保留扫描仪类型; Type 取不到时保守保留
            try:
                dtype = int(info.Type)
                if dtype != WIA_TYPE_SCANNER:
                    continue
            except Exception:  # noqa: BLE001
                pass
            name = "扫描仪"
            dev_id = str(i)
            try:
                name = str(info.Properties("Name").Value) or name
            except Exception:  # noqa: BLE001
                pass
            try:
                dev_id = str(info.Properties("DeviceID").Value) or dev_id
            except Exception:  # noqa: BLE001
                pass
            out.append(Scanner(id=dev_id, name=name))
        return out
    except Exception:  # noqa: BLE001
        return []
    finally:
        pythoncom.CoUninitialize()


def _set_prop(item, prop_id: str, value) -> bool:
    """设置 WIA 属性; 不支持的属性静默忽略 (不同驱动支持度不同)。"""
    try:
        prop = item.Properties.Item(prop_id)
    except Exception:  # noqa: BLE001
        return False
    try:
        prop.Value = value
        return True
    except Exception:  # noqa: BLE001
        return False


def _convert(bmp_path: str, out_dir: str, fmt: str, dpi: int,
             name_prefix: str = "scan") -> str:
    """把扫描得到的 BMP 转成目标格式; 无 Pillow 时回退返回 BMP。

    转换成功后删除中间 BMP, 避免在导出目录留下临时文件。
    """
    if fmt in ("png", "jpg", "pdf"):
        try:
            from PIL import Image  # type: ignore
        except Exception:  # noqa: BLE001
            Image = None  # type: ignore
        if Image is not None:
            out = os.path.join(out_dir, name_prefix + "." + fmt)
            with Image.open(bmp_path) as im:
                if fmt == "pdf":
                    im.convert("RGB").save(out, "PDF", resolution=float(dpi))
                elif fmt == "jpg":
                    im.convert("RGB").save(out, "JPEG", quality=90)
                else:
                    im.save(out, "PNG")
            try:
                os.remove(bmp_path)
            except OSError:
                pass
            return out
    return bmp_path


def scan_page(
    device_id: str,
    out_dir: str,
    dpi: int = 300,
    mode: str = "color",
    fmt: str = "png",
    brightness: int = 0,
    contrast: int = 0,
    name_prefix: str = "scan",
) -> str:
    """执行一次平板扫描, 返回生成的图片文件路径。失败抛 ScanError。

    在哪个线程调用都行 (内部自行初始化 COM)。
    """
    if not HAVE_WIA:
        raise ScanError("当前环境不支持扫描 (需要 Windows + pywin32)。")
    if fmt not in ("png", "jpg", "pdf", "bmp"):
        fmt = "png"
    intent = MODE_INTENTS.get(mode, INTENT_COLOR)
    dpi = max(50, min(1200, int(dpi)))

    os.makedirs(out_dir, exist_ok=True)
    pythoncom.CoInitialize()
    try:
        dmgr = _device_manager()
        try:
            info = dmgr.DeviceInfos.Item(device_id)
        except Exception as exc:  # noqa: BLE001
            raise ScanError(f"未找到扫描仪: {device_id}") from exc
        try:
            device = info.Connect()
        except Exception as exc:  # noqa: BLE001
            raise ScanError(f"连接扫描仪失败: {exc}") from exc
        try:
            item = device.Items.Item(1)  # 平板扫描平台
        except Exception as exc:  # noqa: BLE001
            raise ScanError(f"无法访问扫描平台: {exc}") from exc

        _set_prop(item, PROP_CUR_INTENT, intent)
        _set_prop(item, PROP_XRES, dpi)
        _set_prop(item, PROP_YRES, dpi)
        if brightness:
            _set_prop(item, PROP_BRIGHTNESS, brightness)
        if contrast:
            _set_prop(item, PROP_CONTRAST, contrast)

        try:
            image = item.Transfer(FMT_BMP)
        except Exception:
            try:
                image = item.Transfer()
            except Exception as exc:  # noqa: BLE001
                raise ScanError(f"扫描失败: {exc}") from exc

        bmp_path = os.path.join(out_dir, name_prefix + ".bmp")
        try:
            image.SaveFile(bmp_path)
        except Exception as exc:  # noqa: BLE001
            raise ScanError(f"保存扫描图像失败: {exc}") from exc

        return _convert(bmp_path, out_dir, fmt, dpi, name_prefix=name_prefix)
    finally:
        pythoncom.CoUninitialize()


def merge_images_pdf(paths: list[str], out_path: str, dpi: int = 150) -> str:
    """把多张扫描图片按顺序合并为一个 PDF。无 Pillow 时抛 ScanError。"""
    try:
        from PIL import Image  # type: ignore
    except Exception as exc:  # noqa: BLE001
        raise ScanError("需要 Pillow 才能合并 PDF, 请确认已安装。") from exc
    imgs = []
    try:
        for p in paths:
            if os.path.isfile(p):
                imgs.append(Image.open(p).convert("RGB"))
        if not imgs:
            raise ScanError("没有可合并的扫描页。")
        imgs[0].save(out_path, "PDF", save_all=True, append_images=imgs[1:],
                     resolution=float(dpi))
        return out_path
    finally:
        for im in imgs:
            try:
                im.close()
            except Exception:  # noqa: BLE001
                pass
