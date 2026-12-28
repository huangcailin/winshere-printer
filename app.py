"""
Winshere Printer - 内网共享打印 / 扫描 Web 服务

在接了打印机 (及 USB 扫描仪) 的 Windows 电脑上运行本程序, 内网中的任意设备
(安卓 / iOS / Mac / Windows) 只需用浏览器打开本机地址:
- 上传文件即可打印 (客户端无需安装任何驱动或软件);
- 触发本机扫描仪逐页扫描, 在线预览 / 下载 / 直接打印。
"""

from __future__ import annotations

import argparse
import base64
import getpass
import io
import json
import os
import re
import shutil
import socket
import tempfile
import threading
import traceback
import time
import uuid
import zipfile

from flask import Flask, Response, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

import office_preview
import printing
import scanning

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # 单次上传最大 500MB (支持多图拼版)

UPLOAD_DIR = os.path.join(tempfile.gettempdir(), "winshere_printer")
os.makedirs(UPLOAD_DIR, exist_ok=True)

# 扫描结果与任务状态 (内存; 文件在临时目录, 定期清理)
SCAN_DIR = os.path.join(tempfile.gettempdir(), "winshere_scans")
os.makedirs(SCAN_DIR, exist_ok=True)
SCAN_TASK_TTL = 2 * 3600  # 任务保留 2 小时
scan_tasks: dict[str, dict] = {}
scan_lock = threading.Lock()

# 扫描导出配置（默认不启用；持久化到程序目录下的 JSON 文件）
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCAN_EXPORT_CONFIG = os.path.join(BASE_DIR, "scan_export.json")
scan_export_lock = threading.Lock()


NAS_CRED_TARGET = "winshere_printer_nas"


def _load_scan_export_config() -> dict:
    """读取扫描导出配置；文件不存在或损坏时返回默认值。"""
    default = {"enabled": False, "path": "", "username": ""}
    try:
        with open(SCAN_EXPORT_CONFIG, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return {
                "enabled": bool(data.get("enabled", False)),
                "path": str(data.get("path", "") or "").strip(),
                "username": str(data.get("username", "") or "").strip(),
            }
    except Exception:  # noqa: BLE001
        pass
    return default


def _save_scan_export_config(enabled: bool, path: str, username: str = "") -> None:
    """保存扫描导出配置到本地 JSON 文件（不保存密码）。"""
    data = {
        "enabled": bool(enabled),
        "path": str(path or "").strip(),
        "username": str(username or "").strip(),
    }
    with scan_export_lock:
        tmp = SCAN_EXPORT_CONFIG + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, SCAN_EXPORT_CONFIG)


def _cred_write(username: str, password: str) -> None:
    """把 NAS 密码保存到 Windows 凭据管理器。"""
    import win32cred  # type: ignore

    cred = {
        "Type": win32cred.CRED_TYPE_GENERIC,
        "TargetName": NAS_CRED_TARGET,
        "CredentialBlob": password,
        "UserName": username,
    }
    try:
        cred["Persist"] = win32cred.CRED_PERSIST_LOCAL_MACHINE
        win32cred.CredWrite(cred, 0)
    except Exception:  # noqa: BLE001
        # 某些会话下无法写入本机凭据，退化为当前会话凭据
        cred["Persist"] = win32cred.CRED_PERSIST_SESSION
        win32cred.CredWrite(cred, 0)


def _cred_read() -> tuple[str, str]:
    """读取 NAS 凭据；不存在时返回空字符串。"""
    try:
        import win32cred  # type: ignore

        cred = win32cred.CredRead(NAS_CRED_TARGET, win32cred.CRED_TYPE_GENERIC, 0)
        blob = cred.get("CredentialBlob", b"")
        if isinstance(blob, bytes):
            try:
                password = blob.decode("utf-16-le")
            except Exception:  # noqa: BLE001
                password = blob.decode("utf-8", errors="ignore")
        else:
            password = str(blob)
        return str(cred.get("UserName") or ""), password
    except Exception:  # noqa: BLE001
        return "", ""


def _cred_delete() -> None:
    """删除已保存的 NAS 凭据。"""
    try:
        import win32cred  # type: ignore

        win32cred.CredDelete(NAS_CRED_TARGET, win32cred.CRED_TYPE_GENERIC, 0)
    except Exception:  # noqa: BLE001
        pass


def _unc_root(path: str) -> str:
    r"""从 \\server\share\sub 中取共享根 \\server\share。"""
    p = str(path or "").replace("/", "\\").rstrip("\\")
    if not p.startswith("\\\\"):
        return ""
    parts = p.split("\\")
    if len(parts) >= 4 and parts[2] and parts[3]:
        return "\\\\" + parts[2] + "\\" + parts[3]
    return ""


def _normalize_export_path(path: str) -> str:
    r"""规范化导出路径：去掉首尾空白/引号和末尾分隔符（保留 \\server\share 形式）。"""
    p = str(path or "").strip().strip('"').strip("'").strip()
    if not p:
        return ""
    if p.replace("/", "\\").startswith("\\\\"):
        return p.replace("/", "\\").rstrip("\\")
    return p.rstrip("\\/")


def _winerror(exc: BaseException) -> int:
    """取出异常里的 Windows 错误码（优先 winerror，其次 errno）。"""
    win = getattr(exc, "winerror", None)
    if isinstance(win, int):
        return win
    err = getattr(exc, "errno", None)
    if isinstance(err, int):
        return err
    return 0


WINERROR_HINTS = {
    2: "系统找不到指定的文件",
    3: "系统找不到指定的路径",
    5: "拒绝访问（权限不足或凭据无效）",
    13: "拒绝访问（权限不足或凭据无效）",
    53: "找不到网络路径（主机不可达或共享名错误）",
    67: "找不到网络名（共享不存在）",
    86: "网络密码不正确",
    1219: "已存在指向该共享的连接，凭据冲突",
    1231: "找不到网络位置（主机名无法解析）",
    1311: "找不到该用户",
    1326: "用户名或密码错误",
}


def _describe_exc(exc: BaseException) -> str:
    """把系统异常转换成中文说明（保留原始信息作为兜底）。"""
    code = _winerror(exc)
    if code in WINERROR_HINTS:
        return WINERROR_HINTS[code]
    return str(exc)


def _export_error_hint(path: str, exc: BaseException) -> list[str]:
    """把底层异常整理成用户可执行的排查建议。"""
    code = _winerror(exc)
    lines: list[str] = []
    if code:
        lines.append(f"错误码 {code}：{WINERROR_HINTS.get(code, '未知错误')}")
    root = _unc_root(path)
    lines.append(f"完整路径：{path}")
    if root:
        lines.append(f"共享根：{root}")
    lines.append(f"服务运行账户：{getpass.getuser()}")
    saved_user, _ = _cred_read()
    lines.append(
        f"已保存的 NAS 账号：{saved_user or '（未保存，使用当前 Windows 账户）'}"
    )
    lines.append("")
    lines.append("排查建议：")
    if root:
        lines.append(f"① 在本机资源管理器打开 {root}，确认能访问该共享；")
        lines.append(
            "② 若需要账号密码，请在下方填写 NAS 用户名/密码"
            "（用户名可写成 TRUENAS\\用户名 或 用户名@域名）；"
        )
        lines.append(f"③ 也可在命令行执行：net use {root} 密码 /user:TRUENAS\\用户名；")
        lines.append(
            "④ 主机名解析异常时，可把共享地址换成 IP，"
            "如 \\\\192.168.1.10\\NasShare；"
        )
        lines.append("⑤ 确认 NAS 上该目录（含子目录）对应用户有读写权限。")
        lines.append("⑥ 若目标子目录尚不存在，且共享根禁止列出，请先在 NAS 上手动创建该目录。")
        lines.append(
            "提示：部分 NAS 禁止列出共享根，但允许写入指定子目录，"
            "这种情况本服务会直接写入目标目录，属正常现象。"
        )
    else:
        lines.append("① 确认磁盘已连接、目录存在且服务账户有读写权限；")
        lines.append("② 确认目录路径中没有多余字符。")
    return lines


def _probe_export_write(path: str) -> tuple[bool, BaseException | None]:
    """直接往目标目录写探测文件；有些 NAS 禁止列目录但允许写入。"""
    probe = os.path.join(path, f".winshere_write_test_{uuid.uuid4().hex[:8]}")
    try:
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        try:
            os.remove(probe)
        except OSError:
            pass
        return True, None
    except Exception as exc:  # noqa: BLE001
        try:
            os.remove(probe)
        except OSError:
            pass
        return False, exc


def _ensure_unc_connection(path: str, username: str = "", password: str = "") -> None:
    """为局域网共享目录建立 Windows 连接（可使用 NAS 账号密码）。"""
    root = _unc_root(path)
    if not root:
        return
    if not username:
        username, stored_pwd = _cred_read()
        password = password or stored_pwd
    if not username or not password:
        return  # 使用当前 Windows 账户凭据
    try:
        import win32netcon  # type: ignore
        import win32wnet  # type: ignore

        nr = win32wnet.NETRESOURCE()
        nr.dwType = win32netcon.RESOURCETYPE_DISK
        nr.lpLocalName = None
        nr.lpRemoteName = root
        try:
            win32wnet.WNetAddConnection2(
                nr, password, username, win32netcon.CONNECT_TEMPORARY
            )
        except Exception as exc:  # noqa: BLE001
            code = getattr(exc, "winerror", None)
            if code in (85, 86, 1219):
                # 已有连接但凭据不同：先断开再重连
                try:
                    win32wnet.WNetCancelConnection2(root, 0, True)
                except Exception:  # noqa: BLE001
                    pass
                win32wnet.WNetAddConnection2(
                    nr, password, username, win32netcon.CONNECT_TEMPORARY
                )
            else:
                raise
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(f"连接共享目录失败: {exc}") from exc


def _check_export_path(path: str) -> tuple[bool, str, list[str]]:
    r"""检查导出目录是否可用；支持本地路径和 \\server\share 共享目录。

    返回 (是否可用, 错误信息, 排查建议)。
    """
    path = _normalize_export_path(path)
    if not path:
        return False, "导出路径不能为空", []
    if not (os.path.isabs(path) or path.startswith("\\\\")):
        return False, "请使用绝对路径，如 D:\\scans 或 \\\\192.168.1.10\\share\\scans", []

    # 1) 先用当前连接直接写入，避免“共享根禁止列出”导致的误判
    ok, first_exc = _probe_export_write(path)
    if ok:
        return True, "", []

    # 2) 建立 / 切换共享连接（使用已保存的 NAS 凭据）
    conn_err: BaseException | None = None
    try:
        _ensure_unc_connection(path)
    except Exception as exc:  # noqa: BLE001
        conn_err = exc

    # 3) 连接后再写一次
    ok, second_exc = _probe_export_write(path)
    if ok:
        return True, "", []

    # 4) 目录不存在则创建，创建后再写一次
    create_err: BaseException | None = None
    try:
        os.makedirs(path, exist_ok=True)
    except Exception as exc:  # noqa: BLE001
        create_err = exc
    ok, final_exc = _probe_export_write(path)
    if ok:
        return True, "", []

    parts: list[str] = []
    if conn_err is not None:
        parts.append(f"连接共享目录失败：{conn_err}")
    create_desc = _describe_exc(create_err) if create_err is not None else ""
    final_desc = _describe_exc(final_exc) if final_exc is not None else ""
    if create_desc and final_desc and create_desc == final_desc:
        parts.append(f"目录不可写：{create_desc}")
    else:
        if create_desc:
            parts.append(f"创建目录失败：{create_desc}")
        if final_desc:
            parts.append(f"写入失败：{final_desc}")
    if not parts:
        parts.append("未知错误")
    diag_exc = create_err or final_exc or second_exc or conn_err or first_exc
    return False, "；".join(parts), _export_error_hint(path, diag_exc)


def _export_scan_file(src: str, out_dir: str, filename: str) -> str:
    """把单个扫描文件复制到导出目录，返回目标路径。"""
    out_dir = _normalize_export_path(out_dir)
    dst = os.path.join(out_dir, filename)

    try:
        shutil.copy2(src, dst)
        return dst
    except Exception:  # noqa: BLE001
        pass

    last_exc: BaseException | None = None
    try:
        _ensure_unc_connection(out_dir)
    except Exception as exc:  # noqa: BLE001
        last_exc = exc
    try:
        os.makedirs(out_dir, exist_ok=True)
    except Exception as exc:  # noqa: BLE001
        last_exc = exc
    try:
        shutil.copy2(src, dst)
        return dst
    except Exception as exc:  # noqa: BLE001
        last_exc = exc

    hint = "\n".join(_export_error_hint(out_dir, last_exc)) if last_exc else ""
    raise RuntimeError(f"导出失败：{last_exc}\n{hint}")


SCAN_MIME = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".bmp": "image/bmp",
    ".pdf": "application/pdf",
}


def local_ip() -> str:
    """获取本机在内网中的 IP 地址 (用于展示访问地址)。"""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:  # noqa: BLE001
        ip = "127.0.0.1"
    finally:
        s.close()
    return ip


@app.route("/")
def index():
    printers = printing.list_printers()
    scanners = [
        {"id": s.id, "name": s.name} for s in scanning.list_scanners()
    ]
    return render_template(
        "index.html",
        printers=printers,
        scanners=scanners,
        allowed=sorted(e.lstrip(".") for e in printing.ALLOWED_EXTS),
        host_ip=local_ip(),
    )


@app.route("/api/printers")
def api_printers():
    printers = printing.list_printers()
    return jsonify(
        printers=[{"name": p.name, "default": p.is_default} for p in printers]
    )


@app.route("/api/scanners")
def api_scanners():
    scanners = [
        {"id": s.id, "name": s.name} for s in scanning.list_scanners()
    ]
    return jsonify(ok=True, scanners=scanners)


@app.route("/api/scan/export_config", methods=["GET"])
def api_scan_export_config_get():
    """读取扫描导出配置。"""
    cfg = _load_scan_export_config()
    _, password = _cred_read()
    return jsonify(ok=True, has_password=bool(password), **cfg)


def _apply_scan_export_cred(username: str, password: str) -> tuple[bool, str]:
    """根据表单更新 NAS 凭据（密码只写入 Windows 凭据管理器）。"""
    if username and not password:
        saved_user, saved_pwd = _cred_read()
        if saved_user != username or not saved_pwd:
            return False, "请输入 NAS 密码"
        return True, ""
    if not username and password:
        return False, "请输入 NAS 用户名"
    if username and password:
        try:
            _cred_write(username, password)
        except Exception as exc:  # noqa: BLE001
            return False, f"保存 NAS 密码失败: {exc}"
        return True, ""
    _cred_delete()
    return True, ""


@app.route("/api/scan/export_config", methods=["POST"])
def api_scan_export_config_set():
    """保存扫描导出配置；启用时必须验证目录可写。"""
    data = request.get_json(silent=True)
    if data is None:
        data = request.form.to_dict()
    enabled = str(data.get("enabled", "false")).lower() in TRUTHY
    path = _normalize_export_path(data.get("path", ""))
    username = str(data.get("username", "") or "").strip()
    password = str(data.get("password", "") or "")

    ok, err = _apply_scan_export_cred(username, password)
    if not ok:
        return jsonify(ok=False, error=err), 400

    if enabled:
        ok, msg, hints = _check_export_path(path)
        if not ok:
            return jsonify(ok=False, error=msg, diagnostics=hints), 400
    _save_scan_export_config(enabled, path, username)
    return jsonify(ok=True, enabled=enabled, path=path, username=username)


@app.route("/api/scan/export_test", methods=["POST"])
def api_scan_export_test():
    """测试导出目录是否可写（不修改已保存的导出配置）。"""
    data = request.get_json(silent=True)
    if data is None:
        data = request.form.to_dict()
    path = _normalize_export_path(data.get("path", ""))
    username = str(data.get("username", "") or "").strip()
    password = str(data.get("password", "") or "")
    if username or password:
        ok, err = _apply_scan_export_cred(username, password)
        if not ok:
            return jsonify(ok=False, error=err), 400
    ok, msg, hints = _check_export_path(path)
    return jsonify(ok=ok, error=msg, diagnostics=hints), (200 if ok else 400)


TRUTHY = ("1", "true", "on", "yes")


def _read_options(form) -> dict:
    """从表单解析并清洗打印/预览选项 (打印与预览共用)。"""
    try:
        copies = int(form.get("copies", "1"))
    except ValueError:
        copies = 1
    scale_mode = form.get("scale_mode", "percent")
    if scale_mode not in ("percent", "fit", "shrink"):
        scale_mode = "percent"
    scale_percent = printing.clamp_scale(form.get("scale_percent", "100"))
    paper = form.get("paper", "A4")
    if paper not in printing.PAPER_CHOICES:
        paper = "A4"
    # 页面范围只允许数字/逗号/连字符, 防注入
    pages = form.get("pages", "").strip().replace(" ", "")
    if not re.fullmatch(r"[0-9,\-]*", pages):
        pages = ""
    # 页边距(毫米), 0-50, 用于 PDF 规范化时收缩内容
    try:
        margin_mm = float(form.get("margin_mm", "0"))
    except (TypeError, ValueError):
        margin_mm = 0.0
    margin_mm = max(0.0, min(margin_mm, 50.0))
    return {
        "printer": form.get("printer") or None,
        "copies": copies,
        "color": form.get("color", "auto"),
        "duplex": form.get("duplex", "false").lower() in TRUTHY,
        "scale_mode": scale_mode,
        "scale_percent": scale_percent,
        "paper": paper,
        "pages": pages,
        "margin_mm": margin_mm,
        "auto_rotate": form.get("auto_rotate", "true").lower() in TRUTHY,
        "auto_center": form.get("auto_center", "true").lower() in TRUTHY,
    }


def _is_image_name(name: str) -> bool:
    return os.path.splitext(name)[1].lower() in printing.IMG_EXTS


def _read_image_layout(form) -> dict:
    """解析图片排版选项 (方向 / 模式 / 拼版 / 边距 / 对齐)。"""
    def _num(key: str, default: float, low: float, high: float) -> float:
        try:
            v = float(form.get(key, default))
        except (TypeError, ValueError):
            v = default
        return max(low, min(v, high))

    orientation = form.get("orientation", "portrait")
    if orientation not in ("portrait", "landscape"):
        orientation = "portrait"
    mode = form.get("img_mode", "fit")
    if mode not in printing.IMG_LAYOUT_MODES:
        mode = "fit"
    try:
        per_page = int(form.get("img_per_page", "1"))
    except (TypeError, ValueError):
        per_page = 1
    if per_page not in printing.IMG_PER_PAGE_CHOICES:
        per_page = 1
    align = form.get("img_align", "center")
    if align not in printing.IMG_ALIGNS:
        align = "center"
    return {
        "orientation": orientation,
        "mode": mode,
        "per_page": per_page,
        "margin_mm": _num("img_margin", 0, 0, 50),
        "gap_mm": _num("img_gap", 4, 0, 50),
        "align": align,
        "rotate_landscape": form.get("img_rotate_landscape", "false").lower() in TRUTHY,
    }


def _ensure_upload_dir() -> None:
    """确保上传临时目录存在。

    服务是常驻进程, 只在启动时建过 %TEMP%\\winshere_printer;
    系统临时清理工具 / 用户可能随时把它删掉, 所以每次写入前再确认一次。
    """
    try:
        os.makedirs(UPLOAD_DIR, exist_ok=True)
    except OSError:
        pass


def _write_upload(storage, dst: str, tries: int = 3) -> None:
    """落盘上传文件; 被杀软 / 索引服务短暂占用时自动重试。"""
    _ensure_upload_dir()
    last: OSError | None = None
    for i in range(tries):
        try:
            storage.save(dst)
            return
        except OSError as exc:  # 权限 / 占用 / 磁盘错误
            last = exc
            time.sleep(0.2 * (i + 1))
    raise last if last is not None else OSError("保存上传文件失败")


def _read_file_bytes(path: str, tries: int = 3) -> bytes:
    """读文件; 刚写完可能被占用, 自动重试。"""
    last: OSError | None = None
    for i in range(tries):
        try:
            with open(path, "rb") as fh:
                return fh.read()
        except OSError as exc:
            last = exc
            time.sleep(0.2 * (i + 1))
    raise last if last is not None else OSError("读取文件失败")


def _save_uploads(files, names) -> tuple[list[str], list[str]]:
    """Save uploads in the exact order submitted by the browser.

    The frontend submits files in the user's drag-reordered list order.
    Keep that order here, otherwise image layout would be re-sorted by
    filename and would no longer match the on-page preview.
    """
    saved: list[str] = []
    ordered: list[str] = []
    for f, name in zip(files, names):
        p = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_{name}")
        _write_upload(f, p)
        saved.append(p)
        ordered.append(name)
    return saved, ordered


def _remove_files(paths) -> None:
    for p in paths:
        try:
            os.remove(p)
        except OSError:
            pass


@app.route("/api/print", methods=["POST"])
def api_print():
    files = [f for f in request.files.getlist("file") if f and f.filename]
    if not files:
        return jsonify(ok=False, error="未选择文件"), 400

    names = [secure_filename(f.filename) or "upload" for f in files]
    _ensure_upload_dir()
    for name in names:
        if not printing.is_allowed(name):
            return jsonify(
                ok=False,
                error=f"不支持的文件类型: {os.path.splitext(name)[1] or '(无扩展名)'}",
            ), 400

    opts = _read_options(request.form)
    layout = _read_image_layout(request.form)
    saved: list[str] = []
    composed: str | None = None
    try:
        saved, names = _save_uploads(files, names)

        # 全部是图片: 服务端排版成整页 PDF 再打印, 保证预览 = 实际打印效果
        if all(_is_image_name(n) for n in names):
            composed = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_layout.pdf")
            try:
                pages = printing.compose_images_pdf(
                    saved, composed,
                    paper=opts["paper"],
                    orientation=layout["orientation"],
                    mode=layout["mode"],
                    per_page=layout["per_page"],
                    margin_mm=layout["margin_mm"],
                    gap_mm=layout["gap_mm"],
                    align=layout["align"],
                    rotate_landscape=layout["rotate_landscape"],
                    scale_percent=opts["scale_percent"],
                    sort_by_name=False,
                )
            except printing.PrintError as exc:
                return jsonify(ok=False, error=str(exc)), 500

            msg = printing.print_file(
                composed,
                printer=opts["printer"], copies=opts["copies"],
                color=opts["color"], duplex=opts["duplex"],
                scale_mode="percent", scale_percent=100,
                paper=opts["paper"], pages=opts["pages"],
                auto_rotate=False, auto_center=True,
                orientation=layout["orientation"], preformatted=True,
            )
            if len(names) > 1:
                msg += f"（{len(names)} 张图片 / {pages} 页）"
            return jsonify(ok=True, message=msg)

        # 普通文件: 逐个打印
        msgs = [printing.print_file(p, **opts) for p in saved]
        return jsonify(ok=True, message="；".join(msgs))
    except printing.PrintError as exc:
        traceback.print_exc()
        return jsonify(ok=False, error=str(exc)), 500
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return jsonify(ok=False, error=f"未知错误: {exc}"), 500
    finally:
        if composed:
            _remove_files([composed])
        _remove_files(saved)


def _preview_ext(files, names) -> str:
    """推断预览目标扩展名 (浏览器原始文件名优先, 避免中文被 secure_filename 去掉)。"""
    f = files[0]
    filename = names[0]
    raw_ext = os.path.splitext(f.filename or "")[1].lower()
    ext = os.path.splitext(filename)[1].lower()
    if raw_ext and ext != raw_ext:
        ext = raw_ext
    return ext


def _compose_preview_pdf(files, names) -> tuple[str, int]:
    """按当前表单设置生成排版预览 PDF, 返回 (临时 PDF 路径, 页数)。

    图片: 用 Pillow 拼版成整页 PDF; PDF: 用 pypdf 规范化。
    调用方负责删除返回的临时文件。
    """
    opts = _read_options(request.form)
    layout = _read_image_layout(request.form)

    if all(_is_image_name(n) for n in names):
        saved, names = _save_uploads(files, names)
        composed = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_preview.pdf")
        try:
            page_count = printing.compose_images_pdf(
                saved, composed,
                paper=opts["paper"],
                orientation=layout["orientation"],
                mode=layout["mode"],
                per_page=layout["per_page"],
                margin_mm=layout["margin_mm"],
                gap_mm=layout["gap_mm"],
                align=layout["align"],
                dpi=150,  # 预览用较低分辨率, 更快
                rotate_landscape=layout["rotate_landscape"],
                scale_percent=opts["scale_percent"],
                sort_by_name=False,
            )
        finally:
            _remove_files(saved)
        return composed, page_count

    f = files[0]
    filename = names[0]
    # secure_filename 会去掉中文, 可能连扩展名一起丢掉, 用浏览器里的原始文件名兜底
    raw_ext = os.path.splitext(f.filename or "")[1].lower()
    ext = os.path.splitext(filename)[1].lower()
    if raw_ext and ext != raw_ext:
        ext = raw_ext
        if not filename.lower().endswith(raw_ext):
            filename += raw_ext

    src = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_{filename}")
    dst = src + ".preview.pdf"
    f.save(src)
    try:
        printing.normalize_pdf(
            src, dst,
            paper=opts["paper"],
            auto_rotate=opts["auto_rotate"],
            auto_center=opts["auto_center"],
            scale_mode=opts["scale_mode"],
            scale_percent=opts["scale_percent"],
            pages=opts["pages"],
            margin_mm=opts["margin_mm"],
        )
    finally:
        _remove_files([src])
    return dst, 0


@app.route("/api/preview", methods=["POST"])
def api_preview():
    """返回按当前设置排版后的 PDF, 让网页预览与实际打印一致。

    图片: 用 Pillow 排版成整页 PDF; PDF: 用 pypdf 规范化;
    其它类型返回 reason=raw, 由前端做客户端预览。
    """
    files = [f for f in request.files.getlist("file") if f and f.filename]
    if not files:
        return jsonify(ok=False, error="未选择文件"), 400

    names = [secure_filename(f.filename) or "upload" for f in files]
    _ensure_upload_dir()
    ext = _preview_ext(files, names)

    # ---- Office 文档: 服务端解析 OOXML 渲染成 HTML (无需本机安装 Office) ----
    if ext in office_preview.OFFICE_EXTS:
        f = files[0]
        filename = names[0]
        if ext and not filename.lower().endswith(ext):
            filename += ext
        src = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_{filename}")
        f.save(src)
        try:
            html = office_preview.render_html(src)
            return Response(html, mimetype="text/html")
        except office_preview.OfficePreviewError as exc:
            return jsonify(ok=False, reason="office", error=str(exc)), 200
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            return jsonify(ok=False, reason="office", error=f"Office 预览失败: {exc}"), 200
        finally:
            _remove_files([src])

    if ext != ".pdf" and not all(_is_image_name(n) for n in names):
        return jsonify(ok=False, reason="raw"), 200
    if ext == ".pdf" and not printing.HAVE_PYPDF:
        return jsonify(ok=False, reason="raw"), 200

    composed: str | None = None
    try:
        composed, page_count = _compose_preview_pdf(files, names)
        data = _read_file_bytes(composed)
        return Response(
            data, mimetype="application/pdf",
            headers={"X-Page-Count": str(page_count)},
        )
    except Exception as exc:  # noqa: BLE001 - 预览失败时由前端回退到客户端预览
        traceback.print_exc()
        return jsonify(ok=False, reason="raw", error=str(exc)), 200
    finally:
        if composed:
            _remove_files([composed])


@app.route("/api/preview_pages", methods=["POST"])
def api_preview_pages():
    """把排版后的 PDF 逐页渲染成 PNG 返回 (JSON + base64)。

    移动端浏览器 (iOS Safari / 部分安卓 WebView) 不支持 iframe 内嵌 PDF,
    会显示空白, 因此预览统一改为服务端渲染成图片, 桌面与手机效果一致。
    """
    files = [f for f in request.files.getlist("file") if f and f.filename]
    if not files:
        return jsonify(ok=False, error="未选择文件"), 400

    names = [secure_filename(f.filename) or "upload" for f in files]
    _ensure_upload_dir()
    ext = _preview_ext(files, names)

    if ext != ".pdf" and not all(_is_image_name(n) for n in names):
        return jsonify(ok=False, reason="raw"), 200
    if ext == ".pdf" and not printing.HAVE_PYPDF:
        return jsonify(ok=False, reason="raw"), 200

    composed: str | None = None
    try:
        composed, _ = _compose_preview_pdf(files, names)
        total, pngs = printing.render_pdf_pages(composed)
        return jsonify(
            ok=True,
            page_count=total,
            previewed=len(pngs),
            pages=[base64.b64encode(p).decode("ascii") for p in pngs],
        )
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return jsonify(ok=False, reason="raw", error=str(exc)), 200
    finally:
        if composed:
            _remove_files([composed])


# ---------------------------------------------------------------------------
# 扫描 API
# ---------------------------------------------------------------------------

def _cleanup_scan_tasks() -> None:
    """清理超过 TTL 的扫描任务与其临时文件 (含服务重启后的孤儿目录)。"""
    now = time.time()
    with scan_lock:
        expired = [
            tid for tid, t in scan_tasks.items()
            if now - t.get("created", 0) > SCAN_TASK_TTL
        ]
        for tid in expired:
            scan_tasks.pop(tid, None)
        active = set(scan_tasks)
    for tid in expired:
        d = os.path.join(SCAN_DIR, tid)
        try:
            shutil.rmtree(d, ignore_errors=True)
        except Exception:  # noqa: BLE001
            pass
    # 服务重启后内存任务丢失, 磁盘上可能残留孤儿目录: 按目录修改时间清理
    try:
        for name in os.listdir(SCAN_DIR):
            d = os.path.join(SCAN_DIR, name)
            if name in active or not os.path.isdir(d):
                continue
            try:
                if now - os.path.getmtime(d) > SCAN_TASK_TTL:
                    shutil.rmtree(d, ignore_errors=True)
            except OSError:
                pass
    except OSError:
        pass


def _run_scan(task_id: str, out_dir: str, scanner: str, dpi: int,
              mode: str, fmt: str, export_dir: str = "") -> None:
    """后台线程: 执行一次 WIA 扫描, 更新任务状态。

    勾选「自动导出」时 (export_dir 非空): 扫描结果直接导出到指定目录,
    不保留临时文件; 任务里的 file 指向导出目录中的文件, 仍可下载/预览。
    未勾选时: 保留临时文件供下载。
    """
    try:
        path = scanning.scan_page(scanner, out_dir, dpi=dpi, mode=mode, fmt=fmt)
    except scanning.ScanError as exc:
        with scan_lock:
            task = scan_tasks.get(task_id)
            if task:
                task["state"] = "error"
                task["error"] = str(exc)
        return
    except Exception as exc:  # noqa: BLE001
        with scan_lock:
            task = scan_tasks.get(task_id)
            if task:
                task["state"] = "error"
                task["error"] = f"扫描异常: {exc}"
        return

    ext = os.path.splitext(path)[1].lower()
    export_info = {"enabled": False, "path": "", "ok": False, "error": ""}

    if export_dir:
        # 勾选「自动导出」: 直接导出到指定目录, 随后删除临时文件
        try:
            stamp = time.strftime("%Y%m%d_%H%M%S")
            filename = f"scan_{stamp}_{task_id[:8]}{ext}"
            dst = _export_scan_file(path, export_dir, filename)
            export_info.update(enabled=True, path=export_dir, ok=True, file=dst)
            final_file = dst
        except Exception as exc:  # noqa: BLE001
            _remove_files([path])
            shutil.rmtree(out_dir, ignore_errors=True)
            with scan_lock:
                task = scan_tasks.get(task_id)
                if task:
                    task["state"] = "error"
                    task["error"] = f"导出失败: {exc}"
            return
        # 不保留临时文件
        _remove_files([path])
        shutil.rmtree(out_dir, ignore_errors=True)
    else:
        # 未勾选「自动导出」: 保留临时文件供下载
        final_file = path

    with scan_lock:
        task = scan_tasks.get(task_id)
        if task:
            task["state"] = "done"
            task["file"] = final_file
            task["mime"] = SCAN_MIME.get(ext, "application/octet-stream")
            task["export"] = export_info
            task["direct_export"] = bool(export_dir)


@app.route("/api/scan", methods=["POST"])
def api_scan():
    """提交一次扫描任务, 立即返回 task_id; 前端轮询 /api/scan/<id> 获取结果。"""
    scanner = request.form.get("scanner") or ""
    if not scanner:
        return jsonify(ok=False, error="未选择扫描仪"), 400

    try:
        dpi = int(request.form.get("dpi", "300"))
    except ValueError:
        dpi = 300
    dpi = max(50, min(1200, dpi))

    mode = request.form.get("mode", "color")
    if mode not in scanning.MODE_INTENTS:
        mode = "color"

    fmt = request.form.get("format", "png")
    if fmt not in ("png", "jpg", "pdf", "bmp"):
        fmt = "png"

    # 勾选「自动导出」时: 扫描结果直接导出到指定目录, 不保留临时文件
    export_dir = ""
    cfg = _load_scan_export_config()
    if cfg["enabled"] and cfg["path"]:
        export_dir = _normalize_export_path(cfg["path"])

    _cleanup_scan_tasks()
    task_id = uuid.uuid4().hex
    out_dir = os.path.join(SCAN_DIR, task_id)
    task = {
        "id": task_id, "state": "running", "error": None,
        "file": None, "mime": None, "created": time.time(),
        "scanner": scanner, "dpi": dpi, "mode": mode, "fmt": fmt,
    }
    with scan_lock:
        scan_tasks[task_id] = task

    threading.Thread(
        target=_run_scan,
        args=(task_id, out_dir, scanner, dpi, mode, fmt, export_dir),
        daemon=True,
    ).start()
    return jsonify(ok=True, task_id=task_id)


@app.route("/api/scan/<task_id>")
def api_scan_status(task_id: str):
    with scan_lock:
        task = scan_tasks.get(task_id)
    if not task:
        return jsonify(ok=False, error="扫描任务不存在或已清理"), 404
    return jsonify(
        ok=True,
        id=task_id,
        state=task["state"],
        error=task["error"],
        file=task["file"],
        mime=task["mime"],
        created=task["created"],
        export=task.get("export"),
        direct_export=task.get("direct_export", False),
    )


@app.route("/api/scan/<task_id>/download")
def api_scan_download(task_id: str):
    with scan_lock:
        task = scan_tasks.get(task_id)
    if (
        not task
        or task["state"] != "done"
        or not task["file"]
        or not os.path.isfile(task["file"])
    ):
        return jsonify(ok=False, error="扫描文件不可用"), 404
    ext = os.path.splitext(task["file"])[1]
    download_name = f"scan_{task_id[:8]}{ext}"
    inline = request.args.get("inline", "").lower() in TRUTHY
    return send_file(
        task["file"], mimetype=task["mime"], as_attachment=not inline,
        download_name=download_name,
    )


@app.route("/api/scan_pdf", methods=["POST"])
def api_scan_pdf():
    """把多个扫描页 (task_id) 合并为一个 PDF, 返回可下载的 task_id。"""
    ids = (request.form.get("ids") or "").replace(" ", "").split(",")
    ids = [i for i in ids if i]

    with scan_lock:
        tasks = {i: scan_tasks.get(i) for i in ids}

    paths = []
    for i in ids:
        t = tasks.get(i)
        if not t or t["state"] != "done" or not t["file"]:
            continue
        ext = os.path.splitext(t["file"])[1].lower()
        if ext in (".png", ".jpg", ".jpeg", ".bmp"):
            paths.append(t["file"])
    if not paths:
        return jsonify(ok=False, error="没有可合并的扫描页"), 400

    task_id = uuid.uuid4().hex
    out_dir = os.path.join(SCAN_DIR, task_id)
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, "scans.pdf")
    try:
        scanning.merge_images_pdf(paths, out_path)
    except scanning.ScanError as exc:
        return jsonify(ok=False, error=str(exc)), 500
    except Exception as exc:  # noqa: BLE001
        return jsonify(ok=False, error=f"合并失败: {exc}"), 500

    task = {
        "id": task_id, "state": "done", "error": None,
        "file": out_path, "mime": "application/pdf",
        "created": time.time(), "scanner": "", "dpi": 150,
        "mode": "", "fmt": "pdf",
    }
    with scan_lock:
        scan_tasks[task_id] = task
    return jsonify(ok=True, task_id=task_id)


@app.route("/api/scan_zip", methods=["POST"])
def api_scan_zip():
    """把多个扫描页打包成一个 ZIP 一次返回, 避免浏览器拦截多文件下载。"""
    ids = (request.form.get("ids") or "").replace(" ", "").split(",")
    ids = [i for i in ids if i]

    with scan_lock:
        tasks = {i: scan_tasks.get(i) for i in ids}

    entries = []
    for i in ids:
        t = tasks.get(i)
        if t and t["state"] == "done" and t["file"] and os.path.isfile(t["file"]):
            entries.append(t["file"])
    if not entries:
        return jsonify(ok=False, error="没有可下载的扫描页"), 400

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for n, path in enumerate(entries, 1):
            ext = os.path.splitext(path)[1].lower()
            zf.write(path, arcname="scan_%03d%s" % (n, ext))
    buf.seek(0)
    return send_file(
        buf, mimetype="application/zip", as_attachment=True,
        download_name="scans.zip",
    )


def print_startup_banner(host: str, port: int) -> None:
    ip = local_ip()
    url = f"http://{ip}:{port}"
    line = "=" * 52
    print("\n" + line)
    print("  Winshere Printer 内网共享打印 / 扫描服务已启动")
    print(line)
    print(f"  本机访问 : http://127.0.0.1:{port}")
    print(f"  内网访问 : {url}")
    print("  内网中的手机/平板/电脑用浏览器打开上面的「内网访问」地址即可。")
    print(line)

    # 控制台二维码, 手机扫码直达 (qrcode 可选)
    try:
        import qrcode  # type: ignore

        qr = qrcode.QRCode(border=1)
        qr.add_data(url)
        qr.make(fit=True)
        print("  扫码直达:")
        qr.print_ascii(invert=True)
    except Exception:  # noqa: BLE001
        pass
    print(flush=True)


def main() -> None:
    parser = argparse.ArgumentParser(description="内网共享打印 / 扫描 Web 服务")
    parser.add_argument("--host", default="0.0.0.0", help="监听地址 (默认 0.0.0.0)")
    parser.add_argument("--port", type=int, default=8631, help="监听端口 (默认 8631)")
    args = parser.parse_args()

    print_startup_banner(args.host, args.port)
    # threaded=True 让多个设备可并发上传
    app.run(host=args.host, port=args.port, threaded=True)


if __name__ == "__main__":
    main()













