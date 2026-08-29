"""輸出 tools — 截圖、PDF、儲存 Drawing。"""

from __future__ import annotations

import json
import logging
import os
import shutil
import tempfile
import time
from datetime import datetime
from pathlib import Path

import pythoncom
import win32com.client
from mcp.server.fastmcp import FastMCP

import config
from errors import SWError, ToolError
from sw_connection import SWConnection

logger = logging.getLogger(__name__)

STANDARD_VIEWS = {
    "front":      1,   # swFrontView
    "back":       2,   # swBackView
    "left":       3,   # swLeftView
    "right":      4,   # swRightView
    "top":        5,   # swTopView
    "bottom":     6,   # swBottomView
    "isometric":  7,   # swIsometricView
    "dimetric":   8,   # swDimetricView
    "trimetric":  9,   # swTrimetricView
}

DEFAULT_VIEWS = ["front", "right", "top", "isometric"]

SW_DOC_DRAWING = 3


def validate_views(views: list[str]) -> tuple[list[str], list[str]]:
    """驗證 view 名稱，回傳 (valid, invalid)。"""
    valid = []
    invalid = []
    for v in views:
        name = v.strip().lower()
        if name in STANDARD_VIEWS:
            if name not in valid:
                valid.append(name)
        else:
            invalid.append(v)
    return valid, invalid


SW_SAVE_AS_CURRENT_VERSION = 0
SW_SAVE_WITH_REFERENCES_NO = 0
SW_SAVE_AS_OPTIONS_SILENT = 1
PDF_PRINTER_NAME = "Microsoft Print to PDF"


def _save_as_with_byref_errors(extension, output_path: str, version: int, options: int) -> None:
    """Call SaveAs variants with COM byref error/warning slots."""
    errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)

    try:
        extension.SaveAs3(output_path, version, options, None, None, errors, warnings)
        return
    except TypeError:
        pass

    try:
        extension.SaveAs2(output_path, version, options, None, "", False, errors, warnings)
        return
    except TypeError:
        pass

    extension.SaveAs(output_path, version, options, None, errors, warnings)


def _prop(obj, name):
    value = getattr(obj, name)
    if hasattr(value, "_oleobj_"):
        return value
    return value() if callable(value) else value


def _get_current_sheet_index(drawing) -> int:
    try:
        current_sheet = _prop(drawing, "GetCurrentSheet")
        current_name = _prop(current_sheet, "GetName")
        sheet_names = _prop(drawing, "GetSheetNames")
        for index, name in enumerate(sheet_names, start=1):
            if str(name) == str(current_name):
                return index
    except Exception:
        pass
    return 1


def _print_page_range(current_page: int):
    values = [current_page, current_page]
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I4, values)


def _print_drawing_as_pdf(drawing, pdf_path: str) -> None:
    if Path(pdf_path).suffix.lower() != ".pdf":
        raise SWError(f"PDF 輸出路徑不正確: {pdf_path}")

    old_printer = ""
    try:
        try:
            extension = drawing.Extension
            print_spec = _prop(extension, "GetPrintSpecification")
            if print_spec is None:
                raise SWError("無法取得 SolidWorks 列印設定")
        except Exception as exc:
            raise SWError(f"取得列印設定失敗: {exc}") from exc

        try:
            old_printer = drawing.Printer
        except Exception:
            old_printer = ""

        try:
            drawing.Printer = PDF_PRINTER_NAME
        except Exception as exc:
            raise SWError(f"設定 PDF 印表機失敗: {exc}") from exc

        current_page = _get_current_sheet_index(drawing)
        try:
            print_spec.PrintToFile = True
            print_spec.PrintFile = pdf_path
            print_spec.PrintRange = _print_page_range(current_page)
            print_spec.NumberOfCopies = 1
            print_spec.Collate = True
        except Exception as exc:
            raise SWError(f"設定列印輸出參數失敗: {exc}") from exc

        try:
            ok = extension.PrintOut4(PDF_PRINTER_NAME, pdf_path, print_spec)
        except Exception as exc:
            raise SWError(f"呼叫 PrintOut4 失敗: {exc}") from exc
        if ok is False:
            raise SWError("SolidWorks PrintOut4 回傳 False")

        started = time.monotonic()
        while not os.path.exists(pdf_path) and time.monotonic() - started < 10:
            time.sleep(0.2)

        if not os.path.exists(pdf_path):
            raise SWError(f"已送出 PDF 列印但找不到輸出檔: {pdf_path}")
    finally:
        if old_printer:
            try:
                drawing.Printer = old_printer
            except Exception:
                pass


def register_tools(mcp: FastMCP, sw: SWConnection) -> None:

    @mcp.tool()
    async def capture_drawing(
        resolution: str = "low",
    ) -> str:
        """截取目前 Drawing 畫面，存為 JPEG 回傳檔案路徑。
        resolution: low（800px）/ high（2000px）。
        回傳路徑可用 Read tool 查看截圖。"""
        try:
            result = await sw.execute(
                _capture_drawing,
                resolution,
            )
            return json.dumps(result, ensure_ascii=False)
        except SWError as e:
            raise ToolError(f"capture_drawing 失敗: {e}")

    @mcp.tool()
    async def save_as_pdf(output_path: str | None = None) -> str:
        """將目前的 Drawing 輸出為 PDF。
        output_path: 輸出路徑，預設存到 SMB 共享資料夾。"""
        try:
            result = await sw.execute(_save_as_pdf, output_path)
            return json.dumps(result, ensure_ascii=False)
        except SWError as e:
            raise ToolError(f"save_as_pdf 失敗: {e}")

    @mcp.tool()
    async def save_drawing(file_path: str | None = None) -> str:
        """儲存目前的 Drawing 文件（.slddrw）。
        file_path: 另存路徑，預設覆蓋原檔。"""
        try:
            result = await sw.execute(_save_drawing, file_path)
            return json.dumps(result, ensure_ascii=False)
        except SWError as e:
            raise ToolError(f"save_drawing 失敗: {e}")

    @mcp.tool()
    async def capture_view(
        views: list[str] | None = None,
        doc_name: str | None = None,
        resolution: str = "low",
    ) -> str:
        """從 3D 模型截取多角度標準視圖截圖。
        views: 視圖名稱列表，預設 front/right/top/isometric。
           可用值: front, back, top, bottom, left, right, isometric, dimetric, trimetric。
        doc_name: 文件名稱，預設活動文件。
        resolution: low（800px）/ high（2000px）。
        回傳每個視圖的截圖路徑。"""
        try:
            result = await sw.execute(
                _capture_view,
                views if views is not None else DEFAULT_VIEWS,
                doc_name,
                resolution,
            )
            return json.dumps(result, ensure_ascii=False)
        except SWError as e:
            raise ToolError(f"capture_view 失敗: {e}")


def should_use_base64(output_mode: str, file_size: int, max_size: int) -> bool:
    """判斷截圖應使用 base64 或 SMB。供外部測試呼叫。"""
    if output_mode == "base64":
        return True
    if output_mode == "smb":
        return False
    return file_size <= max_size


JPEG_QUALITY = 85


def _bmp_to_jpeg(bmp_path: str, jpeg_path: str) -> None:
    """將 BMP 轉為 JPEG。"""
    from PIL import Image

    img = Image.open(bmp_path)
    img = img.convert("RGB")
    img.save(jpeg_path, "JPEG", quality=JPEG_QUALITY, optimize=True)


def _server_to_client_path(server_path: str) -> str:
    """將 server 端路徑轉為 client 端可存取的路徑。"""
    if not config.SMB_CLIENT_PATH:
        return server_path
    return server_path.replace(config.SMB_SHARE_PATH, config.SMB_CLIENT_PATH, 1)


def _capture_view(views: list[str], doc_name: str | None, resolution: str) -> dict:
    """COM 操作：多角度 3D 模型截圖。"""
    sw_conn = SWConnection.get_instance()

    # --- 取文件 ---
    if doc_name is None:
        doc = sw_conn.get_active_doc()
    else:
        app = sw_conn.get_app()
        docs = app.GetDocuments
        if docs is None:
            raise SWError(f"找不到文件: {doc_name}")
        found = None
        for d in docs:
            title = d.GetTitle
            path_name = d.GetPathName
            basename = os.path.basename(path_name) if path_name else ""
            if title == doc_name or basename == doc_name:
                found = d
                break
        if found is None:
            raise SWError(f"找不到文件: {doc_name}")
        doc = found
        # SaveBMP 只能截取畫面上的活動文件，需先切換
        app.ActivateDoc(doc.GetTitle)

    # --- 確認非 Drawing ---
    if doc.GetType == SW_DOC_DRAWING:
        raise SWError("capture_view 不適用 Drawing，請用 capture_drawing")

    # --- 驗證 views ---
    valid_views, invalid_views = validate_views(views)
    if not valid_views:
        raise SWError(f"沒有有效的視圖名稱: {views}")

    # --- 文件名稱 ---
    path_name = doc.GetPathName
    if path_name:
        doc_display_name = os.path.basename(path_name)
        name_stem = os.path.splitext(doc_display_name)[0]
    else:
        doc_display_name = doc.GetTitle
        name_stem = doc_display_name.replace(" ", "_")

    width = 800 if resolution == "low" else 2000
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    captures = []
    tmp_dir = tempfile.mkdtemp(prefix="sw_mcp_view_")

    try:
        for view_name in valid_views:
            view_enum = STANDARD_VIEWS[view_name]
            try:
                doc.ShowNamedView2("", view_enum)
                doc.ViewZoomtofit2()

                bmp_path = os.path.join(tmp_dir, f"{view_name}.bmp")
                jpeg_path = os.path.join(tmp_dir, f"{view_name}.jpg")

                doc.SaveBMP(bmp_path, width, 0)

                if not os.path.exists(bmp_path):
                    captures.append({"view": view_name, "error": "SaveBMP 未產生檔案"})
                    continue

                _bmp_to_jpeg(bmp_path, jpeg_path)

                smb_filename = f"{name_stem}_{view_name}_{timestamp}.jpg"
                smb_path = os.path.join(config.SMB_SHARE_PATH, smb_filename)
                os.makedirs(config.SMB_SHARE_PATH, exist_ok=True)
                shutil.copy2(jpeg_path, smb_path)

                client_path = _server_to_client_path(smb_path)
                captures.append({
                    "view": view_name,
                    "path": client_path,
                    "size_bytes": os.path.getsize(smb_path),
                })
            except Exception as e:
                logger.warning("capture_view %s failed: %s", view_name, e)
                captures.append({"view": view_name, "error": str(e)})

        # 還原視角到 isometric
        try:
            doc.ShowNamedView2("", STANDARD_VIEWS["isometric"])
            doc.ViewZoomtofit2()
        except Exception:
            pass

        # 加入無效 view 名稱
        for inv in invalid_views:
            captures.append({"view": inv, "error": f"unknown view: {inv}"})

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    success_count = sum(1 for c in captures if "path" in c)
    if success_count == 0:
        raise SWError("所有視圖截圖都失敗")

    return {
        "doc_name": doc_display_name,
        "total_views": success_count,
        "captures": captures,
    }


def _capture_drawing(resolution: str) -> dict:
    sw_conn = SWConnection.get_instance()
    doc = sw_conn.get_active_doc()

    width = 800 if resolution == "low" else 2000

    tmp_dir = tempfile.mkdtemp(prefix="sw_mcp_")
    bmp_path = os.path.join(tmp_dir, "capture.bmp")
    jpeg_path = os.path.join(tmp_dir, "capture.jpg")

    try:
        doc.SaveBMP(bmp_path, width, 0)

        if not os.path.exists(bmp_path):
            raise SWError("截圖失敗：SaveBMP 未產生檔案")

        _bmp_to_jpeg(bmp_path, jpeg_path)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        title = doc.GetTitle.replace(" ", "_")
        smb_filename = f"{title}_{timestamp}.jpg"
        smb_path = os.path.join(config.SMB_SHARE_PATH, smb_filename)

        os.makedirs(config.SMB_SHARE_PATH, exist_ok=True)
        shutil.copy2(jpeg_path, smb_path)

        client_path = _server_to_client_path(smb_path)

        return {
            "path": client_path,
            "size_bytes": os.path.getsize(smb_path),
            "status": "saved",
        }
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _save_as_pdf(output_path: str | None) -> dict:
    sw_conn = SWConnection.get_instance()
    doc = sw_conn.get_active_doc()

    if output_path is None:
        title = doc.GetTitle.replace(" ", "_")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(
            config.SMB_SHARE_PATH,
            f"{title}_{timestamp}.pdf",
        )

    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    try:
        extension = doc.Extension
        _save_as_with_byref_errors(
            extension,
            output_path,
            SW_SAVE_AS_CURRENT_VERSION,
            SW_SAVE_AS_OPTIONS_SILENT,
        )
    except Exception as exc:
        logger.warning("SaveAs PDF failed, fallback to PrintOut4: %s", exc)
        _print_drawing_as_pdf(doc, output_path)

    if not os.path.exists(output_path):
        raise SWError(f"PDF 輸出失敗: {output_path}")

    return {
        "path": _server_to_client_path(output_path),
        "size_bytes": os.path.getsize(output_path),
        "status": "saved",
    }


def _save_drawing(file_path: str | None) -> dict:
    sw_conn = SWConnection.get_instance()
    doc = sw_conn.get_active_doc()

    if file_path:
        if Path(file_path).suffix.lower() != ".slddrw":
            raise SWError(f"Drawing 儲存路徑不正確: {file_path}")

        extension = doc.Extension
        errors = 0
        warnings = 0
        attempts = [
            lambda: _save_as_with_byref_errors(
                extension,
                file_path,
                SW_SAVE_AS_CURRENT_VERSION,
                SW_SAVE_AS_OPTIONS_SILENT,
            ),
            lambda: extension.SaveAs3(file_path, 0, 1, None, None, errors, warnings),
            lambda: extension.SaveAs2(file_path, 0, 1, None, "", False, errors, warnings),
            lambda: extension.SaveAs(file_path, 0, 1, None, errors, warnings),
            lambda: doc.SaveAs3(file_path, 0, 1),
            lambda: doc.SaveAs2(file_path, 0, True, False),
            lambda: doc.SaveAs(file_path),
        ]

        last_error = None
        for attempt in attempts:
            try:
                result = attempt()
                if result is False:
                    last_error = "SolidWorks returned False"
                    continue
                if os.path.exists(file_path):
                    break
            except Exception as exc:
                last_error = exc
        else:
            raise SWError(f"Drawing 儲存失敗: {file_path}: {last_error}")

        saved_path = file_path
    else:
        doc.Save3(
            SW_SAVE_AS_OPTIONS_SILENT,
            0,
            0,
        )
        saved_path = doc.GetPathName

    return {
        "path": saved_path,
        "status": "saved",
    }
