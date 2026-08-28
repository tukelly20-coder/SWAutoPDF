from __future__ import annotations

import os
import re
import sys
import argparse
import time
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
sys.path.insert(0, str(SRC))

import config  # noqa: E402
from sw_connection import SWConnection  # noqa: E402
from tools.annotation import (  # noqa: E402
    _auto_add_ref_dims,
    _get_drawing_views,
)
from tools.drawing import SW_DRAWING_PAPER_SIZE  # noqa: E402


SW_DOC_PART = 1
SW_DOC_ASSEMBLY = 2
SW_DOC_DRAWING = 3

VIEW_NAME_CANDIDATES = {
    "front": ["*前视", "*前視", "*Front"],
    "top": ["*上视", "*上視", "*Top"],
    "left": ["*左视", "*左視", "*Left"],
    "right": ["*右视", "*右視", "*Right"],
    "isometric": ["*等轴测", "*等角視", "*Isometric"],
}

A4_VIEW_POSITIONS = {
    "front": (0.094, 0.158),
    "top": (0.094, 0.087),
    "left": (0.214, 0.158),
    "isometric": (0.227, 0.087),
}

DEFAULT_VIEW_KEYS = ["front", "top", "left", "isometric"]
DEFAULT_DIM_PROFILE = "semi_auto"
DIM_RULE_PROFILES = {
    # Conservative baseline from the original MCP tool: one main view gets
    # overall extents and simple full-circle diameters.
    "basic": [
        {"view": "left", "phase": "all", "group": "certain", "label": "main_view_overall_and_holes"},
    ],
    # Semi-auto keeps dimensions rule-based: each orthographic view gets its
    # own overall extents, then only simple full-circle diameters are added.
    "semi_auto": [
        {"view": "front", "phase": "bbox", "group": "certain", "label": "overall_width_height"},
        {"view": "top", "phase": "bbox", "group": "certain", "label": "overall_width_depth"},
        {"view": "left", "phase": "bbox", "group": "certain", "label": "overall_depth_height"},
        {"view": "front", "phase": "circles", "group": "certain", "label": "visible_hole_diameters"},
        {"view": "top", "phase": "circles", "group": "certain", "label": "visible_hole_diameters"},
        {"view": "left", "phase": "circles", "group": "certain", "label": "visible_hole_diameters"},
        {"view": "front", "phase": "hole_locations", "group": "inferred", "label": "hole_center_locations"},
        {"view": "top", "phase": "hole_locations", "group": "inferred", "label": "hole_center_locations"},
    ],
}
DEFAULT_DIM_OFFSET_MM = 8.0
ISO_SCALE_MULTIPLIER = 1.25
SW_ALIGN_VIEW_HORIZONTAL_CENTER = 2
SW_ALIGN_VIEW_VERTICAL_CENTER = 3
PDF_PRINTER_NAME = "Microsoft Print to PDF"
RENDER_WAIT_SECONDS_AFTER_SHADING = 2.5

# SolidWorks "Shaded With Edges" / "边线上色".
# Different COM surfaces expose slightly different enum values, so try the
# likely values first and keep shaded as a final visual fallback.
SW_SHADED = 3
SW_SHADED_EDGES = 7
SW_DRAWINGS_DEFAULT_DISPLAY_TYPE_HLR_EDGES_WHEN_SHADED = 207
SHADED_WITH_EDGES_DISPLAY_MODES = [SW_SHADED, SW_SHADED_EDGES]
FAST_DIM_DISPLAY_MODES = [6, 1]


class AppProxy:
    def __init__(self, app, active_doc):
        self._app = app
        self._active_doc = active_doc

    @property
    def ActiveDoc(self):
        return self._active_doc

    def __getattr__(self, name):
        return getattr(self._app, name)


def _prop(obj, name: str):
    value = getattr(obj, name)
    if hasattr(value, "_oleobj_"):
        return value
    return value() if callable(value) else value


def _clean_file_stem(name: str) -> str:
    stem = Path(name).stem or "solidworks_drawing"
    stem = re.sub(r'[\\/:*?"<>|]+', "_", stem)
    return stem.strip(" ._") or "solidworks_drawing"


def _source_output_dir(source_path: str) -> str:
    if not source_path:
        raise RuntimeError(
            "File dang mo chua co duong dan tren disk. Hay save file Part/Assembly truoc roi chay Auto Dim."
        )
    output_dir = os.path.dirname(os.path.abspath(source_path))
    if not output_dir:
        raise RuntimeError(
            "File dang mo chua co duong dan tren disk. Hay save file Part/Assembly truoc roi chay Auto Dim."
        )
    return output_dir


def _source_drawing_path(source_path: str, name_stem: str) -> str:
    return os.path.join(_source_output_dir(source_path), f"{name_stem}.SLDDRW")


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("source_path", nargs="?", default="")
    parser.add_argument("doc_type", nargs="?", type=int, default=0)
    parser.add_argument("source_title", nargs="?", default="")
    parser.add_argument(
        "--dim-profile",
        choices=sorted(DIM_RULE_PROFILES),
        default=os.getenv("MACRO_DIM_PROFILE", DEFAULT_DIM_PROFILE),
        help="Dimension rule profile: basic or semi_auto",
    )
    return parser.parse_args()


def _drawing_template(app) -> str:
    if config.TEMPLATE_PATH and os.path.exists(config.TEMPLATE_PATH):
        return config.TEMPLATE_PATH

    paper_size = config.DEFAULT_PAPER_SIZE.upper()
    paper_enum = SW_DRAWING_PAPER_SIZE.get(paper_size, SW_DRAWING_PAPER_SIZE["A3"])
    try:
        template = app.GetDocumentTemplate(SW_DOC_DRAWING, paper_enum, 0, 0)
    except Exception:
        template = ""

    if template and os.path.exists(template):
        return template

    raise RuntimeError(
        "Khong tim thay drawing template. Hay sua SW_MCP_TEMPLATE trong file .env "
        "thanh duong dan file .drwdot cua SolidWorks."
    )


def _get_active_doc(app):
    try:
        return app.ActiveDoc
    except Exception:
        pass

    try:
        import win32com.client

        late_app = win32com.client.Dispatch("SldWorks.Application")
        return late_app.ActiveDoc
    except Exception as exc:
        raise RuntimeError(f"Khong doc duoc ActiveDoc tu SolidWorks: {exc}") from exc


def _drawing_has_model_views(drawing) -> bool:
    try:
        feat = drawing.FirstFeature
        while feat is not None:
            type_name = feat.GetTypeName2
            if type_name in ("AbsoluteView", "UnfoldedView"):
                return True
            try:
                sub = feat.GetFirstSubFeature()
                while sub is not None:
                    if sub.GetTypeName2 in ("AbsoluteView", "UnfoldedView"):
                        return True
                    sub = sub.GetNextSubFeature()
            except Exception:
                pass
            feat = feat.GetNextFeature
    except Exception:
        return False
    return False


def _model_bbox_mm(doc) -> tuple[float, float, float] | None:
    for method_name in ("GetPartBox", "GetBox"):
        method = getattr(doc, method_name, None)
        if method is None:
            continue
        box = None
        for args in ((True,), (False,), (False, False), (True, False), ()):
            try:
                box = method(*args)
                break
            except Exception:
                box = None
        if box and len(box) >= 6:
            return (
                abs(float(box[3]) - float(box[0])) * 1000.0,
                abs(float(box[4]) - float(box[1])) * 1000.0,
                abs(float(box[5]) - float(box[2])) * 1000.0,
            )
    return None


def _ortho_scale_denominator(source_doc_obj) -> float:
    bbox = _model_bbox_mm(source_doc_obj) if source_doc_obj is not None else None
    max_dim = max(bbox) if bbox else 180.0
    if max_dim <= 95:
        return 1.0
    if max_dim <= 150:
        return 1.5
    if max_dim <= 230:
        return 2.0
    if max_dim <= 330:
        return 2.5
    return 3.0


def _view_name(view) -> str:
    for attr in ("GetName2", "Name"):
        try:
            value = getattr(view, attr)
            value = value() if callable(value) else value
            if value:
                return str(value)
        except Exception:
            pass
    return ""


def _select_view(drawing, view, fallback_name: str = "") -> bool:
    for attempt in (
        lambda: view.Select(False),
        lambda: view.Select2(False, 0),
        lambda: drawing.Extension.SelectByID2(
            fallback_name or _view_name(view),
            "DRAWINGVIEW",
            0,
            0,
            0,
            False,
            0,
            None,
            0,
        ),
    ):
        try:
            if attempt() is not False:
                return True
        except Exception:
            pass
    return False


def _align_view(child_view, parent_view, align_type: int) -> bool:
    for attempt in (
        lambda: child_view.AlignWithView(align_type, parent_view),
        lambda: child_view.AlignWithView(align_type, _view_name(parent_view)),
    ):
        try:
            if attempt() is not False:
                return True
        except Exception:
            pass
    return False


def _create_drawing_doc(app, template_path: str):
    paper_enum = SW_DRAWING_PAPER_SIZE.get(
        config.DEFAULT_PAPER_SIZE.upper(),
        SW_DRAWING_PAPER_SIZE["A4"],
    )
    try:
        return app.NewDocument(template_path, paper_enum, 0, 0)
    except Exception as exc:
        print(f"NewDocument failed, trying fallback: {exc}")
        try:
            return app.INewDocument2(template_path, paper_enum, 0, 0)
        except Exception:
            import win32com.client

            late_app = win32com.client.Dispatch("SldWorks.Application")
            return late_app.NewDocument(template_path, paper_enum, 0, 0)


def _insert_views_with_fallback(drawing, source_doc: str, source_doc_obj=None) -> dict:
    ortho_scale = _ortho_scale_denominator(source_doc_obj)
    iso_scale = max(ortho_scale * ISO_SCALE_MULTIPLIER, 1.5)
    print(
        f"[INFO] Dang chen 4 view layout A4 co rang buoc doi齐, scale ortho 1:{ortho_scale:g}, "
        f"iso 1:{iso_scale:g}..."
    )

    inserted = []
    view_objects = []

    def insert_named_view(view_key: str, scale: float):
        position = A4_VIEW_POSITIONS[view_key]
        last_error = None
        for sw_view_name in VIEW_NAME_CANDIDATES[view_key]:
            try:
                new_view = drawing.CreateDrawViewFromModelView3(
                    source_doc,
                    sw_view_name,
                    position[0],
                    position[1],
                    0,
                )
                if new_view is not None:
                    _set_fast_dimension_display(new_view)
                    try:
                        new_view.ScaleRatio = (1.0, scale)
                    except Exception:
                        try:
                            new_view.ScaleDecimal = 1.0 / scale
                        except Exception:
                            pass
                    return new_view, sw_view_name
            except Exception as exc:
                last_error = exc
        print(f"[WARN] Khong chen duoc {view_key}: {last_error}")
        return None, ""

    front_view, front_sw_name = insert_named_view("front", ortho_scale)
    if front_view is None:
        raise RuntimeError("Khong chen duoc front view")
    front_name = _view_name(front_view)
    inserted.append({"view": "front", "sw_view": front_sw_name, "name": front_name, "aligned_to": None})
    view_objects.append(front_view)

    for view_key, align_type in (
        ("top", SW_ALIGN_VIEW_VERTICAL_CENTER),
        ("left", SW_ALIGN_VIEW_HORIZONTAL_CENTER),
    ):
        position = A4_VIEW_POSITIONS[view_key]
        view = None
        used_name = "projected"
        if _select_view(drawing, front_view, front_name):
            try:
                view = drawing.CreateUnfoldedViewAt3(position[0], position[1], 0, False)
            except Exception as exc:
                print(f"[WARN] Projected view {view_key} that bai: {exc}")

        if view is None:
            view, used_name = insert_named_view(view_key, ortho_scale)
            if view is not None and not _align_view(view, front_view, align_type):
                print(f"[WARN] Chen duoc {view_key} nhung khong tao duoc rang buoc doi齐")

        if view is None:
            continue
        _set_fast_dimension_display(view)
        try:
            view.ScaleRatio = (1.0, ortho_scale)
        except Exception:
            try:
                view.ScaleDecimal = 1.0 / ortho_scale
            except Exception:
                pass
        _align_view(view, front_view, align_type)
        inserted.append({"view": view_key, "sw_view": used_name, "name": _view_name(view), "aligned_to": "front"})
        view_objects.append(view)

    iso_view, iso_sw_name = insert_named_view("isometric", iso_scale)
    if iso_view is not None:
        inserted.append({"view": "isometric", "sw_view": iso_sw_name, "name": _view_name(iso_view), "aligned_to": None})
        view_objects.append(iso_view)

    try:
        drawing.ViewZoomtofit2()
    except Exception:
        pass

    if not inserted:
        raise RuntimeError("Khong chen duoc view nao vao drawing")

    try:
        drawing_views = _get_drawing_views(drawing)
        for index, item in enumerate(inserted):
            if not item.get("name") and index < len(drawing_views):
                item["name"] = drawing_views[index][0]
    except Exception:
        pass

    return {
        "status": "inserted",
        "method": "front_by_model_view__top_left_by_projected_aligned_view",
        "views": inserted,
        "view_objects": view_objects,
    }


def _view_log(views: dict) -> dict:
    return {key: value for key, value in views.items() if key != "view_objects"}


def _set_shaded_with_edges(view) -> bool:
    # SolidWorks API notes: shaded-with-edges is swSHADED plus the global
    # drawing preference that displays HLR edges when views are shaded.
    for display_mode in SHADED_WITH_EDGES_DISPLAY_MODES:
        changed = False
        attempts = [
            lambda: view.SetDisplayMode3(False, display_mode, False, False),
            lambda: view.SetDisplayMode3(False, display_mode, False, True),
            lambda: view.SetDisplayMode3(False, display_mode, True, True),
            lambda: setattr(view, "DisplayMode", display_mode),
        ]
        for attempt in attempts:
            try:
                result = attempt()
                if result is not False:
                    changed = True
            except Exception:
                pass
        if changed:
            return True

    try:
        view.DisplayMode = SHADED_WITH_EDGES_DISPLAY_MODES[0]
        return True
    except Exception:
        print("[WARN] Khong set duoc display style 边线上色 cho mot view")
        return False


def _enable_shaded_edges(app) -> None:
    try:
        app.SetUserPreferenceToggle(
            SW_DRAWINGS_DEFAULT_DISPLAY_TYPE_HLR_EDGES_WHEN_SHADED,
            True,
        )
    except Exception as exc:
        print(f"[WARN] Khong bat duoc preference shaded-with-edges: {exc}")


def _set_fast_dimension_display(view) -> bool:
    for display_mode in FAST_DIM_DISPLAY_MODES:
        try:
            result = view.SetDisplayMode3(False, display_mode, False, False)
            if result is not False:
                return True
        except Exception:
            pass
    return False


def _set_all_views_shaded_with_edges(drawing) -> int:
    count = 0
    try:
        view = _prop(drawing, "GetFirstView")
        if view is not None:
            view = _prop(view, "GetNextView")
        while view is not None:
            if _set_shaded_with_edges(view):
                count += 1
            view = _prop(view, "GetNextView")
        if count:
            return count
    except Exception:
        pass

    try:
        feat = drawing.FirstFeature
        while feat is not None:
            try:
                sub = feat.GetFirstSubFeature()
                while sub is not None:
                    if sub.GetTypeName2 in ("AbsoluteView", "UnfoldedView"):
                        view_obj = sub.GetSpecificFeature2()
                        if view_obj is not None and _set_shaded_with_edges(view_obj):
                            count += 1
                    sub = sub.GetNextSubFeature()
            except Exception:
                pass
            feat = feat.GetNextFeature
    except Exception as exc:
        print(f"[WARN] Khong duyet duoc tat ca view de set 边线上色: {exc}")
    return count


def _rebuild_and_redraw(app, drawing) -> None:
    for action in [
        lambda: drawing.EditRebuild3(),
        lambda: drawing.ForceRebuild3(False),
        lambda: drawing.GraphicsRedraw2(),
        lambda: app.GraphicsRedraw2(),
    ]:
        try:
            action()
        except Exception:
            pass


def _wait_for_shaded_render(app, drawing, seconds: float = RENDER_WAIT_SECONDS_AFTER_SHADING) -> None:
    deadline = time.monotonic() + max(0.0, seconds)
    while time.monotonic() < deadline:
        _rebuild_and_redraw(app, drawing)
        time.sleep(0.25)


def _clear_selection(drawing) -> None:
    try:
        drawing.ClearSelection2(True)
    except Exception:
        try:
            drawing.ClearSelection()
        except Exception:
            pass


def _dim_rules_for_views(
    inserted_views: list[dict],
    profile: str = DEFAULT_DIM_PROFILE,
) -> list[dict]:
    views_by_key = {item.get("view"): item for item in inserted_views}
    rules = []
    for rule in DIM_RULE_PROFILES.get(profile, DIM_RULE_PROFILES[DEFAULT_DIM_PROFILE]):
        view = views_by_key.get(rule["view"])
        if not view:
            continue
        view_name = view.get("name") or ""
        if not view_name:
            continue
        rules.append({**rule, "name": view_name})
    return rules


def _auto_dim_selected_views(
    inserted_views: list[dict],
    profile: str = DEFAULT_DIM_PROFILE,
) -> dict:
    total = 0
    details = []
    rules = _dim_rules_for_views(inserted_views, profile)
    for rule in rules:
        phase = rule["phase"]
        view_name = rule["name"]
        result = _auto_add_ref_dims(view_name, phase, DEFAULT_DIM_OFFSET_MM)
        details.append({
            "view": rule["view"],
            "name": view_name,
            "phase": phase,
            "group": rule["group"],
            "label": rule["label"],
            "result": result,
        })
        if result.get("status") == "done":
            total += int(result.get("dimensions_added", 0))

    if details:
        return {
            "status": "done",
            "profile": profile,
            "dimensions_added": total,
            "details": details,
        }

    # Fallback for SolidWorks versions that do not expose IView.Name cleanly.
    return _auto_add_ref_dims(None, "bbox", DEFAULT_DIM_OFFSET_MM)


def _save_drawing_as_slddrw(drawing, drawing_path: str) -> None:
    if Path(drawing_path).suffix.lower() != ".slddrw":
        raise RuntimeError(f"Chi duoc SaveAs cho file .slddrw, khong SaveAs PDF: {drawing_path}")

    errors = 0
    warnings = 0
    extension = drawing.Extension

    attempts = [
        lambda: extension.SaveAs3(drawing_path, 0, 1, None, None, errors, warnings),
        lambda: extension.SaveAs2(drawing_path, 0, 1, None, "", False, errors, warnings),
        lambda: extension.SaveAs(drawing_path, 0, 1, None, errors, warnings),
        lambda: drawing.SaveAs3(drawing_path, 0, 1),
        lambda: drawing.SaveAs2(drawing_path, 0, True, False),
        lambda: drawing.SaveAs(drawing_path),
    ]

    last_error = None
    for attempt in attempts:
        try:
            result = attempt()
            if result is False:
                last_error = "SolidWorks returned False"
                continue
            if os.path.exists(drawing_path):
                return
        except Exception as exc:
            last_error = exc

    raise RuntimeError(f"Khong luu duoc file {drawing_path}: {last_error}")


def _get_current_sheet_index(drawing) -> int:
    try:
        current_sheet = _prop(drawing, "GetCurrentSheet")
        current_sheet_name = _prop(current_sheet, "GetName")
        sheet_names = _prop(drawing, "GetSheetNames")
    except Exception:
        return 1

    try:
        for index, sheet_name in enumerate(sheet_names, start=1):
            if str(sheet_name) == str(current_sheet_name):
                return index
    except Exception:
        pass

    return 1


def _next_version_path(output_path: str) -> str:
    if not os.path.exists(output_path):
        return output_path

    folder = os.path.dirname(output_path)
    stem = Path(output_path).stem
    suffix = Path(output_path).suffix
    version = 2
    while True:
        candidate = os.path.join(folder, f"{stem}_V{version}{suffix}")
        if not os.path.exists(candidate):
            return candidate
        version += 1


def _print_page_range(current_page: int):
    values = [current_page, current_page]
    try:
        import pythoncom
        import win32com.client

        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I4, values)
    except Exception:
        return values


def _print_drawing_as_pdf(drawing, pdf_path: str) -> str:
    if Path(pdf_path).suffix.lower() != ".pdf":
        raise RuntimeError(f"Duong dan xuat PDF khong hop le: {pdf_path}")

    pdf_path = _next_version_path(pdf_path)
    os.makedirs(os.path.dirname(pdf_path), exist_ok=True)

    old_printer = ""
    try:
        print_spec = _prop(drawing.Extension, "GetPrintSpecification")
        if print_spec is None:
            raise RuntimeError("Khong lay duoc cau hinh in cua SolidWorks")

        try:
            old_printer = drawing.Printer
        except Exception:
            old_printer = ""

        drawing.Printer = PDF_PRINTER_NAME

        current_page = _get_current_sheet_index(drawing)
        print_spec.PrintToFile = True
        print_spec.PrintFile = pdf_path
        print_spec.PrintRange = _print_page_range(current_page)
        print_spec.NumberOfCopies = 1
        print_spec.Collate = True

        print(f"[INFO] Dang PRINT PDF bang {PDF_PRINTER_NAME}: {pdf_path}")
        ok = drawing.Extension.PrintOut4(PDF_PRINTER_NAME, pdf_path, print_spec)
        if ok is False:
            raise RuntimeError("SolidWorks PrintOut4 returned False")

        wait_start = time.monotonic()
        while not os.path.exists(pdf_path) and time.monotonic() - wait_start < 10:
            time.sleep(0.2)

        if not os.path.exists(pdf_path):
            raise RuntimeError(
                "Da gui lenh in PDF nhung chua thay file duoc tao. "
                f"Neu Microsoft Print to PDF hien hop thoai Save, hay chon dung duong dan nay: {pdf_path}"
            )

        return pdf_path
    finally:
        if old_printer:
            try:
                drawing.Printer = old_printer
            except Exception:
                pass


def _save_outputs(drawing, drawing_path: str, pdf_path: str) -> str:
    os.makedirs(os.path.dirname(drawing_path), exist_ok=True)
    _save_drawing_as_slddrw(drawing, drawing_path)
    return _print_drawing_as_pdf(drawing, pdf_path)


def _byref_int(value: int = 0):
    try:
        import pythoncom
        import win32com.client

        return win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, value)
    except Exception:
        return value


def _activate_document(app, title: str):
    errors = _byref_int()
    attempts = [
        lambda: app.ActivateDoc3(title, False, 0, errors),
        lambda: app.ActivateDoc2(title, False, errors),
        lambda: app.ActivateDoc(title),
    ]
    last_error = None
    for attempt in attempts:
        try:
            doc = attempt()
            if doc is not None:
                return doc
        except Exception as exc:
            last_error = exc
    if last_error is not None:
        raise last_error
    return None


def _open_doc7(app, file_path: str):
    spec = app.GetOpenDocSpec(file_path)
    if spec is None:
        raise RuntimeError("GetOpenDocSpec returned None")

    for name, value in (
        ("Silent", True),
        ("ReadOnly", False),
        ("ViewOnly", False),
    ):
        try:
            setattr(spec, name, value)
        except Exception:
            pass

    return app.OpenDoc7(spec)


def _open_existing_drawing(app, drawing_path: str):
    drawing_title = os.path.basename(drawing_path)
    try:
        opened = app.GetOpenDocumentByName(drawing_path)
        if opened is not None:
            try:
                _activate_document(app, drawing_title)
            except Exception:
                pass
            return opened
    except Exception:
        pass

    errors = _byref_int()
    warnings = _byref_int()
    attempts = [
        ("OpenDoc7", lambda: _open_doc7(app, drawing_path)),
        lambda: app.OpenDoc6(drawing_path, SW_DOC_DRAWING, 1, "", errors, warnings),
    ]

    last_error = None
    for item in attempts:
        if isinstance(item, tuple):
            label, attempt = item
        else:
            label, attempt = "OpenDoc6", item
        try:
            opened = attempt()
            if opened is None:
                try:
                    opened = app.ActiveDoc
                except Exception:
                    opened = None
            if opened is not None:
                try:
                    _activate_document(app, drawing_title)
                except Exception:
                    pass
                return opened
        except Exception as exc:
            last_error = exc
            print(f"[WARN] Mo drawing bang {label} that bai: {exc}")

    try:
        _activate_document(app, drawing_title)
        return app.ActiveDoc
    except Exception:
        pass

    # Some SolidWorks installations expose OpenDoc6 but reject the pywin32
    # call signature. Let Windows pass the existing file to SolidWorks as a
    # last resort; the caller still stops immediately after this function.
    try:
        os.startfile(drawing_path)
        print("[INFO] COM khong mo duoc, da yeu cau Windows mo drawing bang ung dung mac dinh.")
        return None
    except (AttributeError, OSError) as exc:
        last_error = exc

    raise RuntimeError(f"Khong mo duoc drawing da ton tai {drawing_path}: {last_error}")


def main() -> int:
    args = _parse_args()
    sw = SWConnection()
    sw.start()

    try:
        app = sw.get_app()
        source_doc_obj = None
        if args.source_path:
            doc_type = args.doc_type
            source_path = args.source_path
            source_title = args.source_title or os.path.basename(source_path)
            try:
                source_doc_obj = app.ActivateDoc2(source_title, False, 0)
            except Exception:
                try:
                    source_doc_obj = app.ActivateDoc(source_title)
                except Exception:
                    pass
            if source_doc_obj is None:
                try:
                    source_doc_obj = app.GetOpenDocumentByName(source_path)
                except Exception:
                    source_doc_obj = None
            if source_doc_obj is not None:
                try:
                    source_path = _prop(source_doc_obj, "GetPathName") or source_path
                except Exception:
                    pass
                try:
                    source_title = _prop(source_doc_obj, "GetTitle") or source_title
                except Exception:
                    pass
        else:
            active_doc = _get_active_doc(app)
            if active_doc is None:
                raise RuntimeError("Chua co file nao dang mo trong SolidWorks")

            source_doc_obj = active_doc
            doc_type = _prop(active_doc, "GetType")
            source_path = _prop(active_doc, "GetPathName")
            source_title = _prop(active_doc, "GetTitle")

        if doc_type in (SW_DOC_PART, SW_DOC_ASSEMBLY):
            source_doc = source_path or source_title
            if not source_doc:
                raise RuntimeError("Khong lay duoc ten file part/assembly dang mo")

            name_stem = _clean_file_stem(source_path or source_title)
            drawing_path = _source_drawing_path(source_path, name_stem)
            if os.path.exists(drawing_path):
                print(f"[INFO] Da co drawing cung ten: {drawing_path}")
                print("[INFO] Chi mo file SLDDRW co san, khong dim, khong in PDF, khong tao moi.")
                _open_existing_drawing(app, drawing_path)
                print(f"[OK] Da mo drawing: {drawing_path}")
                print("[DONE] Hoan tat.")
                return 0

            template_path = _drawing_template(app)
            print(f"[INFO] Dang tao drawing tu: {source_doc}")
            print(f"[INFO] Drawing template: {template_path}")

            drawing = _create_drawing_doc(app, template_path)
            if drawing is None:
                raise RuntimeError(f"Tao drawing that bai voi template: {template_path}")
            sw._sw_app = AppProxy(app, drawing)
            print(f"[OK] Drawing da tao: {_prop(drawing, 'GetTitle')}")

            views = _insert_views_with_fallback(drawing, source_doc, source_doc_obj)
            view_objects = views["view_objects"]
            print(f"[OK] Da chen view: {_view_log(views)}")

        elif doc_type == SW_DOC_DRAWING:
            drawing_title = source_path or source_title
            name_stem = _clean_file_stem(drawing_title)
            drawing = _get_active_doc(app)
            sw._sw_app = AppProxy(app, drawing)
            view_objects = []
            views = {"views": []}
            print(f"[INFO] Dang auto dim drawing hien tai: {drawing_title}")

        else:
            raise RuntimeError(f"Loai document khong ho tro: {doc_type}")

        print("[INFO] Dang auto dim reference... buoc nay co the mat vai giay")
        started = time.perf_counter()
        dims = _auto_dim_selected_views(views.get("views", []), args.dim_profile)
        print(f"[INFO] Auto dim reference xong sau {time.perf_counter() - started:.1f}s")
        if dims.get("status") != "done":
            raise RuntimeError(f"Auto dim that bai: {dims}")

        print(f"[OK] Da them {dims.get('dimensions_added', 0)} kich thuoc")
        for detail in dims.get("details", []):
            result = detail.get("result") or {}
            print(
                "[INFO] DIM rule "
                f"{detail.get('view')}:{detail.get('phase')} "
                f"added={result.get('dimensions_added', 0)} "
                f"status={result.get('status')}"
            )

        print("[INFO] Dang chuyen tat ca view sang 边线上色...")
        _enable_shaded_edges(app)
        shaded_count = 0
        for view_obj in view_objects:
            if _set_shaded_with_edges(view_obj):
                shaded_count += 1
        if shaded_count == 0:
            shaded_count = _set_all_views_shaded_with_edges(drawing)
        _clear_selection(drawing)
        _rebuild_and_redraw(app, drawing)
        print(f"[OK] Da set 边线上色 cho {shaded_count} view")
        print(f"[INFO] Cho SolidWorks render mau {RENDER_WAIT_SECONDS_AFTER_SHADING:.1f}s truoc khi in PDF...")
        _wait_for_shaded_render(app, drawing)

        output_dir = _source_output_dir(source_path)
        print(f"[INFO] Ket qua se luu cung thu muc voi file goc: {output_dir}")

        drawing_path = os.path.join(output_dir, f"{name_stem}.SLDDRW")
        pdf_path = os.path.join(output_dir, f"{name_stem}.pdf")

        current_drawing = SWConnection.get_instance().get_app().ActiveDoc
        pdf_path = _save_outputs(current_drawing, drawing_path, pdf_path)

        print(f"[OK] Drawing: {drawing_path}")
        print(f"[OK] PDF: {pdf_path}")
        print("[DONE] Hoan tat.")
        return 0

    except Exception as exc:
        print(f"[ERROR] {exc}")
        return 1
    finally:
        sw.shutdown()


if __name__ == "__main__":
    raise SystemExit(main())
