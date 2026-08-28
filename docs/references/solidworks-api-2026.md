# SOLIDWORKS API 2026 Reference Map

Source: https://help.solidworks.com/2026/English/api/sldworksapiprogguide/Welcome.htm

Captured for this project on 2026-08-28.

This file is a project-local map to the official SOLIDWORKS 2026 API Help. It
does not mirror the full web help. Use it as the first stop when changing the
COM automation in `src/tools/`, especially drawing generation, annotation,
BOM/balloons, export, and assembly traversal.

## Project Fit

The repo drives SOLIDWORKS through pywin32 COM, mostly via late binding. The
official 2026 API pages are useful for method signatures, enum names, interface
ownership, and availability notes, but code changes should still respect the
pywin32 behavior already verified in this repo:

- Some members exposed as methods in documentation behave as properties in
  pywin32, and the reverse can happen.
- Drawing APIs may be documented on `IDrawingDoc`, but the active COM object is
  often reached as `IModelDoc2`.
- SOLIDWORKS length coordinates passed to COM are generally meters. Tool-facing
  arguments in this repo are usually millimeters and converted internally.
- Prefer existing helper patterns such as `_safe_get`, `_com_get`,
  `_com_prop_or_method`, `_get_drawing_views`, and the worker-thread dispatch in
  `SWConnection`.

## Official Entry Points

- Programming guide:
  https://help.solidworks.com/2026/English/api/sldworksapiprogguide/Welcome.htm
- API reference root:
  https://help.solidworks.com/2026/English/api/sldworksapi/Welcome.htm
- IDrawingDoc members:
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc_members.html
- IModelDoc2 members:
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2_members.html
- IModelDocExtension members:
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension_members.html
- `IModelDocExtension.RenameDocument`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~RenameDocument.html
- IView members:
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView_members.html
- IAssemblyDoc members:
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IAssemblyDoc_members.html

## Drawing Creation And Views

Relevant code:

- `src/tools/drawing.py`
- `docs/plans/*view*`
- `kellynote.md`

Key official pages:

- `IDrawingDoc.Create1stAngleViews2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~Create1stAngleViews2.html
- `IDrawingDoc.Create3rdAngleViews2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~Create3rdAngleViews2.html
- `IDrawingDoc.CreateDrawViewFromModelView`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~CreateDrawViewFromModelView.html
- `IDrawingDoc.CreateDrawViewFromModelView3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~CreateDrawViewFromModelView3.html
- `IDrawingDoc.CreateSectionViewAt5`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~CreateSectionViewAt5.html
- `IDrawingDoc.CreateDetailViewAt4`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~CreateDetailViewAt4.html
- `IView.SetDisplayMode3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~SetDisplayMode3.html

Implementation notes:

- Keep `insert_standard_views_aligned` on `Create1stAngleViews2` for first-angle
  projected/aligned views.
- Keep independent view insertion on `CreateDrawViewFromModelView3` when custom
  placement, scale, or view choice matters more than projection linkage.
- Localized named views vary by SOLIDWORKS language. Keep candidate lists for
  Chinese and English view names.
- For Kelly's macro flow, `Top` and `Left` must be projected/aligned from
  `Front`; placing independent views at matching coordinates is not enough.

## Drawing View Traversal And Visible Geometry

Relevant code:

- `src/tools/annotation.py`
- `docs/phase1a-auto-reference-dimensions.md`

Key official pages:

- `IView.GetVisibleComponents`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~GetVisibleComponents.html
- `IView.GetVisibleEntities2`
  https://help.solidworks.com/2026/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~GetVisibleEntities2.html
- `IView.GetOutline`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~GetOutline.html
- `IView.SelectEntity`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~SelectEntity.html
- `IEdge.GetCurve`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetCurve.html
- `IEdge.GetStartVertex`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetStartVertex.html
- `IEdge.GetEndVertex`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetEndVertex.html
- `ICurve.LineParams`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ICurve~LineParams.html
- `ICurve.CircleParams`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ICurve~CircleParams.html

Implementation notes:

- The repo already confirmed that `IDrawingDoc.GetFirstView` is unreliable from
  pywin32 in this environment. Continue traversing the feature tree:
  `FirstFeature -> DrSheet -> sub-features -> GetSpecificFeature2`.
- `GetVisibleEntities2` needs a component object from `GetVisibleComponents`;
  passing `None` can fail with a type mismatch.
- `ModelToViewTransform` can return `None`. Current dimension placement uses
  `IView.GetOutline` plus model-space relative geometry.
- For auto reference dimensions, keep the conservative baseline from
  `kellynote.md`: bounding-box dimensions plus full-circle diameters.

## Dimensions And Model Annotations

Relevant code:

- `src/tools/annotation.py`
- `docs/phase1a-auto-reference-dimensions.md`

Key official pages:

- `IModelDocExtension.InsertModelAnnotations3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~InsertModelAnnotations3.html
- Insert model annotations example, VBA:
  https://help.solidworks.com/2026/English/api/sldworksapi/Insert_Model_Annotations_Example_VB.htm
- Insert model annotations example, VB.NET:
  https://help.solidworks.com/2026/English/api/sldworksapi/Insert_Model_Annotations_Example_VBNET.htm
- `IModelDocExtension.AddDimension`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~AddDimension.html
- `IModelDoc2.AddDimension2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~AddDimension2.html
- `IModelDoc2.AddHorizontalDimension2`
  https://help.solidworks.com/2023/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~AddHorizontalDimension2.html
- `IModelDoc2.AddVerticalDimension2`
  https://help.solidworks.com/2023/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~AddVerticalDimension2.html
- `IDisplayDimension.SetPrecision3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDisplayDimension~SetPrecision3.html
- `IDisplayDimension.SetUnits2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDisplayDimension~SetUnits2.html

Implementation notes:

- `InsertModelAnnotations3` is useful for parametric/model dimensions, but this
  project should not call it by default in Kelly's macro path because imported
  sketch/model dimensions can land in poor positions.
- When adding reference dimensions, select drawing-view entities first, then add
  the dimension through `IModelDocExtension.AddDimension`; keep `AddDimension2`
  as a fallback.
- For hole center location dimensions, prefer selecting the visible circle edge
  and bbox reference edge, then call `AddHorizontalDimension2` or
  `AddVerticalDimension2` before generic `AddDimension`. SOLIDWORKS normally
  treats arc/circle distance dimensions as center-based unless the selection is
  forced to the perimeter.
- Disable `swInputDimValOnCreate` around automated dimension creation and
  restore the user's previous setting afterward.

## BOM Tables And Balloons

Relevant code:

- `src/tools/annotation.py`
- `docs/specs/bom-table.md`
- `docs/specs/balloon.md`

Key official pages:

- `IView.InsertBomTable4`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IView~InsertBomTable4.html
- `IModelDocExtension.InsertBomTable4`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~InsertBomTable4.html
- `IDrawingDoc.AutoBalloon5`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~AutoBalloon5.html
- `IDrawingDoc.CreateAutoBalloonOptions`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDrawingDoc~CreateAutoBalloonOptions.html
- `IAutoBalloonOptions`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IAutoBalloonOptions.html
- Insert and show BOM table example, VBA:
  https://help.solidworks.com/2026/English/api/sldworksapi/Insert_and_Show_BOM_Table_in_Assembly_Example_VB.htm

Implementation notes:

- Current MVP is Top-Level Only BOM with the built-in standard template. Keep
  that small surface unless a future spec broadens it.
- Keep the existing fallback pattern for `InsertBomTable4 -> InsertBomTable3`
  because late-bound calls can differ by SOLIDWORKS install/version.
- `AutoBalloon5` with an options object is the preferred path; fall back to older
  `AutoBalloon` calls when late binding rejects the newer call.

## Assembly And Feature Tree

Relevant code:

- `src/tools/assembly.py`

Key official pages:

- `IAssemblyDoc.GetComponents`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IAssemblyDoc~GetComponents.html
- `IAssemblyDoc.IGetComponents`
  https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IAssemblyDoc~IGetComponents.html
- `IComponent2.GetBox`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~GetBox.html
- `IFeature.GetTypeName2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~GetTypeName2.html
- `IFeature.GetSpecificFeature2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~GetSpecificFeature2.html
- `IMate2`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMate2.html
- `IMateEntity2.EntityParams`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMateEntity2~EntityParams.html

Implementation notes:

- The current `MateGroup` feature traversal is a good fit for pywin32. Keep
  filtering to the target component before returning mate info.
- Bounding boxes from components and bodies are in meters; return tool results in
  millimeters for the user-facing JSON.

## Export And Capture

Relevant code:

- `src/tools/export.py`
- `kellynote.md`

Key official pages:

- `IModelDocExtension.SaveAs3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~SaveAs3.html
- `IModelDoc2.Save3`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~Save3.html
- `IModelDoc2.SaveBMP`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~SaveBMP.html
- `IModelDocExtension.PrintOut4`
  https://help.solidworks.com/2026/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~PrintOut4.html

Implementation notes:

- MCP `save_as_pdf` currently uses `SaveAs3`; Kelly's macro target prefers
  `Microsoft Print to PDF` with `PrintOut4`, as noted in `kellynote.md`.
- `SaveBMP` captures the active document/view, so code that captures a named
  model document should activate that document before saving the bitmap.

## Enum Pages Worth Checking Before Hard-Coding

- `swDocumentTypes_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swDocumentTypes_e.html
- `swStandardViews_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swStandardViews_e.html
- `swDisplayMode_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swDisplayMode_e.html
- `swUserPreferenceToggle_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swUserPreferenceToggle_e.html
- `swInsertAnnotation_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swInsertAnnotation_e.html
- `swBomType_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swBomType_e.html
- `swBalloonStyle_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swBalloonStyle_e.html
- `swBalloonLayoutStyle_e`
  https://help.solidworks.com/2026/English/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.swBalloonLayoutStyle_e.html

## Maintenance Checklist

When touching SOLIDWORKS COM code:

1. Check the relevant official page above for method ownership and parameters.
2. Check existing tests and docs for pywin32 behavior already observed locally.
3. Keep user-facing tool units in millimeters unless an active spec says
   otherwise.
4. Add or update mocked tests for branching, fallback behavior, and unit
   conversion.
5. If the change needs real SOLIDWORKS validation, note the manual scenario in
   the relevant `docs/plans/` or `docs/specs/` file.
