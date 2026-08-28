# Kelly Note - Macro AutoDIM SolidWorks

## Muc tieu

Tao macro de bam truc tiep trong giao dien SolidWorks, khong can dung AI/chat khi thao tac hang ngay.

Quy trinh mong muon:

1. Mo san file Part hoac Assembly trong SolidWorks.
2. Bam nut macro tren toolbar SolidWorks.
3. Macro tu tao Drawing bang template cong ty.
4. Tu chen cac view theo bo cuc co dinh.
5. Tu them kich thuoc tham chieu o muc vua phai.
6. Luu ket qua `.slddrw` va `.pdf` cung thu muc voi file Part/Assembly dang mo.
   Ten file output phai theo dung ten Part/Assembly, vi du
   `PLSX088-0003-17-A0 张紧块.SLDDRW/PDF`; PDF moi them `_V2`, `_V3` khi file da ton tai.
   Rieng file `.SLDDRW` khong nang version: neu da co `.SLDDRW` cung ten voi
   Part/Assembly thi macro chi mo truc tiep file do va dung lai, khong dim, khong
   in PDF, khong tao moi.
7. Cua so cmd khong bi chat dong; chay xong thi tu dong dong, chi giu lai khi co loi.

PDF nen xuat theo logic trong `Macro_xuatPDF.bas`: dung `Microsoft Print to PDF`,
lay current sheet va goi `Extension.PrintOut4`, khong dung SaveAs PDF mac dinh.

## Template

Dang dung drawing template:

```text
D:\XQT SW 模板文件夹\XQT-工程图模板-A4a.DRWDOT
```

Paper size:

```text
A4
```

## Bo cuc view mong muon

Bo cuc theo mau Kelly gui:

- `Front`: nam goc tren trai.
- `Top`: nam ben duoi `Front`.
- `Left`: nam ben phai `Front`, la view chinh de doc kich thuoc.
- `ISO`: nam phia duoi/phai, chi de nhin hinh dang 3D.

Tinh chinh ngay 2026-08-28:

- Dich ca cum view sang phai khoang 12 mm.
- Nang `Top` va `ISO` len khoang 12 mm de thoang khung ten/phia duoi.

Nguyen tac doi齐:

- `Top` 原点竖直对齐 voi `Front`.
- `Left` 原点水平对齐 voi `Front`.
- `Top` va `Left` phai la projected/aligned view tu `Front`, khong chi dat cung toa do.
- `ISO` khong can rang buoc doi齐.

Luu y SolidWorks:

- View da doi齐 van co the keo theo truc alignment cho phep.
- Neu muon khong keo duoc nua thi do la `Lock View Position / 锁定视图位置`, khac voi doi齐.

## Hien thi view

Mong muon tat ca view o dang:

```text
边线上色 / Shaded With Edges
```

Tuy nhien viec set display style bang Python COM tren SolidWorks 2022 co the khong on dinh. Neu log bao set thanh cong nhung view van la net den trang, can xu ly rieng bang VBA/API sat voi thao tac trong giao dien SolidWorks hon.

Theo API SolidWorks, `Shaded With Edges` can bat preference
`swDrawingsDefaultDisplayTypeHLREdgesWhenShaded = True`, sau do set view mode
`swSHADED`. Tren may Kelly enum tu DLL SolidWorks la:

```text
swSHADED = 3
swSHADED_EDGES = 7
swDrawingsDefaultDisplayTypeHLREdgesWhenShaded = 207
```

## Auto dim

Can giu dung triet ly auto-dim cua repo goc.

Repo goc chi nen auto reference dim nhung thu tuong doi chac chan:

- Kich thuoc bao ngoai `bbox`.
- Full circle/dia don gian.

Khong nen de engine goc tu doan cac feature phuc tap:

- Slot.
- Arc/radius phuc tap.
- Khoang cach lo theo heuristic.
- Cac dim sketch/model import vao sai vi tri.

Ly do: cac lan thu them heuristic arc/slot lam dim bi do, roi, va pha triet ly "reference dim sach" cua repo goc.

Ket luan:

- Macro co the goi auto-dim goc de tao nen ban ve co kich thuoc tham chieu co ban.
- Cac kich thuoc san xuat phuc tap nen lam bang logic rieng co kiem soat, khong nhat vao `src/tools/annotation.py` mot cach heuristic.
- Khong tu dong `InsertModelAnnotations3` trong macro mac dinh, vi no co the keo kich thuoc sketch/model vao sai vi tri.

## Nhung phan nen giu

- File bat chay nhanh:

```text
auto_dim_file_dang_mo.bat
```

- Macro SolidWorks goi bat:

```text
solidworks_macro\AutoDimFromSolidWorks.bas
```

- Script chay logic macro:

```text
scripts\auto_dim_active_document.py
```

- Dependency pin `mcp<2` de tranh loi `FastMCP` voi `mcp 2.x`.
- `.env` chay local `127.0.0.1` va dung template A4 cua Kelly.
- Batch tu dong dong cua so cu, va tu dong dong sau khi thanh cong.

## Nhung phan khong nen lam lai

- Khong sua lung tung engine auto-dim goc trong `src/tools/annotation.py`.
- Khong them arc/slot heuristic vao `_auto_add_ref_dims`.
- Khong dim tat ca view bao gom ISO.
- Khong import all model dimensions mac dinh.
- Khong chi dat view bang toa do roi goi la doi齐; phai dung projected/aligned view hoac `AlignWithView`.

## Huong tiep theo de lam tot hon

Neu can dim san xuat day du hon, nen lam thanh module rieng cho macro, tach khoi engine goc:

- Doc edge/feature theo tung view.
- Nhan dien slot theo quy tac ro rang.
- Chi dim slot khi chac chan co cap cung va 2 canh song song hop le.
- Dat dim theo vung an toan cua sheet, tranh khung ten.
- Co tuy chon bat/tat: `basic`, `slot`, `holes`, `full`.

Mac dinh nen de:

```text
basic = bbox + full circle
```

Sau do moi them cac che do nang cao khi da test tren nhieu part mau.

Cap nhat ngay 2026-08-28:

- Macro mac dinh dung `semi_auto`.
- `semi_auto` dat overall theo rule:
  - `Front`: bbox rong/cao.
  - `Top`: bbox rong/sau.
  - `Left`: bbox sau/cao.
  - `Front`/`Top`/`Left`: chi them duong kinh full-circle don gian.
  - `Front`/`Top`/`Left`: them vi tri tam lo theo rule mep bbox -> tam lo,
    va pitch tam-tam khi lo cung hang/cung cot.
- `basic` van giu lam che do an toan: chi dim `Left` voi bbox + full circle.
- Cac nhom "co the suy luan" va "kho" chua auto bat mac dinh; nen them sau
  bang rule rieng, co log/diagnostic de kiem soat over-dimension.

Ghi chu thuc te khi test vi tri lo:

- Dim vi tri lo dung phase `hole_locations`, thuoc nhom suy luan theo rule.
- Thu tu chon entity dang dung: circle edge truoc, bbox edge sau; sau do goi
  `AddHorizontalDimension2` hoac `AddVerticalDimension2` truoc khi fallback ve
  `AddDimension`.
- Khi chay macro, log phai co dong `DIM rule <view>:hole_locations added=...`.
  Neu `added=0`, can doc chi tiet result/log de biet SolidWorks khong nhan
  selection, khong thay circle, hay khong tao duoc linear dimension.
