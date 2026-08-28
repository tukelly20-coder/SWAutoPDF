# Huong Dan Macro Rename Model Va Drawing

File macro:

```text
C:\Users\Kelly\Desktop\macroDIM\solidworks-mcp\solidworks_macro\RenameModelAndDrawing.bas
```

## Muc Dich

Macro nay dung de rename dong bo file model SolidWorks va file drawing cung ten:

```text
TenCu.SLDPRT  -> TenMoi.SLDPRT
TenCu.SLDDRW  -> TenMoi.SLDDRW
```

Hoac:

```text
TenCu.SLDASM  -> TenMoi.SLDASM
TenCu.SLDDRW  -> TenMoi.SLDDRW
```

Du an AutoDIM dang dua vao viec file model va file `.SLDDRW` co cung basename de lam viec, nen macro nay giup giu ten hai file luon dong bo.

## Cach Cai Vao SolidWorks

1. Mo SolidWorks.
2. Vao `Tools > Macro > New...`.
3. Dat ten macro, vi du:

```text
RenameModelAndDrawing.swp
```

4. Trong VBA editor, xoa code cu.
5. Copy toan bo noi dung file:

```text
C:\Users\Kelly\Desktop\macroDIM\solidworks-mcp\solidworks_macro\RenameModelAndDrawing.bas
```

6. Paste vao VBA editor.
7. Save macro.
8. Vao `Tools > Customize... > Commands > Macro`.
9. Keo nut macro len toolbar.
10. Chon file `.swp` vua tao.
11. Chon method la `main`.

## Cach Dung

1. Mo file `.SLDPRT` hoac `.SLDASM` can rename trong SolidWorks.
2. Bam nut macro `RenameModelAndDrawing`.
3. Nhap ten moi vao hop thoai.
4. Khong can nhap duoi file `.SLDPRT`, `.SLDASM`, hoac `.SLDDRW`.
5. Bam OK.

Vi du, file dang mo la:

```text
P002-2608-023-A0 流水线 8m.SLDASM
```

Nhap ten moi:

```text
P002-2608-023-A0 流水线 8.5m
```

Ket qua:

```text
P002-2608-023-A0 流水线 8.5m.SLDASM
P002-2608-023-A0 流水线 8.5m.SLDDRW
```

## Logic Macro

Macro lam theo thu tu:

1. Kiem tra active document phai la `.SLDPRT` hoac `.SLDASM`.
2. Lay folder va basename cua model dang mo.
3. Tim file drawing cung ten cu trong cung folder:

```text
TenCu.SLDDRW
```

4. Neu co drawing cu, macro mo drawing do truoc de SolidWorks nap reference.
5. Thu rename model bang `IModelDocExtension.RenameDocument`.
6. Neu `RenameDocument` bi SolidWorks tu choi, macro fallback sang `SaveAs3`.
7. Save model ten moi.
8. Save drawing de reference cap nhat sang model ten moi.
9. Dong drawing.
10. Doi ten file drawing tren disk sang basename moi.
11. Neu dung fallback `SaveAs3`, macro xoa model ten cu sau khi model ten moi da tao thanh cong.

## Bao Ve An Toan

Macro se dung lai neu da co san file ten moi:

```text
TenMoi.SLDPRT
TenMoi.SLDASM
TenMoi.SLDDRW
```

Macro khong overwrite file co san.

Neu khong tim thay drawing cu, macro se hoi:

```text
Ban co muon chi rename model khong?
```

Chon `Yes` neu chi can rename model. Chon `No` neu muon dung lai.

## Loi RenameDocument Error 2

Neu SolidWorks bao:

```text
SOLIDWORKS RenameDocument bao loi: 2
```

Macro ban moi se tu dong fallback sang `SaveAs3`.

Khi thanh cong, hop thoai co the hien:

```text
Da dung fallback SaveAs3 vi RenameDocument khong chap nhan ngu canh hien tai.
```

Day la binh thuong. Nghia la SolidWorks khong cho rename bang `RenameDocument` trong context do, nhung macro da doi sang cach save model ten moi, save drawing de cap nhat reference, roi rename file `.SLDDRW`.

## Kiem Tra Sau Khi Chay

Sau khi macro bao thanh cong:

1. Mo file `.SLDDRW` ten moi.
2. Kiem tra drawing co load model binh thuong khong.
3. Neu khong hien hop thoai missing reference, macro da thanh cong.
4. Kiem tra trong folder chi con cap file ten moi.

## Luu Y Khi Dung

- Nen test tren file copy truoc khi dung hang loat.
- Nen dong cac assembly/drawing khac neu chung dang tham chieu file can rename.
- Khong nen rename khi file dang o trang thai unsaved/new document.
- Khong nen rename truc tiep bang Windows Explorer vi co the mat reference.
- Neu file nam trong PDM, nen dung workflow/PDM rename neu cong ty yeu cau.

## Khi Macro Bao Loi

Neu macro dung lai vi file ten moi da ton tai:

1. Kiem tra folder hien tai.
2. Doi sang ten moi khac, hoac tu xu ly file trung truoc.
3. Chay macro lai.

Neu macro bao khong xoa duoc model ten cu sau fallback:

1. Dong cac file SolidWorks dang tham chieu model cu.
2. Mo drawing ten moi de kiem tra reference da dung.
3. Neu reference OK, xoa file model ten cu bang tay.

Neu drawing ten moi mo len bi missing reference:

1. Dung lai, khong xoa them file.
2. Mo drawing va reattach reference sang model ten moi trong SolidWorks.
3. Save drawing.
4. Bao lai loi kem anh man hinh de sua macro tiep.
