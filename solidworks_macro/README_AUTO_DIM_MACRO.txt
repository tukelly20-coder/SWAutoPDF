AUTO DIM MACRO CHO SOLIDWORKS

Muc dich:
Ban bam nut macro trong giao dien SolidWorks. Macro nay se goi file:
<thu_muc_du_an>\auto_dim_file_dang_mo.bat

Sau do script Python se:
- Lay file Part/Assembly/Drawing dang active trong SolidWorks
- Neu la Part/Assembly: tao Drawing A4 bang template da cau hinh
- Chen Front/Top/Left/ISO theo layout A4
- Tu dong dim bbox, duong kinh lo, va vi tri tam lo theo rule semi_auto
- Luu .slddrw va .pdf cung thu muc voi file Part/Assembly dang mo
- Ten file .slddrw va .pdf giong ten Part/Assembly
- Neu da co .slddrw cung ten thi chi mo file do, khong dim, khong in PDF, khong tao moi
- PDF co the them _V2, _V3 neu bi trung

Chay nhanh bang file .bat:
1. Mo SolidWorks.
2. Mo san file .sldprt hoac .sldasm, va save file truoc.
3. Vao thu muc du an solidworks-mcp.
4. Bam dup vao file auto_dim_file_dang_mo.bat.
5. Lan dau tien script se tu tao .venv va cai thu vien Python can thiet.
6. Sau khi chay xong, xem file .slddrw va .pdf trong cung thu muc voi file goc.

Nen dat du an o dau:
- Nen dat o mot duong dan co dinh, ngan gon, khong phu thuoc Desktop cua tung user.
- Duong dan chuan cong ty:
  D:\XQT SW 模板文件夹\solidworks-mcp
- Khong nen dat trong Downloads, Desktop tam, thu muc hay bi don dep, hoac thu muc
  dong bo OneDrive/Google Drive neu SolidWorks dang mo file truc tiep trong do.
- Ly do: nut macro tren toolbar SolidWorks luu duong dan toi file .swp, va macro
  goi tiep auto_dim_file_dang_mo.bat. Neu doi vi tri du an, can sua lai duong dan
  trong macro va co the phai browse lai file .swp cho nut toolbar.
- Cac may trong cong ty da co thu muc D:\XQT SW 模板文件夹, nen dat du an o day
  de ai dang nhap Windows cung dung cung mot duong dan.

Cach tao macro trong SolidWorks:
1. Mo SolidWorks.
2. Vao Tools > Macro > New...
3. Dat ten macro, vi du: AutoDimFromSolidWorks.swp
4. Trong VBA editor, xoa code cu.
5. Copy toan bo noi dung file AutoDimFromSolidWorks.bas vao.
6. Sua dong batPath trong macro thanh dung duong dan tren may dang dung.
   Vi du:
   batPath = "D:\XQT SW 模板文件夹\solidworks-mcp\auto_dim_file_dang_mo.bat"
7. Save macro.
8. Trong SolidWorks, vao Tools > Customize... > tab Commands > Macro.
9. Keo nut New Macro Button len toolbar.
10. Browse toi file AutoDimFromSolidWorks.swp vua tao.
11. Chon Method la main.

Neu chay truc tiep bang file auto_dim_file_dang_mo.bat thi khong can tao nut macro
trong SolidWorks. Nut macro chi de thao tac nhanh hon tu toolbar.

Cach dung bang nut macro:
1. Mo file .sldprt hoac .sldasm trong SolidWorks.
2. Dam bao file da duoc save tren disk.
3. Bam nut macro Auto Dim tren toolbar.
4. Cho script chay xong.
5. Xem ket qua trong cung thu muc voi file Part/Assembly.

Dua du an qua may khac:
1. Tren may moi, cai SolidWorks va Python 3.10 tro len.
2. Copy nguyen thu muc solidworks-mcp vao vi tri chuan:
   D:\XQT SW 模板文件夹\solidworks-mcp
3. Dam bao trong du an co file:
   templates\xqt-a4.drwdot
4. Mo file .env va kiem tra dong:
   SW_MCP_TEMPLATE=templates\xqt-a4.drwdot
5. Chay auto_dim_file_dang_mo.bat lan dau de tao .venv va cai thu vien.
6. Mo SolidWorks, mo san file .sldprt hoac .sldasm, roi chay auto_dim_file_dang_mo.bat.
7. Neu da tao nut macro trong SolidWorks, mo macro AutoDimFromSolidWorks.swp va sua
   dong batPath cho dung vi tri thu muc du an tren may moi.
8. Neu nut macro tren toolbar khong chay sau khi doi may, vao Tools > Customize...
   > tab Commands > Macro, browse lai dung file .swp trong thu muc du an moi.

Luu y khi dua sang may khac:
- Khong can copy rieng template tu o D: nua, vi template da nam trong thu muc templates.
- Neu may moi khong co internet, can chuan bi thu muc wheels/ de cai thu vien offline.
- Neu SolidWorks bao khong tim thay template, kiem tra lai file .env va file
  templates\xqt-a4.drwdot.
- Neu file Part/Assembly chua save, hay save truoc roi chay lai Auto Dim.


RENAME DONG BO MODEL + DRAWING

File macro:
C:\Users\Kelly\Desktop\macroDIM\solidworks-mcp\solidworks_macro\RenameModelAndDrawing.bas

Muc dich:
- Rename file Part/Assembly dang active bang tinh nang RenameDocument cua SolidWorks.
- Mo file Drawing cung ten cu neu co, de SolidWorks cap nhat reference sang ten model moi.
- Save va dong Drawing ten cu.
- Doi ten file .SLDDRW tren disk sang cung basename moi voi Part/Assembly.

Cach dung:
1. Mo file .sldprt hoac .sldasm can rename trong SolidWorks.
2. Chay macro RenameModelAndDrawing.
3. Nhap ten moi, khong can duoi file.
4. Macro se dung lai neu file model hoac .SLDDRW ten moi da ton tai, de tranh ghi de.

Luu y:
- Hay backup/commit truoc khi rename hang loat.
- Macro nay khong overwrite file co san.
- Neu .SLDDRW cu khong ton tai, macro se hoi co chi rename model hay khong.
- Neu SolidWorks tra loi RenameDocument error 2, macro se tu dong fallback sang
  SaveAs3 trong luc Drawing cu dang duoc mo, roi save Drawing va xoa model ten cu
  neu model ten moi da tao thanh cong.
