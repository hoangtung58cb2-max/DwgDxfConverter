# DwgDxfConverter

Chuyển đổi hàng loạt **DWG ⇄ DXF** trên Windows, kéo thả file hoặc cả thư mục dự án.
Batch DWG ⇄ DXF converter for Windows (drag & drop, keeps folder structure), built on the free ODA File Converter.

## Tải về

Vào mục [Releases](../../releases), tải `DwgDxfConverter.exe` và chạy luôn, không cần cài đặt
(Windows 10/11 đã có sẵn .NET Framework 4.x).

App cần **ODA File Converter** (miễn phí) để đọc/ghi DWG/DXF:
https://www.opendesign.com/guestfiles/oda_file_converter

## Tính năng

- Tự động: `.dwg → .dxf` và `.dxf → .dwg`, hoặc chỉ một chiều
- Chọn phiên bản lưu: AutoCAD 2000 … 2018
- Giữ cấu trúc thư mục con, hoặc lưu cạnh file gốc
- Xử lý trùng tên: hỏi / ghi đè / bỏ qua / lưu thêm bản mới
- Chạy song song nhiều file, dừng từng file, chạy lại file lỗi
- Dòng lệnh cho người dùng nâng cao

Hướng dẫn chi tiết: [HUONG_DAN.txt](HUONG_DAN.txt)

## Dòng lệnh

```
DwgDxfConverter.exe "D:\Du an" "D:\file.dwg" --out="D:\Xuat" --mode=dwg2dxf --start
```

Tham số: `--out=DIR | --same-folder | --flat | --keep-structure`,
`--mode=auto|dwg2dxf|dxf2dwg`, `--version=ACAD2018|ACAD2013|ACAD2010|ACAD2007|ACAD2004|ACAD2000`,
`--conflict=ask|overwrite|skip|rename`, `--threads=N`, `--start`, `--exit-when-done`

## Biên dịch từ mã nguồn

Chạy `ma_nguon\build.bat`. Dùng `csc.exe` có sẵn trong .NET Framework 4.x, không cần Visual Studio.
