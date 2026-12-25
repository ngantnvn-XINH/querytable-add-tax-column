---
name: querytable-add-tax-column
description: >-
  Thêm cột tính toán động (điển hình là "Thuế" = Thành tiền × Thuế suất) vào các sheet
  .xlsx gốc Power Query / queryTable (sheet br/mv hóa đơn, bảng data_hddt*) mà không làm hỏng
  workbook. Dùng khi chị Ngân yêu cầu thêm cột Thuế/thành tiền/cột tính toán vào file hóa đơn
  export từ phần mềm (queryTable), khi sửa cột bằng openpyxl làm Excel báo lỗi repair, hoặc khi
  cần công thức cột mới tham chiếu structured reference của bảng. Áp dụng cho mọi kỳ/năm mới
  (br26, mv26...) và dự án mới có cấu trúc tương tự.
---

# Thêm cột tính toán vào workbook queryTable (Excel COM-first)

Workbook gốc do phần mềm kế toán export chứa `xl/connections.xml` + `xl/queryTables/queryTableN.xml`.
**openpyxl save làm rơi các part này → Excel báo lỗi repair.** Vì vậy LUÔN dùng Excel COM làm việc
trực tiếp trên file gốc; Excel tự lo queryTable, tableColumn, calcChain, autoFilter.

## SIPOC

| | Nội dung |
|---|---|
| **Suppliers** | Phần mềm kế toán (export .xlsx queryTable); người vận hành (ZCode + Excel COM trên máy chị Ngân) |
| **Inputs** | File .xlsx gốc (không sửa); ánh xạ cột: sheet nào chèn cột, cột thuế suất (M), cột Thành tiền (L), tên cột mới; quy tắc parse thuế suất |
| **Process** | (1) COM mở file gốc → (2) `Columns(col).Insert` từng sheet cần chèn → (3) ghi header + công thức toàn cột dữ liệu → (4) SaveAs ra `output/<ts>_<tên>.xlsx` → (5) cổng đối chiếu Python (số dòng, tổng TT, tổng thuế) + test mở lại bằng COM |
| **Outputs** | File .xlsx mới mở sạch, cột N động; bảng đối chiếu số liệu; cảnh báo dòng dữ liệu bẩn |
| **Customers** | Chị Ngân / kế toán dùng để kê GTGT (tổng thuế cột mới đối chiếu chỉ tiêu [37]/[38]); file nguồn giữ nguyên làm bằng chứng |

## Quy tắc parse thuế suất (đã chốt, giữ nguyên cho dự án mới)

Thuế suất có thể là **số** (0.1, 0.08) hoặc **text** (`'8%'`, `'10%'`, `'5%'`, `'0%'`, `'KCT'`,
`'KKKNT'`, `''`, `'KHAC: 8%'`, `'KHAC:08.00%'`, giá trị bẩn kiểu `'1409091'`). Công thức Excel:

```
=IF(ISNUMBER(M2), M2,
   IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(
        M2,"KHAC: ",""),"KHAC:",""),"%",""),".",<DEC>)))/100, 0)) * L2
```

- Số → giữ nguyên. Text có `%` → bỏ `%` rồi `/100` (`'8%'` → 0.08). `KHAC:...` → bỏ tiền tố.
- Rỗng / `KCT` / `KKKNT` / lỗi parse → 0.
- `<DEC>` = **dấu thập phân của locale Excel** (`$xl.DecimalSeparator`, máy Việt = `,`). Bắt buộc:
  locale vi-VN không nhận `VALUE("08.00")` — phải thay `.` → `,` trước VALUE, nếu không các dòng
  `'KHAC:08.00%'` im lặng ra 0.

## Quy trình thực hiện

1. **Khảo sát trước bằng Python** (read_only): tên sheet, header dòng 1, vị trí cột Thuế suất /
   Thành tiền, giá trị thuế suất distinct, số dòng. Không nạp cả file vào context.
2. **Viết/paste config** vào `scripts/add_tax_column.ps1` (đầu script: mảng `$cfg` — sheet, có chèn
   cột không, cột insert, cột thuế suất, cột thành tiền, header mới). Chạy:
   `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\add_tax_column.ps1`
3. **Đối chiếu** bằng `scripts\verify_totals.py` (tự tính expected từ file NGUỒN theo đúng quy tắc
   parse ở trên, so từng sheet: số dòng, tổng TT, tổng thuế, đủ công thức). Yêu cầu PASS 100%.
4. **Test mở sạch**: mở output bằng Excel COM (`Workbooks.Open` không lỗi) trước khi báo.
5. Xuất `output/<YYYYMMDD_HHMMSS>_<tên>.xlsx`; file gốc không đụng. Dọn các bản output hỏng/test tạm.

## Ngoại lệ đã gặp (đối chiếu khi gặp lỗi)

| Biểu hiện | Nguyên nhân | Xử lý |
|---|---|---|
| Excel báo repair sau khi openpyxl save | Rơi `connections.xml`, `queryTables/*` | Dùng COM, không openpyxl cho file queryTable |
| Tổng thuế = 1/100 kỳ vọng | `VALUE('8%')` vốn đã 0.08, chia /100 thừa | Bỏ `%` trước, `/100` một lần duy nhất |
| Vài dòng `'KHAC:08.00%'` ra thuế 0 | Locale vi-VN: `VALUE('08.00')` lỗi | SUBSTITUTE `.` → `$xl.DecimalSeparator` trước VALUE |
| Header tiếng Việt thành `Thuáº¿` | PowerShell 5.1 đọc .ps1 UTF-8 không BOM | Dùng `'Thu' + [char]0x1EBF` hoặc lưu .ps1 có BOM |
| `Unable to get the AutoFit property` trên `N:N` | Range cả cột + autoFilter/queryTable | Bỏ qua AutoFit (không bắt buộc) |
| `0x800A03EC` khi gán `.Formula` structured reference có `(%)` | Reference tên cột chứa ký tự đặc biệt dễ hỏng qua COM | Dùng A1 reference (`M2`, `L2`) thay structured reference |
| COM `SpecialCells` null / method trên null | Sheet không có ô khớp điều kiện | Guard `[string]` và kiểm tra từng bước |
| BadZipFile khi tái dùng handle zip | `zipfile.ZipFile` mở lại giữa các build | Mở zip nguồn mới trong mỗi hàm build |

## Checklist báo cáo cuối

- [ ] File output mở sạch bằng COM, 8 sheet nguyên vẹn
- [ ] 100% dòng dữ liệu có công thức cột mới
- [ ] Tổng Thành tiền & Tổng Thuế từng sheet khớp Python-expected
- [ ] Cảnh báo dòng dữ liệu bẩn (thuế suất bất thường) nếu có
- [ ] Đường dẫn `output/` + bảng đối chiếu ngắn gọn