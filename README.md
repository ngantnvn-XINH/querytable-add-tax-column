# querytable-add-tax-column

Skill ZCode: thêm cột tính toán động (điển hình **"Thuế" = Thành tiền × Thuế suất**) vào các sheet
`.xlsx` gốc Power Query / **queryTable** (sheet hóa đơn br/mv, bảng `data_hddt*`) mà Excel không báo
lỗi repair — xử lý bằng **Excel COM** thay vì openpyxl (openpyxl làm rơi `connections.xml` +
`queryTables/*`).

## Cấu trúc

```
querytable-add-tax-column/
├── SKILL.md                      # SIPOC + quy trình + bảng ngoại lệ đã gặp
└── scripts/
    ├── add_tax_column.ps1        # Excel COM: chèn cột, ghi header + công thức, SaveAs
    └── verify_totals.py          # Cổng đối chiếu: số dòng, tổng TT, tổng thuế vs file nguồn
```

## Dùng nhanh

1. Sửa mảng `$cfg` + `$Src`/`$OutDir` trong `scripts/add_tax_column.ps1` theo dự án mới
   (sheet, có chèn cột không, vị trí cột thuế suất/thành tiền).
2. `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\add_tax_column.ps1`
3. `python -I scripts\verify_totals.py <SRC.xlsx> <OUT.xlsx> br22:13:12 mv22:13:12 ...` → phải PASS 100%.
4. Mở output bằng Excel COM test sạch trước khi giao.

## Điểm kỹ thuật đã chốt (xem SKILL.md mục Ngoại lệ)

- `VALUE('8%')` vốn đã 0.08 → bỏ `%` rồi `/100` đúng một lần.
- Locale vi-VN dùng `,` làm dấu thập phân: phải `SUBSTITUTE(...,".", $xl.DecimalSeparator)` trước
  `VALUE`, nếu không các dòng `'KHAC:08.00%'` im lặng ra 0.
- Header tiếng Việt trong .ps1: dùng `'Thu' + [char]0x1EBF` để tránh PowerShell 5.1 đọc UTF-8 không BOM.
- Công thức dùng A1 reference (`M2`, `L2`) thay structured reference để tránh `0x800A03EC`.

## Đã kiểm chứng

Chạy thật trên `HOA DON DT MANY.xlsx` (8 sheet queryTable, 6 sheet cần thêm cột Thuế):
PASS 100% — 495/371/445/9848/6885/6732 dòng, tổng thuế khớp Python expected từng sheet,
file mở sạch không repair.