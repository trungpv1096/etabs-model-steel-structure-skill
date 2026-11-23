---
name: etabs-model-steel-structure
description: Dựng hình phần KẾT CẤU THÉP (khung kèo tổ hợp / thay đổi tiết diện, cột, giằng, xà gồ – nhà xưởng là chính) trong ETABS từ bản vẽ PDF (ưu tiên) + DXF/DWG, qua file Excel trung gian để người thiết kế duyệt, rồi dựng vào bản sao file template bằng MCP etabs. Dùng khi người dùng nhờ "dựng mô hình ETABS từ bản vẽ", "lên model kết cấu thép / nhà xưởng", "đọc bản vẽ khung kèo đưa vào ETABS". Chỉ dựng hình học + tiết diện + gối; KHÔNG gán tải (tải / tổ hợp có sẵn trong template) và KHÔNG xử lý phần bê tông cốt thép trong model.
---

# Dựng hình kết cấu thép trong ETABS từ bản vẽ

> Bản v03 (261123 – thêm mặc định tension-only cho thanh tròn) – người dùng (chủ trì KC, PTK – MGD) tiếp tục chỉnh. Khi sửa skill: giữ các điểm DỪNG chờ duyệt
> và nguyên tắc ghi nguồn.

## Phạm vi
- **Có:** lưới trục, tầng / cao độ, đơn vị, kiểm tra vật liệu, tiết diện thép (tổ hợp, thay đổi, cán nóng), thanh
  (cột, kèo, giằng, xà gồ, dầm thép), khớp đầu thanh, gối; **giằng thanh tròn (rod) mặc định tension-only**.
- **Không:** gán tải trọng, tổ hợp (đã có trong template); phần **bê tông cốt thép** (móng, dầm / cột / sàn BTCT) –
  model thường có sẵn hoặc làm riêng: không tạo, không sửa, không xóa đối tượng / tiết diện BTCT.

## Công cụ
- **MCP `etabs`** (`D:\Tools\etabs_mcp\etabs_mcp_server.py`): `etabs_status`, `model_info`, `list_materials`,
  `list_frame_sections`, `make_model_workbook`, `check_model_workbook`, `build_model_from_workbook`, `delete_frames`,
  `read_table`, `check_builtup_sections`, `set_tension_only`. Không thấy các tool `mcp__etabs__*`: báo người dùng (server chưa đăng ký /
  chưa mở phiên mới), không dựng bằng cách khác.
- **PDF** (nguồn chính): theo CLAUDE.md – MarkItDown sang .md trong scratchpad để lấy ghi chú, bảng; bản vẽ PDF / scan
  đọc trực tiếp theo trang (ảnh) – số liệu bảng phải đối chiếu lại trang gốc.
- **DXF** (bổ trợ tọa độ): `D:\Tools\etabs_mcp\.venv\Scripts\python.exe -I D:\Tools\etabs_mcp\dxf_extract.py <info|entities|texts> <file.dxf> [--layer L] [--types LINE,LWPOLYLINE] [--bbox x0 y0 x1 y1] [--match chữ] [--limit N]`
  (chỉ đọc). DWG: nhờ người dùng Save As DXF trong AutoCAD.
- Quy ước chi tiết (tên tiết diện và các cách ghi trên bản vẽ, chiều thanh, trục địa phương, khớp): [quy-uoc.md](quy-uoc.md).

## Nguyên tắc (bắt buộc)
1. **Không bịa số liệu.** Mỗi dòng Excel trung gian có cột *Nguồn* (file, trang / layer). Bản vẽ không ghi -> để trống,
   ghi câu hỏi vào ThongTin › "Câu hỏi còn mở". Số tự suy ra ghi "suy luận: <cách tính>".
2. **PDF ưu tiên hơn CAD.** File CAD có thể sắp xếp lộn xộn, còn nét / chữ cũ chưa xóa. PDF và DXF lệch nhau -> lấy PDF,
   ghi chỗ lệch vào câu hỏi còn mở để người dùng xác nhận.
3. **Không dựng vào model gốc / template gốc** – chỉ vào bản sao người dùng đã Save As. Luôn `etabs_status` và đọc lại
   tên model cho người dùng trước khi ghi.
4. **Mọi lệnh ghi chạy dry-run trước**, trình kế hoạch, người dùng đồng ý rõ ràng mới chạy `dry_run=False`.
5. Không ghi đè tiết diện có sẵn; không xóa thanh nào ngoài thanh vừa tạo khi người dùng yêu cầu hoàn tác; không đụng
   đối tượng BTCT.
6. Không Save model thay người dùng. Kết thúc luôn nhắc: kết quả chỉ mang tính tham khảo, người ký duyệt kiểm tra lại.

## Quy trình

### Bước 0 – Nhận đầu vào (hỏi những gì còn thiếu, một lần)
- Mã dự án (đặt tên file), thư mục lưu hồ sơ.
- **Bản vẽ PDF (bắt buộc, nguồn chính):** mặt bằng định vị cột, mặt bằng kèo / giằng mái, giằng cột, mặt cắt / mặt
  đứng khung, bảng tiết diện / chi tiết khung, ghi chú chung (mác thép), cao độ.
- **File DXF / DWG (nếu có):** dùng lấy tọa độ chính xác, đối chiếu với PDF.
- File template ETABS (.EDB).
- Phạm vi: có dựng xà gồ / giằng không? Chân cột ngàm hay khớp? (không đoán – hỏi nếu bản vẽ không ghi).

### Bước 1 – Đọc bản vẽ (PDF trước, DXF sau)
1. PDF: đọc theo thứ tự tờ – ghi chú chung (mác thép, quy cách ký hiệu tiết diện) -> mặt bằng định vị (trục, kích
   thước) -> mặt cắt khung (cao độ, tiết diện cột / kèo, vị trí đổi tiết diện) -> mặt bằng giằng / xà gồ -> bảng tiết diện.
2. DXF (nếu có): `dxf_extract.py info` -> đơn vị ($INSUNITS), layer; lấy tọa độ trục, cột. Chỉ dùng nét / chữ khớp với
   PDF; nét lạ không có trên PDF -> bỏ qua và ghi chú.
3. Lập danh sách: trục (tên, tọa độ; gốc = giao trục đầu tiên), cao độ (±0.000, đỉnh cột, đỉnh mái...), tiết diện
   (chuẩn hóa tên theo quy-uoc.md mục 2, giữ ký hiệu gốc), cấu kiện theo từng khung × trục khung, gối.
4. Đối chiếu chéo: số khung = số trục khung; nhịp, bước khớp kích thước ghi; mọi ký hiệu tiết diện có trong bảng.

### Bước 2 – Lập Excel trung gian
- `make_model_workbook(path)` tại thư mục hồ sơ, tên `<YYMMDD>_MGD_PTK_<mã>_DuLieuMoHinh-ETABS.xlsx` (liệt kê file có
  sẵn trước; trùng ngày thì `_v02`).
- Điền bằng openpyxl (Python của MCP): ThongTin, Truc, CaoDo, TietDien (tên chuẩn hóa + ký hiệu trên bản vẽ),
  CauKien, Goi – mỗi dòng có Nguồn.
- `check_model_workbook(path)` -> sửa đến hết lỗi dữ liệu. Mở file Excel cho người dùng xem.

### ⏸ DỪNG 1 – Người dùng duyệt Excel
Trình: số trục / tầng / tiết diện / cấu kiện / gối, bảng quy đổi ký hiệu tiết diện (bản vẽ -> tên chuẩn), giả định
"suy luận", chỗ PDF – DXF lệch nhau, câu hỏi còn mở. Người dùng có thể sửa trực tiếp file Excel – đọc lại file sau khi sửa.

### Bước 3 – Chuẩn bị model
Người dùng mở template, **Save As** tên mới (chuẩn công ty), Unlock nếu cần. `etabs_status` -> đọc lại đường dẫn model.

### Bước 4 – Dựng theo trình tự (mỗi bước: dry-run -> trình -> đồng ý -> ghi)
Dùng `build_model_from_workbook(path, parts=[...])`, chạy lần lượt:

| # | Bước | parts | Ghi chú |
|---|---|---|---|
| 1 | Lưới trục + tầng | `["grids", "stories"]` | `grids` THAY toàn bộ đường trục hệ lưới đầu tiên; `stories` đặt lại toàn bộ tầng (template có thanh BTCT thì ETABS có thể từ chối – báo người dùng) |
| 2 | Đơn vị | `["units"]` | Đặt đơn vị model **kN, m, C**. Chuyển vị **mm**, diện tích thép **cm²**: API không đặt được -> nhắc người dùng chỉnh Options > Set Units (Custom) nếu template chưa có |
| 3 | Vật liệu | (kiểm tra) | `list_materials`; vật liệu trong Excel phải có trong template. Thiếu -> người dùng khai báo trong ETABS (skill chưa tự tạo vật liệu) |
| 4 | Tiết diện | `["sections"]` | Chỉ tạo tiết diện chưa có; trùng tên khác kích thước -> cảnh báo, không ghi đè |
| 5 | Dựng mô hình | `["frames", "supports"]` | Bỏ qua vị trí đã có thanh; lưu `created_frames` để hoàn tác bằng `delete_frames`. Thanh dùng tiết diện **thanh tròn (SteelRod)** tự gán **tension-only** (giới hạn nén = 0, không giới hạn kéo) – dry-run báo số thanh ở `frames.tension_only`, kết quả ghi liệt kê ở `tension_only`. Trình rõ điều này ở DỪNG 2 |

- Tool chỉ tự tạo tiết diện chữ I (tổ hợp / thay đổi / cán nóng). Tiết diện hộp, ống, thanh tròn… phải có sẵn trong
  model: người dùng khai báo tay **trước bước 1** – `build_model_from_workbook` từ chối mọi bước ghi khi sheet CauKien
  còn tham chiếu tiết diện chưa có.
- Model đã dựng trước bản v03 (rod chưa gán tension-only): dùng `set_tension_only()` (bỏ trống `names` = mọi thanh rod)
  – dry-run trước, người dùng đồng ý mới ghi.

⏸ **DỪNG 2** trước mỗi bước ghi: trình kết quả dry-run, chờ người dùng đồng ý. Người dùng có thể cho phép chạy liền
nhiều bước – chỉ làm vậy khi họ nói rõ.

### Bước 5 – Kiểm tra sau dựng
- `model_info` (số thanh), `read_table` "Frame Assignments - Section Properties" -> đối chiếu số thanh theo tiết diện với Excel.
- `check_builtup_sections` -> tiết diện tổ hợp lệch tên.
- Có thanh rod: `set_tension_only()` dry-run -> `current` phải có `limit_compression = 0` cho đủ số thanh rod.
  Nhắc người dùng: tension-only chỉ có hiệu lực trong case **phi tuyến** (Nonlinear Static); case tuyến tính / Modal
  ETABS vẫn cho rod chịu nén – muốn đúng thì chuyển các case ngang (gió, động đất) và tổ hợp liên quan sang phi tuyến.
- Nhờ người dùng xem 3D, Analyze > Check Model, kiểm tra trục địa phương cột / kèo (quy-uoc.md mục 3).
- Báo cáo: đã dựng gì, chưa làm gì (tải trọng, BTCT), file Excel, model; nhắc người dùng tự Save.

## Ngoài phạm vi giai đoạn này
Gán tải trọng, tổ hợp, cầu trục, phần BTCT, giằng cáp (cable object), tension-only cho tiết diện khác thanh tròn
(gán bằng `set_tension_only(names)` khi người dùng yêu cầu đích danh), chuyển case tải sang phi tuyến, tiết diện thay
đổi nhiều đoạn, tôn / mesh mái. Gặp yêu cầu này: báo chưa hỗ trợ trong skill, hỏi người dùng làm tay hay bổ sung skill.
