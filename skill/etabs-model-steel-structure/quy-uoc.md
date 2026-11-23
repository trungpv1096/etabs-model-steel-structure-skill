# Quy ước dựng hình kết cấu thép (v03 – người dùng chỉnh; v03: rod mặc định tension-only)

## 1. Đơn vị, gốc tọa độ
- Excel trung gian: tọa độ, cao độ **m**; kích thước tiết diện **mm**. Tool tự đổi đơn vị khi ghi vào ETABS.
- Đơn vị model sau khi dựng: **kN, m, C**; chuyển vị **mm**, diện tích thép **cm²** (2 mục sau người dùng đặt trong
  Options > Set Units – API không hỗ trợ).
- Gốc (0,0) = giao trục đầu tiên phương X và phương Y (vd. 1/A); ±0.000 = cao độ chân cột trừ khi bản vẽ ghi khác.
- Phương X: thường theo phương nhịp khung (mặt cắt khung); phương Y: theo bước khung. Ghi rõ lựa chọn trong ThongTin.

## 2. Tiết diện
### 2.1 Tên chuẩn trong ETABS (quy ước PTK – đã có trong các model)
| Loại | Tên chuẩn | Kích thước |
|---|---|---|
| Tổ hợp | `300.5-150.8`, `400.6-200.10/12` | bụng hw.tw – cánh bf.tf[/tf dưới]; **h = hw + tf + tf dưới** |
| Thay đổi (kèo / cột vát) | `(900-500).5-180.10` | 1 đoạn, đầu I = `900.5-180.10`, đầu J = `500.5-180.10`; tool tự tạo 2 tiết diện đầu nếu chưa có; EI33 Parabol, EI22 Tuyến tính |
| Cán nóng | `H-200x100x5.5x8`, ... | nhập h, bf, tf, tw trong sheet TietDien |

### 2.2 Ký hiệu trên bản vẽ -> tên chuẩn
Bản vẽ của đơn vị khác có thể ghi khác quy ước PTK. Luôn **chuẩn hóa về tên chuẩn** ở cột "Tên tiết diện" và **giữ
ký hiệu gốc** ở cột "Ký hiệu trên bản vẽ" (sheet TietDien) để tra lại.

| Cách ghi gặp trên bản vẽ | Hiểu là | Tên chuẩn |
|---|---|---|
| `300.5-150.8` | bụng 300×5, cánh 150×8 | `300.5-150.8` |
| `W300.5-F150.9` (W = web, F = flange) | bụng 300×5, cánh 150×9 | `300.5-150.9` |
| `W300x5 + F150x8`, `BỤNG 300x5, CÁNH 150x8` | như trên | `300.5-150.8` |
| Kiểu thép cán: `I316x150x5x8`, `BH316x150x5x8` (h×bf×tw×tf) | **cần xác định** số đầu là chiều cao tổng h hay chiều cao bụng hw | h tổng: hw = h − tf − tf dưới -> `300.5-150.8` |

Quy tắc khi chuẩn hóa:
- Ghi chú chung / bảng tiết diện của bản vẽ có định nghĩa ký hiệu -> theo bản vẽ, ghi Nguồn (tờ, mục).
- Ký hiệu kiểu thép cán cho tiết diện tổ hợp: **không tự đoán** số đầu là h hay hw – kiểm tra chi tiết mặt cắt tiết diện
  (kích thước ghi) hoặc hỏi người dùng; ghi "suy luận" nếu suy từ chi tiết.
- Tiết diện tổ hợp có chiều dày lẻ (vd. 4.5) hoặc 2 cánh khác bề rộng: quy ước tên PTK chưa biểu diễn được -> khai báo
  loại **CanNong** (nhập đủ kích thước) với tên giữ theo bản vẽ, ghi chú lại.
- Ký hiệu chưa gặp trong bảng trên -> hỏi người dùng, bổ sung bảng này sau khi được xác nhận.

### 2.3 Chưa hỗ trợ
Tiết diện thay đổi nhiều đoạn (vd. `(300-500-300)...`): chia thành nhiều thanh 1 đoạn hoặc hỏi người dùng.

## 3. Chiều thanh và trục địa phương
- Cột: đầu I ở chân, J ở đỉnh (tool cảnh báo nếu ngược).
- Kèo vát: đầu I = đầu có chiều cao `hw1` (số đầu trong ngoặc). Vd. kèo từ đỉnh cột (cao 900) lên đỉnh mái (cao 500):
  vẽ từ đỉnh cột -> đỉnh mái, dùng `(900-500)...`.
- Góc xoay (cột Excel "Góc xoay"), **suy luận – cần kiểm tra trên ETABS khi dùng lần đầu**:
  - Cột đứng: mặc định trục 2 song song X toàn cục -> bụng nằm trong mặt phẳng XZ: khung nằm trong mặt phẳng XZ
    để góc 0; khung trong mặt phẳng YZ dùng góc 90.
  - Kèo / dầm nằm ngang hoặc dốc: mặc định trục 2 nằm trong mặt phẳng đứng -> bụng đứng, góc 0.

## 4. Liên kết
- Chân cột: theo bản vẽ (ngàm / khớp) – sheet Goi. Không ghi -> hỏi.
- Khớp đầu thanh (sheet CauKien): "Co" = giải phóng M2, M3 tại đầu đó; khớp cả 2 đầu -> tool giải phóng thêm xoắn ở đầu I
  để thanh không mất ổn định (thường dùng cho giằng, xà gồ, dầm phụ liên kết khớp).
- **Giằng thanh tròn (tiết diện SteelRod, vd. ROD D16): mặc định tension-only** – tool tự gán giới hạn nén = 0, không
  giới hạn kéo khi dựng. Vẫn ghi khớp 2 đầu ("Co" / "Co") trong CauKien. Giới hạn chỉ có hiệu lực trong phân tích phi
  tuyến (case tuyến tính / Modal ETABS bỏ qua) – ghi chú vào ThongTin và nhắc người dùng.
- Liên kết kèo – cột, kèo – kèo tại đỉnh: mặc định cứng trừ khi bản vẽ thể hiện khác.
- Cột thép đặt trên cột / dầm BTCT có sẵn trong model: gối đặt tại đỉnh cấu kiện BTCT theo bản vẽ, không tạo / sửa BTCT.

## 5. Đọc bản vẽ – kinh nghiệm
- **PDF là nguồn chính** (đúng thứ tự tờ, đã được kiểm duyệt). CAD có thể còn nét / chữ cũ, nhiều phương án chồng nhau:
  chỉ dùng để lấy tọa độ chính xác cho đối tượng đã thấy trên PDF.
- Layer thường gặp trong DXF (xác định bằng `dxf_extract.py info`): trục (AXIS / TRUC / GRID), cột, kèo, giằng, chữ, DIM.
  Bubble trục thường là block có thuộc tính (ATTRIB) chứa tên trục.
- Ưu tiên kích thước ghi (chữ / DIMENSION) hơn đo hình; lệch nhau -> ghi cả hai và hỏi.
- Bảng PDF qua MarkItDown dễ vỡ cấu trúc -> đối chiếu lại ảnh trang gốc.
- Khung lặp theo trục: lập 1 khung điển hình rồi nhân theo tọa độ trục – Nguồn ghi "khung điển hình trục X, mặt cắt <tên>".

## 6. Kiểm tra nhanh trước khi trình duyệt
- Số cột = số trục khung × số cột mỗi khung; mỗi chân cột có gối.
- Kèo liên tục: đầu J đoạn trước trùng đầu I đoạn sau (tới mm).
- Mọi tiết diện dùng trong CauKien có trong TietDien hoặc đã có trong template.
- Tổng chiều dài kèo mỗi bên ≈ nửa nhịp / cos(góc dốc).
