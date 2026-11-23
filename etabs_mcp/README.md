# ETABS MCP server

Cho phép Claude (Claude Code / Claude desktop) **đọc và khai báo dữ liệu trong model ETABS đang mở** bằng lời,
thông qua giao thức MCP. Server dùng lại phần lõi của ETABS Tool (`D:\Tools\etabs_tool\etabs_tool\core`) nhưng
**chạy độc lập** với môi trường Python riêng (`.venv` trong thư mục này) – không ảnh hưởng tới ETABS Tool.

```
D:\Tools\etabs_mcp\
  etabs_mcp_server.py   server MCP (stdio)
  model_builder.py      dựng mô hình từ Excel trung gian (dùng cho skill etabs-model-steel-structure)
  dxf_extract.py        đọc DXF -> JSON (layer, đối tượng, chữ) – chỉ đọc
  requirements.txt      mcp, comtypes, psutil, openpyxl, ezdxf
  .venv\                môi trường Python riêng (Python 3.13)
```

## 1. Có những lệnh (tool) nào

| Tool | Việc làm | Ghi model? |
|---|---|---|
| `etabs_status` | Liệt kê cửa sổ ETABS đang mở (pid), model đang kết nối | Không |
| `etabs_connect` | Kết nối theo pid (chỉ cần khi mở nhiều cửa sổ ETABS) | Không |
| `model_info` | File, đơn vị, khóa/không, danh sách tầng, load pattern / case / combo, số đối tượng | Không |
| `list_tables` | Tên bảng Database (lọc theo chữ; `include_empty` để xem cả bảng chưa có dữ liệu) | Không |
| `read_table` | Đọc 1 bảng bất kỳ: chọn case/combo, cột, lọc dòng, đơn vị (mặc định kN-m) | Không* |
| `list_materials` | Vật liệu và loại | Không |
| `list_frame_sections` | Tiết diện thanh + kích thước (mm), lọc tên / loại | Không |
| `check_builtup_sections` | Tiết diện tổ hợp `300.5-150.8` có kích thước lệch so với tên | Không |
| `get_selected` / `select_objects` | Xem / chọn đối tượng trong ETABS theo UniqueName | Chỉ đổi vùng chọn |
| `define_i_section` | Khai báo tiết diện I (nhập kích thước) | **Có** |
| `define_builtup_sections` | Khai báo hàng loạt tiết diện tổ hợp từ tên | **Có** |
| `make_model_workbook` | Tạo file Excel trung gian dựng mô hình (ThongTin, Truc, CaoDo, TietDien, CauKien, Goi) | Không |
| `check_model_workbook` | Kiểm tra file Excel trung gian + so với model đang mở | Không |
| `build_model_from_workbook` | Dựng tầng, trục, tiết diện (kể cả thay đổi `(900-500).5-180.10`), thanh, gối từ Excel; thanh tiết diện thanh tròn (SteelRod) tự gán tension-only | **Có** |
| `delete_frames` | Xóa thanh theo tên (hoàn tác thanh vừa dựng) | **Có** |
| `set_tension_only` | Gán tension-only (giới hạn nén = 0) cho thanh theo tên; bỏ trống = mọi thanh rod. Chỉ hiệu lực khi phân tích phi tuyến | **Có** |

\* `read_table` có chọn case/combo thì tạm đổi lựa chọn hiển thị của ETABS, đọc xong trả lại như cũ.

**An toàn khi ghi:**
- Tool ghi mặc định `dry_run=True`: chỉ báo trước sẽ tạo / đổi gì. Claude phải hỏi anh, anh đồng ý mới ghi thật.
- Tiết diện trùng tên **không bị ghi đè** trừ khi anh cho phép (`overwrite=True`). Trùng tên khác loại: không bao giờ ghi đè.
- Server **không Save model** – anh tự Save trong ETABS. Không muốn giữ thay đổi: đóng ETABS không Save.
- Claude Code còn hỏi quyền mỗi lần gọi tool (trừ khi anh cho phép luôn).

## 2. Đăng ký server với Claude

### Claude Code (tab Code của app desktop, hoặc `claude` trong terminal)
Thêm vào mục `"mcpServers"` – chọn **một** trong hai chỗ:

- **Mọi dự án** (khuyến nghị): file `C:\Users\<tên>\.claude.json`, mục `"mcpServers"` ở cấp ngoài cùng.
- **Chỉ một dự án**: file `.mcp.json` trong thư mục dự án (vd. `H:\My Drive\Etabs API\.mcp.json`); lần đầu Claude
  sẽ hỏi có tin cậy server này không.

```json
{
  "mcpServers": {
    "etabs": {
      "type": "stdio",
      "command": "D:\\Tools\\etabs_mcp\\.venv\\Scripts\\python.exe",
      "args": ["D:\\Tools\\etabs_mcp\\etabs_mcp_server.py"],
      "env": { "ETABS_TOOL_DIR": "D:\\Tools\\etabs_tool" }
    }
  }
}
```

Nếu có lệnh `claude` trong terminal, có thể đăng ký bằng 1 dòng thay cho sửa file:

```powershell
claude mcp add etabs --scope user -e ETABS_TOOL_DIR=D:\Tools\etabs_tool -- D:\Tools\etabs_mcp\.venv\Scripts\python.exe D:\Tools\etabs_mcp\etabs_mcp_server.py
```

Sau khi đăng ký: **mở phiên Claude mới** (server chỉ nạp khi bắt đầu phiên). Trong phiên mới các tool hiện với tên
dạng `mcp__etabs__model_info`.

### Claude desktop (tab Chat)
Settings > Developer > Edit Config (file `%APPDATA%\Claude\claude_desktop_config.json`), thêm cùng khối `"etabs"`
như trên vào `"mcpServers"`, rồi khởi động lại app.

## 3. Cách dùng
1. Mở ETABS và model cần làm việc (nên mở 1 cửa sổ ETABS; nhiều cửa sổ thì nói rõ model nào).
2. Hỏi Claude bằng lời, ví dụ:
   - "Model ETABS đang mở có những tổ hợp tải nào?"
   - "Đọc bảng Base Reactions cho combo U1, U2, đơn vị kN" (model phải đã chạy phân tích)
   - "Liệt kê tiết diện I có cánh 180.10, kèm chiều cao"
   - "Lực dọc lớn nhất của cột tầng 1 theo combo U1" (Claude tự đọc bảng `Element Forces - Columns` rồi lọc)
   - "Kiểm tra tiết diện tổ hợp lệch tên"
   - "Khai báo các tiết diện 300.5-150.8, 400.6-200.10/12 vật liệu Q345" -> Claude báo kế hoạch (dry-run), anh
     xác nhận thì mới ghi.
3. Muốn số liệu đưa vào hồ sơ: yêu cầu Claude ghi rõ bảng, combo, đơn vị lấy từ đâu và tự kiểm tra lại.

## 4. Cài trên máy khác
```powershell
cd D:\Tools\etabs_mcp
py -3.13 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```
Cần có ETABS Tool tại `D:\Tools\etabs_tool` (hoặc sửa `ETABS_TOOL_DIR`) và ETABS 22/23 đã cài API
(cùng điều kiện như ETABS Tool; file `ETABSv1.tlb` tìm như tool, đặt `ETABS_TLB` nếu ETABS ở chỗ khác).

## 5. Lỗi thường gặp
| Thông báo | Xử lý |
|---|---|
| Không có ETABS nào đang chạy | Mở ETABS + model trước |
| Có nhiều cửa sổ ETABS | Nói Claude kết nối model nào (Claude gọi `etabs_status` rồi `etabs_connect`) |
| Không đọc được bảng ... (ret=...) | Sai tên bảng, hoặc bảng kết quả khi model chưa chạy phân tích |
| Model ETABS đang khóa | Khai báo tiết diện cần Analyze > Unlock Model |
| Lỗi COM | ETABS bị đóng hoặc đang bận (đang chạy phân tích / có hộp thoại mở) |

## 6. Ghi chú kỹ thuật
- Mọi lệnh COM chạy trên 1 luồng riêng (COM của ETABS không chịu được gọi đồng thời từ nhiều luồng).
- Đơn vị: tạm đặt đơn vị theo yêu cầu khi đọc / ghi rồi trả lại đơn vị cũ của model.
- Thêm tool mới: viết hàm `async def` có `@mcp.tool(...)` trong `etabs_mcp_server.py`, phần gọi ETABS bọc bằng
  `await com(hàm)`; khởi động lại phiên Claude để nạp.

## 7. Skill dựng hình kết cấu thép
Skill `etabs-model-steel-structure` (`C:\Users\<tên>\.claude\skills\etabs-model-steel-structure\`): quy trình đọc
bản vẽ DXF + PDF -> Excel trung gian (có cột Nguồn) -> người thiết kế duyệt -> dựng vào bản sao template bằng
`build_model_from_workbook`. Quy ước chi tiết trong `quy-uoc.md` của skill.
