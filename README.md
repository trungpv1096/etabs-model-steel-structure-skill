# Skill dựng hình kết cấu thép ETABS

Skill Claude Code để dựng mô hình **kết cấu thép** (khung kèo, cột, giằng, xà gồ – nhà xưởng là chính) trong ETABS từ
bản vẽ PDF / DXF. Dữ liệu đi qua file Excel trung gian để người thiết kế duyệt, sau đó MCP server `etabs` ghi vào
model ETABS đang mở qua COM API.

## Cấu trúc

| Thư mục | Nội dung | Cài đặt trên máy |
|---|---|---|
| `skill/etabs-model-steel-structure/` | `SKILL.md` (quy trình, điểm dừng chờ duyệt), `quy-uoc.md` (quy ước tiết diện, trục địa phương, liên kết) | Chép vào `~/.claude/skills/etabs-model-steel-structure/` |
| `etabs_mcp/` | MCP server `etabs` (`etabs_mcp_server.py`), bộ dựng từ Excel (`model_builder.py`), trích DXF (`dxf_extract.py`) | `D:\Tools\etabs_mcp\` – xem `etabs_mcp/README.md` |

## Yêu cầu
- ETABS 22 / 23 (COM API), Windows.
- Python + các gói trong `etabs_mcp/requirements.txt`.
- Thư viện `etabs_tool` (đọc / khai báo tiết diện) tại `D:\Tools\etabs_tool` hoặc đường dẫn trong biến môi trường
  `ETABS_TOOL_DIR`. **Không kèm trong repo này.**

## Lịch sử
- v01, v02 (23/11/2026): quy trình PDF -> Excel trung gian -> ETABS, quy ước tên tiết diện PTK.
- v03 (23/11/2026): giằng thanh tròn (SteelRod) mặc định tension-only khi dựng; thêm tool `set_tension_only`.

Kết quả mô hình chỉ mang tính tham khảo; người ký duyệt kiểm tra lại trước khi sử dụng.
