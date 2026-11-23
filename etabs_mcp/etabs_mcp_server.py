"""MCP server cho ETABS (stdio) – để Claude đọc / ghi model ETABS đang mở qua COM API.

Dùng lại phần lõi của ETABS Tool (D:\\Tools\\etabs_tool\\etabs_tool\\core) – không sửa gì tool.
Đường dẫn tool đổi được bằng biến môi trường ETABS_TOOL_DIR.

Mọi lệnh COM chạy trên MỘT luồng riêng (COM của ETABS không chịu được gọi từ nhiều luồng).
Không in gì ra stdout (stdout là kênh giao thức MCP); log ghi ra stderr.
"""
from __future__ import annotations

import asyncio
import concurrent.futures
import fnmatch
import logging
import os
import sys

TOOL_DIR = os.environ.get("ETABS_TOOL_DIR", r"D:\Tools\etabs_tool")
sys.path.insert(0, TOOL_DIR)

import comtypes  # noqa: E402
from mcp.server.mcpserver import MCPServer  # noqa: E402
from mcp.server.mcpserver.exceptions import ToolError  # noqa: E402
from mcp.types import ToolAnnotations  # noqa: E402

from etabs_tool.core import api  # noqa: E402
from etabs_tool.core import section_import as SI  # noqa: E402
from etabs_tool.core import section_template as ST  # noqa: E402
from etabs_tool.core.selection import KINDS, select_by_names  # noqa: E402

logging.basicConfig(stream=sys.stderr, level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("etabs-mcp")

UNITS = {"kN_m_C": 6, "kN_mm_C": 5, "N_mm_C": 9, "N_m_C": 10, "kgf_m_C": 8, "kgf_cm_C": 14, "Ton_m_C": 12}
UNIT_NAME = {v: k for k, v in UNITS.items()}
RO = ToolAnnotations(readOnlyHint=True, destructiveHint=False, idempotentHint=True, openWorldHint=False)
WRITE = ToolAnnotations(readOnlyHint=False, destructiveHint=True, idempotentHint=False, openWorldHint=False)

mcp = MCPServer(
    name="etabs",
    instructions=(
        "Đọc / ghi model ETABS đang mở trên máy (COM API, ETABS 22/23). "
        "Gọi etabs_status / etabs_connect trước nếu có nhiều cửa sổ ETABS. "
        "Kích thước tiết diện luôn tính bằng mm. read_table trả số liệu theo đơn vị tham số 'units' (mặc định kN_m_C). "
        "Các tool ghi (define_*) mặc định dry_run=True: chỉ báo trước thay đổi; phải hỏi người dùng xác nhận rồi mới gọi "
        "lại với dry_run=False. Không bao giờ ghi đè tiết diện đã có nếu người dùng chưa đồng ý (overwrite=True). "
        "Tool không Save model – việc lưu do người dùng làm trong ETABS."
    ),
)

# ------------------------------------------------------------------ luồng COM
_exec = concurrent.futures.ThreadPoolExecutor(max_workers=1, initializer=comtypes.CoInitialize,
                                              thread_name_prefix="etabs-com")
_conn = api.EtabsConnection()


async def com(fn, *args, **kw):
    """Chạy fn trên luồng COM; lỗi dự kiến (ETABS, tham số sai) trả về Claude thành thông báo đọc được."""
    try:
        return await asyncio.get_running_loop().run_in_executor(_exec, lambda: fn(*args, **kw))
    except (api.EtabsError, ValueError, KeyError) as e:
        raise ToolError(str(e)) from e
    except OSError as e:          # COMError / mất kết nối ETABS
        _conn.sap = None
        raise ToolError(f"Lỗi COM khi gọi ETABS (ETABS đã đóng hoặc đang bận?): {e}") from e


def _ensure():
    """Tự kết nối nếu chỉ có 1 cửa sổ ETABS; nhiều cửa sổ thì yêu cầu chọn pid."""
    if _conn.connected:
        try:
            _conn.model_filename()
            return _conn
        except Exception:  # noqa: BLE001  – ETABS đã đóng
            _conn.sap = None
    procs = api.list_etabs_processes()
    if not procs:
        raise api.EtabsError("Không có ETABS nào đang chạy.")
    if len(procs) > 1:
        raise api.EtabsError("Có nhiều cửa sổ ETABS: gọi etabs_connect(pid) với pid trong etabs_status. "
                             + "; ".join(str(p) for p in procs))
    _conn.connect(procs[0].pid)
    return _conn


def _names(r) -> list[str]:
    """Kết quả GetNameList dạng [n, (tên...), ret] -> list tên."""
    if r[-1] != 0:
        return []
    return [x for x in (r[1] or [])][: r[0]]


# ------------------------------------------------------------------ kết nối
@mcp.tool(annotations=RO)
async def etabs_status() -> dict:
    """Liệt kê các cửa sổ ETABS đang mở (pid, tiêu đề) và model đang kết nối."""
    def _do():
        procs = [{"pid": p.pid, "title": p.title} for p in api.list_etabs_processes()]
        model = None
        if _conn.connected:
            try:
                model = _conn.model_filename()
            except Exception:  # noqa: BLE001
                _conn.sap = None
        return {"etabs_windows": procs, "connected_pid": _conn.pid if _conn.connected else None, "model": model}
    return await com(_do)


@mcp.tool(annotations=RO)
async def etabs_connect(pid: int | None = None) -> dict:
    """Kết nối tới cửa sổ ETABS theo pid (lấy từ etabs_status). Bỏ trống pid: tự chọn khi chỉ có 1 cửa sổ."""
    def _do():
        if pid is None:
            _conn.sap = None
            _ensure()
        else:
            _conn.connect(pid)
        return {"pid": _conn.pid, "model": _conn.model_filename()}
    return await com(_do)


# ------------------------------------------------------------------ thông tin model
@mcp.tool(annotations=RO)
async def model_info() -> dict:
    """Tổng quan model: file, đơn vị hiện tại, trạng thái khóa, danh sách tầng, load pattern / case / combo,
    số đối tượng điểm / thanh / vùng."""
    def _do():
        sap = _ensure().require()
        u = sap.GetPresentUnits()
        stories = _names(sap.Story.GetNameList(0, []))
        return {
            "model": _conn.model_filename(),
            "present_units": UNIT_NAME.get(u, u),
            "locked": bool(sap.GetModelIsLocked()),
            "stories": stories,
            "load_patterns": _names(sap.LoadPatterns.GetNameList(0, [])),
            "load_cases": _names(sap.LoadCases.GetNameList(0, [])),
            "load_combos": _names(sap.RespCombo.GetNameList(0, [])),
            "n_points": sap.PointObj.Count(),
            "n_frames": sap.FrameObj.Count(),
            "n_areas": sap.AreaObj.Count(),
        }
    return await com(_do)


@mcp.tool(annotations=RO)
async def list_tables(contains: str = "", include_empty: bool = False) -> dict:
    """Tên các bảng Database ETABS đang có dữ liệu (lọc theo chuỗi con, không phân biệt hoa thường).
    Vd. contains='Forces' -> 'Element Forces - Beams', 'Strip Forces'...
    Bảng kết quả (phản lực, nội lực...) chỉ có khi model đã chạy phân tích; include_empty=True liệt kê mọi bảng."""
    def _do():
        dt = _ensure().require().DatabaseTables
        r = dt.GetAllTables(0, [], [], []) if include_empty else dt.GetAvailableTables(0, [], [], [])
        api.check(r[-1], "DatabaseTables.GetAvailableTables")
        keys = list(r[1] or [])
        c = contains.lower()
        found = sorted(k for k in keys if c in k.lower())
        return {"count": len(found), "tables": found}
    return await com(_do)


@mcp.tool(annotations=RO)
async def read_table(table: str, load_cases: list[str] | None = None, load_combos: list[str] | None = None,
                     columns: list[str] | None = None, where: dict[str, str] | None = None,
                     max_rows: int = 200, units: str = "kN_m_C") -> dict:
    """Đọc 1 bảng Database ETABS (tên đúng như list_tables), vd. 'Story Forces', 'Joint Reactions',
    'Element Forces - Beams', 'Frame Assignments - Section Properties'.
    - load_cases / load_combos: chỉ định case / combo hiển thị cho bảng kết quả (tạm đặt, xong trả lại như cũ).
      Bảng kết quả mà không truyền gì thì dùng lựa chọn hiển thị đang có trong ETABS.
    - columns: chỉ lấy các cột này; where: lọc {cột: mẫu} (khớp đúng hoặc wildcard *, ?).
    - units: kN_m_C (mặc định), kN_mm_C, N_mm_C, N_m_C, kgf_m_C, kgf_cm_C, Ton_m_C.
    Trả về: fields, rows (tối đa max_rows), total_rows (sau lọc), truncated."""
    if units not in UNITS:
        raise ToolError(f"units phải là một trong {list(UNITS)}")

    def _do():
        conn = _ensure()
        sap = conn.require()
        dt = sap.DatabaseTables
        old_c = old_l = None
        try:
            if load_cases is not None or load_combos is not None:
                old_c = [x for x in (dt.GetLoadCombinationsSelectedForDisplay(0, [])[1] or []) if x]
                old_l = [x for x in (dt.GetLoadCasesSelectedForDisplay(0, [])[1] or []) if x]
                dt.SetLoadCasesSelectedForDisplay(list(load_cases or []))
                dt.SetLoadCombinationsSelectedForDisplay(list(load_combos or []))
            with conn.units(UNITS[units]):
                t = dt.GetTableForDisplayArray(table, [], "All", 0, [], 0, [])
        finally:
            if old_c is not None:
                dt.SetLoadCombinationsSelectedForDisplay(old_c)
                dt.SetLoadCasesSelectedForDisplay(old_l)
        if t[-1] != 0:
            raise api.EtabsError(f"Không đọc được bảng '{table}' (ret={t[-1]}). Kiểm tra tên bằng list_tables; "
                                 "bảng kết quả cần chạy phân tích trước.")
        flds = list(t[2] or [])
        nf, data = len(flds), list(t[4] or [])
        rows = [data[i * nf:(i + 1) * nf] for i in range(t[3])]
        if where:
            for col, pat in where.items():
                if col not in flds:
                    raise ValueError(f"Không có cột '{col}'. Các cột: {flds}")
                j = flds.index(col)
                rows = [r for r in rows if fnmatch.fnmatchcase(str(r[j]), str(pat))]
        if columns:
            bad = [c for c in columns if c not in flds]
            if bad:
                raise ValueError(f"Không có cột {bad}. Các cột: {flds}")
            idx = [flds.index(c) for c in columns]
            flds, rows = list(columns), [[r[j] for j in idx] for r in rows]
        n = len(rows)
        return {"table": table, "units": units, "fields": flds, "rows": rows[:max_rows],
                "total_rows": n, "truncated": n > max_rows}
    return await com(_do)


@mcp.tool(annotations=RO)
async def list_materials() -> dict:
    """Vật liệu trong model: tên và loại (Steel / Concrete / Rebar...)."""
    types = {1: "Steel", 2: "Concrete", 3: "NoDesign", 4: "Aluminum", 5: "ColdFormed", 6: "Rebar", 7: "Tendon",
             8: "Masonry"}

    def _do():
        sap = _ensure().require()
        out = []
        for n in _names(sap.PropMaterial.GetNameList(0, [], 0)):
            t = sap.PropMaterial.GetTypeOAPI(n, 0, 0)
            out.append({"name": n, "type": types.get(t[0], t[0]) if t[-1] == 0 else "?"})
        return {"materials": out}
    return await com(_do)


FRAME_TYPES = {1: "I", 2: "Channel", 3: "T", 4: "Angle", 5: "DblAngle", 6: "Box", 7: "Pipe", 8: "Rectangular",
               9: "Circle", 10: "General", 14: "Variable(Nonprismatic)", 51: "SteelRod"}


@mcp.tool(annotations=RO)
async def list_frame_sections(name_pattern: str = "*", section_type: str = "") -> dict:
    """Tiết diện thanh trong model, kích thước mm (h=T3, bf=T2, tf, tw, bf_bottom=T2b, tf_bottom=Tfb – ý nghĩa tùy loại).
    name_pattern: wildcard (vd. '*-180.10', 'C*'); section_type: I, Rectangular, Box, Pipe, Variable(Nonprismatic)..."""
    def _do():
        mp = SI.read_model(_ensure())
        out = []
        for k, (t, d) in mp.frames.items():
            name, tn = mp.names[k], FRAME_TYPES.get(t, str(t))
            if not fnmatch.fnmatch(name.upper(), name_pattern.upper()):
                continue
            if section_type and tn.lower() != section_type.lower():
                continue
            out.append({"name": name, "type": tn, "h": round(d[0], 3), "bf": round(d[1], 3), "tf": round(d[2], 3),
                        "tw": round(d[3], 3), "bf_bottom": round(d[4], 3), "tf_bottom": round(d[5], 3)})
        out.sort(key=lambda x: x["name"])
        return {"units": "mm", "count": len(out), "sections": out}
    return await com(_do)


@mcp.tool(annotations=RO)
async def check_builtup_sections() -> dict:
    """Tiết diện I có tên theo quy ước tổ hợp <hw>.<tw>-<bf>.<tf>[/<tf dưới>] (h = hw + tf trên + tf dưới):
    liệt kê tiết diện có kích thước khai báo LỆCH so với tên."""
    def _do():
        conn = _ensure()
        mp = SI.read_model(conn)
        rows = SI.audit_rows(mp, lambda n: SI.i_material(conn, n))
        bad = [{"name": s.name, "material": s.mat, "by_name_mm": dict(zip(SI.DIM_KEYS, s.dims)),
                "in_model_mm": dict(zip(SI.DIM_KEYS, mp.frames[s.name.upper()][1])), "detail": s.detail}
               for s in rows if s.status == SI.DIFF]
        return {"checked": len(rows), "mismatched": len(bad), "items": bad}
    return await com(_do)


# ------------------------------------------------------------------ chọn đối tượng
@mcp.tool(annotations=RO)
async def get_selected() -> dict:
    """Đối tượng đang chọn trong ETABS: loại (1 Point, 2 Frame, 3 Cable, 4 Tendon, 5 Area, 6 Solid, 7 Link) và UniqueName."""
    def _do():
        return {"selected": [{"type": t, "name": n} for t, n in _ensure().get_selected()]}
    return await com(_do)


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=True))
async def select_objects(kind: str, names: list[str], clear_first: bool = True) -> dict:
    """Chọn đối tượng trong ETABS theo UniqueName (chỉ đổi vùng chọn, không sửa model). kind: Point, Frame, Shell."""
    if kind not in KINDS:
        raise ToolError(f"kind phải là {list(KINDS)}")

    def _do():
        r = select_by_names(_ensure(), kind, names, clear_first)
        return {"selected": len(r.selected), "missing": r.missing}
    return await com(_do)


# ------------------------------------------------------------------ khai báo tiết diện (ghi)
def _declare(rows: list[SI.SecRow], overwrite: bool, dry_run: bool) -> dict:
    conn = _ensure()
    mp = SI.read_model(conn)
    SI.compare(rows, mp, lambda n: SI.i_material(conn, n))
    for s in rows:
        s.checked = s.status == SI.NEW or (overwrite and s.status == SI.DIFF)
    plan = [{"name": s.name, "material": s.mat, "dims_mm": dict(zip(SI.DIM_KEYS, s.dims)), "status": s.status,
             "detail": s.detail, "will_write": s.checked and s.can_apply} for s in rows]
    res = {"dry_run": dry_run, "plan": plan}
    if dry_run:
        res["note"] = "Chưa ghi gì. Hỏi người dùng xác nhận rồi gọi lại với dry_run=False."
        return res
    rep = SI.apply(conn, rows)
    res.update(created=rep.created, overwritten=rep.overwritten, failed=rep.failed,
               note="Đã ghi vào model đang mở (chưa Save).")
    return res


@mcp.tool(annotations=WRITE)
async def define_i_section(name: str, material: str, h: float, bf: float, tf: float, tw: float,
                           bf_bottom: float | None = None, tf_bottom: float | None = None,
                           overwrite: bool = False, dry_run: bool = True) -> dict:
    """Khai báo tiết diện thép chữ I (PropFrame.SetISection), kích thước mm: h tổng, bf/tf cánh trên, tw bụng,
    bf_bottom/tf_bottom cánh dưới (bỏ trống = bằng cánh trên). Vật liệu phải có sẵn.
    dry_run=True (mặc định): chỉ so sánh với model. overwrite=True mới ghi đè tiết diện I trùng tên."""
    s = SI.SecRow(ST.SHEET_HOT, 0, name.strip(), material.strip(), h, bf, tf, tw,
                  bf if bf_bottom is None else bf_bottom, tf if tf_bottom is None else tf_bottom)
    for k in SI.DIM_KEYS:
        if getattr(s, k) <= 0:
            s.errors.append(f"{SI.DIM_VN[k]} phải > 0")
    if not s.errors and s.h <= s.tf + s.tfb:
        s.errors.append("h ≤ tf trên + tf dưới")
    return await com(_declare, [s], overwrite, dry_run)


@mcp.tool(annotations=WRITE)
async def define_builtup_sections(names: list[str], material: str, overwrite: bool = False,
                                  dry_run: bool = True) -> dict:
    """Khai báo hàng loạt tiết diện I tổ hợp từ TÊN theo quy ước <hw>.<tw>-<bf>.<tf>[/<tf dưới>] (mm),
    vd. '300.5-150.8' -> h = 316; '400.6-200.10/12' -> h = 422. Vật liệu phải có sẵn.
    dry_run=True (mặc định): chỉ so sánh với model. overwrite=True mới ghi đè tiết diện I trùng tên."""
    rows = []
    for n in names:
        s = SI.SecRow(ST.SHEET_BU, 0, n.strip(), material.strip())
        b = ST.parse_builtup(n)
        if b is None:
            s.errors.append("Tên sai quy ước <hw>.<tw>-<bf>.<tf>[/<tf dưới>]")
        else:
            s.h, s.bf, s.tf, s.tw, s.bfb, s.tfb = b.h, b.bf, b.tf, b.tw, b.bf, b.tfb
        rows.append(s)
    return await com(_declare, rows, overwrite, dry_run)


# ------------------------------------------------------------------ dựng mô hình từ Excel trung gian
import model_builder as MB  # noqa: E402

PARTS = ("grids", "stories", "units", "sections", "frames", "supports")


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=False))
async def make_model_workbook(path: str) -> dict:
    """Tạo file Excel trung gian trống để dựng mô hình (sheet ThongTin, Truc, CaoDo, TietDien, CauKien, Goi).
    Không ghi đè file đã có. Tọa độ / cao độ: m; tiết diện: mm."""
    if os.path.exists(path):
        raise ToolError(f"File đã tồn tại, không ghi đè: {path}")
    MB.write_template(path)
    return {"created": path, "sheets": list(MB.SHEETS)}


@mcp.tool(annotations=RO)
async def check_model_workbook(path: str) -> dict:
    """Kiểm tra file Excel trung gian: lỗi / cảnh báo dữ liệu; nếu đã kết nối ETABS thì so với model đang mở
    (tầng, trục hiện có, tiết diện mới / đã có, cấu kiện mới / trùng vị trí). Không ghi gì."""
    def _do():
        M = MB.read_workbook(path)
        res = {"counts": {"grids": len(M.grids), "stories": len(M.stories), "sections": len(M.sections),
                          "frames": len(M.frames), "supports": len(M.supports)},
               "errors": M.errors, "warnings": M.warns}
        try:
            conn = _ensure()
        except api.EtabsError as e:
            res["model_compare"] = f"Chưa so với model: {e}"
            return res
        res["plan"] = MB.plan(conn, M)
        return res
    return await com(_do)


@mcp.tool(annotations=WRITE)
async def build_model_from_workbook(path: str, parts: list[str] | None = None, dry_run: bool = True) -> dict:
    """Dựng mô hình vào model ETABS đang mở từ file Excel trung gian.
    parts: chọn trong grids, stories, units, sections, frames, supports (mặc định tất cả). Trình tự khuyến nghị (gọi
    lần lượt): ["grids","stories"] -> ["units"] -> kiểm tra vật liệu -> ["sections"] -> ["frames","supports"].
    - grids: THAY toàn bộ đường trục của hệ lưới đầu tiên; stories: đặt lại toàn bộ tầng theo sheet CaoDo.
    - units: đặt đơn vị model kN-m-C (chuyển vị mm / diện tích thép cm² người dùng tự chỉnh, API không hỗ trợ).
    - sections: chỉ tạo tiết diện chưa có (không ghi đè); frames: bỏ qua vị trí đã có thanh; supports: gán ngàm / khớp.
    - frames: thanh dùng tiết diện thanh tròn (SteelRod) MẶC ĐỊNH gán tension-only (giới hạn nén = 0) – danh sách
      trong 'tension_only'; chỉ có hiệu lực khi phân tích phi tuyến.
    dry_run=True (mặc định): chỉ trả kế hoạch. Phải hỏi người dùng rồi mới gọi dry_run=False.
    Không Save model."""
    sel = tuple(parts) if parts else PARTS
    bad = [p for p in sel if p not in PARTS]
    if bad:
        raise ToolError(f"parts không hợp lệ {bad}; chọn trong {list(PARTS)}")

    def _do():
        conn = _ensure()
        M = MB.read_workbook(path)
        if dry_run:
            return {"dry_run": True, "parts": list(sel), "plan": MB.plan(conn, M),
                    "note": "Chưa ghi gì. Trình kế hoạch cho người dùng, được đồng ý mới gọi dry_run=False."}
        rep = MB.build(conn, M, sel)
        rep["note"] = "Đã dựng vào model đang mở (chưa Save). Hoàn tác thanh vừa tạo: delete_frames(created_frames)."
        return rep
    return await com(_do)


@mcp.tool(annotations=WRITE)
async def delete_frames(names: list[str], dry_run: bool = True) -> dict:
    """Xóa các thanh (frame) theo tên – dùng để hoàn tác thanh vừa dựng (created_frames của build_model_from_workbook).
    dry_run=True: chỉ liệt kê thanh có trong model. Chỉ xóa khi người dùng đã đồng ý."""
    def _do():
        conn = _ensure()
        sap = conn.require()
        r = sap.FrameObj.GetNameList(0, [])
        have = set(list(r[1] or [])[: r[0]])
        found = [n for n in names if n in have]
        if dry_run:
            return {"dry_run": True, "will_delete": found, "not_found": [n for n in names if n not in have]}
        return MB.delete_frames(conn, found)
    return await com(_do)


@mcp.tool(annotations=WRITE)
async def set_tension_only(names: list[str] | None = None, dry_run: bool = True) -> dict:
    """Gán tension-only (giới hạn nén = 0, không giới hạn kéo) cho thanh trong model đang mở.
    names: tên thanh; bỏ trống = mọi thanh dùng tiết diện thanh tròn (SteelRod).
    dry_run=True: chỉ liệt kê thanh sẽ gán và giới hạn kéo / nén hiện có. Chỉ ghi khi người dùng đã đồng ý.
    Giới hạn chỉ có hiệu lực trong phân tích phi tuyến (case tuyến tính / Modal ETABS bỏ qua). Không Save model."""
    def _do():
        conn = _ensure()
        sap = conn.require()
        if names:
            r = sap.FrameObj.GetNameList(0, [])
            have = set(list(r[1] or [])[: r[0]])
            target = [n for n in names if n in have]
            missing = [n for n in names if n not in have]
        else:
            target, missing = [n for n, _s in MB.rod_frames(conn)], []
        if dry_run:
            return {"dry_run": True, "count": len(target), "not_found": missing,
                    "current": [MB.tc_limits(sap, n) for n in target],
                    "note": "Chưa ghi gì. Trình danh sách cho người dùng, được đồng ý mới gọi dry_run=False."}
        rep = MB.set_tension_only(conn, target)
        rep["not_found"] = missing
        rep["note"] = "Đã gán (chưa Save). Có hiệu lực khi phân tích phi tuyến."
        return rep
    return await com(_do)


if __name__ == "__main__":
    log.info("ETABS MCP server – tool dir: %s", TOOL_DIR)
    mcp.run("stdio")
