"""Dựng mô hình ETABS (nhà xưởng thép) từ file Excel trung gian: trục, cao độ, tiết diện, cấu kiện, gối.

Đơn vị trong Excel: TỌA ĐỘ / CAO ĐỘ = m; KÍCH THƯỚC TIẾT DIỆN = mm.
Quy ước tên tiết diện (PTK):
  tổ hợp       <hw>.<tw>-<bf>.<tf>[/<tf dưới>]            vd. 300.5-150.8      (h = hw + tf + tf dưới)
  thay đổi     (<hw1>-<hw2>).<tw>-<bf>.<tf>[/<tf dưới>]    vd. (900-500).5-180.10
               = 1 đoạn: đầu I = <hw1>.<tw>-<bf>.<tf>, đầu J = <hw2>.<tw>-<bf>.<tf>,
                 chiều dài tương đối, EI33 Parabol, EI22 Tuyến tính (theo các model hiện có của PTK)
  cán nóng     tên tùy ý, nhập đủ h, bf, tf, tw (cánh dưới trống = cánh trên)
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from etabs_tool.core import section_import as SI
from etabs_tool.core import section_template as ST
from etabs_tool.core.api import EtabsError

UNITS_KN_M_C = 6
TOL = 0.001                       # m – trùng điểm
PROP_I, PROP_NONPRISMATIC = 1, 14
PROP_ROD = 51                     # SteelRod (mã loại do SI.read_model trả về)
# Thanh tròn (rod) mặc định CHỈ CHỊU KÉO: giới hạn nén = 0, không giới hạn kéo (FrameObj.SetTCLimits).
# Chỉ có hiệu lực trong phân tích phi tuyến; case tuyến tính / Modal ETABS bỏ qua giới hạn này.

# ------------------------------------------------------------------ cấu trúc file Excel
SHEETS = {
    "ThongTin": [("key", "Mục", 26), ("value", "Nội dung", 70)],
    "Truc": [("dir", "Phương\n(X / Y)", 9), ("id", "Tên trục", 10), ("coord", "Tọa độ\n(m)", 11),
             ("bubble", "Vị trí đầu trục\n(End / Start)", 14), ("src", "Nguồn (file, trang / layer)", 46)],
    "CaoDo": [("name", "Tên tầng\n(Base = chân cột)", 18), ("elev", "Cao độ\n(m)", 11),
              ("src", "Nguồn (file, trang / layer)", 46)],
    "TietDien": [("name", "Tên tiết diện\n(tên chuẩn PTK)", 24), ("drawing", "Ký hiệu trên bản vẽ", 18), ("kind", "Loại\n(ToHop / ThayDoi / CanNong)", 16),
                 ("mat", "Vật liệu\n(tên trong ETABS)", 14), ("h", "h\n(mm)", 8), ("bf", "bf trên\n(mm)", 8),
                 ("tf", "tf trên\n(mm)", 8), ("tw", "tw\n(mm)", 8), ("bfb", "bf dưới\n(mm)", 8),
                 ("tfb", "tf dưới\n(mm)", 8), ("src", "Nguồn (file, trang / layer)", 40)],
    "CauKien": [("label", "Mã cấu kiện\n(tên trong ETABS)", 14), ("group", "Nhóm\n(Cot / Keo / Giang / XaGo / Dam)", 14),
                ("x1", "X1\n(m)", 9), ("y1", "Y1\n(m)", 9), ("z1", "Z1\n(m)", 9),
                ("x2", "X2\n(m)", 9), ("y2", "Y2\n(m)", 9), ("z2", "Z2\n(m)", 9),
                ("section", "Tiết diện", 22), ("angle", "Góc xoay\n(độ)", 9),
                ("pin_i", "Khớp đầu I\n(Co / Khong)", 10), ("pin_j", "Khớp đầu J\n(Co / Khong)", 10),
                ("src", "Nguồn (file, trang / layer)", 40)],
    "Goi": [("x", "X\n(m)", 9), ("y", "Y\n(m)", 9), ("z", "Z\n(m)", 9), ("type", "Loại\n(Ngam / Khop)", 12),
            ("src", "Nguồn (file, trang / layer)", 46)],
}
INFO_KEYS = ["Dự án", "Mã dự án", "Hạng mục", "Bản vẽ nguồn (DXF / PDF)", "Model template", "Model dựng (file .EDB)",
             "Người lập", "Ngày lập", "Câu hỏi còn mở / Ghi chú"]
HEAD_ROW, DATA_ROW = 2, 3
YES = {"co", "có", "yes", "x", "1", "true"}
KINDS = {"tohop": "ToHop", "thaydoi": "ThayDoi", "cannong": "CanNong"}
TAPER_RE = re.compile(r"^\((\d+)-(\d+)\)\.(\d+)-(\d+)\.(\d+)(?:/(\d+))?$")

FONT = "Times New Roman"
THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_template(path: str, n_rows: int = 400) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for name, cols in SHEETS.items():
        ws = wb.create_sheet(name)
        ws.cell(1, 1, {"ThongTin": "THÔNG TIN DỰNG MÔ HÌNH", "Truc": "TRỤC ĐỊNH VỊ (m)", "CaoDo": "CAO ĐỘ / TẦNG (m)",
                       "TietDien": "TIẾT DIỆN (mm)", "CauKien": "CẤU KIỆN – tọa độ 2 đầu (m)",
                       "Goi": "LIÊN KẾT GỐI (m)"}[name]).font = Font(name=FONT, size=13, bold=True)
        ws.row_dimensions[HEAD_ROW].height = 45
        for c, (_k, head, w) in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
            cell = ws.cell(HEAD_ROW, c, head)
            cell.font, cell.fill, cell.alignment, cell.border = Font(name=FONT, size=11, bold=True), HEAD_FILL, CENTER, BORDER
        ws.freeze_panes = ws.cell(DATA_ROW, 1)
        if name == "ThongTin":
            for i, k in enumerate(INFO_KEYS):
                ws.cell(DATA_ROW + i, 1, k).font = Font(name=FONT, size=11, bold=True)
            continue
        keys = [k for k, *_ in cols]
        last = DATA_ROW + n_rows - 1

        def col(k, keys=keys):
            return get_column_letter(keys.index(k) + 1)

        lists = {"dir": "X,Y", "bubble": "End,Start", "kind": "ToHop,ThayDoi,CanNong", "pin_i": "Co,Khong",
                 "pin_j": "Co,Khong", "type": "Ngam,Khop", "group": "Cot,Keo,Giang,XaGo,Dam,Khac"}
        for k, opts in lists.items():
            if k in keys:
                dv = DataValidation(type="list", formula1=f'"{opts}"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{col(k)}{DATA_ROW}:{col(k)}{last}")
    wb.save(path)


# ------------------------------------------------------------------ đọc + kiểm tra
@dataclass
class Model:
    info: dict = field(default_factory=dict)
    grids: list = field(default_factory=list)        # (dir, id, coord, bubble, row)
    stories: list = field(default_factory=list)      # (name, elev, row)
    sections: list = field(default_factory=list)     # dict
    frames: list = field(default_factory=list)       # dict
    supports: list = field(default_factory=list)     # dict
    errors: list = field(default_factory=list)
    warns: list = field(default_factory=list)


def _f(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        return "?"


def _rows(ws, keys):
    for r, vals in enumerate(ws.iter_rows(min_row=DATA_ROW, max_col=len(keys), values_only=True), DATA_ROW):
        d = dict(zip(keys, vals))
        if any(v not in (None, "") for k, v in d.items() if k != "src"):
            yield r, d


def parse_tapered(name: str):
    m = TAPER_RE.match(str(name or "").strip())
    if not m:
        return None
    h1, h2, tw, bf, tf, tfb = m.groups()
    tail = f".{tw}-{bf}.{tf}" + (f"/{tfb}" if tfb else "")
    return f"{h1}{tail}", f"{h2}{tail}"


def read_workbook(path: str) -> Model:
    wb = load_workbook(path, read_only=True, data_only=True)
    M = Model()
    miss = [s for s in SHEETS if s not in wb.sheetnames]
    if miss:
        raise EtabsError(f"File thiếu sheet {miss} – dùng file tạo từ make_model_workbook.")
    keys = {s: [k for k, *_ in c] for s, c in SHEETS.items()}
    for r, d in _rows(wb["ThongTin"], keys["ThongTin"]):
        if d.get("key"):
            M.info[str(d["key"]).strip()] = d.get("value")

    def err(sheet, r, msg):
        M.errors.append(f"{sheet} dòng {r}: {msg}")

    def warn(sheet, r, msg):
        M.warns.append(f"{sheet} dòng {r}: {msg}")

    for r, d in _rows(wb["Truc"], keys["Truc"]):
        di, gid, c = str(d.get("dir") or "").strip().upper(), str(d.get("id") or "").strip(), _f(d.get("coord"))
        if di not in ("X", "Y") or not gid or c in (None, "?"):
            err("Truc", r, "cần Phương X/Y, Tên trục, Tọa độ (số)")
            continue
        M.grids.append((di, gid, c, str(d.get("bubble") or "End").strip() or "End", r))
    for di in ("X", "Y"):
        ids = [g[1] for g in M.grids if g[0] == di]
        if len(ids) != len(set(ids)):
            M.errors.append(f"Truc: trùng tên trục phương {di}")

    for r, d in _rows(wb["CaoDo"], keys["CaoDo"]):
        n, z = str(d.get("name") or "").strip(), _f(d.get("elev"))
        if not n or z in (None, "?"):
            err("CaoDo", r, "cần Tên tầng và Cao độ (số)")
            continue
        M.stories.append((n, z, r))
    if M.stories:
        if not any(s[0].lower() == "base" for s in M.stories):
            M.errors.append("CaoDo: cần 1 dòng tên 'Base' (cao độ chân cột)")
        zs = sorted(M.stories, key=lambda s: s[1])
        if zs[0][0].lower() != "base":
            M.errors.append("CaoDo: 'Base' phải có cao độ thấp nhất")
        if len({round(s[1], 4) for s in zs}) != len(zs):
            M.errors.append("CaoDo: có 2 tầng cùng cao độ")

    for r, d in _rows(wb["TietDien"], keys["TietDien"]):
        name, mat = str(d.get("name") or "").strip(), str(d.get("mat") or "").strip()
        kind = KINDS.get(str(d.get("kind") or "").strip().lower().replace(" ", ""))
        s = {"row": r, "name": name, "mat": mat, "kind": kind}
        if not name or not mat or not kind:
            err("TietDien", r, "cần Tên, Loại (ToHop / ThayDoi / CanNong), Vật liệu")
            continue
        if kind == "ToHop":
            b = ST.parse_builtup(name)
            if b is None:
                err("TietDien", r, f"'{name}' sai quy ước tổ hợp <hw>.<tw>-<bf>.<tf>[/<tf dưới>]")
                continue
            s["dims"] = (b.h, b.bf, b.tf, b.tw, b.bf, b.tfb)
        elif kind == "ThayDoi":
            ends = parse_tapered(name)
            if ends is None:
                err("TietDien", r, f"'{name}' sai quy ước (<hw1>-<hw2>).<tw>-<bf>.<tf>[/<tf dưới>]")
                continue
            s["ends"] = ends
        else:
            vals = [_f(d.get(k)) for k in ("h", "bf", "tf", "tw", "bfb", "tfb")]
            vals[4] = vals[1] if vals[4] is None else vals[4]
            vals[5] = vals[2] if vals[5] is None else vals[5]
            if any(v in (None, "?") or v <= 0 for v in vals):
                err("TietDien", r, f"'{name}' cán nóng: cần đủ h, bf, tf, tw (> 0)")
                continue
            s["dims"] = tuple(vals)
        M.sections.append(s)
    names = [s["name"].upper() for s in M.sections]
    for n in {x for x in names if names.count(x) > 1}:
        M.errors.append(f"TietDien: trùng tên '{n}'")

    labels = []
    for r, d in _rows(wb["CauKien"], keys["CauKien"]):
        xyz = [_f(d.get(k)) for k in ("x1", "y1", "z1", "x2", "y2", "z2")]
        sec = str(d.get("section") or "").strip()
        if any(v in (None, "?") for v in xyz) or not sec:
            err("CauKien", r, "cần đủ X1..Z2 (số) và Tiết diện")
            continue
        p1, p2 = tuple(xyz[:3]), tuple(xyz[3:])
        if math.dist(p1, p2) < 0.01:
            err("CauKien", r, "cấu kiện dài < 10 mm (2 đầu trùng nhau)")
            continue
        ang = _f(d.get("angle"))
        lab = str(d.get("label") or "").strip()
        fr = {"row": r, "label": lab, "group": str(d.get("group") or "").strip(), "p1": p1, "p2": p2,
              "section": sec, "angle": 0.0 if ang in (None, "?") else ang,
              "pin_i": str(d.get("pin_i") or "").strip().lower() in YES,
              "pin_j": str(d.get("pin_j") or "").strip().lower() in YES}
        if lab:
            labels.append(lab.upper())
        M.frames.append(fr)
    for n in {x for x in labels if labels.count(x) > 1}:
        M.errors.append(f"CauKien: trùng mã cấu kiện '{n}'")
    seen = {}
    for fr in M.frames:
        k = frozenset((_key(fr["p1"]), _key(fr["p2"])))
        if k in seen:
            M.errors.append(f"CauKien dòng {fr['row']}: trùng vị trí với dòng {seen[k]}")
        else:
            seen[k] = fr["row"]

    for r, d in _rows(wb["Goi"], keys["Goi"]):
        xyz = [_f(d.get(k)) for k in ("x", "y", "z")]
        t = str(d.get("type") or "").strip().lower()
        if any(v in (None, "?") for v in xyz) or t not in ("ngam", "ngàm", "khop", "khớp"):
            err("Goi", r, "cần X, Y, Z (số) và Loại Ngam / Khop")
            continue
        M.supports.append({"row": r, "p": tuple(xyz), "fixed": t.startswith("ng")})
    _cross_checks(M)
    return M


def _key(p):
    return tuple(round(v / TOL) for v in p)


def _cross_checks(M: Model):
    ends = {_key(fr["p1"]) for fr in M.frames} | {_key(fr["p2"]) for fr in M.frames}
    for s in M.supports:
        if _key(s["p"]) not in ends:
            M.warns.append(f"Goi dòng {s['row']}: điểm gối không trùng đầu cấu kiện nào")
    base = next((s[1] for s in M.stories if s[0].lower() == "base"), None)
    if base is not None:
        for fr in M.frames:
            if fr["group"].lower() == "cot" and abs(min(fr["p1"][2], fr["p2"][2]) - base) > TOL:
                M.warns.append(f"CauKien dòng {fr['row']}: cột '{fr['label']}' chân không ở cao độ Base")
        sup = {_key(s["p"]) for s in M.supports}
        for fr in M.frames:
            if fr["group"].lower() == "cot":
                low = fr["p1"] if fr["p1"][2] <= fr["p2"][2] else fr["p2"]
                if abs(low[2] - base) <= TOL and _key(low) not in sup:
                    M.warns.append(f"CauKien dòng {fr['row']}: chân cột '{fr['label']}' chưa có gối")
    for fr in M.frames:
        if fr["group"].lower() == "cot" and fr["p1"][2] > fr["p2"][2]:
            M.warns.append(f"CauKien dòng {fr['row']}: cột '{fr['label']}' vẽ từ trên xuống (nên đầu I ở chân cột)")


# ------------------------------------------------------------------ so với model + dựng
def _existing_frames(sap):
    """-> (tên UserName đã có, tập vị trí đã có frame)."""
    r = sap.FrameObj.GetNameList(0, [])
    names = [x for x in (r[1] or [])][: r[0]]
    coords, keys = {}, set()
    for n in names:
        pts = sap.FrameObj.GetPoints(n, "", "")
        ps = []
        for p in pts[:2]:
            if p not in coords:
                c = sap.PointObj.GetCoordCartesian(p, 0, 0, 0, "Global")
                coords[p] = tuple(c[:3])
            ps.append(coords[p])
        keys.add(frozenset((_key(ps[0]), _key(ps[1]))))
    return {n.upper() for n in names}, keys


def plan(conn, M: Model) -> dict:
    """So sánh nội dung Excel với model đang mở -> kế hoạch (không ghi gì)."""
    sap = conn.require()
    mp = SI.read_model(conn)
    p = {"model": conn.model_filename(), "locked": bool(sap.GetModelIsLocked()), "errors": list(M.errors),
         "warnings": list(M.warns)}
    # tầng / trục
    with conn.units(UNITS_KN_M_C):
        st = sap.Story.GetStories_2(0, 0, [], [], [], [], [], [], [], [])
        p["stories_now"] = [{"name": n, "elev": round(z, 4)} for n, z in zip(st[2] or [], st[3] or [])]
        n_frames = sap.FrameObj.Count()
        g = sap.DatabaseTables.GetTableForEditingArray("Grid Definitions - Grid Lines", "", 0, [], 0, [])
        gf, gd = list(g[1] or []), list(g[3] or [])
        p["grids_now"] = [gd[i * len(gf) + 2] for i in range(g[2])] if g[-1] == 0 else []
    p["stories_new"] = [{"name": n, "elev": z} for n, z, _ in sorted(M.stories, key=lambda s: s[1])]
    if M.stories and n_frames:
        p["warnings"].append(f"Model đã có {n_frames} thanh: ETABS có thể từ chối đặt lại tầng – nên dựng trên template trống")
    p["grids_new"] = len(M.grids)
    # tiết diện
    mats = mp.mats
    sec_plan, defined = [], set(mp.frames)
    for s in M.sections:
        st_ = "Mới"
        if s["mat"].upper() not in mats:
            p["errors"].append(f"TietDien dòng {s['row']}: vật liệu '{s['mat']}' chưa có trong model")
            st_ = "Lỗi"
        elif s["name"].upper() in mp.frames:
            st_ = "Đã có (giữ nguyên, không ghi đè)"
            t, d = mp.frames[s["name"].upper()]
            if s.get("dims") and (t != PROP_I or any(abs(a - b) > 0.01 for a, b in zip(d, s["dims"]))):
                p["warnings"].append(f"TietDien dòng {s['row']}: '{s['name']}' đã có trong model nhưng kích thước / loại "
                                     f"khác Excel (model: loại {t}, {[round(x, 1) for x in d]}) – tool KHÔNG ghi đè")
        sec_plan.append({"name": s["name"], "kind": s["kind"], "status": st_})
        defined.add(s["name"].upper())
        if s["kind"] == "ThayDoi":
            defined.update(e.upper() for e in s["ends"])
    p["sections"] = sec_plan
    for fr in M.frames:
        if fr["section"].upper() not in defined:
            p["errors"].append(f"CauKien dòng {fr['row']}: tiết diện '{fr['section']}' không có trong sheet TietDien "
                               "lẫn model")
    # cấu kiện
    names, keys = _existing_frames(sap)
    new, dup, clash = 0, [], []
    for fr in M.frames:
        if frozenset((_key(fr["p1"]), _key(fr["p2"]))) in keys:
            dup.append(fr["row"])
        elif fr["label"] and fr["label"].upper() in names:
            clash.append(fr["row"])
        else:
            new += 1
    p["frames"] = {"new": new, "skip_existing_position": dup, "label_taken": clash}
    rods = rod_sections(mp)
    n_to = sum(1 for fr in M.frames if fr["section"].upper() in rods
               and frozenset((_key(fr["p1"]), _key(fr["p2"]))) not in keys)
    if n_to:
        p["frames"]["tension_only"] = n_to
        p["warnings"].append(f"{n_to} thanh tiết diện rod sẽ được gán tension-only (giới hạn nén = 0) – chỉ có hiệu "
                             "lực trong phân tích phi tuyến")
    if clash:
        p["errors"].append(f"CauKien dòng {clash}: mã cấu kiện đã có trong model")
    p["supports"] = len(M.supports)
    if p["locked"]:
        p["errors"].append("Model đang khóa: Analyze > Unlock Model trước khi dựng")
    p["ok"] = not p["errors"]
    return p


def build(conn, M: Model, parts=("grids", "stories", "units", "sections", "frames", "supports")) -> dict:
    sap = conn.require()
    pl = plan(conn, M)
    if not pl["ok"]:
        raise EtabsError("Còn lỗi, chưa dựng:\n- " + "\n- ".join(pl["errors"][:40]))
    rep = {"done": [], "failed": [], "created_frames": [], "supports": 0}
    with conn.units(UNITS_KN_M_C) as sap:
        if "stories" in parts and M.stories:
            zs = sorted(M.stories, key=lambda s: s[1])
            base, ups = zs[0][1], zs[1:]
            hs, prev = [], base
            for _n, z, _r in ups:
                hs.append(z - prev)
                prev = z
            n = len(ups)
            ret = sap.Story.SetStories_2(base, n, [s[0] for s in ups], hs, [True] * n, ["None"] * n,
                                         [False] * n, [0.0] * n, [0] * n)
            ret = ret[-1] if isinstance(ret, (list, tuple)) else ret
            (rep["done"] if ret == 0 else rep["failed"]).append(f"Tầng: SetStories_2 ret={ret}")
        if "grids" in parts and M.grids:
            rep["done" if _set_grids(sap, M.grids, rep) else "failed"].append(f"Trục: {len(M.grids)} trục")
        if "sections" in parts:
            _sections(conn, sap, M, rep)
        if "frames" in parts:
            names, keys = _existing_frames(sap)
            rods = rod_sections(SI.read_model(conn))
            rep["tension_only"] = []
            for fr in M.frames:
                if frozenset((_key(fr["p1"]), _key(fr["p2"]))) in keys:
                    continue
                r = sap.FrameObj.AddByCoord(*fr["p1"], *fr["p2"], "", fr["section"], fr["label"], "Global")
                if r[-1] != 0:
                    rep["failed"].append(f"CauKien dòng {fr['row']}: AddByCoord ret={r[-1]}")
                    continue
                name = r[0]
                rep["created_frames"].append(name)
                if fr["angle"]:
                    sap.FrameObj.SetLocalAxes(name, fr["angle"], 0)
                if fr["pin_i"] or fr["pin_j"]:
                    # khớp: giải phóng M2, M3 tại đầu khớp; khớp 2 đầu thì giải phóng thêm xoắn (T) đầu I để không mất ổn định
                    ii = [False, False, False, fr["pin_i"] and fr["pin_j"], fr["pin_i"], fr["pin_i"]]
                    jj = [False, False, False, False, fr["pin_j"], fr["pin_j"]]
                    rr = sap.FrameObj.SetReleases(name, ii, jj, [0.0] * 6, [0.0] * 6, 0)
                    rr = rr[-1] if isinstance(rr, (list, tuple)) else rr
                    if rr != 0:
                        rep["failed"].append(f"CauKien dòng {fr['row']}: SetReleases ret={rr}")
                if fr["section"].upper() in rods:
                    rr = _set_tc(sap, name)
                    if rr != 0:
                        rep["failed"].append(f"CauKien dòng {fr['row']}: SetTCLimits (tension-only) ret={rr}")
                    else:
                        rep["tension_only"].append(name)
            rep["done"].append(f"Cấu kiện: tạo {len(rep['created_frames'])}")
            if rep["tension_only"]:
                rep["done"].append(f"Tension-only (rod): gán {len(rep['tension_only'])} thanh")
        if "supports" in parts:
            for s in M.supports:
                r = sap.PointObj.AddCartesian(*s["p"], "", "", "Global", False, 0)
                if r[-1] != 0:
                    rep["failed"].append(f"Goi dòng {s['row']}: AddCartesian ret={r[-1]}")
                    continue
                val = [True] * 6 if s["fixed"] else [True, True, True, False, False, False]
                rr = sap.PointObj.SetRestraint(r[0], val, 0)
                rr = rr[-1] if isinstance(rr, (list, tuple)) else rr
                if rr != 0:
                    rep["failed"].append(f"Goi dòng {s['row']}: SetRestraint ret={rr}")
                else:
                    rep["supports"] += 1
            rep["done"].append(f"Gối: {rep['supports']}")
    if "units" in parts:
        # đơn vị model kN-m-C (đặt sau cùng vì các bước trên tạm đổi đơn vị rồi trả lại);
        # chuyển vị mm / diện tích thép cm² API không đặt được -> người dùng chỉnh Options > Set Units
        u0 = sap.GetPresentUnits()
        if u0 == UNITS_KN_M_C:
            rep["done"].append("Đơn vị: đã là kN-m-C (giữ nguyên, không đặt lại để giữ đơn vị tùy chỉnh)")
        else:
            ret = sap.SetPresentUnits(UNITS_KN_M_C)
            ret = ret[-1] if isinstance(ret, (list, tuple)) else ret
            (rep["done"] if ret == 0 else rep["failed"]).append(f"Đơn vị: {u0} -> kN-m-C (ret={ret})")
        rep["units_note"] = "Chuyển vị mm, diện tích thép cm²: chỉnh trong ETABS Options > Set Units (API không hỗ trợ)."
    try:
        conn.refresh_view()
    except Exception:  # noqa: BLE001
        pass
    return rep


def _set_grids(sap, grids, rep) -> bool:
    dt = sap.DatabaseTables
    gen = dt.GetTableForEditingArray("Grid Definitions - General", "", 0, [], 0, [])
    if gen[-1] != 0 or gen[2] < 1:
        rep["failed"].append("Trục: không đọc được hệ lưới (Grid Definitions - General)")
        return False
    gname = list(gen[3])[list(gen[1]).index("Name")]
    cur = dt.GetTableForEditingArray("Grid Definitions - Grid Lines", "", 0, [], 0, [])
    ver, flds = cur[0], list(cur[1])
    rows = []
    for di, gid, c, bub, _r in grids:
        rec = {"Name": gname, "LineType": f"{di} (Cartesian)", "ID": gid, "Ordinate": f"{c:g}", "BubbleLoc": bub,
               "Visible": "Yes"}
        rows += [rec.get(f, "") for f in flds]
    ret = dt.SetTableForEditingArray("Grid Definitions - Grid Lines", ver, flds, len(grids), rows)
    ret = ret[-1] if isinstance(ret, (list, tuple)) else ret
    if ret != 0:
        rep["failed"].append(f"Trục: SetTableForEditingArray ret={ret}")
        return False
    a = dt.ApplyEditedTables(True, 0, 0, 0, 0, "")
    if a[0] or a[-1] != 0:
        rep["failed"].append(f"Trục: ApplyEditedTables lỗi {a[0]}, log: {str(a[4])[:400]}")
        return False
    return True


def _sections(conn, sap, M: Model, rep):
    mp = SI.read_model(conn)
    have = set(mp.frames)
    rows = []

    def want_i(name, mat, dims):
        if name.upper() in have:
            return
        have.add(name.upper())
        s = SI.SecRow(ST.SHEET_BU, 0, name, mat, *dims, checked=True, status=SI.NEW)
        rows.append(s)

    tapered = []
    for s in M.sections:
        if s["kind"] in ("ToHop", "CanNong"):
            want_i(s["name"], s["mat"], s["dims"])
        else:
            for e in s["ends"]:
                b = ST.parse_builtup(e)
                want_i(e, s["mat"], (b.h, b.bf, b.tf, b.tw, b.bf, b.tfb))
            tapered.append(s)
    if rows:
        r = SI.apply(conn, rows)
        rep["done"].append(f"Tiết diện I: tạo {len(r.created)}")
        rep["failed"] += r.failed
    n = 0
    for s in tapered:
        if s["name"].upper() in mp.frames:
            continue
        ret = sap.PropFrame.SetNonPrismatic(s["name"], 1, [s["ends"][0]], [s["ends"][1]], [1.0], [1], [2], [1],
                                            -1, "", "")
        ret = ret[-1] if isinstance(ret, (list, tuple)) else ret
        if ret != 0:
            rep["failed"].append(f"TietDien '{s['name']}': SetNonPrismatic ret={ret}")
        else:
            n += 1
    if tapered:
        rep["done"].append(f"Tiết diện thay đổi: tạo {n}")


def rod_sections(mp) -> set[str]:
    """Tên (UPPER) các tiết diện thanh tròn (SteelRod) trong model."""
    return {k for k, (t, _d) in mp.frames.items() if t == PROP_ROD}


def _set_tc(sap, name: str) -> int:
    """Tension-only: giới hạn nén = 0, không giới hạn kéo."""
    rr = sap.FrameObj.SetTCLimits(name, True, 0.0, False, 0.0, 0)
    return rr[-1] if isinstance(rr, (list, tuple)) else rr


def tc_limits(sap, name: str) -> dict:
    r = sap.FrameObj.GetTCLimits(name, False, 0.0, False, 0.0)
    if r[-1] != 0:
        return {"name": name, "error": f"GetTCLimits ret={r[-1]}"}
    return {"name": name, "limit_compression": r[1] if r[0] else None, "limit_tension": r[3] if r[2] else None}


def rod_frames(conn) -> list[tuple[str, str]]:
    """[(tên thanh, tiết diện)] của mọi thanh dùng tiết diện rod trong model."""
    sap = conn.require()
    rods = rod_sections(SI.read_model(conn))
    r = sap.FrameObj.GetNameList(0, [])
    out = []
    for n in list(r[1] or [])[: r[0]]:
        s = sap.FrameObj.GetSection(n, "", "")
        if s[-1] == 0 and s[0].upper() in rods:
            out.append((n, s[0]))
    return out


def set_tension_only(conn, names: list[str]) -> dict:
    sap = conn.require()
    ok, bad = [], []
    for n in names:
        (ok if _set_tc(sap, n) == 0 else bad).append(n)
    try:
        conn.refresh_view()
    except Exception:  # noqa: BLE001
        pass
    return {"tension_only": ok, "failed": bad}


def delete_frames(conn, names: list[str]) -> dict:
    sap = conn.require()
    ok, bad = [], []
    for n in names:
        r = sap.FrameObj.Delete(n, 0)
        r = r[-1] if isinstance(r, (list, tuple)) else r
        (ok if r == 0 else bad).append(n)
    try:
        conn.refresh_view()
    except Exception:  # noqa: BLE001
        pass
    return {"deleted": ok, "failed": bad}
