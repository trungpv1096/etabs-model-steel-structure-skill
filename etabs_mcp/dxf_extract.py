"""Đọc file DXF bản vẽ kết cấu -> JSON gọn để Claude phân tích (trục, cột, kèo, giằng...).

Chạy bằng Python của MCP:  D:\\Tools\\etabs_mcp\\.venv\\Scripts\\python.exe -I dxf_extract.py <lệnh> <file.dxf> [tùy chọn]

Lệnh:
  info      đơn vị bản vẽ ($INSUNITS), khung bao, danh sách layer + số đối tượng mỗi loại, danh sách block
  entities  liệt kê đối tượng (lọc --layer, --types, --block, --bbox), tọa độ theo đơn vị bản vẽ
  texts     liệt kê chữ (TEXT, MTEXT, ATTRIB trong block) – dùng tìm tên trục, ký hiệu cấu kiện, cao độ
DWG: ezdxf không đọc DWG – lưu ra DXF từ AutoCAD (Save As > DXF) trước.
Chỉ đọc file, không sửa / ghi gì vào bản vẽ.
"""
from __future__ import annotations

import argparse
import collections
import json
import math
import sys

import ezdxf
from ezdxf import bbox

UNITS = {0: "không đặt", 1: "inch", 2: "feet", 4: "mm", 5: "cm", 6: "m"}


def _pt(p, nd=3):
    return [round(float(v), nd) for v in tuple(p)[:3]]


def _text(e) -> str:
    if e.dxftype() == "MTEXT":
        return e.plain_text().strip()
    return (e.dxf.text or "").strip()


def info(doc, args):
    msp = doc.modelspace()
    layers = collections.defaultdict(collections.Counter)
    for e in msp:
        layers[e.dxf.layer][e.dxftype()] += 1
    ext = bbox.extents(msp, fast=True)
    blocks = collections.Counter(e.dxf.name for e in msp.query("INSERT"))
    return {
        "file": args.file,
        "insunits": UNITS.get(doc.header.get("$INSUNITS", 0), doc.header.get("$INSUNITS")),
        "extents": {"min": _pt(ext.extmin), "max": _pt(ext.extmax)} if ext.has_data else None,
        "layers": {k: dict(v) for k, v in sorted(layers.items())},
        "blocks_inserted": dict(blocks.most_common(60)),
    }


def _in_bbox(points, box):
    if not box:
        return True
    x0, y0, x1, y1 = box
    return any(x0 <= p[0] <= x1 and y0 <= p[1] <= y1 for p in points)


def _entity(e):
    t = e.dxftype()
    d = {"type": t, "layer": e.dxf.layer, "handle": e.dxf.handle}
    if t == "LINE":
        d["start"], d["end"] = _pt(e.dxf.start), _pt(e.dxf.end)
        d["length"] = round(math.dist(e.dxf.start, e.dxf.end), 3)
        pts = [d["start"], d["end"]]
    elif t in ("LWPOLYLINE", "POLYLINE"):
        pts = [_pt(p) for p in (e.get_points("xy") if t == "LWPOLYLINE" else [v.dxf.location for v in e.vertices])]
        d["points"], d["closed"] = pts, bool(e.closed if t == "LWPOLYLINE" else e.is_closed)
    elif t in ("CIRCLE", "ARC"):
        d["center"], d["radius"] = _pt(e.dxf.center), round(e.dxf.radius, 3)
        pts = [d["center"]]
    elif t in ("TEXT", "MTEXT"):
        d["text"], d["insert"] = _text(e), _pt(e.dxf.insert)
        d["height"] = round(e.dxf.char_height if t == "MTEXT" else e.dxf.height, 3)
        pts = [d["insert"]]
    elif t == "INSERT":
        d["block"], d["insert"] = e.dxf.name, _pt(e.dxf.insert)
        d["rotation"] = round(e.dxf.rotation, 3)
        d["attribs"] = {a.dxf.tag: a.dxf.text for a in e.attribs}
        pts = [d["insert"]]
    elif t == "DIMENSION":
        try:
            d["measurement"] = round(e.get_measurement(), 3)
        except Exception:  # noqa: BLE001
            d["measurement"] = None
        d["text_override"] = e.dxf.get("text", "")
        d["defpoint"] = _pt(e.dxf.defpoint)
        pts = [d["defpoint"]]
    else:
        return None, []
    return d, pts


def entities(doc, args):
    msp = doc.modelspace()
    types = set(t.strip().upper() for t in args.types.split(",")) if args.types else None
    out = []
    for e in msp:
        if args.layer and e.dxf.layer not in args.layer:
            continue
        if types and e.dxftype() not in types:
            continue
        if args.block and (e.dxftype() != "INSERT" or e.dxf.name not in args.block):
            continue
        d, pts = _entity(e)
        if d is None or not _in_bbox(pts, args.bbox):
            continue
        out.append(d)
    n = len(out)
    return {"count": n, "truncated": n > args.limit, "entities": out[: args.limit]}


def texts(doc, args):
    msp = doc.modelspace()
    out = []
    for e in msp:
        if args.layer and e.dxf.layer not in args.layer:
            continue
        if e.dxftype() in ("TEXT", "MTEXT"):
            p = _pt(e.dxf.insert)
            if _in_bbox([p], args.bbox):
                out.append({"text": _text(e), "insert": p, "layer": e.dxf.layer})
        elif e.dxftype() == "INSERT":
            p = _pt(e.dxf.insert)
            if _in_bbox([p], args.bbox):
                for a in e.attribs:
                    if a.dxf.text.strip():
                        out.append({"text": a.dxf.text.strip(), "insert": _pt(a.dxf.insert), "layer": e.dxf.layer,
                                    "block": e.dxf.name, "tag": a.dxf.tag})
    if args.match:
        m = args.match.lower()
        out = [t for t in out if m in t["text"].lower()]
    n = len(out)
    return {"count": n, "truncated": n > args.limit, "texts": out[: args.limit]}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cmd", choices=["info", "entities", "texts"])
    ap.add_argument("file")
    ap.add_argument("--layer", action="append", help="lọc layer (lặp lại được)")
    ap.add_argument("--types", help="vd. LINE,LWPOLYLINE,INSERT")
    ap.add_argument("--block", action="append", help="lọc tên block (INSERT)")
    ap.add_argument("--bbox", type=float, nargs=4, metavar=("X0", "Y0", "X1", "Y1"), help="chỉ lấy trong khung")
    ap.add_argument("--match", help="texts: lọc chữ chứa chuỗi này")
    ap.add_argument("--limit", type=int, default=500)
    args = ap.parse_args()
    if args.file.lower().endswith(".dwg"):
        sys.exit("File DWG: ezdxf không đọc được – lưu ra DXF từ AutoCAD trước.")
    try:
        doc = ezdxf.readfile(args.file)
    except ezdxf.DXFStructureError:
        from ezdxf import recover
        doc, _aud = recover.readfile(args.file)
    res = {"info": info, "entities": entities, "texts": texts}[args.cmd](doc, args)
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
