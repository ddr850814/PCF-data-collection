"""AA-36051 幻影件取证：hook 幻影绘制与 dashed，对比管端页面坐标。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions
from pcf import render as R

AA = (r"C:\新建文件夹\童轶苓\后处理\3000PP02\分散粉体\000烘箱尾气风管-C0-20260105"
      r"\HQSH_Iso_Pipeline_PTFE\2105-AA-36051.pcf")
PG = (r"C:\新建文件夹\童轶苓\后处理\3000PP01\分散凝聚工序-C1-20260206"
      r"\HQSH_Iso_Pipeline_PTFE\2105-PG-35001.pcf")
doc = load(AA)
nb = {"2105-PG-35001": load(PG)}

orig_ph = R._draw_phantom_mate
PH = []


def ph(canvas, proj, d_, cont, options):
    at = proj.page(cont.point)
    PH.append((cont.point, at))
    print(f"PHANTOM cont at world={tuple(round(v,1) for v in cont.point)} "
          f"page=({at[0]:.1f},{at[1]:.1f}) inboard={cont.inboard} "
          f"label={cont.label!r} sheets={cont.sheets}")
    return orig_ph(canvas, proj, d_, cont, options)


R._draw_phantom_mate = ph

orig_dash = R._Canvas.dashed
DASH = []


def dashed(self, a, b, **k):
    import traceback
    st = traceback.extract_stack()
    frame = [f"{f.filename.split(chr(92))[-1]}:{f.lineno}:{f.name}"
             for f in st[-4:-1]]
    DASH.append((a, b, frame))
    return orig_dash(self, a, b, **k)


R._Canvas.dashed = dashed

orig_page = R.Projector.page
PROJ = []


def page(self, w, *a, **k):
    r = orig_page(self, w, *a, **k)
    PROJ.append((w, r))
    return r


R.Projector.page = page

opts = RenderOptions()
opts.drawing_no = "2105-AA-36051"
opts.neighbour_docs = nb
render_pdf(doc, r"temp\out\aa36051_ph.pdf", opts)

print("\n=== dashed segs ===")
for a, b, fr in DASH:
    print(f"  ({a[0]:.1f},{a[1]:.1f})->({b[0]:.1f},{b[1]:.1f})  <= {fr[-1]}")

print("\n=== page() of joint pts & pipe ends ===")
for w, r in PROJ:
    ws = tuple(round(v, 1) for v in w)
    if ws in [(6453808.1, 4929650.0, 111805.6), (6460208.1, 4929650.0, 111805.6),
              (6458293.7, 4929650.0, 111805.6)]:
        print(f"  world={ws} page=({r[0]:.1f},{r[1]:.1f})")
