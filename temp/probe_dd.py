"""调试 106 档绘制结果与警告。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
import pcf.render as R
import pcf.dimensions_draw as DD
from pcf import load, render_pdf, RenderOptions

P = (r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
     r"\2105-TRIM-V11002B^2FL4.pcf")

calls = []
_orig_dd = R._draw_dimension


def _dd(canvas, proj, dim, *a, **k):
    ok = _orig_dd(canvas, proj, dim, *a, **k)
    calls.append((tuple(round(x, 1) for x in dim.p_from),
                  tuple(round(x, 1) for x in dim.p_to),
                  dim.computed_text("MM"), bool(k.get("box")), ok))
    return ok


R._draw_dimension = _dd

doc = load(P)
opts = RenderOptions()
opts.drawing_no = "FL4-dbg2"
r = render_pdf(doc, r"temp/out/fl4_dbg2.pdf", opts)
for c in calls:
    print(f"{c[3]=} ok={c[4]} text={c[2]!r}  {c[0]} -> {c[1]}")
print("warnings:", getattr(r, "warnings", None))
