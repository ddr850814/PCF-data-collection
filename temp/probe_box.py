"""FL4 分解盒取证：hook iso_text + _draw_offset_box。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
import pcf.render as R
import pcf.dimensions_draw as DD
from pcf import load, render_pdf, RenderOptions

texts = []
_orig_iso = R._Canvas.iso_text


def _iso(self, baseline, message, size, *a, **k):
    texts.append((tuple(round(v, 1) for v in baseline), message))
    return _orig_iso(self, baseline, message, size, *a, **k)


R._Canvas.iso_text = _iso

boxes = []
_orig_box = DD._draw_offset_box


def _box(canvas, proj, dim, delta, axes, *a, **k):
    boxes.append((tuple(round(x, 1) for x in dim.p_from),
                  tuple(round(x, 1) for x in dim.p_to),
                  tuple(round(x, 1) for x in delta), list(axes),
                  dim.text, dim.computed_text("MM")))
    return _orig_box(canvas, proj, dim, delta, axes, *a, **k)


DD._draw_offset_box = _box

P = (r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
     r"\2105-TRIM-V11002B^2FL4.pcf")
doc = load(P)
opts = RenderOptions()
opts.drawing_no = "FL4-probe"
render_pdf(doc, r"temp/out/fl4_probe.pdf", opts)

print("=== offset boxes ===")
for b in boxes:
    print(f"from={b[0]} to={b[1]} delta={b[2]} axes={b[3]} text={b[4]!r} comp={b[5]!r}")
print("=== all iso texts ===", len(texts))
for pos, msg in texts:
    print(f"({pos[0]:6.1f},{pos[1]:6.1f}) {msg!r}")
