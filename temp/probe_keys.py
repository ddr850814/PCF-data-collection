"""打印 box_span_keys 与各档 key 对照。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
import pcf.render as R
from pcf import load, render_pdf, RenderOptions

P = (r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
     r"\2105-TRIM-V11002B^2FL4.pcf")

orig_span = R._span_axes


def _span(proj, p_from, delta, inch_f):
    axes = orig_span(proj, p_from, delta, inch_f)
    print(f"    span_axes({tuple(round(x,1) for x in p_from)}, "
          f"delta={tuple(round(x,1) for x in delta)}) -> {axes}")
    return axes


R._span_axes = _span

doc = load(P)
opts = RenderOptions()
opts.drawing_no = "FL4-keys"
render_pdf(doc, r"temp/out/fl4_keys.pdf", opts)
