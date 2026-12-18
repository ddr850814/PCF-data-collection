"""调试 box_span_keys 命中明细。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
import pcf.render as R
import pcf.dimensions_draw as DD
from pcf import load, render_pdf, RenderOptions

P = (r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
     r"\2105-TRIM-V11002B^2FL4.pcf")

_orig_chains = R._dim_chains
seen = {}


def _chains(ordered, projector, ecc_alias):
    groups = _orig_chains(ordered, projector, ecc_alias)
    for gi, members in enumerate(groups):
        seen[gi] = [(tuple(round(x, 1) for x in d.p_from),
                     tuple(round(x, 1) for x in d.p_to),
                     d.text, d.coaxial) for d in members]
    return groups


R._dim_chains = _chains

doc = load(P)
opts = RenderOptions()
opts.drawing_no = "FL4-dbg"
render_pdf(doc, r"temp/out/fl4_dbg.pdf", opts)
for gi, ms in seen.items():
    print(f"group {gi}:")
    for pf, pt, tx, cx in ms:
        print(f"   {pf} -> {pt} text={tx} coaxial={cx}")
