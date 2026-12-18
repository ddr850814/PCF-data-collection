"""验证 WELD9 dot 位置：page() 键匹配与 point_offsets 注册。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions
from pcf import render as R
from pcf.welds import derive_welds

AA = (r"C:\新建文件夹\童轶苓\后处理\3000PP02\分散粉体\000烘箱尾气风管-C0-20260105"
      r"\HQSH_Iso_Pipeline_PTFE\2105-AA-36051.pcf")
doc = load(AA)
w9 = [w for w in derive_welds(doc) if w.number == 9][0]
print("weld9.xyz =", repr(w9.xyz))

proj_holder = {}
orig_page = R.Projector.page


def page(self, p, *a, **k):
    proj_holder["proj"] = self
    r = orig_page(self, p, *a, **k)
    if isinstance(p, tuple) and abs(p[0] - 6458534.8) < 1.0 \
            and abs(p[2] - 112046.7) < 1.0:
        off = self.point_offsets.get(p)
        print(f"page({p!r}) = ({r[0]:.2f},{r[1]:.2f}) offset_reg={off}")
    return r


R.Projector.page = page

opts = RenderOptions()
opts.drawing_no = "2105-AA-36051"
render_pdf(doc, r"temp\out\aa36051_w9.pdf", opts)

proj = proj_holder.get("proj")
if proj is not None:
    print("\npoint_offsets keys near branch1:")
    for k, v in proj.point_offsets.items():
        if abs(k[0] - 6458534.78) < 5 and abs(k[2] - 112046.7) < 5:
            print(f"  key={k!r} off=({v[0]:.2f},{v[1]:.2f})")
    print("\npage(branch1 exact) =",
          tuple(round(v, 2) for v in proj.page((6458534.777, 4929650.0, 112046.702))))
    print("page(weld9.xyz)     =",
          tuple(round(v, 2) for v in proj.page(w9.xyz)))
