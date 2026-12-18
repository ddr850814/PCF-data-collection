"""关键点最终页面坐标：挂点/支管端/焊点/管端。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions
from pcf import render as R

AA = (r"C:\新建文件夹\童轶苓\后处理\3000PP02\分散粉体\000烘箱尾气风管-C0-20260105"
      r"\HQSH_Iso_Pipeline_PTFE\2105-AA-36051.pcf")
doc = load(AA)

KEYS = {
    "CENTRE/挂点": (6458293.675, 4929650.0, 111805.6),
    "BRANCH1": (6458534.777, 4929650.0, 112046.702),
    "WELD10": (6458976.711, 4929650.0, 112488.636),
    "PIPE25左端/接点1": (6453808.079, 4929650.0, 111805.6),
    "PIPE26右端/接点2": (6460208.079, 4929650.0, 111805.6),
}
finals = {v: [] for v in KEYS.values()}
orig_page = R.Projector.page


def page(self, p, *a, **k):
    r = orig_page(self, p, *a, **k)
    for v in KEYS.values():
        if all(abs(a_ - b_) < 1e-6 for a_, b_ in zip(p, v)):
            finals[v].append(r)
    return r


R.Projector.page = page

opts = RenderOptions()
opts.drawing_no = "2105-AA-36051"
render_pdf(doc, r"temp\out\aa36051_kp.pdf", opts)

print("\n=== 最终页面坐标 ===")
for name, v in KEYS.items():
    rs = finals[v]
    uniq = sorted({(round(a, 2), round(b, 2)) for a, b in rs})
    print(f"{name}: {len(rs)} 次调用 -> {uniq}")
