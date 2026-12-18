"""接图块取证：_draw_line_tie_in 调用与 cont 解析状态。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions
from pcf import render as R
from pcf.continuations import build_continuation_map

AA = (r"C:\新建文件夹\童轶苓\后处理\3000PP02\分散粉体\000烘箱尾气风管-C0-20260105"
      r"\HQSH_Iso_Pipeline_PTFE\2105-AA-36051.pcf")
doc = load(AA)

conts = build_continuation_map([("2105-AA-36051", doc)])
print("continuations:")
for k, cl in conts.items():
    for c in cl:
        print(f"  {k}: point={tuple(round(v,1) for v in c.point)} "
              f"label={c.label!r} sheets={c.sheets} "
              f"resolved={getattr(c,'resolved',None)}")

calls = []
orig = R._draw_line_tie_in


def tie(canvas, proj, cont, doc_, options):
    at = proj.page(cont.point)
    calls.append(at)
    print(f"TIE-IN at page=({at[0]:.2f},{at[1]:.2f}) label={cont.label!r}")
    return orig(canvas, proj, cont, doc_, options)


R._draw_line_tie_in = tie

opts = RenderOptions()
opts.drawing_no = "2105-AA-36051"
render_pdf(doc, r"temp\out\aa36051_tie.pdf", opts)
print("tie-in calls:", len(calls))
