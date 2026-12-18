"""渲染 2105-TRIM-V11002B 全部 7 张，输出到 temp/out/ 供比对。"""
import glob
import os
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions

ROOT = r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)

for p in sorted(glob.glob(os.path.join(ROOT, "*V11002B*"))):
    stem = os.path.basename(p).replace(".pcf", "")
    doc = load(p)
    opts = RenderOptions()
    opts.drawing_no = stem
    r = render_pdf(doc, os.path.join(OUT, stem + ".pdf"), opts)
    print(stem, "pages:", len(r.dimensions) if hasattr(r, "dimensions") else "?",
          "sheets:", getattr(r, "page_width_mm", None))
