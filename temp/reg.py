"""回归渲染脚本：语料集 → PDF 目录。用法: py -3 temp/reg.py <输出目录>"""
import glob
import os
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load, render_pdf, RenderOptions

ROOTS = [
    r"C:\新建文件夹\童轶苓\管廊\0000PP01\HQSH_Iso_Pipeline_PTFE",
    r"C:\新建文件夹\童轶苓\TFE回收\6000PP01\HQSH_Iso_Pipeline_PTFE",
    r"C:\新建文件夹\童轶苓\TFE回收\6000PPTR\HQSH_Iso_Pipeline_PTFE",
    r"C:\新建文件夹\童轶苓\废水\5000PPTR\HQSH_Iso_Pipeline_PTFE",
    r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001",
]
EXTRA = [
    r"C:\新建文件夹\童轶苓\后处理\3000PP03\后处理悬浮C1-20260424\HQSH_Iso_Pipeline_PTFE\2105-DWH-31052.pcf",
    r"C:\新建文件夹\童轶苓\后处理\3000PP03\后处理悬浮C1-20260424\HQSH_Iso_Pipeline_PTFE\2105-DWH-31052 (1).pcf",
]
OUT = sys.argv[1]
os.makedirs(OUT, exist_ok=True)

files = []
for root in ROOTS:
    files.extend(glob.glob(os.path.join(root, "*.pcf")))
files.extend(EXTRA)
files = sorted(set(files))
print(f"{len(files)} files")

fail = 0
for i, p in enumerate(files):
    stem = os.path.basename(p).replace(".pcf", "").replace("\\", "_")
    try:
        doc = load(p)
        opts = RenderOptions()
        opts.drawing_no = stem
        render_pdf(doc, os.path.join(OUT, stem + ".pdf"), opts)
    except Exception as e:
        fail += 1
        print(f"FAIL {stem}: {e}")
    if (i + 1) % 25 == 0:
        print(f"... {i+1}/{len(files)}")
print(f"done, fail={fail}")
