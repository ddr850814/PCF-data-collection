"""提取 temp/out/ 下 PDF 每页文本，看尺寸数字。"""
import glob
import os
import sys

from pypdf import PdfReader

for p in sorted(glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                       "out", "*.pdf"))):
    name = os.path.basename(p)
    if "FL4" not in name:
        continue
    rd = PdfReader(p)
    print("=" * 20, name, len(rd.pages), "pages")
    for i, pg in enumerate(rd.pages):
        txt = pg.extract_text()
        print(f"--- page {i+1} ---")
        print(txt)
