"""断口判据取证：AA-36051 复制品注入两种断口指纹，吸附应被拦住。

case A：WELD 23 第二端点改成 CENTRE 坐标 → 两端距 341mm>300 长跨焊缝，
        BRANCH1 命中断口端点集 → 不吸附，支管端停在偏距位 (154.1,89.0)。
case B：TEE-STUB 加 MATERIAL-LIST EXCLUDE → 接缝双写副本挂点 → 不吸附。
对照：原文件吸附生效，支管端 (151.1,94.1) 连上主管。
"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
import fitz
from pcf import load, render_pdf, RenderOptions

AA = (r"C:\新建文件夹\童轶苓\后处理\3000PP02\分散粉体\000烘箱尾气风管-C0-20260105"
      r"\HQSH_Iso_Pipeline_PTFE\2105-AA-36051.pcf")
MM = 72 / 25.4
raw = open(AA, "rb").read()
lines = raw.split(b"\r\n")
assert lines[385].strip().startswith(b"END-POINT"), lines[385]
assert lines[386].strip().startswith(b"END-POINT"), lines[386]
assert lines[452].strip() == b"SKEY    TESO", lines[452]


def tee_end(pdf):
    d = fitz.open(pdf)
    hits = []
    for dr in d[0].get_drawings():
        for it in dr["items"]:
            if it[0] != "l":
                continue
            if dr.get("dashes") and dr["dashes"] != "[] 0":
                continue
            a, b = it[1], it[2]
            for px, py in ((a.x / MM, a.y / MM), (b.x / MM, b.y / MM)):
                for tag, tx, ty in (("吸附", 151.1, 94.1), ("偏距", 154.1, 89.0)):
                    if abs(px - tx) < 0.3 and abs(py - ty) < 0.3 and tag not in hits:
                        hits.append(tag)
    print("  支管端特征点:", hits or "未找到")


# case A：长跨焊缝指纹
la = list(lines)
la[386] = (b"    END-POINT    6458293.675    4929650.000    111805.600"
           b"     700    ")
open("temp/out/break_caseA.pcf", "wb").write(b"\r\n".join(la))
# case B：接缝副本指纹
lb = list(lines)
lb.insert(452, b"    MATERIAL-LIST    EXCLUDE")
open("temp/out/break_caseB.pcf", "wb").write(b"\r\n".join(lb))

opts = RenderOptions()
opts.drawing_no = "t"
for tag, pcf in (("对照(原文件)", AA), ("caseA 长跨WELD", r"temp\out\break_caseA.pcf"),
                 ("caseB EXCLUDE副本", r"temp\out\break_caseB.pcf")):
    print(tag)
    doc = load(pcf)
    render_pdf(doc, r"temp\out\break_%s.pdf" % tag[:2], opts)
    tee_end(r"temp\out\break_%s.pdf" % tag[:2])
print("吸附位=(151.1,94.1) 连上主管 / 偏距位=(154.1,89.0) 断口如实")
