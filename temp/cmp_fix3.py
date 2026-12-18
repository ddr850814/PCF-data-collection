"""回归比对：reg_fix3 vs reg_base，剥离时间戳后逐字节比。"""
import glob
import os
import re


def norm(p):
    d = open(p, "rb").read()
    d = re.sub(rb"/CreationDate \(D:[^)]*\)", b"", d)
    d = re.sub(rb"/ModDate \(D:[^)]*\)", b"", d)
    d = re.sub(rb"/ID\s*\[?\s*<[0-9A-Fa-f]+>\s*<[0-9A-Fa-f]+>\s*\]?", b"", d)
    return d


base = r"temp/reg_base"
fix = r"temp/reg_fix3"
bf = {os.path.basename(p): p for p in glob.glob(os.path.join(base, "*.pdf"))}
ff = {os.path.basename(p): p for p in glob.glob(os.path.join(fix, "*.pdf"))}
print(len(bf), "base,", len(ff), "fix")
diff = []
for name in sorted(set(bf) & set(ff)):
    if norm(bf[name]) != norm(ff[name]):
        diff.append(name)
for name in sorted(set(bf) ^ set(ff)):
    diff.append("MISSING " + name)
print("diff:", len(diff))
for n in diff[:30]:
    print(" ", n)
