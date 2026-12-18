"""基线 vs 修复版 PDF diff：页内容流 md5 + 数字字符流核验。"""
import hashlib
import os
import sys
import zlib

from pypdf import PdfReader

BASE, FIX = sys.argv[1], sys.argv[2]


def content_streams(path):
    rd = PdfReader(path)
    out = []
    for pg in rd.pages:
        data = pg.get_contents().get_data()
        out.append(hashlib.md5(data).hexdigest())
    return out


def digits(path):
    rd = PdfReader(path)
    all_d = []
    for pg in rd.pages:
        txt = pg.extract_text() or ""
        all_d.extend(ch for ch in txt if ch.isdigit())
    all_d.sort()
    return "".join(all_d)


names = sorted(set(os.listdir(BASE)) & set(os.listdir(FIX)))
changed = []
for n in names:
    a, b = os.path.join(BASE, n), os.path.join(FIX, n)
    if content_streams(a) != content_streams(b):
        changed.append(n)
print(f"{len(changed)} changed / {len(names)}")
for n in changed:
    da, db = digits(a), digits(b)
    same = "digits-SAME" if da == db else "digits-DIFF"
    from collections import Counter
    ca, cb = Counter(da), Counter(db)
    delta = {k: cb[k] - ca[k] for k in set(ca) | set(cb) if cb[k] != ca[k]}
    print(f"  {n}  {same} {dict(sorted(delta.items()))}")
