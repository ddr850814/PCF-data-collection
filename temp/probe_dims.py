"""FL4 尺寸取证：infer_dimensions 全列 + 项目结构。"""
import sys

sys.path.insert(0, r"d:\Users\jiazheng100002\Desktop\PCF_Python")
from pcf import load
from pcf.dims import infer_dimensions

P = (r"C:\新建文件夹\童轶苓\TRIM 20260117\Trim\HQSH_Iso_Pipeline_051000-001"
     r"\2105-TRIM-V11002B^2FL4.pcf")
doc = load(P)

print("=== components ===")
for c in doc.pipelines[0].components:
    skey = c.get("SKEY")
    ident = c.get("COMPONENT-IDENTIFIER")
    eps = c.get_all("END-POINT") if hasattr(c, "get_all") else None
    print(f"id={ident} type={c.type} skey={skey!r}")
    if eps is None:
        continue

print("=== dimensions ===")
for d in infer_dimensions(doc):
    pf = tuple(round(x, 1) for x in d.p_from)
    pt = tuple(round(x, 1) for x in d.p_to)
    print(f"from={pf} to={pt} text={d.text!r} computed={d.computed_text('MM')!r} "
          f"offset={d.offset_mm} coaxial={d.coaxial}")
