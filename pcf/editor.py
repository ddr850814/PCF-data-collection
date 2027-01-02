"""管线建模数据层：元件库（尺寸）+ 等级库（引用/范围/端面）+ 放置模型。

三库定稿（2026-12-25 第三批，用户逐条确认）：
- **元件库** components.db 只存尺寸：bore_table 管径表（标准 DN 全系列，
  尺寸行口径必须取自表内，可维护）+ sets（型号×尺寸套，同型号可挂多套
  如 GB I系列/ASME/厂家）+ sizes（每套按管径分数据行）
- **等级库** specs.db 只存引用与约束：specs（等级名）+ spec_refs
  （声明式：类别+压力等级+允许口径范围+端口类型，不绑元件套）；等级
  选料=元件库「类别+等级匹配声明」的实际尺寸行 ∩ 范围，等级里没有的
  管径不出现，库内新增同类别同等级料号自动进入等级
- **选料双管径下拉**：大端管径（所有元件）+ 小端管径（变径件过滤；
  「全部」时非变径件照常列出）
- 等级引用行的端口类型（FL/BW/SW…）覆盖元件库缺省端面
- 几何语义（不变）：直通占距/弯头绕轴转角/TEE 支管端开放/OLET 零占距/
  CAP·盲板拓扑封死/偏心变径 z 落差
"""

from __future__ import annotations

import json
import math
import os
import re
import sqlite3
from dataclasses import asdict, dataclass, field, fields

from .i18n import tr

# 世界轴向（PCF 惯例：x 东、y 北、z 上），单位 mm
DIRS: dict[str, tuple[int, int, int]] = {
    "+X": (1, 0, 0), "-X": (-1, 0, 0),
    "+Y": (0, 1, 0), "-Y": (0, -1, 0),
    "+Z": (0, 0, 1), "-Z": (0, 0, -1),
}

# 类别全集（语料实测名；INSTRUMENT=仪表件 313 件、MISC-COMPONENT=杂项
# 占距件 18 件，2026-12-27 依语料统计补入——两者均为 EP=2 直通占距件，
# 语义同 VALVE）
CATEGORIES = ("PIPE", "ELBOW", "FLANGE", "VALVE", "GASKET",
              "REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC", "FLANGE-BLIND",
              "CAP", "TEE", "OLET", "COUPLING", "PIPE-FIXED", "TEE-STUB",
              "INSTRUMENT", "MISC-COMPONENT")

# 变径类：选料需要双管径（大端+小端）
REDUCING_CATEGORIES = ("REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC",
                       "COUPLING")

# 每类专属尺寸字段（GUI 编辑表单按类别动态渲染）
CATEGORY_FIELDS: dict[str, tuple[str, ...]] = {
    "PIPE": ("weight", "max_len"),
    "ELBOW": ("angle", "bend_radius", "weight"),
    "FLANGE": ("thickness", "weight"),
    "VALVE": ("thickness", "weight"),
    "GASKET": ("thickness", "weight"),
    "REDUCER-CONCENTRIC": ("bore2", "thickness", "weight"),
    "REDUCER-ECCENTRIC": ("bore2", "thickness", "ecc_drop", "weight"),
    "FLANGE-BLIND": ("thickness", "weight"),
    "CAP": ("thickness", "weight"),
    "TEE": ("bore2", "branch_conn", "c_len", "m_len", "weight"),
    "OLET": ("bore2", "m_len", "weight"),
    "COUPLING": ("bore2", "thickness", "weight"),
    "PIPE-FIXED": ("weight", "max_len"),
    "TEE-STUB": ("bore2", "m_len", "weight"),
    "INSTRUMENT": ("bore2", "branch_conn", "m_len", "thickness", "weight"),
    "MISC-COMPONENT": ("thickness", "weight"),
}

# 拓扑封死类别：放置后主管方向末端关闭
END_CLOSED_CATEGORIES = ("FLANGE-BLIND", "CAP")

# 新建缺省 SKEY（语料实测通配权威；阀门/支管台/仪表/杂项必填不设缺省
# ——语料符号多样（仪表 SV**/II**/CV**、杂项 NC**），放错符号比不放假
# 提示更糟，一律从等级引用行配）
DEFAULT_SKEYS = {
    "PIPE": "", "ELBOW": "ELBW", "FLANGE": "FLWN", "VALVE": "",
    "GASKET": "", "REDUCER-CONCENTRIC": "RC**",
    "REDUCER-ECCENTRIC": "RE**", "FLANGE-BLIND": "FLBL", "CAP": "CAP",
    "TEE": "TE**", "OLET": "", "COUPLING": "", "PIPE-FIXED": "",
    "TEE-STUB": "TESO", "INSTRUMENT": "", "MISC-COMPONENT": "",
}

# 预置管径表（GB/T 1047 DN 系列 mm；用户可在元件库弹窗维护）
DEFAULT_BORE_TABLE = (6, 8, 10, 15, 20, 25, 32, 40, 50, 65, 80, 90, 100,
                      125, 150, 200, 250, 300, 350, 400, 450, 500, 600,
                      700, 800, 900, 1000, 1200, 1400, 1600, 1800, 2000)

# 英制元件库缺省管径表（NPS 英寸数值）。库内 bore 数值语义跟随库单位：
# 公制库 50=DN50mm（≈2 英寸），英制库 2=2 英寸、50=50 英寸——同一数值
# 两个体系意义完全不同，故单位在建库时锁定、导入按单位族过滤
DEFAULT_BORE_TABLE_INCH = (0.125, 0.25, 0.375, 0.5, 0.75, 1.0, 1.25, 1.5,
                           2.0, 2.5, 3.0, 3.5, 4.0, 5.0, 6.0, 8.0, 10.0,
                           12.0, 14.0, 16.0, 18.0, 20.0, 24.0, 30.0, 36.0,
                           42.0, 48.0)

# 口径 → 标准实际外径 mm（2027-01-01 弯管倍率定稿「D 分母=实际外径」：
# 语料实测 DN20 弯 R80.01=3D（80.01÷26.9）、DN25 弯 R100.2=3D（÷33.7）
# ——除 DN 得 4D 是错的；公制=EN 10220 系列，英制=NPS 外径恒定值
# ASME B36.10）。管径表 od 列种子按此预填，可手工改录非标外径
_BORE_OD_MM = {
    6: 10.2, 8: 13.5, 10: 17.2, 15: 21.3, 20: 26.9, 25: 33.7,
    32: 42.4, 40: 48.3, 50: 60.3, 65: 76.1, 80: 88.9, 90: 101.6,
    100: 114.3, 125: 139.7, 150: 168.3, 200: 219.1, 250: 273.0,
    300: 323.9, 350: 355.6, 400: 406.4, 450: 457.0, 500: 508.0,
    600: 610.0, 700: 711.0, 800: 813.0, 900: 914.0, 1000: 1016.0,
    1200: 1219.0, 1400: 1422.0, 1600: 1626.0, 1800: 1829.0,
    2000: 2032.0,
}
_BORE_OD_INCH = {
    0.125: 10.3, 0.25: 13.7, 0.375: 17.1, 0.5: 21.3, 0.75: 26.9,
    1.0: 33.4, 1.25: 42.2, 1.5: 48.3, 2.0: 60.3, 2.5: 73.0,
    3.0: 88.9, 3.5: 101.6, 4.0: 114.3, 5.0: 141.3, 6.0: 168.3,
    8.0: 219.1, 10.0: 273.0, 12.0: 323.9, 14.0: 355.6, 16.0: 406.4,
    18.0: 457.0, 20.0: 508.0, 24.0: 610.0, 30.0: 762.0, 36.0: 914.0,
    42.0: 1067.0, 48.0: 1219.0,
}


def _seed_od(bore: float, unit: str) -> float:
    """口径 → 种子外径（库单位族查表；表外口径=0 未录）。"""
    table = _BORE_OD_MM if unit == "MM" else _BORE_OD_INCH
    for k, v in table.items():
        if abs(bore - k) < 0.05:
            return v
    return 0.0

# 旧单库（components.db/specs.db）迁移注册名
DEFAULT_LIB_NAME = "默认"


def bore_label(bore: float, unit: str = "MM") -> str:
    """管径显示：公制 DN50；英制数值即英寸（2、1/2 系以 2\" 显示）。"""
    return f"DN{bore:g}" if unit == "MM" else f'{bore:g}"'


def bore_value(text: str) -> float:
    """解析 bore_label 产物或裸数值（DN50 / 2\" / 2 → 数值）。负值拒绝
    （复查修复：左全角引号一并剥除、负数抛 ValueError）。"""
    t = (text or "").strip().replace('"', "").replace("”", "") \
        .replace("“", "")
    v = float(t.replace("DN", "").replace("dn", "").strip())
    if not math.isfinite(v) or v < 0:
        raise ValueError("口径必须是不小于 0 的数字")
    return v


def _num_bound(v) -> float:
    """数值列入库校验：口径范围等数值字段只收有限非负数字。"""
    try:
        f = float(v if v not in (None, "") else 0)
    except (TypeError, ValueError):
        raise ValueError("数值字段必须是数字")
    if not math.isfinite(f) or f < 0:
        raise ValueError("数值字段必须是不小于 0 的数字")
    return f

# 端口对接表缺省白名单（放置校验：两端端面声明齐全时必须在表内才可
# 直接对接）。任一端空=未声明放行。承口(SW)只能插平端(PL)，故无 SW-SW。
# 平端统一写 PL（2027-01-01 定稿「统一成 PL 去掉 PE」：语料 805 处全
# PL、PE 0 处，建模端历史引入的 PE 废弃）。
# WA=对夹端（2026-12-27 定稿「对夹只用一组螺栓贯穿」）：阀体无法兰面，
# 夹在两片法兰之间——WA 贴法兰面（垫片夹持）或对夹阀背靠背。垫片端面
# 2027-01-02 定稿也归 WA（夹持件同语义，展开时强制）：法兰-垫片-法兰
# 由 FL-WA/WA-FL 放行，垫片贴对夹阀靠 WA-WA，贴光管/焊端天然禁掉；
# FL 与 PL 不再放行（原为垫片加的 FL-PL 已删，垫片不再走 PL）。
DEFAULT_PORT_MATES = (
    ("FL", "FL"),    # 法兰面对法兰面：螺栓对接（垫片可选）
    ("BW", "BW"),    # 对焊端对对焊端
    ("THD", "THD"),  # 螺纹端（内外螺纹按料号，同码视为可旋合）
    ("PL", "PL"),    # 平端对平端
    ("SW", "PL"),    # 承插焊承口 × 平端管
    ("THD", "PL"),   # 螺纹端 × 平端
    ("WA", "FL"),    # 对夹端（含垫片）× 法兰面：夹持（一组螺栓贯穿）
    ("WA", "WA"),    # 对夹端 × 对夹端：双阀/垫片背靠背
)


def port_mates_ok(a: str, b: str, port_mates) -> bool:
    """端口对接白名单判定。任一端空=未声明放行；对称查询。"""
    a, b = (a or "").strip().upper(), (b or "").strip().upper()
    if not a or not b:
        return True
    return frozenset((a, b)) in port_mates

# 90° 长半径弯头缺省腿长系数：R = 1.5 × NPS 英寸
ELBOW_RATIO = 1.5

# 虚拟等级：不加入任何等级时按全元件库选料
ALL_SPEC = "（全部等级）"


def data_dir() -> str:
    """库文件目录：%APPDATA%\\PCF收集（不可写时退回用户目录）。"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "PCF收集")


def components_db_path() -> str:
    return os.path.join(data_dir(), "components.db")


def specs_db_path() -> str:
    return os.path.join(data_dir(), "specs.db")


# 兼容旧引用（材料库=元件库）
def materials_db_path() -> str:
    return components_db_path()


# ---------------------------------------------------------------------------
# 库清单（libraries.json）：元件库/等级库各可建多个实例。
#
# 清单只记 名→文件；单位存各元件库 db 内 meta 表（自描述，清单丢失
# 不丢单位）。首次读清单（json 不存在）把旧单库注册为「默认」——旧
# 库 bore 语义恒为公制 DN，meta.unit 缺省写 MM。等级引用行记录所属
# 元件库名（spec_refs.lib），跨库引用在展开时按名解析。


def libraries_manifest_path() -> str:
    return os.path.join(data_dir(), "libraries.json")


def _lib_file_stem(name: str) -> str:
    """库名 → 安全文件名片段（Windows 非法字符与空白转下划线）。"""
    return re.sub(r'[\\/:*?"<>|\s]+', "_", (name or "").strip()) or "lib"


def _load_manifest() -> tuple[dict, bool]:
    """读清单 → ({"components":[{name,file}…], "specs":[…]}, 是否首次)。

    json 不存在或损坏视为首次：扫描 data_dir 下旧单库注册「默认」。
    条目文件丢失不剔除（打开时按空库重建，库名保留）。"""
    path = libraries_manifest_path()
    data: dict | None = None
    try:
        with open(path, "r", encoding="utf-8") as fh:
            loaded = json.load(fh)
        if isinstance(loaded, dict):
            data = loaded
    except (OSError, ValueError):
        data = None
    fresh = data is None
    if data is None:
        data = {}
    comps = data.get("components")
    specs = data.get("specs")
    out = {"components": comps if isinstance(comps, list) else [],
           "specs": specs if isinstance(specs, list) else []}
    if fresh:
        base = data_dir()
        # 旧单库（默认名）优先注册；清单丢失后按命名约定扫描恢复
        # 其余库（components_库名.db / specs_库名.db，名字从文件名还原，
        # 原名含非法字符已被文件名化，还原不精确但数据不丢）
        names = sorted(os.listdir(base)) if os.path.isdir(base) else []
        if os.path.exists(components_db_path()):
            out["components"].append(
                {"name": DEFAULT_LIB_NAME, "file": "components.db"})
        taken = {e["name"] for e in out["components"]}
        for fn in names:
            m = re.fullmatch(r"components_(.+)\.db", fn)
            if m and m.group(1) not in taken:
                out["components"].append({"name": m.group(1), "file": fn})
                taken.add(m.group(1))
        if os.path.exists(specs_db_path()):
            out["specs"].append({"name": DEFAULT_LIB_NAME,
                                 "file": "specs.db"})
        taken = {e["name"] for e in out["specs"]}
        for fn in names:
            m = re.fullmatch(r"specs_(.+)\.db", fn)
            if m and m.group(1) not in taken:
                out["specs"].append({"name": m.group(1), "file": fn})
                taken.add(m.group(1))
    return out, fresh


def _save_manifest(data: dict) -> None:
    path = libraries_manifest_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def _manifest_entries(kind: str) -> list[tuple[str, str]]:
    """清单条目 → [(库名, 文件名)]。"""
    data, fresh = _load_manifest()
    if fresh:
        _save_manifest(data)
    out = []
    for e in data.get(kind) or []:
        if isinstance(e, dict) and e.get("name"):
            out.append((str(e["name"]), str(e.get("file") or "")))
    return out


def list_component_libs() -> list[tuple[str, str]]:
    return _manifest_entries("components")


def list_spec_libs() -> list[tuple[str, str]]:
    return _manifest_entries("specs")


def component_lib_path(name: str) -> str:
    for n, f in list_component_libs():
        if n == name:
            return os.path.join(data_dir(), f)
    raise ValueError(f"元件库 {name} 不存在")


def spec_lib_path(name: str) -> str:
    for n, f in list_spec_libs():
        if n == name:
            return os.path.join(data_dir(), f)
    raise ValueError(f"等级库 {name} 不存在")


def _lib_filename(data: dict, kind: str, prefix: str, name: str) -> str:
    """新库文件名：默认名复用旧单库文件，其余 prefix_库名.db，撞名加序号。"""
    if name == DEFAULT_LIB_NAME:
        fixed = "components.db" if kind == "components" else "specs.db"
        return fixed
    used = {e.get("file") for e in data.get(kind) or []}
    base = f"{prefix}_{_lib_file_stem(name)}.db"
    file, n = base, 1
    while file in used or os.path.exists(os.path.join(data_dir(), file)):
        n += 1
        file = f"{prefix}_{_lib_file_stem(name)}-{n}.db"
    return file


def create_component_lib(name: str, unit: str = "MM") -> ComponentsLibrary:
    """新建元件库：单位在建库时锁定（MM=公制 DN / INCH=英制英寸），
    管径表按单位预置种子。重名拒绝。"""
    name = (name or "").strip()
    if not name:
        raise ValueError("元件库名称不能为空")
    unit = (unit or "").strip().upper()
    if unit not in ("MM", "INCH"):
        raise ValueError(f"未知管径单位：{unit}")
    data, fresh = _load_manifest()
    if fresh:
        _save_manifest(data)
    if any(e["name"] == name for e in data["components"]):
        raise ValueError(f"元件库 {name} 已存在")
    file = _lib_filename(data, "components", "components", name)
    lib = ComponentsLibrary(os.path.join(data_dir(), file),
                            unit=unit, name=name)
    lib.initialize()
    data["components"].append({"name": name, "file": file})
    _save_manifest(data)
    return lib


def create_spec_lib(name: str) -> SpecsLibrary:
    """新建等级库（等级只存引用与约束，无单位语义）。"""
    name = (name or "").strip()
    if not name:
        raise ValueError("等级库名称不能为空")
    data, fresh = _load_manifest()
    if fresh:
        _save_manifest(data)
    if any(e["name"] == name for e in data["specs"]):
        raise ValueError(f"等级库 {name} 已存在")
    file = _lib_filename(data, "specs", "specs", name)
    specs = SpecsLibrary(path=os.path.join(data_dir(), file), name=name)
    specs.initialize()
    data["specs"].append({"name": name, "file": file})
    _save_manifest(data)
    return specs


def _try_remove_db(file: str) -> bool:
    """删库文件：库方法用 with 连接不显式 close，连接对象回收时机不定
    （Windows 上未关连接锁文件）——删除前强制 GC 回收全部连接再试。
    返回是否已删除（文件本就不存在也算成功）；仍被占用返回 False。"""
    import gc
    path = os.path.join(data_dir(), file)
    if not os.path.exists(path):
        return True
    for _ in range(3):
        gc.collect()
        try:
            os.remove(path)
            return True
        except PermissionError:
            pass
        except OSError:
            return False
    return False


def _remove_lib_entry(kind: str, name: str) -> None:
    """清单移除条目 + 删库文件（复查修复：先删文件，删不掉保留条目并
    抛错——原实现先删清单再静默放弃删文件，残留 db 在重建同名「默认」
    库时会整套复活旧数据）。"""
    data, _ = _load_manifest()
    hit = next((e for e in data[kind] if e["name"] == name), None)
    if hit is None:
        raise ValueError(
            (f"元件库 {name} 不存在" if kind == "components"
             else f"等级库 {name} 不存在"))
    file = hit.get("file") or ""
    if file and not _try_remove_db(file):
        raise OSError(
            f"库文件 {file} 仍被占用，删除失败——请关闭占用后重试（库条目保留）")
    data[kind].remove(hit)
    _save_manifest(data)


def remove_component_lib(name: str) -> None:
    """从清单移除并删除元件库文件。等级库引用该库的引用行失效
    （展开时按名解析不到即跳过），不自动清理。"""
    _remove_lib_entry("components", name)


def remove_spec_lib(name: str) -> None:
    _remove_lib_entry("specs", name)


@dataclass
class MaterialItem:
    """选料视图（等级展开产物）：尺寸来自元件库，SKEY/描述/端面/规格
    来自等级引用行（等级上下文决定表现）。"""

    category: str = "PIPE"
    item_code: str = ""          # 型号/料号（元件库套级）
    set_name: str = ""           # 尺寸套名（同型号多套）
    description: str = ""        # 零件描述（等级引用行配）
    skey: str = ""               # 等级引用行配（空=类别缺省兜底）
    bore: float = 0.0            # 主口径 DN mm（必须 ∈ 管径表）
    bore2: float = 0.0           # 副口径：变径小端/TEE·OLET 支径
    connection: str = ""         # 端口类型（等级引用行配）
    piping_spec: str = ""        # 等级名（PIPING-SPEC 语义）
    thickness: float = 0.0       # 轴向占距（语义随类别）
    bend_radius: float = 0.0     # ELBOW 弯径（0=1.5×NPS）
    angle: float = 0.0           # ELBOW 角度（度；0=未标=90°，语料缺
                                 # ANGLE 行即 90°）
    c_len: float = 0.0           # TEE C 距（0=1×NPS）
    m_len: float = 0.0           # TEE/OLET 支距 M（0=1×NPS支）
    ecc_drop: float = 0.0        # REDUCER-ECCENTRIC 偏心落差
    rating: str = ""             # 压力等级（CL150/PN16/3000#…；导入后人工
                                 # 分配，新建必填；同口径不同压力等级并存）
    weight: float = 0.0
    bolt_holes: int = 0          # 法兰螺栓孔数量：一组螺栓有几个（仅法兰
                                 # 类尺寸行维护；WA 对夹阀按参照法兰计算）
    flange_thickness: float = 0.0  # 法兰盘厚度：纯螺栓夹持长度计算用（仅
                                   # 法兰类尺寸行维护；占距 thickness 是
                                   # 元件总长，两者互不相干）
    bolt_hole_dia: float = 0.0   # 螺栓孔孔径：决定螺栓规格（M20/M24…，
                                 # 仅法兰类尺寸行维护）
    bolt_ref_rating: str = ""    # 参照法兰压力等级：端面 FL/WA 的元件按某
                                 # 压力等级法兰的螺栓孔数量计算（等级引用
                                 # 行配；为「添加螺栓」功能做数据准备）
    root_conn: str = ""          # 法兰根部端面（接管端连接码 BW/SW；存元
                                 # 件库尺寸行——等级引用行端面留空，密封面
                                 # FL 语义固定在类别里；导入时从 SKEY 尾码
                                 # 提取，同料号不同根端面拆套）
    branch_conn: str = ""        # 支口端面（TEE 支管口/三通仪表第三端的连
                                 # 接码；空=与 connection 同码。语料实测三
                                 # 通仪表主端 FL×支口 SW 异码——导入按
                                 # BRANCH1/第三 EP 尾码提取，写出时优先）
    max_len: float = 0.0         # 最长管段 mm（0=不限）：仅 PIPE/PIPE-FIXED
                                 # 尺寸行维护——定尺/运输上限，建模放置与
                                 # 属性框改长度时按此限输入最大值
    set_id: int = 0              # 元件库 sets.id（入库定位）

    def display_text(self, unit: str = "MM") -> str:
        """显示文本（复查修复：按库单位出 DN/英寸，原硬编码 DN 把英制
        2\" 显成 DN2）。"""
        code = self.item_code or "（无料号）"
        bore = bore_label(self.bore, unit)
        if self.bore2:
            bore += f"×{bore_label(self.bore2, unit)}"
        return f"[{self.category}] {bore}  {code}"

    @property
    def display(self) -> str:
        return self.display_text()

    def to_size_row(self) -> tuple:
        return (self.bore, self.bore2, self.thickness, self.bend_radius,
                self.c_len, self.m_len, self.ecc_drop, self.weight)


@dataclass
class SpecRef:
    """等级引用行：按（类别+压力等级+口径范围）声明，不绑定元件套——
    展开时从元件库动态取「该类别该等级、口径在范围内」的全部尺寸行，
    库里新增料号自动进入等级。

    SKEY/描述/端面都属等级上下文：同声明在不同等级可配不同符号、
    描述、端口（空 SKEY=类别缺省兜底，空描述=空，空端面=无连接码）。"""

    ref_id: int = 0
    category: str = ""           # 声明的元件类别（PIPE/ELBOW/FLANGE…）
    rating: str = ""             # 声明的压力等级（空=未分配）
    lib: str = ""                # 所属元件库名（跨库引用按名解析）
    bore_min: float = 0.0        # 0=不限下限
    bore_max: float = 0.0        # 0=不限上限
    connection: str = ""         # 端口类型（BW/FL/SW…）
    skey: str = ""               # 等级级 SKEY（空=DEFAULT_SKEYS 类别兜底）
    description: str = ""        # 等级级零件描述（空=无）
    bolt_ref: str = ""           # 参照法兰压力等级：端面 FL/WA 的引用按某
                                 # 压力等级法兰算螺栓孔数（空=按自身）

    def range_text(self, unit: str = "MM") -> str:
        lo = bore_label(self.bore_min, unit) if self.bore_min else "—"
        hi = bore_label(self.bore_max, unit) if self.bore_max else "—"
        return f"{lo}~{hi}"

    @property
    def range_label(self) -> str:
        return self.range_text()

    def covers(self, bore: float) -> bool:
        if self.bore_min and bore < self.bore_min - 0.05:
            return False
        if self.bore_max and bore > self.bore_max + 0.05:
            return False
        return True


@dataclass
class SpecBoltRef:
    """等级的螺栓表引用行：元件库某张螺栓表 + 口径范围。

    螺栓不参与端口匹配（无端面/SKEY 概念）：管径落在范围内的法兰，
    其螺栓规格由命中的螺栓表给出，长度按该表的圆整值向上圆整。"""

    ref_id: int = 0
    table_name: str = ""         # 螺栓表名（元件库 bolt_tables）
    lib: str = ""                # 所属元件库名（跨库引用按名解析）
    bore_min: float = 0.0        # 0=不限下限
    bore_max: float = 0.0        # 0=不限上限

    def range_text(self, unit: str = "MM") -> str:
        lo = bore_label(self.bore_min, unit) if self.bore_min else "—"
        hi = bore_label(self.bore_max, unit) if self.bore_max else "—"
        return f"{lo}~{hi}"

    @property
    def range_label(self) -> str:
        return self.range_text()

    def covers(self, bore: float) -> bool:
        if self.bore_min and bore < self.bore_min - 0.05:
            return False
        if self.bore_max and bore > self.bore_max + 0.05:
            return False
        return True


def round_up_len(value: float, step: float) -> float:
    """螺栓长度向上圆整到 step 的倍数（工程惯例：宁长勿短；step<=0
    不圆整原样返回）。浮点先收敛再除，避免 84.000000004/5 误入上档。"""
    if step <= 0:
        return value
    return math.ceil(round(value / step, 9)) * step


_BOLT_LEN_TAIL = re.compile(
    r"\s*[-—]\s*\d+(?:\.\d+)?\s*mm\s*Length\s*$", re.I)


def strip_bolt_len_tail(desc: str) -> str:
    """截掉螺栓描述尾部的长度声明（"… -  120 mm Length"）：长度随对接
    几何现算，描述库存主干，写出时再按当下长度拼回（对齐语料形态）。"""
    return _BOLT_LEN_TAIL.sub("", (desc or "").strip()).strip()


def bolt_len_description(desc: str, length: float) -> str:
    """拼语料形态的螺栓描述："… -  120 mm Length"（主干非空才拼）。"""
    desc = (desc or "").strip()
    return f"{desc} -  {length:g} mm Length" if desc else ""


# 法兰根端面提取（SKEY 尾码→连接码，2026-12-28 定稿「根部端面入元件库」）：
# FLSW 承插焊→SW、FLSO 套焊→SW（也是焊）、FLWN/FLBW 对焊→BW；FLBL 盲板
# 无根部（尾码 BL 不映射→空）。非法兰 SKEY 或无尾码 → 空。
_FLANGE_ROOT_CONN = {"SW": "SW", "SO": "SW", "BW": "BW", "WN": "BW"}


def flange_root_conn(skey: str) -> str:
    """法兰 SKEY → 根部端面码（BW/SW；非焊接法兰/盲板/无尾码 → 空）。"""
    sk = (skey or "").strip().upper()
    if not sk.startswith("FL") or len(sk) < 4:
        return ""
    return _FLANGE_ROOT_CONN.get(sk[-2:], "")


@dataclass
class ComponentSet:
    """元件库型号档案（纯身份：料号+套名，尺寸全在管径行）。"""

    set_id: int = 0
    category: str = ""
    item_code: str = ""
    set_name: str = ""

    @property
    def display(self) -> str:
        # 套名不显示（=等级名，一个元件可对应多个等级，元件层面无意义）
        code = self.item_code or "（无料号）"
        return f"[{self.category}] {code}"


@dataclass
class ChainItem:
    """一个放置动作：材料引用 + 现场参数 + 接驳位置。

    host>=0 为**挂件模式**（OLET 贴主管中部）：不占链节点、不影响主
    管方向与端点，宿主必须是已放置的 PIPE 段，中心落在 host_pos 处
    （0<pos<宿主长）；支管端开放可接续，主末端不开放。
    """

    material: MaterialItem
    length: float = 0.0         # PIPE：直管长度 mm
    angle: float = 90.0         # ELBOW：出腿绕进方向轴旋转角（右手定则）
    branch_angle: float = 90.0  # TEE/OLET：支管方向绕主管轴旋转角
    parent: int = -1
    on_branch: bool = False     # True=接驳父件支管端
    host: int = -1              # 挂件模式：宿主 PIPE 序号（>=0）
    host_pos: float = 0.0       # 挂点距宿主段起点 mm
    bend_radius: float = 0.0    # PIPE 弯管：>0=弯制（BEND），R mm（=倍率
                                # ×od 换算存）；angle 即弯角
    bend_ratio: float = 0.0     # 弯管倍率原值（D；2027-01-01 定稿「弯管
                                # 半径填倍率」：放置输入即倍率，R=bend_ratio
                                # ×实际外径 od 换算 mm 存 bend_radius；0=未
                                # 记录（旧档），写出 BEND-RADIUS 回退 R/DN）
    stem_dir: str | None = None  # VALVE：阀柄方向名（SPINDLE-DIRECTION
                                 # 原文 UP/DOWN/NORTH/SOUTH/EAST/WEST）；
                                 # None=不写行（渲染不画柄）
    leg: str = ""               # VALVE 出腿形态（2026-12-27 定稿「有出腿
                                # 的 skey 统一方法：按填的转角旋转出腿方
                                # 向」）：""=直通；"angle"=角式（链在阀处
                                # 转向，angle=出腿方位角，几何同弯头、占
                                # 距=臂长）；"tee"=三通式（直通+支管，支
                                # 方向=branch_angle，写出 BRANCH1-POINT）
    ref_leg: int = 1            # 参考端=哪条腿贴放置点（2026-12-28 定稿
                                 # 「有腿零件腿1/腿2/腿3 三选」）：1=起端/
                                 # 腿1（默认）、2=末端/腿2（TEE/三通式阀
                                 # 主管轴反转，链沿腿1 反向延续）、3=腿3
                                 # （支管口贴点，主管垂直延伸，链沿腿2 延
                                 # 续、腿1 复用支端字段开放）。非多腿零件
                                 # 只有 1/2 两态
    flat_dir: str = "DOWN"      # REDUCER-ECCENTRIC 平侧朝向（2026-12-29
                                # 定稿「放置方向与尺寸无关」：语料
                                # FLAT-DIRECTION 记录的是放置朝向，随图
                                # 而异，不落元件库——放置时选 DOWN/UP）
    close_owner: int | None = None   # 闭环绑定（2026-12-29）：本件远端与
                                # 该序号件的开放端结构性对接（补偿拉长后
                                # 坐标重合），两端从开放端集合消失——
                                # 预览橙圈消失、端点不再开放放置；
                                # None=未闭环
    close_kind: str = "end"     # 绑定端类型：end=主端/管线起点、
                                # branch=支管端
    tap_host: int = -1          # TAP 引管（2026-12-30 定稿「预览菜单
                                # 引出，宿主不限于支管台」）：宿=任意
                                # 已放链件 placed 序号（>=0）——支管台/
                                # 三通短节=根部（挂点 centre）、直管=
                                # 距宿主起点 tap_pos 处、其他有中心点
                                # 零件=中心点；方向=tap_dir 向量（弹窗
                                # 输入，优先）/angle 方位角（回退）——磨平焊接连
                                # 接，与宿主间不放焊（writer 写
                                # TAP-CONNECTION，端面 PL 对齐语料）；
                                # 占链节点末端照常开放续接
    tap_pos: float = 0.0        # TAP 挂点：宿主为直管时距宿主管起点
                                # 距离(mm)（预览点击投影预填；OLET 等
                                # 中心点宿主忽略）
    tap_conn: str = "PL"        # TAP 引出端面码（CO-ORDS 行尾；语料
                                # 全 PL=平端焊，放置时可改 BW/SW 等）
    tap_dir: tuple | None = None   # TAP 引出方向向量（2026-12-31 定稿
                                    # 「距离/端面/方向一个弹窗」）：世界坐标
                                    # (x,y,z)=(E,N,EL) 任意向量（与起点首段
                                    # 方向同语义，斜向如 (1,1,0) 亦可）；UI
                                    # 弹窗 ΔN/ΔE/ΔEL 输入；None/零向量=
                                    # 旧档回退按 angle 方位角绕宿主轴
    tap_off: float = 0.0       # TAP 挂点垂向偏移（mm；2026-12-31 定稿
                                # 「手填通用」——不限变径任何宿主可用）：
                                # 挂点=基准点+垂直宿主轴 0° 基准方向
                                # （basis_for：水平管=竖直上、立管=朝东）
                                # ×偏移；正=0° 向、负=反向、0=中心线/
                                # 件中心（正中间）
    branch_tilt: float = 0.0    # 支管倾角（度；2026-12-31 补真缺口①
                                # 「斜支口」）：0=支管⊥主管（标准三通/
                                # 支管台）；非 0=支管向朝链前进向倾斜
                                # 该角度——S3D 立管焊接三通支口斜向引
                                # 出形态（PL-12001 XV-12002A 实锤 45°
                                # 级）；TEE/OLET/TEE-STUB 的支管向共用
    bend_angle: float = 0.0     # 弯管弯曲角（度；2026-12-31 补真缺口⑥
                                # 「非 90° 弯管」）：0=90°（直角弯，语料
                                # 主流）；45° 等=语料 BEND ANGLE 288 条
                                # 实测形态；仅 PIPE 弯管（bend_radius>0）
                                # 生效，turn_angle/写出 ANGLE 用它
    c_out: float = 0.0          # TEE 出腿长（mm；2026-12-31 补真缺口②
                                # 「主管不对称」）：0=与 c_len 对称（标
                                # 准三通 2c）；>0=链前进侧出腿长独立设
                                # 定——立管焊接三通进/出腿 69/1314 实测
                                # 形态；仅 ref_leg=1 生效（ref_leg=2/3
                                # 的链向定义下不对称无独立意义）
    erection: bool = True       # 施工标记（2026-12-29 定稿对齐语料主流）：
                                # True=现场安装件（ERECTION-ITEM）、
                                # False=预制件（FABRICATION-ITEM）
    direction: str = ""         # DIRECTION 柄转方向（2026-12-29 语料核
                                # 实：578 同值/19 异值——阀杆六向正交，
                                # 异值全在立管阀且为 N 45 E/U .9 N 角度
                                # 语法=手柄在垂直阀杆平面内的偏转指向；
                                # 即 SPINDLE-DIRECTION=阀柄主方向、
                                # DIRECTION=阀柄自转方向。自由文本，
                                # 空=不写）
    flow: str = ""              # FLOW 流向码（语料数值型，如 1/3；
                                # 空=不写）
    note: str = ""              # 零件注释（2026-12-29：语料 95% MESSAGE
                                # 锚点重合零件点——如管架段「Do Not Cut
                                # Hole In Pipe」；非空时 writer 紧跟该件
                                # 写 MESSAGE 记录，锚点=零件点下偏 95mm
                                # （语料摆放惯例，避免压管线））
    pad: bool = False           # 补板圈（2026-12-29 语料核实：74 例全部
                                # MASTER 指向 TEE-STUB——挂件类跟随项，
                                # writer 在该挂件记录后写 REINFORCEMENT-
                                # PAD 块，MATERIAL-LIST EXCLUDE 不进 BOM）
    pad_weight: float = 0.0     # 补板圈重量（WEIGHT 行，语料实测有值）
    spec_overrides: dict = field(default_factory=dict)
                                # 件级规格覆盖（2026-12-29 语料实锤：五个
                                # SPEC 每件一行且同管线内值变化 3815 组——
                                # 键→非空值覆盖管线默认，空=用默认；值域如
                                # INSULATION-SPEC 的 C/H/HC/None 照写原样）

    @property
    def flip(self) -> bool:
        """参考端=腿2/零件终点：占位/链方向不变，变径类大小端调换（小
        端贴放置点）+偏心落差侧反转；对称件（弯头/直管/阀法）无差异。
        旧字段名保留为 ref_leg==2 的派生属性（只读），既有读点零改。"""
        return self.ref_leg == 2


@dataclass
class ChainCap:
    """端点装饰：管口/接图线（不占链节点、不改拓扑）。

    owner=-1 挂**管线起点**（管线从设备口出来/从另一张图接进来的
    声明位置），owner>=0 挂该链件开放端（on_branch=True 支端，否则
    主末端）。CO-ORDS=挂点坐标（cap_point 重放求得），kind 决定 PCF
    记录类型：nozzle→END-CONNECTION-EQUIPMENT（渲染端虚线 NZ 符号+
    信息块），pipeline→END-CONNECTION-PIPELINE（渲染端 SEE ISO 标注
    块）。ref=CONNECTION-REFERENCE 文本（$ 为 ISOGEN 显示换行；接图
    线必填否则渲染端不识别）。"""

    owner: int = -1
    on_branch: bool = False
    kind: str = "nozzle"        # "nozzle" / "pipeline" / "support" /
                                # "closed"（端点纯声明封死，2026-12-31
                                # 补真缺口⑤：建模封端不必放实体 CAP/盲
                                # 板，装饰即写 END-POSITION-CLOSED）
    ref: str = ""
    # —— support 支撑点专属（2026-12-29 定稿「属性框管理」）：语料
    # SUPPORT 独立记录锚 CO-ORDS（坐标+口径），PIPE 无 tap 字段——
    # 建模挂 owner 件沿段偏移点，写出完整 SUPPORT 记录
    offset: float = 0.0         # 距 owner 件起点的沿段位置 mm
    skey: str = ""              # 管架符号（语料 01HG 等）
    item_code: str = ""         # 料号（语料惯例 "Pipe Support"）
    desc: str = ""              # ITEM-DESCRIPTION
    sup_dir: str = "DOWN"       # SUPPORT-DIRECTION（六向，管架来向）
    weight: float = 0.0
    note: str = ""              # 支撑注释（语料 SUPPORT 内嵌 MESSAGE/TEXT）
    weld: bool = False          # 接图边界焊（2026-12-31 补真缺口④：
                                # kind="pipeline" 且 weld=True 时该接
                                # 图点附写一条 WELD 记录——语料 BR3S 实
                                # 测接续线端带焊；渲染画点不进表）


@dataclass
class PlacedItem:
    """build_chain 的落位结果。"""

    item: ChainItem
    p1: tuple[int, int, int]
    p2: tuple[int, int, int]
    centre: tuple[int, int, int] | None = None
    in_vec: tuple = ()
    out_vec: tuple = ()
    turn_angle: float = 0.0
    branch_vec: tuple | None = None
    branch_point: tuple | None = None
    end_closed: bool = False


@dataclass
class ChainModel:
    """拼装模型：起点 + 首段方向向量 + 放置序列（3D 事实源）。"""

    start: tuple[int, int, int] = (0, 0, 0)
    start_dir: str = "+X"
    start_vec: tuple | None = None
    items: list[ChainItem] = field(default_factory=list)
    caps: list[ChainCap] = field(default_factory=list)


def chain_to_json(chain: ChainModel) -> dict:
    """ChainModel → JSON 可序列化 dict（建模会话自动保存，2026-12-30）。

    material/装饰全字段快照——恢复不依赖元件库/等级库还在不在。"""
    return {
        "start": [int(x) for x in chain.start],
        "start_vec": list(chain.start_vec) if chain.start_vec else None,
        "items": [asdict(it) for it in chain.items],
        "caps": [asdict(c) for c in chain.caps],
    }


def chain_from_json(data: dict) -> ChainModel:
    """chain_to_json 逆运算（会话恢复）：存档缺的字段落 dataclass 默认
    值（字段增删的旧档兼容），多余键忽略；形状不对抛 ValueError——
    调用方捕获后丢弃存档即可。"""
    if not isinstance(data, dict) or not isinstance(
            data.get("items"), list):
        raise ValueError("bad autosave shape")

    def _fields_of(cls, d):
        return {f.name: d[f.name] for f in fields(cls) if f.name in d}

    items = []
    for d in data["items"]:
        if not isinstance(d, dict) or not isinstance(d.get("material"),
                                                     dict):
            raise ValueError("bad autosave item")
        kw = _fields_of(ChainItem, d)
        kw.pop("material", None)          # material 单独构造，避免重复参数
        if isinstance(kw.get("tap_dir"), (list, tuple)):
            kw["tap_dir"] = tuple(float(v) for v in kw["tap_dir"])
        items.append(ChainItem(
            material=MaterialItem(**_fields_of(MaterialItem,
                                               d["material"])),
            **kw))
    caps = []
    for d in data.get("caps") or []:
        if not isinstance(d, dict):
            raise ValueError("bad autosave cap")
        caps.append(ChainCap(**_fields_of(ChainCap, d)))
    start = data.get("start") or (0, 0, 0)
    vec = data.get("start_vec")
    return ChainModel(
        start=tuple(int(x) for x in start),
        start_vec=tuple(float(x) for x in vec) if vec else None,
        items=items, caps=caps)


def cap_point(placed: list[PlacedItem], cap: ChainCap,
              chain: ChainModel) -> tuple:
    """装饰的 CO-ORDS：起点（owner=-1）、owner 链件开放端（支端/主末端）、
    或支撑点=owner 件沿段偏移插值（kind="support"，offset mm 处）。"""
    if cap.owner >= len(placed):
        raise ChainError("装饰挂点超出已放置零件范围（进度存档可能已过期）")
    if cap.kind == "support" and cap.owner >= 0:
        pi = placed[cap.owner]
        if pi.centre is not None:
            # CENTRE 类（弯头拐点/三通/角式阀中心/OLET 挂点）：支撑锚
            # 中心，位置不可选（2026-12-29 定稿）
            return pi.centre
        dl = math.dist(pi.p1, pi.p2)
        t = min(max(cap.offset / dl, 0.0), 1.0) if dl > 1e-9 else 0.0
        return tuple(a + (b - a) * t for a, b in zip(pi.p1, pi.p2))
    if cap.owner < 0:
        return tuple(chain.start)
    pi = placed[cap.owner]
    if cap.on_branch:
        if pi.branch_point is None:
            raise ChainError("装饰挂点没有支管端")
        return pi.branch_point
    return pi.p2


@dataclass
class OpenEnd:
    """开放端点：可放置位置。"""

    pos: tuple[int, int, int]
    vec: tuple
    owner: int
    kind: str = "end"       # end=主末端 / branch=支管端
    label: str = ""


class ChainError(ValueError):
    """放置/重建校验失败，GUI 直接显示消息。"""


# ---------------------------------------------------------------------------
# 元件库（components.db）：管径表 + 套 + 尺寸行


class ComponentsLibrary:
    """元件库：只存尺寸。bore_table 管径表约束全部口径值合法。

    库单位（unit）在建库时锁定并存 meta 表：'MM'=公制 DN（50=DN50mm）、
    'INCH'=英制（数值即英寸，2=2"）；管径表种子、导入过滤、显示都按
    库单位走。旧 components.db 无 meta → 缺省 MM。"""

    def __init__(self, path: str | None = None, unit: str | None = None,
                 name: str | None = None):
        self.path = path or components_db_path()
        self._unit = (unit or "").strip().upper() or None   # 新建显式单位
        if name:
            self.lib_name = name
        else:
            base = os.path.splitext(os.path.basename(self.path))[0]
            self.lib_name = (DEFAULT_LIB_NAME if base == "components"
                             else base)
        self.items: list[MaterialItem] = []
        self.sets: list[ComponentSet] = []

    @property
    def unit(self) -> str:
        """库管径单位 'MM'/'INCH'（首次访问读 meta，旧库缺省写 MM）。"""
        if self._unit is None:
            with self._connect() as conn:
                pass
        return self._unit or "MM"

    def initialize(self) -> None:
        """建库（建表+单位+管径表种子），供 create_component_lib 使用。"""
        with self._connect() as conn:
            pass

    def _connect(self) -> sqlite3.Connection:
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        conn = sqlite3.connect(self.path)
        conn.execute("PRAGMA foreign_keys=ON")
        # 单位自描述（先于管径表种子：英制库按英寸预置）
        conn.execute("""CREATE TABLE IF NOT EXISTS meta (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL)""")
        row = conn.execute(
            "SELECT value FROM meta WHERE key='unit'").fetchone()
        if row:
            self._unit = row[0]
        else:
            if self._unit is None:
                self._unit = "MM"    # 旧库/缺省：公制 DN 语义
            conn.execute("INSERT OR IGNORE INTO meta(key,value) "
                         "VALUES('unit',?)", (self._unit,))
            conn.commit()
        conn.execute("""
            CREATE TABLE IF NOT EXISTS bore_table (
                bore REAL PRIMARY KEY
                    CHECK(typeof(bore) IN ('integer','real')),
                od REAL NOT NULL DEFAULT 0
                    CHECK(typeof(od) IN ('integer','real'))
            )""")
        # 旧库补 od 列（2027-01-01 弯管倍率）：口径已有行的 od=0，按标准
        # 外径表回填一次（用户手填过非标值不覆盖——od=0 即未录）
        if "od" not in {r[1] for r in conn.execute(
                "PRAGMA table_info(bore_table)").fetchall()}:
            try:
                conn.execute("ALTER TABLE bore_table ADD COLUMN od "
                             "REAL NOT NULL DEFAULT 0")
                for r in conn.execute(
                        "SELECT bore FROM bore_table").fetchall():
                    od = _seed_od(float(r[0]), self._unit)
                    if od > 0:
                        conn.execute(
                            "UPDATE bore_table SET od=? WHERE bore=?",
                            (od, r[0]))
                conn.commit()
            except sqlite3.OperationalError:
                pass
        # 管径表种子只做一次（复查修复：原按「表为空」判定，用户删光口径
        # 重开会被重新播种污染自维护表）——meta 标记已初始化
        seeded = conn.execute(
            "SELECT 1 FROM meta WHERE key='bore_seeded'").fetchone()
        if not seeded:
            if not conn.execute(
                    "SELECT 1 FROM bore_table LIMIT 1").fetchone():
                seed = (DEFAULT_BORE_TABLE if self._unit == "MM"
                        else DEFAULT_BORE_TABLE_INCH)
                conn.executemany(
                    "INSERT OR IGNORE INTO bore_table(bore,od) "
                    "VALUES(?,?)",
                    [(float(b), _seed_od(float(b), self._unit))
                     for b in seed])
            conn.execute("INSERT OR IGNORE INTO meta(key,value) "
                         "VALUES('bore_seeded','1')")
            conn.commit()
        # 螺栓表：多张命名螺栓表（等级库按管径范围引用，每张表一个
        # 圆整值），行=螺栓孔径→螺栓料号（法兰 bolt_hole_dia 查此表得
        # 螺栓规格料号，「添加螺栓」功能的数据源）；同表内孔径唯一。
        # 螺母长度/外露长度为螺栓长度计算参数（长度=2×法兰盘厚+垫片厚
        # +2×螺母长+外露量，按所在表的圆整值向上圆整）
        conn.execute("""
            CREATE TABLE IF NOT EXISTS bolt_tables (
                name TEXT PRIMARY KEY,
                rounding REAL NOT NULL DEFAULT 5
                    CHECK(typeof(rounding) IN ('integer','real'))
            )""")
        bolt_cols = {r[1] for r in conn.execute(
            "PRAGMA table_info(bolts)").fetchall()}
        if bolt_cols and "set_name" not in bolt_cols:
            # 旧单表结构（孔径全局唯一）：重建为按表分组，旧行归入空表
            # 名（bolts 无外键引用，RENAME 重建安全；同孔径重复行只在
            # INSERT OR REPLACE 下保留一条）
            conn.execute("ALTER TABLE bolts RENAME TO bolts_old")
            conn.execute("""
                CREATE TABLE bolts (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    set_name TEXT NOT NULL DEFAULT '',
                    hole_dia REAL NOT NULL
                        CHECK(typeof(hole_dia) IN ('integer','real')),
                    item_code TEXT NOT NULL DEFAULT '',
                    description TEXT NOT NULL DEFAULT '',
                    nut_len REAL NOT NULL DEFAULT 0
                        CHECK(typeof(nut_len) IN ('integer','real')),
                    exposed_len REAL NOT NULL DEFAULT 0
                        CHECK(typeof(exposed_len) IN ('integer','real')),
                    UNIQUE(set_name, hole_dia)
                )""")
            # 旧表缺 nut_len/exposed_len/description 列时（更早结构）按
            # 空/0 迁
            old_cols = {r[1] for r in conn.execute(
                "PRAGMA table_info(bolts_old)").fetchall()}
            nut = "COALESCE(nut_len,0)" if "nut_len" in old_cols else "0"
            exp = ("COALESCE(exposed_len,0)"
                   if "exposed_len" in old_cols else "0")
            desc = ("COALESCE(description,'')"
                    if "description" in old_cols else "''")
            conn.execute(f"""
                INSERT OR REPLACE INTO bolts
                (set_name,hole_dia,item_code,description,nut_len,exposed_len)
                SELECT '',hole_dia,item_code,{desc},{nut},{exp}
                FROM bolts_old""")
            conn.execute("DROP TABLE bolts_old")
        elif not bolt_cols:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS bolts (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    set_name TEXT NOT NULL DEFAULT '',
                    hole_dia REAL NOT NULL
                        CHECK(typeof(hole_dia) IN ('integer','real')),
                    item_code TEXT NOT NULL DEFAULT '',
                    description TEXT NOT NULL DEFAULT '',
                    nut_len REAL NOT NULL DEFAULT 0
                        CHECK(typeof(nut_len) IN ('integer','real')),
                    exposed_len REAL NOT NULL DEFAULT 0
                        CHECK(typeof(exposed_len) IN ('integer','real')),
                    UNIQUE(set_name, hole_dia)
                )""")
        bolt_cols = {r[1] for r in conn.execute(
            "PRAGMA table_info(bolts)").fetchall()}
        for col, ddl in (("nut_len", "REAL NOT NULL DEFAULT 0"),
                         ("exposed_len", "REAL NOT NULL DEFAULT 0"),
                         ("description", "TEXT NOT NULL DEFAULT ''")):
            if col not in bolt_cols:
                conn.execute(
                    f"ALTER TABLE bolts ADD COLUMN {col} {ddl}")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                item_code TEXT NOT NULL DEFAULT '',
                set_name TEXT NOT NULL DEFAULT '',
                UNIQUE(category, item_code, set_name)
            )""")
        # 旧 sets 表可能含 skey/description/connection/piping_spec 列
        # （等级侧接管前遗留）：不重建表（RENAME 会级联改写 sizes 外键
        # 指向 sets_old 致悬空），全部 SQL 显式列清单忽略旧列即可
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sizes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                set_id INTEGER NOT NULL REFERENCES sets(id)
                    ON DELETE CASCADE,
                bore REAL NOT NULL
                    CHECK(typeof(bore) IN ('integer','real')),
                bore2 REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bore2) IN ('integer','real')),
                thickness REAL NOT NULL DEFAULT 0
                    CHECK(typeof(thickness) IN ('integer','real')),
                bend_radius REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bend_radius) IN ('integer','real')),
                angle REAL NOT NULL DEFAULT 0
                    CHECK(typeof(angle) IN ('integer','real')),
                c_len REAL NOT NULL DEFAULT 0
                    CHECK(typeof(c_len) IN ('integer','real')),
                m_len REAL NOT NULL DEFAULT 0
                    CHECK(typeof(m_len) IN ('integer','real')),
                ecc_drop REAL NOT NULL DEFAULT 0
                    CHECK(typeof(ecc_drop) IN ('integer','real')),
                rating TEXT NOT NULL DEFAULT '',
                weight REAL NOT NULL DEFAULT 0
                    CHECK(typeof(weight) IN ('integer','real')),
                bolt_holes INTEGER NOT NULL DEFAULT 0
                    CHECK(typeof(bolt_holes) IN ('integer','real')),
                flange_thickness REAL NOT NULL DEFAULT 0
                    CHECK(typeof(flange_thickness) IN ('integer','real')),
                bolt_hole_dia REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bolt_hole_dia) IN ('integer','real')),
                bolt_ref_rating TEXT NOT NULL DEFAULT '',
                max_len REAL NOT NULL DEFAULT 0
                    CHECK(typeof(max_len) IN ('integer','real'))
            )""")
        # 旧 sizes 表缺 rating/bolt_holes/flange_thickness/bolt_hole_dia/
        # bolt_ref_rating 列：补齐（压力等级显式字段，同口径不同压力等级
        # 并存为不同行，不覆盖；螺栓孔数量/法兰盘厚/孔径/参照法兰等级为
        # 「添加螺栓」功能的数据准备）
        size_cols = {r[1] for r in conn.execute(
            "PRAGMA table_info(sizes)").fetchall()}
        for col, ddl in (("rating", "TEXT NOT NULL DEFAULT ''"),
                         ("bolt_holes", "INTEGER NOT NULL DEFAULT 0"),
                         ("flange_thickness",
                          "REAL NOT NULL DEFAULT 0"),
                         ("bolt_hole_dia", "REAL NOT NULL DEFAULT 0"),
                         ("bolt_ref_rating", "TEXT NOT NULL DEFAULT ''"),
                         ("root_conn", "TEXT NOT NULL DEFAULT ''"),
                         ("branch_conn", "TEXT NOT NULL DEFAULT ''"),
                         ("angle", "REAL NOT NULL DEFAULT 0"),
                         ("max_len", "REAL NOT NULL DEFAULT 0")):
            if col not in size_cols:
                try:
                    conn.execute(f"ALTER TABLE sizes ADD COLUMN {col} {ddl}")
                    conn.commit()
                except sqlite3.OperationalError:
                    pass
        conn.execute("""
            CREATE TABLE IF NOT EXISTS port_mates (
                port_a TEXT NOT NULL,
                port_b TEXT NOT NULL,
                PRIMARY KEY(port_a, port_b)
            )""")
        # 平端码归一（2027-01-01 定稿「统一成 PL 去掉 PE」）：旧库存量
        # PE 行改写 PL——port_mates 先删旧行再插新行（OR IGNORE 防主键
        # 撞车），端面文本列直接替换（无唯一约束）
        pe_rows = conn.execute(
            "SELECT port_a,port_b FROM port_mates "
            "WHERE port_a='PE' OR port_b='PE'").fetchall()
        for a, b in pe_rows:
            conn.execute("DELETE FROM port_mates WHERE port_a=? AND port_b=?",
                         (a, b))
            a2, b2 = ("PL" if a == "PE" else a, "PL" if b == "PE" else b)
            conn.execute(
                "INSERT OR IGNORE INTO port_mates(port_a,port_b) "
                "VALUES(?,?)", (min(a2, b2), max(a2, b2)))
        if pe_rows:
            conn.commit()
        # FL-PL 误放行清理（2027-01-02 定稿「FL×PL 是最严重错误」：法兰
        # 面×平端无法判断加螺栓还是开焊缝，此前为垫片短暂种过该行；
        # 垫片端面已改 WA，不再依赖 FL-PL）——旧库打开即删该行
        conn.execute(
            "DELETE FROM port_mates WHERE (port_a='FL' AND port_b='PL') "
            "OR (port_a='PL' AND port_b='FL')")
        conn.execute(
            "UPDATE sizes SET root_conn='PL' WHERE TRIM(root_conn)='PE'")
        conn.execute(
            "UPDATE sizes SET branch_conn='PL' WHERE TRIM(branch_conn)='PE'")
        if not conn.execute("SELECT 1 FROM port_mates LIMIT 1").fetchone():
            conn.executemany(
                "INSERT OR IGNORE INTO port_mates(port_a,port_b) VALUES(?,?)",
                [(min(a, b), max(a, b)) for a, b in DEFAULT_PORT_MATES])
            conn.commit()
        # 压力等级声明（手动新建的空等级页；与尺寸行已用等级取并集）
        conn.execute("""
            CREATE TABLE IF NOT EXISTS ratings (
                name TEXT PRIMARY KEY
            )""")
        self._migrate_legacy(conn)
        return conn

    @staticmethod
    def _migrate_legacy(conn: sqlite3.Connection) -> None:
        """旧 materials.db（types/sizes/spec_types）→ 元件库 sets/sizes。

        旧库仍在（未改名）且元件库无数据时执行；迁移后旧库改名 .bak。
        等级引用由 SpecsLibrary._migrate_legacy 处理。"""
        base = os.path.dirname(conn.execute("PRAGMA database_list")
                               .fetchone()[2])
        legacy = os.path.join(base, "materials.db")
        if not os.path.exists(legacy):
            return
        if conn.execute("SELECT 1 FROM sets LIMIT 1").fetchone():
            return   # 元件库已有数据，不重复迁移
        try:
            old = sqlite3.connect(legacy)
            old_cols = {r[1] for r in old.execute(
                "PRAGMA table_info(types)").fetchall()}
            if not old_cols:
                old.close()
                return
            # sets ← types（纯身份：SKEY/描述/端面/规格已移交等级库）
            for row in old.execute(
                    "SELECT id,category,item_code FROM types").fetchall():
                conn.execute(
                    "INSERT INTO sets(id,category,item_code,set_name) "
                    "VALUES(?,?,?,'')", row)
            for row in old.execute(
                    "SELECT type_id,bore,COALESCE(bore2,0),"
                    "COALESCE(thickness,0),COALESCE(bend_radius,0),"
                    "COALESCE(c_len,0),COALESCE(m_len,0),"
                    "COALESCE(ecc_drop,0),COALESCE(weight,0) "
                    "FROM sizes").fetchall():
                # 旧库空列是 NULL：显式插 NULL 撞新表 NOT NULL 且被
                # OR IGNORE 静默丢行，必须 COALESCE 归零后迁
                conn.execute(
                    "INSERT OR IGNORE INTO sizes(set_id,bore,bore2,thickness,"
                    "bend_radius,c_len,m_len,ecc_drop,weight) "
                    "VALUES(?,?,?,?,?,?,?,?,?)", row)
            conn.commit()
            old.close()
            os.replace(legacy, legacy + ".bak")
        except sqlite3.Error as exc:
            # 迁移失败不静默：写盘侧遗留半迁移状态比静默丢数据更危险
            print(f"[元件库迁移失败] {exc}")

    # -- 管径表 --------------------------------------------------------------

    def bores(self) -> list[float]:
        with self._connect() as conn:
            return [float(r[0]) for r in conn.execute(
                "SELECT bore FROM bore_table ORDER BY bore").fetchall()]

    def bores_with_od(self) -> list[tuple[float, float]]:
        """[(bore, od)]：od=实际外径 mm（0=未录；弯管倍率 D 分母）。"""
        with self._connect() as conn:
            return [(float(r[0]), float(r[1] or 0)) for r in conn.execute(
                "SELECT bore,od FROM bore_table ORDER BY bore").fetchall()]

    def od_of(self, bore: float) -> float:
        """口径 → 实际外径 mm（0=未录/口径不在表；弯管倍率 D 分母）。"""
        with self._connect() as conn:
            row = conn.execute(
                "SELECT od FROM bore_table WHERE ABS(bore-?)<0.05",
                (round(float(bore), 1),)).fetchone()
            return float(row[0] or 0) if row else 0.0

    def add_bore(self, bore: float, od: float | None = None) -> bool:
        try:
            v = float(bore)
        except (TypeError, ValueError):
            raise ValueError("口径必须是数字")
        if not math.isfinite(v) or v <= 0:
            raise ValueError("口径必须是大于 0 的数字")
        od_v = None
        if od is not None:
            try:
                od_v = float(od)
            except (TypeError, ValueError):
                raise ValueError("外径必须是数字")
            if not math.isfinite(od_v) or od_v < 0:
                raise ValueError("外径必须是不小于 0 的数字")
        try:
            with self._connect() as conn:
                if od_v is not None:
                    # 带外径：重录即覆盖（od=0=清除回未录）
                    conn.execute(
                        "INSERT INTO bore_table(bore,od) VALUES(?,?) "
                        "ON CONFLICT(bore) DO UPDATE SET od=excluded.od",
                        (round(v, 1), od_v))
                else:
                    conn.execute("INSERT OR IGNORE INTO bore_table(bore) "
                                 "VALUES(?)", (round(v, 1),))
            return True
        except sqlite3.Error:
            return False

    def remove_bore(self, bore: float) -> None:
        """删除管径表口径；仍被尺寸行引用时拒绝（口径必须 ∈ 管径表）。"""
        with self._connect() as conn:
            used = conn.execute(
                "SELECT 1 FROM sizes WHERE ABS(bore-?)<0.05 "
                "OR ABS(bore2-?)<0.05 LIMIT 1",
                (round(float(bore), 1), round(float(bore), 1))).fetchone()
            if used:
                raise ValueError(
                    f"DN{bore:g} 仍被元件库尺寸行引用，请先删除相关尺寸行")
            conn.execute("DELETE FROM bore_table WHERE ABS(bore-?)<0.05",
                         (round(float(bore), 1),))

    def _check_bore(self, conn, bore: float, bore2: float) -> None:
        """口径必须 ∈ 管径表（容差 0.05），否则拒绝入库。"""
        legal = {float(r[0]) for r in conn.execute(
            "SELECT bore FROM bore_table").fetchall()}
        for v in (bore, bore2):
            if v and not any(abs(v - t) < 0.05 for t in legal):
                raise ValueError(
                    f"DN{v:g} 不在管径表中：请先在管径表添加该口径")

    # -- 螺栓表 ---------------------------------------------------------------
    # 螺栓表（按表名分组）：法兰尺寸行的 bolt_hole_dia 查所属表得螺栓
    # 规格料号，为「添加螺栓」功能的数据源；等级库按管径范围引用表。

    def bolt_tables(self) -> list[tuple[str, float]]:
        """全部螺栓表：(表名, 圆整值)，按表名排序。"""
        with self._connect() as conn:
            return [(str(r[0]), float(r[1])) for r in conn.execute(
                "SELECT name,rounding FROM bolt_tables "
                "ORDER BY name").fetchall()]

    def add_bolt_table(self, name: str, rounding: float = 5.0) -> bool:
        """新建螺栓表（重名返回 False）。圆整值=长度向上圆整的步进。"""
        name = (name or "").strip()
        if not name:
            raise ValueError("螺栓表名不能为空")
        try:
            rounding = float(rounding)
        except (TypeError, ValueError):
            raise ValueError("圆整值必须是数字")
        if rounding < 0 or not math.isfinite(rounding):
            raise ValueError("圆整值必须不小于 0")
        with self._connect() as conn:
            try:
                conn.execute(
                    "INSERT INTO bolt_tables(name,rounding) VALUES(?,?)",
                    (name, round(float(rounding), 2)))
            except sqlite3.IntegrityError:
                return False
        return True

    def remove_bolt_table(self, name: str) -> None:
        """删除螺栓表：表下仍有行时拒绝（防误删整表料号）。"""
        with self._connect() as conn:
            used = conn.execute(
                "SELECT 1 FROM bolts WHERE set_name=? LIMIT 1",
                (name,)).fetchone()
            if used:
                raise ValueError("螺栓表下仍有螺栓行，请先清空")
            conn.execute("DELETE FROM bolt_tables WHERE name=?", (name,))

    def update_bolt_table(self, name: str, rounding: float) -> None:
        """修改螺栓表圆整值（只影响此后计算的长度，不改已录行）。"""
        try:
            rounding = float(rounding)
        except (TypeError, ValueError):
            raise ValueError("圆整值必须是数字")
        if rounding < 0 or not math.isfinite(rounding):
            raise ValueError("圆整值必须不小于 0")
        with self._connect() as conn:
            conn.execute("UPDATE bolt_tables SET rounding=? WHERE name=?",
                         (round(float(rounding), 2), name))

    def bolts(self, table: str = "") -> list[tuple[float, str, str,
                                                  float, float]]:
        """螺栓行：(孔径, 料号, 描述, 螺母长度, 外露长度)，按孔径排序；
        table 空串=未分组的旧行。描述存主干（导入时已截掉长度尾巴）。"""
        with self._connect() as conn:
            return [(float(r[0]), str(r[1]), str(r[2] or ""),
                     float(r[3] or 0), float(r[4] or 0)) for r in
                    conn.execute(
                "SELECT hole_dia,item_code,description,nut_len,exposed_len "
                "FROM bolts WHERE set_name=? ORDER BY hole_dia",
                (table,)).fetchall()]

    def add_bolt(self, hole_dia: float, item_code: str,
                 nut_len: float = 0.0, exposed_len: float = 0.0,
                 table: str = "", description: str = "") -> None:
        """录入/更新螺栓：同表内同孔径重录即改料号。料号必填。
        表不存在时自动建（圆整值取默认 5）。描述存主干（不带长度尾巴）。"""
        try:
            hole_dia = float(hole_dia)
        except (TypeError, ValueError):
            raise ValueError("螺栓孔径必须是数字")
        if not math.isfinite(hole_dia) or hole_dia <= 0:
            raise ValueError("螺栓孔径必须大于 0")
        item_code = (item_code or "").strip()
        if not item_code:
            raise ValueError("螺栓料号不能为空")
        try:
            nut_len = float(nut_len or 0)
            exposed_len = float(exposed_len or 0)
        except (TypeError, ValueError):
            raise ValueError("螺母长度/外露长度必须是数字")
        if not (math.isfinite(nut_len) and math.isfinite(exposed_len)) \
                or nut_len < 0 or exposed_len < 0:
            raise ValueError("螺母长度/外露长度必须是不小于 0 的数字")
        with self._connect() as conn:
            if table and not conn.execute(
                    "SELECT 1 FROM bolt_tables WHERE name=?",
                    (table,)).fetchone():
                conn.execute(
                    "INSERT INTO bolt_tables(name,rounding) VALUES(?,5)",
                    (table,))
            conn.execute(
                "INSERT INTO bolts(set_name,hole_dia,item_code,description,"
                "nut_len,exposed_len) VALUES(?,?,?,?,?,?) "
                "ON CONFLICT(set_name,hole_dia) DO UPDATE SET "
                "item_code=excluded.item_code,"
                "description=excluded.description,"
                "nut_len=excluded.nut_len,exposed_len=excluded.exposed_len",
                (table, round(hole_dia, 1), item_code,
                 strip_bolt_len_tail(description), round(nut_len, 1),
                 round(exposed_len, 1)))

    def remove_bolt(self, hole_dia: float, table: str = "") -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM bolts WHERE set_name=? AND ABS(hole_dia-?)<0.05",
                (table, round(float(hole_dia), 1)))

    # -- 端口对接表 -----------------------------------------------------------

    def port_pairs(self) -> list[tuple[str, str]]:
        """全部对接白名单（有序对，存储即归一化字典序）。"""
        with self._connect() as conn:
            return [(r[0], r[1]) for r in conn.execute(
                "SELECT port_a,port_b FROM port_mates "
                "ORDER BY port_a,port_b").fetchall()]

    def add_port_pair(self, a: str, b: str) -> None:
        a, b = (a or "").strip().upper(), (b or "").strip().upper()
        if not a or not b:
            raise ValueError("端口类型不能为空")
        lo, hi = sorted((a, b))
        with self._connect() as conn:
            conn.execute("INSERT OR IGNORE INTO port_mates(port_a,port_b) "
                         "VALUES(?,?)", (lo, hi))

    def remove_port_pair(self, a: str, b: str) -> None:
        lo, hi = sorted(((a or "").strip().upper(),
                         (b or "").strip().upper()))
        with self._connect() as conn:
            conn.execute("DELETE FROM port_mates WHERE port_a=? AND "
                         "port_b=?", (lo, hi))

    # -- 压力等级声明 ---------------------------------------------------------

    def ratings(self) -> list[str]:
        """等级清单 = ratings 表声明 ∪ 尺寸行已用等级（sorted）。"""
        with self._connect() as conn:
            declared = {r[0] for r in conn.execute(
                "SELECT name FROM ratings").fetchall()}
        used = {m.rating for m in self.items if m.rating}
        return sorted(declared | used)

    def add_rating(self, name: str) -> str:
        """登记等级声明（大写归一、重名幂等），返回归一后的名字。"""
        name = (name or "").strip().upper()
        if not name:
            raise ValueError("等级名称不能为空")
        with self._connect() as conn:
            conn.execute("INSERT OR IGNORE INTO ratings(name) VALUES(?)",
                         (name,))
            conn.commit()
        return name

    # -- 套与尺寸行 -----------------------------------------------------------

    def load(self) -> None:
        with self._connect() as conn:
            self.sets = [ComponentSet(
                set_id=r[0], category=r[1], item_code=r[2], set_name=r[3])
                for r in conn.execute(
                "SELECT id,category,item_code,set_name FROM sets "
                "ORDER BY category,item_code,set_name").fetchall()]
            self.items = [MaterialItem(
                set_id=r[0], category=r[1], item_code=r[2], set_name=r[3],
                bore=float(r[4]), bore2=float(r[5]), thickness=float(r[6]),
                bend_radius=float(r[7]), angle=float(r[8] or 0),
                c_len=float(r[9]), m_len=float(r[10]),
                ecc_drop=float(r[11]),
                rating=(r[12] or "").strip().upper(), weight=float(r[13]),
                bolt_holes=int(r[14] or 0),
                flange_thickness=float(r[15] or 0),
                bolt_hole_dia=float(r[16] or 0),
                bolt_ref_rating=r[17] or "",
                root_conn=r[18] or "",
                branch_conn=r[19] or "",
                max_len=float(r[20] or 0))
                for r in conn.execute(
                "SELECT s.set_id,t.category,t.item_code,t.set_name,"
                "s.bore,s.bore2,s.thickness,s.bend_radius,s.angle,s.c_len,"
                "s.m_len,s.ecc_drop,s.rating,s.weight,"
                "s.bolt_holes,s.flange_thickness,s.bolt_hole_dia,"
                "s.bolt_ref_rating,s.root_conn,s.branch_conn,s.max_len "
                "FROM sizes s JOIN sets t ON t.id=s.set_id "
                "ORDER BY t.category,t.item_code,t.set_name,s.bore,s.bore2,"
                "s.rating"
            ).fetchall()]

    def items_of_set(self, set_id: int) -> list[MaterialItem]:
        return [it for it in self.items if it.set_id == set_id]

    def add(self, item: MaterialItem) -> None:
        """新增/覆盖尺寸行；口径必须在管径表中（否则抛 ValueError）。

        行键 =（套, 主径, 副径, 压力等级）：同口径不同压力等级并存为
        不同行（PCF 无压力字段，导入留空后人工分配），不互相覆盖。
        数值字段入库前统一转成数字（口径/尺寸列不接受字符，口径必须
        是大于 0 的有限数）。"""
        try:
            bore = float(item.bore)
            bore2 = float(item.bore2 or 0)
            (thk, br, ang, cl, ml, ecc, wt, fthk, hdia, mlen) = [
                float(getattr(item, f) or 0) for f in (
                    "thickness", "bend_radius", "angle", "c_len", "m_len",
                    "ecc_drop", "weight", "flange_thickness",
                    "bolt_hole_dia", "max_len")]
            holes = int(item.bolt_holes or 0)
        except (TypeError, ValueError):
            raise ValueError("口径与尺寸字段必须是数字")
        if not (math.isfinite(bore) and math.isfinite(bore2)) \
                or bore <= 0 or bore2 < 0:
            raise ValueError("口径必须是大于 0 的数字")
        if any((not math.isfinite(v)) or v < 0
               for v in (thk, br, ang, cl, ml, ecc, wt, fthk, hdia, mlen)) \
                or holes < 0:
            raise ValueError("尺寸字段必须是不小于 0 的有限数字")
        rating = (item.rating or "").strip().upper()
        with self._connect() as conn:
            self._check_bore(conn, bore, bore2)
            row = conn.execute(
                "SELECT id FROM sets WHERE category=? AND item_code=? "
                "AND set_name=?",
                (item.category, item.item_code, item.set_name)).fetchone()
            if row:
                tid = row[0]
            else:
                cur = conn.execute(
                    "INSERT INTO sets(category,item_code,set_name) "
                    "VALUES(?,?,?)",
                    (item.category, item.item_code, item.set_name))
                tid = cur.lastrowid
            existing = conn.execute(
                "SELECT id FROM sizes WHERE set_id=? AND ABS(bore-?)<0.05 "
                "AND ABS(bore2-?)<0.05 AND UPPER(TRIM(rating))=?",
                (tid, round(bore, 1), round(bore2, 1), rating)).fetchone()
            if existing:
                conn.execute(
                    "UPDATE sizes SET thickness=?,bend_radius=?,angle=?,"
                    "c_len=?,m_len=?,ecc_drop=?,weight=?,"
                    "bolt_holes=?,flange_thickness=?,bolt_hole_dia=?,"
                    "bolt_ref_rating=?,root_conn=?,branch_conn=?,max_len=? "
                    "WHERE id=?",
                    (thk, br, ang, cl, ml, ecc, wt, holes, fthk, hdia,
                     item.bolt_ref_rating or "",
                     (item.root_conn or "").strip().upper(),
                     (item.branch_conn or "").strip().upper(),
                     mlen if item.category in ("PIPE", "PIPE-FIXED") else 0,
                     existing[0]))
            else:
                conn.execute(
                    "INSERT INTO sizes(set_id,bore,bore2,thickness,"
                    "bend_radius,angle,c_len,m_len,ecc_drop,"
                    "rating,weight,bolt_holes,flange_thickness,"
                    "bolt_hole_dia,bolt_ref_rating,root_conn,branch_conn,"
                    "max_len) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (tid, bore, bore2, thk, br, ang, cl, ml, ecc,
                     rating, wt, holes, fthk, hdia,
                     item.bolt_ref_rating or "",
                     (item.root_conn or "").strip().upper(),
                     (item.branch_conn or "").strip().upper(),
                     mlen if item.category in ("PIPE", "PIPE-FIXED") else 0))
        item.set_id = tid      # 写回（新建套时调用方立即可引用）
        self.load()

    def update(self, old: MaterialItem, new: MaterialItem) -> None:
        """编辑保存：旧行键（套身份或 bore/bore2/rating）变了就先删旧行
        再写入新行，避免「改料号/改口径」变成新增、旧行残留成重复。"""
        with self._connect() as conn:
            same_set = (old.category == new.category
                        and old.item_code == new.item_code
                        and old.set_name == new.set_name)
            same_key = (abs(old.bore - new.bore) < 0.05
                        and abs(old.bore2 - new.bore2) < 0.05
                        and (old.rating or "").strip().upper()
                        == (new.rating or "").strip().upper())
            if not (same_set and same_key):
                conn.execute(
                    "DELETE FROM sizes WHERE set_id=? AND ABS(bore-?)<0.05 "
                    "AND ABS(bore2-?)<0.05 AND UPPER(TRIM(rating))=?",
                    (old.set_id, round(old.bore, 1), round(old.bore2, 1),
                     (old.rating or "").strip().upper()))
                if not same_set:
                    conn.execute(
                        "DELETE FROM sets WHERE id=? AND NOT EXISTS "
                        "(SELECT 1 FROM sizes WHERE set_id=?)",
                        (old.set_id, old.set_id))
        self.add(new)

    def remove(self, item: MaterialItem) -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM sizes WHERE set_id=? AND ABS(bore-?)<0.05 "
                "AND ABS(bore2-?)<0.05 AND UPPER(TRIM(rating))=?",
                (item.set_id, round(item.bore, 1), round(item.bore2, 1),
                 (item.rating or "").strip().upper()))
            # 删空尺寸行的套不再保留（套只是尺寸分组，空套无意义）
            conn.execute(
                "DELETE FROM sets WHERE id=? AND NOT EXISTS "
                "(SELECT 1 FROM sizes WHERE set_id=?)",
                (item.set_id, item.set_id))
        self.load()

    def delete_set(self, item: MaterialItem) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM sets WHERE id=?", (item.set_id,))
        self.load()

    # -- 导入 ---------------------------------------------------------------

    @staticmethod
    def from_document(doc) -> list[MaterialItem]:
        """从已解析 PCF 聚合（视图层带实测 SKEY/描述/端面/规格，供导入
        流程自动建等级用；元件库落库时只写尺寸）。"""
        out: dict[tuple, MaterialItem] = {}
        for pl in doc.pipelines:
            # 预扫同管线直管段（PIPE/PIPE-FIXED 双 EP）：OLET/TEE-STUB 宿主
            # 径推断用——语料 TEE-STUB 的 CENTRE-POINT 无尾随宿主径
            segs: list[tuple[tuple, tuple, float]] = []
            for c2 in pl.components:
                if c2.type.upper() in ("PIPE", "PIPE-FIXED") \
                        and len(c2.end_points) >= 2:
                    a, b = c2.end_points[0].xyz, c2.end_points[1].xyz
                    if a != b:
                        segs.append((a, b,
                                     float(c2.end_points[0].bore or 0)))
            for c in pl.components:
                raw = c.type.upper()
                cat = raw
                # 角式/三通变体归主类（leg 是放置参数不入库；VALVE-ANGLE
                # →VALVE、INSTRUMENT-ANGLE/3WAY→INSTRUMENT，尺寸行通用）
                if cat == "VALVE-ANGLE":
                    cat = "VALVE"
                elif cat in ("INSTRUMENT-ANGLE", "INSTRUMENT-3WAY"):
                    cat = "INSTRUMENT"
                if cat not in CATEGORIES:
                    continue
                code = c.get("ITEM-CODE") or ""
                if not code or code.upper() == "NON-REPORTABLE" \
                        or c.material_excluded():
                    continue
                eps = c.end_points
                centres = c.centre_points
                branches = c.branch1_points
                try:
                    weight = float(c.get("WEIGHT") or 0)
                except ValueError:
                    weight = 0.0
                bore = float((eps[0].bore if eps else
                              (centres[0].bore if centres else 0)) or 0)
                if bore <= 0 and cat in ("OLET", "TEE-STUB") and centres:
                    # 宿主径推断：挂点落在（距线段≤1mm、投影在段内）的
                    # 同管线直管段口径；推断不到跳过该行——不能用支径冒
                    # 充宿主径（选料大端过滤会落错档）
                    c0 = centres[0].xyz
                    for sa, sbp, sbore in segs:
                        if sbore <= 0:
                            continue
                        ab = tuple(sbp[k] - sa[k] for k in range(3))
                        l2 = sum(vv * vv for vv in ab)
                        if l2 < 1e-9:
                            continue
                        tt = sum((c0[k] - sa[k]) * ab[k]
                                 for k in range(3)) / l2
                        if 0.0 <= tt <= 1.0:
                            d2 = sum((c0[k] - (sa[k] + ab[k] * tt)) ** 2
                                     for k in range(3))
                            if d2 <= 1.0:
                                bore = sbore
                                break
                if bore <= 0:
                    continue
                bore2 = 0.0
                if cat in REDUCING_CATEGORIES and len(eps) >= 2 \
                        and eps[1].bore:
                    bore2 = float(eps[1].bore)
                elif cat in ("TEE", "OLET", "TEE-STUB") and branches:
                    bore2 = float(branches[0].bore or 0)
                elif raw == "INSTRUMENT-ANGLE" and len(eps) >= 2 \
                        and eps[1].bore:
                    bore2 = float(eps[1].bore)
                elif raw == "INSTRUMENT-3WAY" and len(eps) >= 3 \
                        and eps[2].bore:
                    # 三通仪表：EP1/EP2=直通两端（同径），EP3=支口——
                    # 支径取第三端，不是第二端
                    bore2 = float(eps[2].bore)
                thk = c_len = m_len = ecc = 0.0
                # 占距厚度=两端点距离；仪表/杂项同为 EP=2 直通占距件
                # （2026-12-29 补：白名单原漏这两类，导入厚度恒 0）
                if cat in ("FLANGE", "VALVE", "GASKET", "FLANGE-BLIND",
                           "CAP", "REDUCER-CONCENTRIC",
                           "REDUCER-ECCENTRIC", "INSTRUMENT",
                           "MISC-COMPONENT", "COUPLING") and len(eps) >= 2:
                    dist = math.dist(eps[0].xyz, eps[1].xyz)
                    if raw in ("VALVE-ANGLE", "INSTRUMENT-ANGLE") \
                            and centres:
                        # 角式：两端点直线距离是斜边，占距（臂长）取
                        # 拐点两侧较长腿
                        thk = round(max(math.dist(eps[0].xyz,
                                                  centres[0].xyz),
                                        math.dist(centres[0].xyz,
                                                  eps[1].xyz)))
                    elif cat == "REDUCER-ECCENTRIC" and len(eps) >= 2:
                        # 偏心变径端点差含落差：厚度取轴向投影
                        # （勾股扣掉落差，否则占距被落差放大）
                        raw_ecc = abs(eps[1].z - eps[0].z)
                        thk = round(math.sqrt(max(0.0, dist * dist
                                                  - raw_ecc * raw_ecc)))
                    else:
                        thk = round(dist)
                if cat == "TEE" and centres:
                    c_len = round(math.dist(eps[0].xyz, centres[0].xyz))
                    if branches:
                        m_len = round(math.dist(centres[0].xyz,
                                                branches[0].xyz))
                if raw == "INSTRUMENT-3WAY" and centres and len(eps) >= 3:
                    # 三通仪表：直通跨距已入 thk；腿1/支腿按拐点求
                    c_len = round(math.dist(eps[0].xyz, centres[0].xyz))
                    m_len = round(math.dist(centres[0].xyz, eps[2].xyz))
                if cat in ("OLET", "TEE-STUB") and branches and centres:
                    m_len = round(math.dist(centres[0].xyz,
                                            branches[0].xyz))
                if cat == "ELBOW" and centres:
                    c_len = round(math.dist(eps[0].xyz, centres[0].xyz))
                # 弯头角度（2026-12-29 入库）：语料 ANGLE=度×100（4500=45°），
                # 90° 弯头缺 ANGLE 行（S3D 惯例）→ 默认 90
                angle = 0.0
                if cat == "ELBOW":
                    try:
                        angle = float(c.get("ANGLE") or 0) / 100.0
                    except ValueError:
                        angle = 0.0
                    if angle <= 0:
                        angle = 90.0
                if cat == "REDUCER-ECCENTRIC" and len(eps) >= 2:
                    ecc = round(abs(eps[1].z - eps[0].z))
                # 来源材料等级（PIPING-SPEC）：元件库不考虑材料等级
                # （2026-12-30 定稿「材料等级是另外一个库」）——只入
                # piping_spec 列存档备查，不参与套分组/去重/展开任何逻辑
                spec = (c.get("PIPING-SPEC") or "").strip()
                # 法兰根端面（2026-12-28 定稿「根部端面入元件库」）：从
                # SKEY 尾码提取，存尺寸行 root_conn 列（套名不拼后缀）
                root = (flange_root_conn(c.get("SKEY") or "")
                        if cat in ("FLANGE", "FLANGE-BLIND") else "")
                # 支口端面（TEE 支管口/三通仪表第三端；空=与主端同码）
                bconn = ""
                if cat == "TEE" and branches:
                    bconn = branches[0].connection_type or ""
                elif raw == "INSTRUMENT-3WAY" and len(eps) >= 3:
                    bconn = eps[2].connection_type or ""
                set_name = code
                # 套按料号分组（2026-12-30 定稿「同料号=一个压力等级」：
                # 材料等级 PIPING-SPEC 是另一个库的概念，不再作为套的
                # 分组键——同料号跨 PCF/跨材料等级归并同套，尺寸行
                # (套,口径,压力等级) 唯一，元件库不再出现同料号同口径
                # 的重复行）
                key = (cat, code, round(bore, 1), round(bore2, 1),
                       root,
                       # 弯头 45°/90° 同料号并存时拆条聚合（落库行键仍是
                       # 套+口径+压力等级，后导覆盖先导）
                       round(angle, 1) if cat == "ELBOW" else 0.0)
                if key not in out:
                    out[key] = MaterialItem(
                        category=cat, item_code=code,
                        set_name=set_name,
                        bore=bore, bore2=bore2,
                        connection=(eps[0].connection_type if eps else
                                    (branches[0].connection_type
                                     if branches else "")) or "",
                        piping_spec=spec, skey=c.get("SKEY") or "",
                        # 描述兜底 TAG（2026-12-28 定稿「仪表改用 tag
                        # 辨识」）：语料仪表不带 ITEM-DESCRIPTION、只有
                        # TAG（$=ISOGEN 显示换行，落库转 "-"）
                        description=c.get("ITEM-DESCRIPTION")
                        or (c.get("TAG") or "").replace("$", "-") or "",
                        thickness=thk,
                        bend_radius=(c_len if cat == "ELBOW" else 0.0),
                        angle=angle,
                        c_len=(c_len if cat == "TEE" else 0.0),
                        m_len=m_len, ecc_drop=ecc,
                        weight=weight, root_conn=root,
                        branch_conn=(bconn
                                     if bconn != (eps[0].connection_type
                                                  if eps else "") else ""))
        # 压力等级=料号（2026-12-30 定稿「干脆拿料号当压力等级 相同料号
        # 的算一个压力等级」）：PCF 无压力等级属性，料号即该件的唯一规格
        # 身份——同料号全部尺寸行归同一压力等级，等级展开去重键
        # (rating,类别,口径) 下同口径天然唯一
        for m in out.values():
            m.rating = (m.item_code or "").strip().upper()
        return list(out.values())

    def import_document(self, doc, specs: "SpecsLibrary | None" = None,
                        log=None) -> int:
        """导入并落库：尺寸入元件库（套名=料号，同料号跨文件归并同套，
        实测口径自动补管径表）；等级库三级分层——等级名=材料等级
        （PIPING-SPEC，空回退料号）、声明行压力等级=料号、套=料号——
        并按（等级,类别,料号）写范围声明（实测端面/SKEY/描述）。BOLT
        记录顺手补进螺栓表「导入」命名表（孔径→料号）。返回条数；等级
        操作结果经 log(str) 回报。"""
        # 螺栓表同步收集：PCF 的 BOLT 记录自带螺栓直径与料号，同孔径
        # 重录即改料号（异文件冲突以后到为准）；脏数据跳过不中断导入。
        # 描述存主干（长度尾巴截掉——长度随对接几何现算）。
        # 表名恒「导入」（等级引用弹窗按命名表选，未分组行不可引用）
        for c in doc.all_components():
            if c.type != "BOLT":
                continue
            dia_t = c.get("BOLT-DIA")
            code = (c.get("BOLT-ITEM-CODE") or "").strip()
            if not dia_t or not code:
                continue
            try:
                self.add_bolt(float(dia_t), code, table=tr("导入"),
                              description=c.get("BOLT-ITEM-DESCRIPTION")
                              or "")
            except (ValueError, TypeError):
                continue
        items = self.from_document(doc)
        groups: dict[tuple, list[MaterialItem]] = {}
        for mi in items:
            groups.setdefault(
                (mi.category, mi.item_code, mi.set_name), []).append(mi)
        for (cat, code, set_name), rows in groups.items():
            for r in rows:
                with self._connect() as conn:
                    for v in (r.bore, r.bore2):
                        if v:
                            # 导入补口径顺带播标准外径种子（非标口径 od=0
                            # 未录；已有行 OR IGNORE 不动）
                            conn.execute(
                                "INSERT OR IGNORE INTO bore_table(bore,od) "
                                "VALUES(?,?)",
                                (round(v, 1),
                                 _seed_od(round(v, 1), self._unit)))
                # 同料号同口径尺寸冲突检测：覆盖保留最新，差异 >1mm 汇报
                tid_old = next((s.set_id for s in self.sets
                                if s.category == cat and s.item_code == code
                                and s.set_name == set_name), None)
                old = next((x for x in self.items_of_set(tid_old)
                            if abs(x.bore - r.bore) < 0.05
                            and abs(x.bore2 - r.bore2) < 0.05
                            and (x.rating or "") == (r.rating or "")),
                           None) if tid_old is not None else None
                if old is not None:
                    _SIZE_FIELDS = (("thickness", "占距"), ("bend_radius",
                                  "弯径"), ("c_len", "C距"), ("m_len", "M距"),
                                  ("ecc_drop", "落差"), ("weight", "重量"))
                    diffs = [f"{label} {getattr(old, f):g}→{getattr(r, f):g}"
                             for f, label in _SIZE_FIELDS
                             if abs(getattr(old, f) - getattr(r, f)) > 1.0]
                    if diffs and log:
                        log(tr("{code} DN{b:g} 尺寸被覆盖：{d}").format(
                            code=code, b=r.bore, d="、".join(diffs)))
                self.add(r)
        if specs is not None and specs.comp_lib != self.lib_name:
            if log:
                log(tr("等级库 {s} 已绑定元件库「{b}」，本次导入的「{c}」"
                       "零件不会进入该等级库").format(
                           s=specs.lib_name, b=specs.comp_lib,
                           c=self.lib_name))
            specs = None      # 复查修复：绑定不一致时不写引用行（否则把
                              # 异库实测口径并进绑定库范围=范围污染）
        if specs is not None:            # 声明式引用聚合：同（材料等级, 类别, 压力等级, 端面, SKEY）
            # 合并为一条范围声明 [实测min, 实max]——不绑定元件套。三级
            # 分层定稿：**等级名=材料等级（PIPING-SPEC，空回退料号）**、
            # 声明行压力等级 rating=料号、套=料号——材料等级是库的分组
            # 维度，料号只是行属性，两者不可混用。
            agg: dict[tuple, list] = {}
            for mi in items:
                if not mi.set_name:
                    continue
                grp = (mi.piping_spec or "").strip() or mi.set_name
                key = (grp, mi.category, mi.rating,
                       mi.connection, mi.skey)
                agg.setdefault(key, []).append(mi)
            seen_bores: dict[str, set] = {}
            for (grp, cat, rating, conn, sk), rows_ in agg.items():
                if specs.add_spec(grp):
                    if log:
                        log(tr("已建等级 {s}").format(s=grp))
                bores = [r.bore for r in rows_ if r.bore]
                specs.add_ref(grp, cat, rating,
                              min(bores) if bores else 0,
                              max(bores) if bores else 0, conn, sk,
                              rows_[0].description)
                # 复查修复：反推口径并入支径（bore2）——支管表反推出的
                # 异径组合（主径×支径）支径若不在清单，用户开可选口径
                # 直接点确定会被 prune 误删（支径跟随进轴却没进清单）
                seen_bores.setdefault(grp, set()).update(
                    round(v, 1) for r in rows_ for v in (r.bore, r.bore2)
                    if v)
            # 可选口径清单反推（2027-01-02）：等级实测口径并入清单
            # （只增不删，与引用范围只扩不缩同语义；空清单直接落实测
            # 集）——选料过滤与支管表共用这份清单
            for grp, bs in seen_bores.items():
                cur = set(specs.spec_bores(grp))
                specs.set_spec_bores(grp, sorted(cur | bs))
            # 支管表反推（2027-01-02 定稿「pcf 导入从等级倒推出管径
            # 选择」）：TEE/OLET/TEE-STUB 的 bore=主径（OLET/TEE-STUB
            # 已带宿主径推断）、bore2=支径——按实测组合聚合落表；
            # 表空照 PCF 初始化，已有内容只增不改
            bc: dict[tuple, set] = {}
            for mi in items:
                if mi.category not in BRANCH_CATS:
                    continue
                if not mi.bore2 or mi.bore2 > mi.bore:
                    continue
                grp = (mi.piping_spec or "").strip() or mi.set_name
                bc.setdefault((grp, round(mi.bore, 1),
                               round(mi.bore2, 1)), set()).add(mi.category)
            bcells: dict[str, dict] = {}
            for (grp, run, br), cats in bc.items():
                bcells.setdefault(grp, {})[(run, br)] = sorted(cats)
            for grp, cells in bcells.items():
                specs.branch_merge_pcf(grp, cells)
        return len(items)


# ---------------------------------------------------------------------------
# 等级库（specs.db）：等级 + 声明式引用行（类别×等级×范围×端面）

# 支管表类型与单字母编码（格内字母串逗号隔开，如 "O,S,T"）：O=支管台
# OLET、S=支管短节 TEE-STUB、T=三通 TEE（等径格=等径三通、异径格=
# 变径三通，同一类别由主/支径关系自然区分）；空格=该组合不允许开支管
BRANCH_CATS = ("OLET", "TEE-STUB", "TEE")
BRANCH_LETTER = {"OLET": "O", "TEE-STUB": "S", "TEE": "T"}
BRANCH_FROM_LETTER = {v: k for k, v in BRANCH_LETTER.items()}


class SpecsLibrary:
    """等级库：按类别+压力等级+口径范围声明引用（不绑元件套）。

    **整库绑定唯一元件库**（2026-12-30 定稿「一个等级库只能绑定一个
    元件库」）：绑定名存 meta.comp_lib，全部引用行/螺栓表引用行恒指
    该库——旧库（引用行带各自 lib）首次访问自愈：取首个引用行 lib
    归一并按（等级，类别，压力等级）去重；此后绑定名只随导入期首次
    触发落定，UI 无改绑入口。绑定库被删：展开为空（引用行仍在，重建
    同名元件库即恢复）。"""

    def __init__(self, comps: ComponentsLibrary | None = None,
                 path: str | None = None, name: str | None = None):
        self.comps = comps
        self.libs: dict[str, ComponentsLibrary] = {}   # 名→元件库实例
        self.path = path or specs_db_path()
        self._comp_lib_name: str | None = None   # 绑定元件库名（懒读）
        if name:
            self.lib_name = name
        else:
            base = os.path.splitext(os.path.basename(self.path))[0]
            self.lib_name = (DEFAULT_LIB_NAME if base == "specs" else base)

    def initialize(self) -> None:
        with self._connect() as conn:
            pass

    def _comp_lib(self, libname: str) -> ComponentsLibrary | None:
        if libname and libname in self.libs:
            return self.libs[libname]
        if self.comps is not None and (not libname
                                       or self.comps.lib_name == libname):
            return self.comps
        return None

    @property
    def comp_lib(self) -> str:
        """绑定元件库名：懒读 meta；空（旧库/未绑）自愈——取首个引用行
        lib，否则构造传入 comps，否则「默认」；自愈时把全部引用行/
        螺栓行归一到绑定名并按（等级，类别，压力等级）去重。"""
        if self._comp_lib_name is None:
            with self._connect() as conn:
                row = conn.execute(
                    "SELECT value FROM meta WHERE key='comp_lib'"
                ).fetchone()
            name = (row[0] if row else "").strip()
            heal = not name
            if heal:
                with self._connect() as conn:
                    r = conn.execute(
                        "SELECT lib FROM spec_refs WHERE lib<>'' "
                        "LIMIT 1").fetchone()
                name = ((r[0] if r else "") or
                        (self.comps.lib_name if self.comps else "") or
                        DEFAULT_LIB_NAME)
            self._comp_lib_name = name
            self._save_comp_lib(name)
            if heal:
                self._normalize_binding(name)
        return self._comp_lib_name

    def set_comp_lib(self, name: str) -> None:
        """绑定名落盘（仅**自动**路径使用：首次访问自愈/导入期首次触
        发；UI 无手动改绑入口——2026-12-30 定稿「不允许改绑」）。"""
        name = (name or "").strip()
        self._comp_lib_name = name
        self._save_comp_lib(name)
        self._normalize_binding(name)

    def _save_comp_lib(self, name: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO meta(key,value) VALUES('comp_lib',?) "
                "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (name,))

    def _normalize_binding(self, name: str) -> None:
        """引用行/螺栓行 lib 列归一到绑定名 + 旧跨库重复行去重（绑定
        唯一库后（等级，类别，压力等级）重复无意义，保留最早行）。

        复查修复：旧模型行（只绑套、类别/等级空）先去重会按空值同组
        互相 DELETE（一个等级绑多套时只活 1 行）——这里先按 set_id
        回填类别/等级再按（等级，类别，压力等级）去重；仍回填不到的
        旧行按 set_id 分组保留（不互相吞）。"""
        lib = self._comp_lib(name)
        if lib is not None and not lib.sets:
            try:
                lib.load()
            except (sqlite3.Error, OSError, ValueError):
                lib = None
        with self._connect() as conn:
            conn.execute("UPDATE spec_refs SET lib=? WHERE lib<>?",
                         (name, name))
            conn.execute("UPDATE spec_bolts SET lib=? WHERE lib<>?",
                         (name, name))
            if lib is not None:
                cat_of = {s.set_id: s.category for s in lib.sets}
                rt_of: dict[int, str] = {}
                for m in lib.items:
                    if m.rating and m.set_id not in rt_of:
                        rt_of[m.set_id] = m.rating
                for r in conn.execute(
                        "SELECT id,set_id FROM spec_refs "
                        "WHERE category='' AND set_id<>0").fetchall():
                    cat = cat_of.get(r[1], "")
                    if cat:
                        conn.execute(
                            "UPDATE spec_refs SET category=?, rating=? "
                            "WHERE id=?", (cat, rt_of.get(r[1], ""), r[0]))
            conn.execute(
                "DELETE FROM spec_refs WHERE id NOT IN ("
                "SELECT MIN(id) FROM spec_refs "
                "GROUP BY spec_id, category, rating, "
                "CASE WHEN category='' THEN set_id ELSE 0 END)")

    def _connect(self) -> sqlite3.Connection:
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        conn = sqlite3.connect(self.path)
        conn.execute("PRAGMA foreign_keys=ON")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS specs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                description TEXT NOT NULL DEFAULT ''
            )""")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS spec_refs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                set_id INTEGER NOT NULL DEFAULT 0,
                category TEXT NOT NULL DEFAULT '',
                rating TEXT NOT NULL DEFAULT '',
                bore_min REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bore_min) IN ('integer','real')),
                bore_max REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bore_max) IN ('integer','real')),
                connection TEXT NOT NULL DEFAULT '',
                skey TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                lib TEXT NOT NULL DEFAULT '',
                bolt_ref TEXT NOT NULL DEFAULT ''
            )""")
        # 旧引用行缺 skey/description/lib/bolt_ref/category/rating 列：补齐
        ref_cols = {r[1] for r in conn.execute(
            "PRAGMA table_info(spec_refs)").fetchall()}
        for col in ("skey", "description", "lib", "bolt_ref",
                    "category", "rating"):
            if col not in ref_cols:
                try:
                    conn.execute(
                        f"ALTER TABLE spec_refs ADD COLUMN {col} "
                        "TEXT NOT NULL DEFAULT ''")
                except sqlite3.OperationalError:
                    pass
        # 引用行端面码归一（2027-01-01 统一 PL 去 PE）：历史端口类型
        # 自由填的 PE 改写 PL
        conn.execute(
            "UPDATE spec_refs SET connection='PL' "
            "WHERE TRIM(connection)='PE'")
        # 螺栓表引用行：等级按管径范围圈定可用螺栓表（无端面/SKEY——
        # 螺栓不参与端口匹配），lib 恒写绑定库（列保留兼容），同 spec
        # 同表唯一（绑定唯一库后 lib 维度无意义）
        conn.execute("""
            CREATE TABLE IF NOT EXISTS spec_bolts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                table_name TEXT NOT NULL,
                lib TEXT NOT NULL DEFAULT '',
                bore_min REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bore_min) IN ('integer','real')),
                bore_max REAL NOT NULL DEFAULT 0
                    CHECK(typeof(bore_max) IN ('integer','real')),
                UNIQUE(spec_id, table_name)
            )""")
        # 支管表（2027-01-02 定稿）：等级×主径×支径→允许的支管类型
        # （多选=多行）；空格=该组合不允许开支管（全都不能用）
        conn.execute("""
            CREATE TABLE IF NOT EXISTS branch_table (
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                run REAL NOT NULL,
                branch REAL NOT NULL,
                category TEXT NOT NULL,
                PRIMARY KEY (spec_id, run, branch, category)
            )""")
        # 库级绑定（2026-12-30 定稿）：整库唯一绑定元件库，绑定名自述
        conn.execute("""
            CREATE TABLE IF NOT EXISTS meta (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL DEFAULT ''
            )""")
        self._migrate_legacy(conn)
        return conn

    def _migrate_legacy(self, conn: sqlite3.Connection) -> None:
        """旧等级（materials.db 的 specs/spec_types）→ 引用行。

        元件库迁移可能已把旧库改名 .bak：先找原名再找备份。"""
        base = os.path.dirname(conn.execute("PRAGMA database_list")
                               .fetchone()[2])
        legacy = os.path.join(base, "materials.db")
        if not os.path.exists(legacy):
            legacy = legacy + ".bak"
        if not os.path.exists(legacy):
            return
        if conn.execute("SELECT 1 FROM spec_refs LIMIT 1").fetchone():
            return
        try:
            old = sqlite3.connect(legacy)
            if not {r[1] for r in old.execute(
                    "PRAGMA table_info(spec_types)").fetchall()}:
                old.close()
                return
            for row in old.execute(
                    "SELECT id,name FROM specs").fetchall():
                conn.execute(
                    "INSERT OR IGNORE INTO specs(id,name,description) "
                    "VALUES(?,?,?)", (row[0], row[1], ""))
            # 旧 spec_types(spec_id, type_id)：type_id 即旧 types.id =
            # 元件库 sets.id（迁移保持 id 不变）
            for row in old.execute(
                    "SELECT spec_id,type_id FROM spec_types").fetchall():
                conn.execute(
                    "INSERT OR IGNORE INTO spec_refs(spec_id,set_id,"
                    "bore_min,bore_max,connection) VALUES(?,?,0,0,'')",
                    (row[0], row[1]))
            conn.commit()
            old.close()
        except sqlite3.Error:
            pass

    # -- 等级 ----------------------------------------------------------------

    def specs(self) -> list[str]:
        """等级名列表（2027-01-02 定稿「等级描述先去掉」：PCF 无对应
        字段，描述列保留兼容旧库但不再读写）。"""
        with self._connect() as conn:
            return [r[0] for r in conn.execute(
                "SELECT name FROM specs ORDER BY name").fetchall()]

    def add_spec(self, name: str) -> bool:
        name = name.strip()
        if not name:
            return False
        with self._connect() as conn:
            try:
                conn.execute("INSERT INTO specs(name) VALUES(?)", (name,))
            except sqlite3.IntegrityError:
                return False
        return True

    def delete_spec(self, name: str) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM specs WHERE name=?", (name,))
            # 复查修复：可选口径清单存 meta（spec_bores:<name>），规格行
            # 删除时原未清——同名重建等级会继承旧清单，一并删掉
            conn.execute("DELETE FROM meta WHERE key=?",
                         (f"spec_bores:{name}",))
        # 支管表行随 specs 外键级联删除，无需手动清理

    # -- 支管表 ---------------------------------------------------------------

    def branch_matrix(self, name: str) -> dict[tuple[float, float],
                                               list[str]]:
        """等级支管表：{(主径,支径): [类别...]}（类别见 BRANCH_CATS）。"""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT bt.run,bt.branch,bt.category FROM branch_table bt "
                "JOIN specs s ON s.id=bt.spec_id "
                "WHERE s.name=? ORDER BY bt.run,bt.branch,bt.category",
                (name,)).fetchall()
        out: dict[tuple[float, float], list[str]] = {}
        for run, br, cat in rows:
            out.setdefault((float(run), float(br)), []).append(cat)
        # 类别统一按 BRANCH_CATS 序（SQL 按字母序返回，字母序≠O,S,T 序）
        for cats in out.values():
            cats.sort(key=BRANCH_CATS.index)
        return out

    def branch_set(self, name: str, run: float, branch: float,
                   cats: list[str]) -> None:
        """覆盖写一格：cats=允许类别（多选）；空列表=清空该格（该组合
        不允许开支管）。run/branch 取 1 位小数与管径表口径同精度。"""
        run, branch = round(float(run), 1), round(float(branch), 1)
        with self._connect() as conn:
            sid = conn.execute("SELECT id FROM specs WHERE name=?",
                               (name,)).fetchone()
            if sid is None:
                return
            conn.execute(
                "DELETE FROM branch_table WHERE spec_id=? AND run=? "
                "AND branch=?", (sid[0], run, branch))
            for cat in cats:
                conn.execute(
                    "INSERT OR IGNORE INTO branch_table(spec_id,run,"
                    "branch,category) VALUES(?,?,?,?)",
                    (sid[0], run, branch, cat))

    def branch_init_default(self, name: str, bores) -> None:
        """新建等级默认表（2027-01-02 定稿）：等径格=三通，异径格=全选
        （支管台/短节/三通）；bores=绑定元件库管径升序。表已有内容不动
        （只在空表上铺默认，避免抹掉 PCF 反推/手工编辑结果）。"""
        if self.branch_matrix(name):
            return
        with self._connect() as conn:      # 单连接批量写（原逐格
            # branch_set 各开一次连接：528 格首次建等级卡约 3.5s）
            row = conn.execute("SELECT id FROM specs WHERE name=?",
                               (name,)).fetchone()
            if row is None:
                return
            rows = []
            for run in bores:
                for br in bores:
                    if br > run:
                        continue
                    cats = ["TEE"] if round(br, 1) == round(run, 1) \
                        else list(BRANCH_CATS)
                    for c in cats:
                        rows.append((row[0], round(float(run), 1),
                                     round(float(br), 1), c))
            conn.executemany(
                "INSERT OR IGNORE INTO branch_table(spec_id,run,branch,"
                "category) VALUES(?,?,?,?)", rows)

    def branch_merge_pcf(self, name: str,
                         cells: dict[tuple[float, float],
                                     list[str]]) -> None:
        """PCF 导入反推：cells={(主径,支径): [类别]}。表空=照 PCF 实际
        初始化；已有内容只增不改（保护手工编辑，主键去重）。"""
        cur = self.branch_matrix(name)
        for (run, br), cats in cells.items():
            merged = sorted(set(cur.get((run, br), [])) | set(cats),
                            key=BRANCH_CATS.index)
            self.branch_set(name, run, br, merged)

    def branch_clear(self, name: str) -> None:
        """清空整张支管表（全部组合不允许开支管）。"""
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM branch_table WHERE spec_id IN "
                "(SELECT id FROM specs WHERE name=?)", (name,))

    def prune_branch_table(self, name: str, keep: set[float]) -> int:
        """按保留口径集删行删列（2027-01-02 定稿「可选口径少了管径，
        支管表删除对应行列」）：主径或支径越出 keep 的组合整格删除；
        keep 空=不限=不动。返回删除格数。"""
        if not keep:
            return 0
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT bt.run,bt.branch FROM branch_table bt "
                "JOIN specs s ON s.id=bt.spec_id WHERE s.name=?",
                (name,)).fetchall()
            drop = sorted({(r, b) for (r, b) in rows
                           if round(r, 1) not in keep
                           or round(b, 1) not in keep})
            for r, b in drop:
                conn.execute(
                    "DELETE FROM branch_table WHERE spec_id IN "
                    "(SELECT id FROM specs WHERE name=?) "
                    "AND run=? AND branch=?", (name, r, b))
            return len(drop)

    @staticmethod
    def branch_letters(cats) -> str:
        """类别列表→格内字母串（固定 O,S,T 顺序逗号隔开；空=无）。"""
        return ",".join(BRANCH_LETTER[c] for c in BRANCH_CATS
                        if c in cats)

    @staticmethod
    def parse_branch_letters(text: str) -> list[str]:
        """格内字母串→类别列表（忽略空白与未知字母，按 BRANCH_CATS
        序返回）。"""
        seen = {ch.upper() for ch in text if not ch.isspace()}
        return [c for c in BRANCH_CATS if BRANCH_LETTER[c] in seen]

    # -- 引用行 ---------------------------------------------------------------

    def spec_refs(self, name: str) -> list[SpecRef]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT r.id,r.category,r.rating,r.bore_min,r.bore_max,"
                "r.connection,r.skey,r.description,r.lib,r.bolt_ref,"
                "r.set_id FROM spec_refs r "
                "JOIN specs s ON s.id=r.spec_id "
                "WHERE s.name=? ORDER BY r.id", (name,)).fetchall()
        refs = []
        bound = self.comp_lib          # 全部引用恒指绑定库（列已废弃）
        for r in rows:
            cat, rt = r[1] or "", r[2] or ""
            # 旧模型旧行（只绑套、无类别声明）：按 set_id 回填类别/等级
            # 并落库——旧库打开即自愈，无需专门迁移时机
            if not cat and r[10]:
                lib = self._comp_lib(bound)
                if lib is not None:
                    if not lib.sets:
                        lib.load()
                    meta = next((s for s in lib.sets
                                 if s.set_id == r[10]), None)
                    if meta is not None:
                        cat = meta.category
                        rt = next((m.rating or "" for m in lib.items
                                   if m.set_id == r[10] and m.rating), "")
                        with self._connect() as conn:
                            conn.execute(
                                "UPDATE spec_refs SET category=?,rating=? "
                                "WHERE id=?", (cat, rt, r[0]))
            refs.append(SpecRef(
                ref_id=r[0], category=cat, rating=rt,
                lib=bound,
                bore_min=float(r[3]), bore_max=float(r[4]),
                connection=r[5], skey=r[6], description=r[7],
                bolt_ref=r[9] or ""))
        return refs

    def add_ref(self, name: str, category: str, rating: str = "",
                bore_min: float = 0.0, bore_max: float = 0.0,
                connection: str = "", skey: str = "",
                description: str = "",
                bolt_ref: str = "") -> bool:
        """声明一条引用：（等级，类别，压力等级）唯一（等级库绑定唯一
        元件库，lib 维度消失）——重复时补空字段（重导入自愈，手工值
        不覆盖）并把新口径并入口径范围（只扩不缩，0=不限保持 0），
        返回 False。lib 列恒写绑定名（兼容列保留）。"""
        category = (category or "").strip()
        if not category:
            raise ValueError("引用行必须声明元件类别")
        bore_min = _num_bound(bore_min)
        bore_max = _num_bound(bore_max)
        if bore_min > 0 and bore_max > 0 and bore_min > bore_max:
            raise ValueError("口径范围下限不能大于上限")
        rating = (rating or "").strip().upper()
        bound = self.comp_lib
        with self._connect() as conn:
            sid = conn.execute("SELECT id FROM specs WHERE name=?",
                               (name,)).fetchone()
            if not sid:
                return False
            dup = conn.execute(
                "SELECT id,connection,skey,description,bore_min,bore_max,"
                "bolt_ref FROM spec_refs "
                "WHERE spec_id=? AND category=? "
                "AND UPPER(TRIM(rating))=?",
                (sid[0], category, rating)).fetchone()
            if dup:
                # 重导入自愈：引用行已在时仅补空字段——手工维护过的值
                # 不被导入覆盖，旧行缺描述/SKEY 重导入即自动补齐；
                # 口径范围取并集（跨文件重导入实测到新口径时范围要
                # 跟着扩，否则库里有行但声明范围不覆盖 → 等级展开漏件）
                rid, rconn, rskey, rdesc, rmin, rmax, rbolt = dup
                merged = (rconn or connection.strip(),
                          rskey or skey.strip(),
                          rdesc or description.strip())
                if rmin == 0:
                    nmin = 0.0
                elif bore_min and bore_min > 0:
                    nmin = min(float(rmin), float(bore_min))
                else:
                    nmin = float(rmin)
                if rmax == 0:
                    nmax = 0.0
                elif bore_max and bore_max > 0:
                    nmax = max(float(rmax), float(bore_max))
                else:
                    nmax = float(rmax)
                nbolt = rbolt or (bolt_ref or "").strip()
                if merged != (rconn, rskey, rdesc) or \
                        (nmin, nmax) != (float(rmin), float(rmax)) or \
                        nbolt != rbolt:
                    conn.execute(
                        "UPDATE spec_refs SET connection=?,skey=?,"
                        "description=?,bore_min=?,bore_max=?,bolt_ref=? "
                        "WHERE id=?",
                        (*merged, nmin, nmax, nbolt, rid))
                return False
            conn.execute(
                "INSERT INTO spec_refs(spec_id,category,rating,bore_min,"
                "bore_max,connection,skey,description,lib,bolt_ref) "
                "VALUES(?,?,?,?,?,?,?,?,?,?)",
                (sid[0], category, rating, bore_min,
                 bore_max, connection, skey.strip(), description.strip(),
                 bound, (bolt_ref or "").strip()))
        return True

    def update_ref(self, ref_id: int, category: str, rating: str,
                   bore_min: float, bore_max: float, connection: str,
                   skey: str = "", description: str = "",
                   bolt_ref: str = "") -> None:
        bore_min = _num_bound(bore_min)
        bore_max = _num_bound(bore_max)
        if bore_min > 0 and bore_max > 0 and bore_min > bore_max:
            raise ValueError("口径范围下限不能大于上限")
        cat_n = (category or "").strip()
        rt_n = (rating or "").strip().upper()
        with self._connect() as conn:
            row = conn.execute(
                "SELECT spec_id FROM spec_refs WHERE id=?",
                (ref_id,)).fetchone()
            if row is None:
                return
            dup = conn.execute(
                "SELECT id FROM spec_refs WHERE spec_id=? AND category=? "
                "AND UPPER(TRIM(rating))=? AND id<>?",
                (row[0], cat_n, rt_n, ref_id)).fetchone()
            if dup:
                raise ValueError("该类别该等级在本等级已有声明")
            conn.execute(
                "UPDATE spec_refs SET category=?,rating=?,bore_min=?,"
                "bore_max=?,connection=?,skey=?,description=?,bolt_ref=? "
                "WHERE id=?",
                (cat_n, rt_n,
                 bore_min, bore_max, connection, skey.strip(),
                 description.strip(), (bolt_ref or "").strip(), ref_id))

    def remove_ref(self, ref_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM spec_refs WHERE id=?", (ref_id,))

    # -- 螺栓表引用行 ---------------------------------------------------------

    def bolt_refs(self, name: str) -> list[SpecBoltRef]:
        """等级的螺栓表引用行（管径范围圈定可用螺栓表，无端口概念）；
        lib 恒=绑定库。"""
        bound = self.comp_lib
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT b.id,b.table_name,b.bore_min,b.bore_max "
                "FROM spec_bolts b JOIN specs s ON s.id=b.spec_id "
                "WHERE s.name=? ORDER BY b.id", (name,)).fetchall()
        return [SpecBoltRef(ref_id=r[0], table_name=r[1], lib=bound,
                            bore_min=float(r[2]), bore_max=float(r[3]))
                for r in rows]

    def add_bolt_ref(self, name: str, table_name: str,
                     bore_min: float = 0.0, bore_max: float = 0.0) -> bool:
        """等级里登记一张螺栓表的适用管径范围；同表重复返回 False。"""
        table_name = (table_name or "").strip()
        if not table_name:
            return False
        bore_min = _num_bound(bore_min)
        bore_max = _num_bound(bore_max)
        bound = self.comp_lib
        with self._connect() as conn:
            sid = conn.execute("SELECT id FROM specs WHERE name=?",
                               (name,)).fetchone()
            if not sid:
                return False
            dup = conn.execute(
                "SELECT 1 FROM spec_bolts WHERE spec_id=? AND table_name=?",
                (sid[0], table_name)).fetchone()
            if dup:
                return False
            conn.execute(
                "INSERT INTO spec_bolts(spec_id,table_name,lib,bore_min,"
                "bore_max) VALUES(?,?,?,?,?)",
                (sid[0], table_name, bound, bore_min, bore_max))
        return True

    def update_bolt_ref(self, ref_id: int, bore_min: float,
                        bore_max: float) -> None:
        """螺栓表引用只改范围（表/库归属建后固定，改就删了重加）。"""
        bore_min = _num_bound(bore_min)
        bore_max = _num_bound(bore_max)
        with self._connect() as conn:
            conn.execute(
                "UPDATE spec_bolts SET bore_min=?,bore_max=? WHERE id=?",
                (bore_min, bore_max, ref_id))

    def remove_bolt_ref(self, ref_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM spec_bolts WHERE id=?", (ref_id,))

    def bolt_table_for(self, name: str, bore: float) -> list[SpecBoltRef]:
        """口径命中的螺栓表引用（范围内法兰的螺栓规格来源；按行序）。"""
        return [r for r in self.bolt_refs(name) if r.covers(bore)]

    # -- 选料展开 -------------------------------------------------------------

    def members_for_spec(self, name: str) -> list[MaterialItem]:
        """等级展开：元件库「类别+压力等级」匹配声明、口径 ∩ 范围的全部
        尺寸行；SKEY/描述/端面/规格全部取自等级引用行（SKEY 空=类别缺省
        兜底），元件库不携带表现属性。库内新增同类别同等级料号自动进入
        等级。只解析**绑定元件库**（2026-12-30 定稿：整库唯一绑定）；
        绑定库被删（解析不到）展开为空，重新绑定即恢复。"""
        lib = self._comp_lib(self.comp_lib)
        if lib is None:
            return []
        if not lib.items:
            lib.load()
        out_by_key: dict[tuple, MaterialItem] = {}
        clears = set(self.spec_bores(name))   # 等级可选清单（空=不限）
        for ref in self.spec_refs(name):
            for src in lib.items:
                if src.category != ref.category:
                    continue
                if (src.rating or "").strip().upper() != \
                        (ref.rating or "").strip().upper():
                    continue
                # 口径范围按大端（bore）判定：变径小端/支径不受声明
                # 范围约束（既有定稿口径，复查确认保留）；等级可选清单
                # 同样只限大端
                if not ref.covers(src.bore):
                    continue
                if clears and round(src.bore, 1) not in clears:
                    continue
                mi = MaterialItem(
                    category=src.category, item_code=src.item_code,
                    set_name=src.set_name,
                    description=ref.description,
                    skey=ref.skey or DEFAULT_SKEYS.get(src.category, ""),
                    bore=src.bore, bore2=src.bore2,
                    # 垫片端面 2027-01-02 定稿归 WA（对夹端/夹持件同语义）：
                    # 展开时强制，不看引用行配了什么（旧库引用行 PL/空
                    # 照常工作）——FL-WA/WA-FL 放行法兰夹持，writer 写
                    # GASKET 的 END-POINT 不输出这个内部码
                    connection=("WA" if src.category == "GASKET"
                                else ref.connection),
                    piping_spec=name,
                    thickness=src.thickness, bend_radius=src.bend_radius,
                    angle=src.angle,
                    c_len=src.c_len, m_len=src.m_len,
                    ecc_drop=src.ecc_drop, rating=src.rating,
                    weight=src.weight, set_id=src.set_id,
                    bolt_holes=src.bolt_holes,
                    flange_thickness=src.flange_thickness,
                    bolt_hole_dia=src.bolt_hole_dia,
                    root_conn=src.root_conn,
                    branch_conn=src.branch_conn,
                    bolt_ref_rating=ref.bolt_ref)
                # 去重键=(压力等级,类别,主径,支径)：一个压力等级内同口径
                # 只留一条（item_code 升序最小胜出）——2026-12-30 定稿
                # 「一个压力等级不允许有重复口径」（PCF 读不到压力等级，
                # 元件库 rating 列人工维护，声明按压力等级分条即天然唯一）
                key = (mi.rating, mi.category, mi.bore, mi.bore2)
                old = out_by_key.get(key)
                if old is None or mi.item_code < old.item_code:
                    out_by_key[key] = mi
        return sorted(out_by_key.values(),
                      key=lambda m: (m.category, m.bore, m.bore2,
                                     m.item_code))

    def allowed_bores(self, name: str) -> list[float]:
        """等级可选大端管径：声明匹配的尺寸行 bore ∩ 范围，再 ∩ 等级
        可选口径清单（spec_bores，空=不限）（去重升序）。"""
        lib = self._comp_lib(self.comp_lib)
        if lib is None:
            return []
        if not lib.items:
            lib.load()
        out: set[float] = set()
        for ref in self.spec_refs(name):
            for src in lib.items:
                if src.category != ref.category:
                    continue
                if (src.rating or "").strip().upper() != \
                        (ref.rating or "").strip().upper():
                    continue
                if ref.covers(src.bore):
                    out.add(round(src.bore, 1))
        allowed = self.spec_bores(name)
        if allowed:
            out &= set(allowed)
        return sorted(out)

    def spec_bores(self, name: str) -> list[float]:
        """等级可选口径清单（meta spec_bores:<name>，逗号分隔；2027-01-02
        定稿「给口径范围再限制一个范围，选料与支管表共用」）；空=未限制
        （沿用引用范围全集）。"""
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM meta WHERE key=?",
                (f"spec_bores:{name}",)).fetchone()
        if not row or not row[0].strip():
            return []
        out = []
        for tok in row[0].replace("，", ",").split(","):
            try:
                out.append(round(float(tok), 1))
            except ValueError:
                continue
        return sorted(set(out))

    def set_spec_bores(self, name: str, bores) -> None:
        """写等级可选口径清单；空列表=删键=不限。"""
        vals = sorted({round(float(b), 1) for b in bores})
        with self._connect() as conn:
            if vals:
                conn.execute(
                    "INSERT INTO meta(key,value) VALUES(?,?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (f"spec_bores:{name}",
                     ",".join(f"{v:g}" for v in vals)))
            else:
                conn.execute("DELETE FROM meta WHERE key=?",
                             (f"spec_bores:{name}",))


# ---------------------------------------------------------------------------
# 放置模型几何（与库结构无关）


def _norm(v) -> tuple[float, float, float]:
    n = math.sqrt(sum(a * a for a in v))
    return (v[0] / n, v[1] / n, v[2] / n) if n else (0.0, 0.0, 0.0)


def _cross(a, b):
    return (a[1] * b[2] - a[2] * b[1],
            a[2] * b[0] - a[0] * b[2],
            a[0] * b[1] - a[1] * b[0])


def basis_for(v: tuple[float, float, float]) -> tuple[float, float, float]:
    """绕管轴旋转角的 0° 基准出腿方向：水平管 0°=朝上，立管 0°=朝东。"""
    if abs(v[2]) > 0.999:
        return (1.0, 0.0, 0.0)
    d = v[2]
    return _norm((-d * v[0], -d * v[1], 1.0 - d * v[2]))


def _branch_vec(d: tuple, branch_angle: float,
                tilt: float = 0.0) -> tuple[float, float, float]:
    """支管向（2026-12-31 支口几何统一入口）：branch_angle=⊥主管平面
    内的方位角（绕 d 右手，0°=basis_for）；tilt=支管倾角（0=⊥主管
    标准；非 0=朝链前进向 d 倾斜——S3D 立管焊接三通斜支口形态）。"""
    v = rotate_about(d, basis_for(d), branch_angle)
    if tilt:
        t = math.radians(tilt)
        v = _norm(tuple(math.cos(t) * v[k] + math.sin(t) * d[k]
                        for k in range(3)))
    return v


def rotate_about(v: tuple[float, float, float],
                 base: tuple[float, float, float],
                 deg: float) -> tuple[float, float, float]:
    """把基准方向 base 绕轴 v（单位向量、base⊥v）右手旋转 deg 度。"""
    t = math.radians(deg)
    k = _cross(v, base)
    c, s = math.cos(t), math.sin(t)
    return _norm(tuple(b * c + kk * s for b, kk in zip(base, k)))


# DIRECTION 柄转（2026-12-30 用户定稿「UI 填角度，程序算 PCF 写法」）：
# DIRECTION=手柄绕阀杆（SPINDLE-DIRECTION）自转后的指向。UI 只收转角
# 度数，文本由此编码——六向全写名（指向落世界轴，语料主流）或
# 「A a B」角度语法（N 45 E=北偏东 45°，语料 66 值的第二形态）
_DIR_AXES: tuple[tuple[str, tuple[float, float, float]], ...] = (
    ("UP", (0.0, 0.0, 1.0)), ("DOWN", (0.0, 0.0, -1.0)),
    ("NORTH", (0.0, 1.0, 0.0)), ("SOUTH", (0.0, -1.0, 0.0)),
    ("EAST", (1.0, 0.0, 0.0)), ("WEST", (-1.0, 0.0, 0.0)))
_DIR_BY_NAME = dict(_DIR_AXES)
_DIR_BY_LETTER = {n[0]: v for n, v in _DIR_AXES}    # U D N S E W


def _dir_vec(text) -> tuple[float, float, float] | None:
    """DIRECTION 文本 → 单位向量（六向全写名 / A a B 角度语法，缩写或
    全写均可）；解析失败返回 None。与渲染端 _isogen_direction 同语义。"""
    t = (text or "").strip().upper()
    if not t:
        return None
    if t in _DIR_BY_NAME:
        return _DIR_BY_NAME[t]
    if t in _DIR_BY_LETTER:
        return _DIR_BY_LETTER[t]
    parts = t.split()
    if len(parts) != 3:
        return None
    a = _DIR_BY_LETTER.get(parts[0]) or _DIR_BY_NAME.get(parts[0])
    b = _DIR_BY_LETTER.get(parts[2]) or _DIR_BY_NAME.get(parts[2])
    if a is None or b is None:
        return None
    try:
        ang = float(parts[1])
    except ValueError:
        return None
    dot = sum(a[i] * b[i] for i in range(3))
    perp = tuple(b[i] - dot * a[i] for i in range(3))
    ln = math.sqrt(sum(x * x for x in perp))
    if ln < 1e-9:                  # A∥B 无定义
        return None
    r = math.radians(ang)
    v = tuple(math.cos(r) * a[i] + math.sin(r) * perp[i] / ln
              for i in range(3))
    ln = math.sqrt(sum(x * x for x in v))
    return tuple(x / ln for x in v) if ln > 1e-9 else None


def _dir_stem_base(stem, base):
    """(阀杆向量, 默认臂=base 去阀杆分量归一)；任一退化返回 None。"""
    sd = _DIR_BY_NAME.get((stem or "").strip().upper())
    if sd is None:
        return None
    b = _norm(tuple(base or (0.0, 0.0, 0.0)))
    if b == (0.0, 0.0, 0.0):
        return None
    d = sum(b[i] * sd[i] for i in range(3))
    b = _norm(tuple(b[i] - d * sd[i] for i in range(3)))
    if b == (0.0, 0.0, 0.0):
        return None                # 默认臂∥阀杆：无自转基准
    return sd, b


def direction_text(stem: str, base: tuple, turn) -> str:
    """手柄绕阀杆自转 turn 度后的 DIRECTION 文本（「柄转角」编码器）：
    h=默认臂（管轴投影）绕阀杆（stem 六向名）右手转 turn；h 落世界轴
    写六向全写名，否则按轮盘平面两轴「竖直>南北>东西」优先取 A 编成
    「A a B」角度语法。turn 空/0 → ""（不写行=渲染落回默认顺管臂）。"""
    try:
        deg = float(turn)
    except (TypeError, ValueError):
        return ""
    if not deg:
        return ""
    sb = _dir_stem_base(stem, base)
    if sb is None:
        return ""
    sd, b = sb
    h = rotate_about(sd, b, deg)
    d = sum(h[i] * sd[i] for i in range(3))
    h = _norm(tuple(h[i] - d * sd[i] for i in range(3)))
    # 轮盘平面（⊥阀杆）的两根世界轴：竖直轴为 sd 时取南北+东西，
    # 否则取竖直+另一根水平轴（语料形态：水平阀 N 45 E、立管阀 U 45 S）
    if abs(sd[2]) > 0.5:
        an, bn = ("NORTH", "SOUTH"), ("EAST", "WEST")
        ac, bc = h[1], h[0]
    elif abs(sd[1]) > 0.5:
        an, bn = ("UP", "DOWN"), ("EAST", "WEST")
        ac, bc = h[2], h[0]
    else:
        an, bn = ("UP", "DOWN"), ("NORTH", "SOUTH")
        ac, bc = h[2], h[1]
    if abs(ac) > 0.999999:         # 恰落 A 轴 → 全写名
        return an[0] if ac > 0 else an[1]
    if abs(bc) > 0.999999:         # 恰落 B 轴 → 全写名
        return bn[0] if bc > 0 else bn[1]
    a = math.degrees(math.atan2(abs(bc), abs(ac)))
    return f"{an[0][0] if ac > 0 else an[1][0]} {a:g} " \
           f"{bn[0][0] if bc > 0 else bn[1][0]}"


def direction_turn(stem: str, base: tuple, text) -> str:
    """DIRECTION 文本 → 相对默认臂 base 的自转角数字串（属性框回显）；
    文本空/非法/与阀杆同值（渲染落默认的占位写法）→ ""。"""
    h = _dir_vec(text)
    if h is None:
        return ""
    sb = _dir_stem_base(stem, base)
    if sb is None:
        return ""
    sd, b = sb
    d = sum(h[i] * sd[i] for i in range(3))
    hp = _norm(tuple(h[i] - d * sd[i] for i in range(3)))
    if hp == (0.0, 0.0, 0.0):
        return ""                  # 同值占位：分量≈0=默认
    cosv = sum(b[i] * hp[i] for i in range(3))
    sinv = sum(_cross(sd, b)[i] * hp[i] for i in range(3))
    return f"{math.degrees(math.atan2(sinv, cosv)):g}"


def vec_label(v: tuple[float, float, float]) -> str:
    for name, dv in DIRS.items():
        if all(abs(a - b) < 1e-6 for a, b in zip(v, dv)):
            zh = {"+X": "东", "-X": "西", "+Y": "北", "-Y": "南",
                  "+Z": "上", "-Z": "下"}[name]
            return f"{name} {zh}"
    return f"({v[0]:.2f}, {v[1]:.2f}, {v[2]:.2f})"


def _q(v) -> tuple[int, int, int]:
    return (int(round(v[0])), int(round(v[1])), int(round(v[2])))


def elbow_radius(mi) -> float:
    """弯头腿长：sizes bend_radius 优先，未录按 1.5×NPS（DN100→152.4）。"""
    if mi.bend_radius > 0:
        return mi.bend_radius
    from .units import bore_to_nps
    return ELBOW_RATIO * bore_to_nps(mi.bore, "MM") * 25.4


def _nps_mm(bore: float) -> float:
    from .units import bore_to_nps
    return bore_to_nps(bore, "MM") * 25.4


def tee_c(mi) -> float:
    return mi.c_len if mi.c_len > 0 else _nps_mm(mi.bore)


def tee_m(mi) -> float:
    if mi.m_len > 0:
        return mi.m_len
    return _nps_mm(mi.bore2 if mi.bore2 > 0 else mi.bore)


def span_of(mi, length: float) -> float:
    """元件沿主管方向的占距。"""
    cat = mi.category
    if cat in ("PIPE", "PIPE-FIXED"):
        return length
    if cat == "ELBOW":
        return elbow_radius(mi)
    if cat == "TEE":
        return 2.0 * tee_c(mi)
    return mi.thickness


def _flat_axis(v: tuple) -> tuple:
    """偏心变径的跨向单位向量（垂直于管轴）：取世界 z 在垂直于管轴
    平面上的投影——水平管=竖直向（DOWN 即 z 负向，与语料一致）；
    立管 z 投影退化，回退世界 X 的投影（东向）。"""
    v = _norm(tuple(float(a) for a in v))
    zproj = (0.0 - v[2] * v[0], 0.0 - v[2] * v[1], 1.0 - v[2] * v[2])
    if math.sqrt(sum(a * a for a in zproj)) < 1e-6:
        xproj = (1.0 - v[0] * v[0], -v[0] * v[1], -v[0] * v[2])
        return _norm(xproj)
    return _norm(zproj)


def default_thickness(category: str, bore: float) -> float:
    """手工新建缺省占距：法兰/盲板 ≈0.78×DN（样本 WN 实测），其余 0。"""
    if category in ("FLANGE", "FLANGE-BLIND"):
        return round(0.78 * bore)
    return 0.0


def ortho_examples(vec: tuple) -> list[tuple[float, str]]:
    if not vec or not any(vec):
        return []
    v = _norm(tuple(float(a) for a in vec))
    base = basis_for(v)
    return [(deg, vec_label(rotate_about(v, base, deg)))
            for deg in (0, 90, 180, 270)]


def build_chain(chain: ChainModel,
                port_mates: frozenset | None = None) -> list[PlacedItem]:
    """按放置序重建几何并逐件校验（每件必须接在开放主端/支管端上）。

    ``port_mates``：元件库端口对接白名单（frozenset[frozenset]，由
    port_pairs() 构造）；两端端面声明齐全时不在此表即拒绝接驳，None
    跳过校验。"""
    if not chain.items:
        raise ChainError("管线为空：请先放置元件")
    if chain.start_vec is not None:
        d0 = _norm(tuple(float(a) for a in chain.start_vec))
        if not any(d0):
            raise ChainError("首段方向向量不能全为零")
    else:
        d0 = DIRS.get(chain.start_dir)
        if d0 is None:
            raise ChainError(f"非法首段方向：{chain.start_dir}")
    d: tuple = d0
    placed: list[PlacedItem] = []
    used_ends: set[tuple[int, bool]] = set()
    last_chain = -1          # 最近链节点序号（挂件不占链，顺序接驳跳过）
    for i, it in enumerate(chain.items):
        mi = it.material
        cat = mi.category
        if cat not in CATEGORIES:
            raise ChainError(f"第 {i + 1} 件类别不支持：{cat}")
        # 挂件模式（OLET/TEE-STUB 贴主管中部）：不占链节点，中心=宿主管段
        # 沿线
        if it.host >= 0:
            if cat not in ("OLET", "TEE-STUB"):
                raise ChainError(f"第 {i + 1} 件：只有支管台/管台类可挂"
                                 "主管段")
            if not (0 <= it.host < len(placed)) \
                    or placed[it.host].item.material.category != "PIPE" \
                    or placed[it.host].item.bend_radius > 0:
                raise ChainError(
                    f"第 {i + 1} 件挂载位置无效：#{it.host + 1} 不是已放置"
                    "的直管段（弯管不能当宿主）")
            host = placed[it.host]
            span_h = host.item.length
            # 挂点范围 [0, 段长]：贴端点（0 或段长）合法（2026-12-28
            # 定稿「贴端点=距离填 0 或管长」，取代旧 0.01 边界）
            if not (0.0 <= it.host_pos <= span_h):
                raise ChainError(
                    f"第 {i + 1} 件挂载位置必须在宿主段范围内"
                    f"（0~{span_h:g}mm 之间）")
            hv = host.out_vec
            centre = (host.p1[0] + hv[0] * it.host_pos,
                      host.p1[1] + hv[1] * it.host_pos,
                      host.p1[2] + hv[2] * it.host_pos)
            bvec = _branch_vec(hv, it.branch_angle, it.branch_tilt)
            bpt = (centre[0] + bvec[0] * tee_m(mi),
                   centre[1] + bvec[1] * tee_m(mi),
                   centre[2] + bvec[2] * tee_m(mi))
            # 主末端不开放（end_closed 语义复用：无主端可接）
            placed.append(PlacedItem(it, _q(centre), _q(centre),
                                     centre=_q(centre),
                                     in_vec=tuple(hv), out_vec=tuple(hv),
                                     branch_vec=bvec, branch_point=_q(bpt),
                                     end_closed=True))
            continue
        # TAP 引管（2026-12-30 定稿「宿主不限于支管台」）：支管台/三通
        # 短节=根部（挂点 centre）、直管=沿轴 tap_pos 处（夹紧到管长）、
        # 其他有中心点零件=中心点；方向=绕宿主轴 it.angle 方位角（转角
        # 框，向量语义）。不消费任何端点（磨平连接非焊接非端口对接），
        # 占链节点（末端照常开放续接）
        if it.tap_host >= 0:
            if not (0 <= it.tap_host < len(placed)):
                raise ChainError(
                    f"第 {i + 1} 件 TAP 连接无效：#{it.tap_host + 1} 不是"
                    "已放置的零件")
            hp = placed[it.tap_host]
            hc = hp.item.material.category
            if hc in ("OLET", "TEE-STUB"):
                if hp.centre is None:
                    raise ChainError(
                        f"第 {i + 1} 件 TAP 连接无效：#{it.tap_host + 1} "
                        "无挂点")
                base, axis = hp.centre, hp.in_vec
            elif hc in ("PIPE", "PIPE-FIXED") and hp.item.bend_radius <= 0:
                tp = min(max(it.tap_pos, 0.0), hp.item.length)
                base = tuple(a + b * tp for a, b in zip(hp.p1, hp.in_vec))
                axis = hp.in_vec
            elif hp.centre is not None:
                base, axis = hp.centre, hp.in_vec
            elif math.dist(hp.p1, hp.p2) > 1e-9:
                # 通用挂点（2026-12-31「任何件都可能开 tap」）：无中心点
                # 的占距件（变径/阀/法兰/盲板等）取两端中点为基准
                base = tuple((a + b) / 2 for a, b in zip(hp.p1, hp.p2))
                axis = hp.in_vec
            else:
                raise ChainError(
                    f"第 {i + 1} 件 TAP 连接无效：#{it.tap_host + 1} "
                    "（该零件既无中心点也无跨度，不支持引出 TAP）")
            # 挂点垂向偏移（手填通用）：沿垂直宿主轴 0° 基准方向平移基准
            # 点——正=0° 向（水平管=上、立管=东）、负=反向、0=原基准
            if it.tap_off:
                ob = basis_for(axis)
                base = tuple(b + o * it.tap_off for b, o in zip(base, ob))
            # 引出方向：tap_dir 任意向量优先（2026-12-31 弹窗定稿「与起点
            # 首段方向同语义」）；None/零向量回退 angle 方位角（绕宿主轴，
            # 旧档兼容）
            td = tuple(float(v) for v in it.tap_dir) if it.tap_dir else None
            if td is not None and any(abs(v) > 1e-9 for v in td):
                d = _norm(td)
            else:
                d = rotate_about(axis, basis_for(axis), it.angle)
            owner_kind = None
        elif it.on_branch:
            if not (0 <= it.parent < len(placed)) \
                    or placed[it.parent].branch_point is None:
                raise ChainError(
                    f"第 {i + 1} 件接驳位置无效：#{it.parent + 1} 无支管端")
            if (it.parent, True) in used_ends:
                raise ChainError(f"#{it.parent + 1} 的支管端已被占用")
            parent = placed[it.parent]
            base, d = parent.branch_point, parent.branch_vec
            owner_kind = (it.parent, True)
        elif it.parent >= 0:
            if it.parent >= len(placed):
                raise ChainError(
                    f"第 {i + 1} 件接驳位置无效：#{it.parent + 1} 尚未放置")
            if (it.parent, False) in used_ends:
                raise ChainError(
                    f"#{it.parent + 1} 的末端已被占用：一个端点只能接一个元件")
            parent = placed[it.parent]
            base, d = parent.p2, parent.out_vec
            owner_kind = (it.parent, False)
        elif last_chain < 0:
            base, owner_kind = chain.start, (-1, False)
        else:
            if (last_chain, False) in used_ends:
                raise ChainError(
                    f"#{last_chain + 1} 的末端已被占用：一个端点只能接一个"
                    "元件")
            parent = placed[last_chain]
            base, d = parent.p2, parent.out_vec
            owner_kind = (last_chain, False)
        # 端口对接校验：目标端件与新件的端面声明齐全时必须在白名单内
        #（起点无类型不查；挂件贴主管中部在上方已 continue 不经过这里）
        if port_mates and owner_kind is not None and owner_kind[0] >= 0:
            pm = chain.items[owner_kind[0]].material
            # 垫片夹持双向豁免（2027-01-02）：垫片端面已归 WA（对夹端，
            # FL-WA/WA-FL/WA-WA 在默认端口表内可正常放行）——本豁免作
            # 旧数据/旧库兜底（旧垫片件端面 PL/空），保证垫片放置机制
            # 不依赖用户端口表配置
            if cat != "GASKET" and pm.category != "GASKET":
                # 支口接驳取支口端面（branch_conn 优先，空回退主端码——
                # 复查修复：原统一用主管端面，FL 主管×SW 支口会误拒）
                tconn = ((pm.branch_conn or "").strip().upper()
                         or pm.connection) if owner_kind[1] else pm.connection
                if not port_mates_ok(tconn, mi.connection, port_mates):
                    raise ChainError(
                        f"第 {i + 1} 件（{mi.item_code or cat}）端面 "
                        f"{mi.connection} 不能与 #{owner_kind[0] + 1} 的端面 "
                        f"{tconn} 直接对接：请在元件库「端口对接表」添加该组合")
        if cat in ("PIPE", "PIPE-FIXED") and it.length <= 0 \
                and it.bend_radius <= 0:
            # 弯管形态（bend_radius>0）长度不参与：占位几何只由 R+θ 决定
            # （同弯头切线模型），下料长 writer 按弧长程序算——2027-01-01
            # 定稿「BEND 放置同弯头，不要求用户输长度」
            raise ChainError(
                f"第 {i + 1} 件（{mi.item_code}）直管长度必须大于 0")
        if cat in ("VALVE", "GASKET", "FLANGE", "FLANGE-BLIND", "CAP",
                   "REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC",
                   "INSTRUMENT", "MISC-COMPONENT", "COUPLING") \
                and mi.thickness <= 0:
            raise ChainError(
                f"第 {i + 1} 件（{mi.item_code}）占距无效："
                "请在元件库录入该管径行的尺寸")
        span = span_of(mi, it.length)
        if cat == "ELBOW":
            # 弯曲角 θ 取元件库角度 mi.angle（0/空=90°）；it.angle 是方位
            # 角（出腿绕进方向轴旋转，0°=上）。非 90° 弯曲：出腿方向=
            # cosθ·进向+sinθ·方位向，占距=切线长 R·tan(θ/2)——语料 45°
            # 弯头实测 CENTRE=切线交点、|EP-CENTRE|=R·tan(22.5°)。
            # turn_angle 存弯曲角（写出 ANGLE 行用）
            # 复查修复：越界角度（含 180° 切线模型不可表示）显式拒绝，
            # 原实现静默吞成 90° 直角弯
            if not (0.0 <= mi.angle < 180.0):
                raise ChainError(
                    f"第 {i + 1} 件（{mi.item_code or cat}）弯头角度无效"
                    f"（{mi.angle:g}°）：须在 0~180° 之间（不含 180°）")
            theta = mi.angle if mi.angle > 0.0 else 90.0
            bear = rotate_about(d, basis_for(d), it.angle)
            if abs(theta - 90.0) > 0.5:
                span = elbow_radius(mi) * math.tan(
                    math.radians(theta) / 2.0)
                out = _norm(tuple(
                    math.cos(math.radians(theta)) * d[k]
                    + math.sin(math.radians(theta)) * bear[k]
                    for k in range(3)))
            else:
                out = bear
            centre = (base[0] + d[0] * span, base[1] + d[1] * span,
                      base[2] + d[2] * span)
            p2 = (centre[0] + out[0] * span, centre[1] + out[1] * span,
                  centre[2] + out[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_vec=tuple(d), out_vec=out,
                                     turn_angle=theta))
            d = out
        elif cat == "TEE":
            # 三条腿（2026-12-28 定稿「腿1/腿2/腿3 三选」）：EP1=腿1、
            # EP2=腿2、BRANCH1=腿3（写出端序对齐）
            if it.ref_leg == 3:
                # 腿3（支管口）贴放置点：支管沿进方向深入，主管轴=支管
                # 转角方位（绕进方向轴旋转）；链沿腿2（out_vec=mvec）延
                # 续，腿1 复用支端字段开放可接
                mvec = _branch_vec(d, it.branch_angle, it.branch_tilt)
                m = tee_m(mi)
                centre = (base[0] + d[0] * m, base[1] + d[1] * m,
                          base[2] + d[2] * m)
                leg2 = (centre[0] + mvec[0] * span / 2,
                        centre[1] + mvec[1] * span / 2,
                        centre[2] + mvec[2] * span / 2)
                leg1 = (centre[0] - mvec[0] * span / 2,
                        centre[1] - mvec[1] * span / 2,
                        centre[2] - mvec[2] * span / 2)
                placed.append(PlacedItem(it, _q(base), _q(leg2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=mvec,
                                         branch_vec=tuple(-v for v in mvec),
                                         branch_point=_q(leg1)))
                d = mvec
            elif it.ref_leg == 2:
                # 腿2（直通末端）贴放置点：主管轴反转（链沿腿1 反向延
                # 续），支管腿随镜像（转角基准随反向轴）
                dm = (-d[0], -d[1], -d[2])
                bvec = _branch_vec(dm, it.branch_angle, it.branch_tilt)
                centre = (base[0] - d[0] * tee_c(mi),
                          base[1] - d[1] * tee_c(mi),
                          base[2] - d[2] * tee_c(mi))
                p2 = (base[0] - d[0] * span, base[1] - d[1] * span,
                      base[2] - d[2] * span)
                bpt = (centre[0] + bvec[0] * tee_m(mi),
                       centre[1] + bvec[1] * tee_m(mi),
                       centre[2] + bvec[2] * tee_m(mi))
                placed.append(PlacedItem(it, _q(base), _q(p2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=dm,
                                         branch_vec=bvec,
                                         branch_point=_q(bpt)))
                d = dm
            else:
                bvec = _branch_vec(d, it.branch_angle, it.branch_tilt)
                # 主管不对称（2026-12-31 补真缺口②）：c_out>0 时出腿独立
                # 设定（立管焊接三通进/出腿 69/1314 实测形态），0=对称 2c
                c_in = tee_c(mi)
                c_out = it.c_out if it.c_out > 0 else c_in
                centre = (base[0] + d[0] * c_in,
                          base[1] + d[1] * c_in,
                          base[2] + d[2] * c_in)
                p2 = (centre[0] + d[0] * c_out,
                      centre[1] + d[1] * c_out,
                      centre[2] + d[2] * c_out)
                bpt = (centre[0] + bvec[0] * tee_m(mi),
                       centre[1] + bvec[1] * tee_m(mi),
                       centre[2] + bvec[2] * tee_m(mi))
                placed.append(PlacedItem(it, _q(base), _q(p2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=tuple(d),
                                         branch_vec=bvec, branch_point=_q(bpt)))
        elif cat in ("OLET", "TEE-STUB"):
            # 挂件几何：中心=贴点，支口=绕轴旋转 tee_m（TEE-STUB 语料
            # 形态同 OLET：CENTRE-POINT 宿主径 + BRANCH1-POINT 支径）
            if it.tap_host >= 0:
                # TAP 首件支管台（2026-12-31 放开「任何端面对得上的
                # 件」）：根部贴 TAP 挂点、支口沿引出向量（不绕轴旋转
                # ——弹窗向量即支管向，「直管+TAP+支管台」≡「直管挂
                # 支管台」）；根部端拓扑封死（磨平连接由
                # TAP-CONNECTION 声明，不开放不占端）
                bvec = tuple(d)
                _closed = True
            else:
                bvec = _branch_vec(d, it.branch_angle, it.branch_tilt)
                _closed = False
            bpt = (base[0] + bvec[0] * tee_m(mi),
                   base[1] + bvec[1] * tee_m(mi),
                   base[2] + bvec[2] * tee_m(mi))
            placed.append(PlacedItem(it, _q(base), _q(base),
                                     centre=_q(base),
                                     in_vec=tuple(d), out_vec=tuple(d),
                                     branch_vec=bvec, branch_point=_q(bpt),
                                     end_closed=_closed))
        elif cat in ("VALVE", "INSTRUMENT") and it.leg == "angle":
            # 角式阀/角式仪表（2026-12-27 定稿）：链在件处转向，几何同
            # 弯头——占距即臂长（进/出端口各距拐点一个占距），CENTRE=
            # 拐点；写出双 EP 垂直 + CENTRE-POINT（类型名 VALVE-ANGLE/
            # INSTRUMENT-ANGLE），渲染端走通用拐点分支摆链式位
            out = rotate_about(d, basis_for(d), it.angle)
            centre = (base[0] + d[0] * span, base[1] + d[1] * span,
                      base[2] + d[2] * span)
            p2 = (centre[0] + out[0] * span, centre[1] + out[1] * span,
                  centre[2] + out[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_vec=tuple(d), out_vec=out,
                                     turn_angle=it.angle))
            d = out
        elif cat in ("VALVE", "INSTRUMENT") and it.leg == "tee":
            # 三通式阀/三通仪表：直通占距 + 支管端（同 TEE 几何与腿1/
            # 腿2/腿3 三选参考端，支距用 tee_m——m_len 空=支径 NPS 兜
            # 底），写出 BRANCH1-POINT（三通仪表写第三 EP），支管端开放
            if it.ref_leg == 3:
                mvec = _branch_vec(d, it.branch_angle, it.branch_tilt)
                m = tee_m(mi)
                centre = (base[0] + d[0] * m, base[1] + d[1] * m,
                          base[2] + d[2] * m)
                leg2 = (centre[0] + mvec[0] * span / 2,
                        centre[1] + mvec[1] * span / 2,
                        centre[2] + mvec[2] * span / 2)
                leg1 = (centre[0] - mvec[0] * span / 2,
                        centre[1] - mvec[1] * span / 2,
                        centre[2] - mvec[2] * span / 2)
                placed.append(PlacedItem(it, _q(base), _q(leg2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=mvec,
                                         branch_vec=tuple(-v for v in mvec),
                                         branch_point=_q(leg1)))
                d = mvec
            elif it.ref_leg == 2:
                dm = (-d[0], -d[1], -d[2])
                bvec = _branch_vec(dm, it.branch_angle, it.branch_tilt)
                centre = (base[0] - d[0] * span / 2,
                          base[1] - d[1] * span / 2,
                          base[2] - d[2] * span / 2)
                p2 = (base[0] - d[0] * span, base[1] - d[1] * span,
                      base[2] - d[2] * span)
                bpt = (centre[0] + bvec[0] * tee_m(mi),
                       centre[1] + bvec[1] * tee_m(mi),
                       centre[2] + bvec[2] * tee_m(mi))
                placed.append(PlacedItem(it, _q(base), _q(p2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=dm,
                                         branch_vec=bvec,
                                         branch_point=_q(bpt)))
                d = dm
            else:
                bvec = _branch_vec(d, it.branch_angle, it.branch_tilt)
                centre = (base[0] + d[0] * span / 2,
                          base[1] + d[1] * span / 2,
                          base[2] + d[2] * span / 2)
                p2 = (base[0] + d[0] * span, base[1] + d[1] * span,
                      base[2] + d[2] * span)
                bpt = (centre[0] + bvec[0] * tee_m(mi),
                       centre[1] + bvec[1] * tee_m(mi),
                       centre[2] + bvec[2] * tee_m(mi))
                placed.append(PlacedItem(it, _q(base), _q(p2),
                                         centre=_q(centre),
                                         in_vec=tuple(d), out_vec=tuple(d),
                                         branch_vec=bvec,
                                         branch_point=_q(bpt)))
        elif cat == "REDUCER-ECCENTRIC" and mi.ecc_drop:
            fa = _flat_axis(d)
            # 语料惯例「小端 DOWN」：正放（大端贴放置点）落差在小端=
            # 外侧 p2 向下；flip（小端贴放置点）平齐侧换到小端（内侧），
            # 外侧大端向上翘，方向取反
            sign = -1.0 if (it.flat_dir or "DOWN").upper() == "DOWN" \
                else 1.0
            if it.flip:
                sign = -sign
            p2 = (base[0] + d[0] * span + fa[0] * sign * mi.ecc_drop,
                  base[1] + d[1] * span + fa[1] * sign * mi.ecc_drop,
                  base[2] + d[2] * span + fa[2] * sign * mi.ecc_drop)
            placed.append(PlacedItem(it, _q(base), _q(p2),
                                     in_vec=tuple(d), out_vec=tuple(d)))
        elif cat == "PIPE" and it.bend_radius > 0:
            # 弯管（BEND）：材料是直管，放置形态同弯头（R 现场定）。
            # 弯曲角=bend_angle（0/空=90°；2026-12-31 补缺口⑥「非 90°
            # 弯管」——语料 45° 弯管 288 条+任意角 68 条实测），腿长=
            # R·tan(θ/2) 同弯头切线；it.angle 是方位角（出腿绕轴）。
            # turn_angle 存弯曲角（writer 写 ANGLE=度×100 语料方言，
            # 旧代码存方位角仅 90° 巧合对——45° 弯管写出即错）
            # 复查修复：越界（含 180°，切线模型不可表示）显式拒绝，
            # 原实现静默吞成 90° 直角弯
            if not (0.0 <= it.bend_angle < 180.0):
                raise ChainError(
                    f"第 {i + 1} 件（{mi.item_code or cat}）弯管弯曲角无效"
                    f"（{it.bend_angle:g}°）：须在 0~180° 之间（不含 180°）")
            theta = it.bend_angle if it.bend_angle > 0.0 else 90.0
            bear = rotate_about(d, basis_for(d), it.angle)
            if abs(theta - 90.0) > 0.5:
                leg = it.bend_radius * math.tan(
                    math.radians(theta) / 2.0)
                out = _norm(tuple(
                    math.cos(math.radians(theta)) * d[k]
                    + math.sin(math.radians(theta)) * bear[k]
                    for k in range(3)))
            else:
                leg = it.bend_radius
                out = bear
            centre = (base[0] + d[0] * leg,
                      base[1] + d[1] * leg,
                      base[2] + d[2] * leg)
            p2 = (centre[0] + out[0] * leg,
                  centre[1] + out[1] * leg,
                  centre[2] + out[2] * leg)
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_vec=tuple(d), out_vec=out,
                                     turn_angle=theta))
            d = out
        else:
            p2 = (base[0] + d[0] * span, base[1] + d[1] * span,
                  base[2] + d[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2),
                                     in_vec=tuple(d), out_vec=tuple(d),
                                     end_closed=cat in END_CLOSED_CATEGORIES))
        if owner_kind is not None:
            used_ends.add(owner_kind)
        last_chain = i
        if cat in END_CLOSED_CATEGORIES:
            used_ends.add((i, False))
    return placed


def open_ends(chain: ChainModel, placed: list[PlacedItem]) -> list[OpenEnd]:
    """当前全部开放端点（主末端 + 支管端）+ 起点端点。

    每件实际接驳父 = parent>=0 ? parent : 前一个链节点（挂件不占链，
    需按 items 顺序重放计算）；挂件只有支端开放。"""
    taken = set()
    last = -1
    for i, it in enumerate(chain.items):
        if it.host >= 0:
            continue          # 挂件：不占链，支端在 placed 循环里出
        if it.tap_host >= 0:
            last = i          # TAP 起点：不占父端/不占链尾端（磨平连接），
            continue          # 末端照常开放
        if it.on_branch:
            last = i          # 支管接驳只占支端（并集处 (parent,True)），
            continue          # 不占父件主端——三通支管接续后主尖仍开放
        p = it.parent if it.parent >= 0 else last
        taken.add((p, False))
        last = i
    taken |= {(it.parent, True) for i, it in enumerate(chain.items)
              if it.on_branch}
    # 闭环绑定：闭环件远端与其对接端的开放标记同时占用——两端从
    # 开放端集合消失（预览橙圈消失、端点不再开放放置）
    for i, it in enumerate(chain.items):
        if it.host >= 0 or it.close_owner is None:
            continue
        taken.add((it.close_owner, it.close_kind == "branch"))
        taken.add((i, False))
    out: list[OpenEnd] = []
    if (-1, False) not in taken:
        sv = chain.start_vec
        v0 = _norm(tuple(float(a) for a in sv)) if sv else DIRS[chain.start_dir]
        out.append(OpenEnd(pos=chain.start, vec=v0 or (1.0, 0.0, 0.0),
                           owner=-1, kind="end", label=tr("管线起点")))
    for i, p in enumerate(placed or []):
        if (i, False) not in taken and not p.end_closed:
            out.append(OpenEnd(
                pos=p.p2, vec=p.out_vec, owner=i, kind="end",
                label=f"#{i + 1} {p.item.material.item_code} 末端"))
        if p.branch_point is not None and (i, True) not in taken:
            out.append(OpenEnd(
                pos=p.branch_point, vec=p.branch_vec, owner=i, kind="branch",
                label=f"#{i + 1} {p.item.material.item_code} 支端"))
    return out
