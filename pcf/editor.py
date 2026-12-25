"""链式/分支管线建模：类型化材料库（types+sizes 两级）+ 放置模型 + 几何重建。

设计定稿（2026-12-25 第二批修订）：
- 材料库两级存储（对齐管件样本册结构）：types 表存元件型号档案
  （类别/料号/描述/SKEY/端面/规格），sizes 表按管径分数据行存专属尺寸
  （同型号 DN50/80/100 各一行）；等级=型号子集
- 类别全集（对齐语料 2105-*）：PIPE / ELBOW / FLANGE / VALVE / GASKET /
  REDUCER-CONCENTRIC / REDUCER-ECCENTRIC / FLANGE-BLIND / CAP / TEE / OLET
- 每类专属尺寸字段（CATEGORY_FIELDS 映射，GUI 按类别动态渲染表单）：
  ELBOW→bend_radius；FLANGE/VALVE/GASKET/FLANGE-BLIND/CAP→thickness
  （轴向占距）；REDUCER→bore2(小径)+thickness(+ecc_drop 偏心落差)；
  TEE→bore2(支径)+c_len(C距)+m_len(支距)；OLET→bore2+M
- 几何语义：直通占距类 p2=p1+dir×span；CAP/FLANGE-BLIND 拓扑封死
  （p2 端关闭不能再接）；TEE 主管占 2×C + 支管端开放；OLET 零占距
  贴端点 + 支管端开放（贴主管中部的挂件模型属后续批次）
- 弯头出腿与三通/支管台支管方向统一「角度绕进管轴旋转」（右手定则）
- 焊点/编号/BOM 一概不预写：落盘的 PCF 由现有渲染端自动派生
"""

from __future__ import annotations

import math
import os
import sqlite3
from dataclasses import dataclass, field

# 世界轴向（PCF 惯例：x 东、y 北、z 上），单位 mm
DIRS: dict[str, tuple[int, int, int]] = {
    "+X": (1, 0, 0), "-X": (-1, 0, 0),
    "+Y": (0, 1, 0), "-Y": (0, -1, 0),
    "+Z": (0, 0, 1), "-Z": (0, 0, -1),
}

# 类别全集（语料实测名）；REDUCER 按语料分同心/偏心两类
CATEGORIES = ("PIPE", "ELBOW", "FLANGE", "VALVE", "GASKET",
              "REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC", "FLANGE-BLIND",
              "CAP", "TEE", "OLET")

# 每类专属尺寸字段（GUI 编辑表单按类别动态渲染；sizes 表为宽列，
# 映射之外的列不适用该类）
CATEGORY_FIELDS: dict[str, tuple[str, ...]] = {
    "PIPE": ("weight",),
    "ELBOW": ("bend_radius", "weight"),
    "FLANGE": ("thickness", "weight"),
    "VALVE": ("thickness", "weight"),
    "GASKET": ("thickness", "weight"),
    "REDUCER-CONCENTRIC": ("bore2", "thickness", "weight"),
    "REDUCER-ECCENTRIC": ("bore2", "thickness", "ecc_drop", "flat_dir",
                          "weight"),
    "FLANGE-BLIND": ("thickness", "weight"),
    "CAP": ("thickness", "weight"),
    "TEE": ("bore2", "c_len", "m_len", "weight"),
    "OLET": ("bore2", "m_len", "weight"),
}

# 拓扑封死类别：放置后主管方向末端关闭（盲板盖死/管帽封口）
END_CLOSED_CATEGORIES = ("FLANGE-BLIND", "CAP")

# 新建缺省 SKEY（语料实测：TE**/RC**/RE**/FLBL 通配权威；阀门/支管台
# 型号差异大必填不设缺省）
DEFAULT_SKEYS = {
    "PIPE": "", "ELBOW": "ELBW", "FLANGE": "FLWN", "VALVE": "",
    "GASKET": "", "REDUCER-CONCENTRIC": "RC**",
    "REDUCER-ECCENTRIC": "RE**", "FLANGE-BLIND": "FLBL", "CAP": "CAP",
    "TEE": "TE**", "OLET": "",
}

# 90° 长半径弯头缺省腿长系数：R = 1.5 × NPS 英寸（语料实测 DN100→152.4、
# DN80→114.3）；sizes 表带 bend_radius 时优先用库值
ELBOW_RATIO = 1.5

# 虚拟等级：不加入任何等级时按全库选料
ALL_SPEC = "（全部材料）"


def materials_db_path() -> str:
    """材料库位置：%APPDATA%\\PCF收集\\materials.db（不可写时退回用户目录）"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "PCF收集", "materials.db")


@dataclass
class MaterialItem:
    """选料视图（types+sizes JOIN 展平）：一条可放置的 型号×管径 组合。

    固定尺寸入库（放置时不重复输入）：占距类 thickness（法兰面距/阀长/
    垫厚/盲厚/帽高/变径长）、ELBOW bend_radius（0=1.5×NPS）、TEE/OLET
    c_len/m_len（0=1×NPS 兜底）、REDUCER bore2 小径+ecc_drop 偏心落差；
    PIPE 长度现场输入。"""

    category: str = "PIPE"       # CATEGORIES 之一
    item_code: str = ""          # 型号/料号（types 级）
    description: str = ""
    skey: str = ""
    bore: float = 0.0            # 主口径 DN mm（sizes 行）
    bore2: float = 0.0           # 第二口径：变径小端/TEE·OLET 支径
    connection: str = ""
    piping_spec: str = ""
    thickness: float = 0.0       # 轴向占距（语义随类别）
    bend_radius: float = 0.0     # ELBOW 弯径（0=1.5×NPS）
    c_len: float = 0.0           # TEE 主管端→中心 C 距（0=1×NPS）
    m_len: float = 0.0           # TEE/OLET 中心→支管端 M 距（0=1×NPS支）
    ecc_drop: float = 0.0        # REDUCER-ECCENTRIC 偏心落差（|Δz| 实测）
    flat_dir: str = ""           # FLAT-DIRECTION DOWN/UP
    weight: float = 0.0
    type_id: int = 0             # types.id（入库定位；视图层只读）

    @property
    def display(self) -> str:
        """下拉框/列表单行显示文本。"""
        code = self.item_code or "（无料号）"
        bore = f"DN{self.bore:g}"
        if self.bore2:
            bore += f"×DN{self.bore2:g}"
        return f"[{self.category}] {bore}  {code}"

    def to_size_row(self) -> tuple:
        return (self.bore, self.bore2, self.thickness, self.bend_radius,
                self.c_len, self.m_len, self.ecc_drop, self.weight)


def default_thickness(category: str, bore: float) -> float:
    """手工新建时的缺省占距：法兰/盲板按 WN 法兰总长估计（样本实测
    DN100→77、DN80→70 ≈ 0.78×DN），其余 0（阀门/垫片无可靠公式必须录入）。"""
    if category in ("FLANGE", "FLANGE-BLIND"):
        return round(0.78 * bore)
    return 0.0


def _category_fields(cat: str) -> tuple[str, ...]:
    return CATEGORY_FIELDS.get(cat, ("weight",))


class MaterialLibrary:
    """SQLite 两级材料库：types（型号档案）+ sizes（管径数据行）+ 等级。

    连接短开短闭（GUI 单用户）；load 展平成 MaterialItem 列表供选料；
    add 按 (category,item_code) 定位 type、(type_id,bore,bore2) 定位
    size 行，即改即存。旧单表 materials 自动迁移（一次）。"""

    def __init__(self, path: str | None = None):
        self.path = path or materials_db_path()
        self.items: list[MaterialItem] = []

    # -- 连接、建表与旧库迁移 ------------------------------------------------

    def _connect(self) -> sqlite3.Connection:
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        conn = sqlite3.connect(self.path)
        conn.execute("PRAGMA foreign_keys=ON")
        self._migrate_legacy(conn)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS types (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                item_code TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                skey TEXT NOT NULL DEFAULT '',
                connection TEXT NOT NULL DEFAULT '',
                piping_spec TEXT NOT NULL DEFAULT '',
                UNIQUE(category, item_code)
            )""")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sizes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                type_id INTEGER NOT NULL REFERENCES types(id)
                    ON DELETE CASCADE,
                bore REAL NOT NULL,
                bore2 REAL NOT NULL DEFAULT 0,
                thickness REAL NOT NULL DEFAULT 0,
                bend_radius REAL NOT NULL DEFAULT 0,
                c_len REAL NOT NULL DEFAULT 0,
                m_len REAL NOT NULL DEFAULT 0,
                ecc_drop REAL NOT NULL DEFAULT 0,
                weight REAL NOT NULL DEFAULT 0,
                UNIQUE(type_id, bore, bore2)
            )""")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS specs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE
            )""")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS spec_types (
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                type_id INTEGER NOT NULL REFERENCES types(id)
                    ON DELETE CASCADE,
                UNIQUE(spec_id, type_id)
            )""")
        return conn

    @staticmethod
    def _migrate_legacy(conn: sqlite3.Connection) -> None:
        """旧单表 materials（阶段1）→ types+sizes+spec_types 一次迁移。"""
        has_old = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name='materials'").fetchone()
        has_new = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name='types'").fetchone()
        if not has_old or has_new:
            return
        # 旧表列集合探测（最早版无 bend_radius；一律按缺省补齐）
        old_cols = {r[1] for r in conn.execute(
            "PRAGMA table_info(materials)").fetchall()}
        sel = [c if c in old_cols else "0"
               for c in ("category", "item_code", "description", "skey",
                         "bore", "connection", "piping_spec", "thickness",
                         "bend_radius", "weight")]
        rows = conn.execute(
            f"SELECT {', '.join(sel)} FROM materials").fetchall()
        spec_links = []
        if conn.execute("SELECT name FROM sqlite_master WHERE type='table' "
                        "AND name='spec_items'").fetchone():
            spec_links = conn.execute(
                "SELECT si.spec_id, s.name, m.category, m.item_code, m.bore "
                "FROM spec_items si JOIN specs s ON s.id=si.spec_id "
                "JOIN materials m ON m.id=si.material_id").fetchall()
        conn.execute("""
            CREATE TABLE types (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                item_code TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                skey TEXT NOT NULL DEFAULT '',
                connection TEXT NOT NULL DEFAULT '',
                piping_spec TEXT NOT NULL DEFAULT '',
                UNIQUE(category, item_code)
            )""")
        conn.execute("""
            CREATE TABLE sizes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                type_id INTEGER NOT NULL REFERENCES types(id)
                    ON DELETE CASCADE,
                bore REAL NOT NULL,
                bore2 REAL NOT NULL DEFAULT 0,
                thickness REAL NOT NULL DEFAULT 0,
                bend_radius REAL NOT NULL DEFAULT 0,
                c_len REAL NOT NULL DEFAULT 0,
                m_len REAL NOT NULL DEFAULT 0,
                ecc_drop REAL NOT NULL DEFAULT 0,
                weight REAL NOT NULL DEFAULT 0,
                UNIQUE(type_id, bore, bore2)
            )""")
        conn.execute("""
            CREATE TABLE spec_types (
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                type_id INTEGER NOT NULL REFERENCES types(id)
                    ON DELETE CASCADE,
                UNIQUE(spec_id, type_id)
            )""")
        for cat, code, desc, skey, bore, conn_code, spec, thk, rad, w in rows:
            cur = conn.execute(
                "INSERT INTO types(category,item_code,description,skey,"
                "connection,piping_spec) VALUES(?,?,?,?,?,?)",
                (cat, code, desc, skey, conn_code, spec))
            conn.execute(
                "INSERT INTO sizes(type_id,bore,thickness,bend_radius,weight)"
                " VALUES(?,?,?,?,?)", (cur.lastrowid, bore, thk, rad, w))
        for spec_id, name, cat, code, bore in spec_links:
            row = conn.execute(
                "SELECT t.id FROM types t WHERE t.category=? AND t.item_code=?",
                (cat, code)).fetchone()
            if row:
                conn.execute(
                    "INSERT OR IGNORE INTO spec_types(spec_id,type_id) "
                    "VALUES(?,?)", (spec_id, row[0]))
        conn.execute("DROP TABLE materials")
        conn.execute("DROP TABLE IF EXISTS spec_items")
        conn.commit()

    # -- 材料条目（types+sizes）----------------------------------------------

    def load(self) -> None:
        """JOIN 两表展平成选料列表（按类别+料号+口径排序）。"""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT t.id,t.category,t.item_code,t.description,t.skey,"
                "t.connection,t.piping_spec,s.bore,s.bore2,s.thickness,"
                "s.bend_radius,s.c_len,s.m_len,s.ecc_drop,s.weight "
                "FROM types t JOIN sizes s ON s.type_id=t.id "
                "ORDER BY t.category,t.item_code,s.bore,s.bore2").fetchall()
        self.items = [MaterialItem(
            type_id=r[0], category=r[1], item_code=r[2], description=r[3],
            skey=r[4], connection=r[5], piping_spec=r[6], bore=float(r[7]),
            bore2=float(r[8]), thickness=float(r[9]),
            bend_radius=float(r[10]), c_len=float(r[11]), m_len=float(r[12]),
            ecc_drop=float(r[13]), weight=float(r[14])) for r in rows]

    def _type_id(self, conn, item: MaterialItem, create: bool) -> int | None:
        """定位/创建型号行。"""
        row = conn.execute(
            "SELECT id FROM types WHERE category=? AND item_code=?",
            (item.category, item.item_code)).fetchone()
        if row:
            return row[0]
        if not create:
            return None
        cur = conn.execute(
            "INSERT INTO types(category,item_code,description,skey,"
            "connection,piping_spec) VALUES(?,?,?,?,?,?)",
            (item.category, item.item_code, item.description,
             item.skey or DEFAULT_SKEYS.get(item.category, ""),
             item.connection, item.piping_spec))
        return cur.lastrowid

    def add(self, item: MaterialItem) -> None:
        """新增/覆盖一条管径行（同 型号+主径+副径 键即更新），即改即存。"""
        with self._connect() as conn:
            tid = self._type_id(conn, item, create=True)
            conn.execute(
                "INSERT OR REPLACE INTO sizes(type_id,bore,bore2,thickness,"
                "bend_radius,c_len,m_len,ecc_drop,weight) "
                "VALUES(?,?,?,?,?,?,?,?,?)",
                (tid, item.bore, item.bore2, item.thickness,
                 item.bend_radius, item.c_len, item.m_len, item.ecc_drop,
                 item.weight))
        self.load()

    def remove(self, item: MaterialItem) -> None:
        with self._connect() as conn:
            tid = self._type_id(conn, item, create=False)
            if tid is None:
                return
            conn.execute(
                "DELETE FROM sizes WHERE type_id=? AND ABS(bore-?)<0.05 "
                "AND ABS(bore2-?)<0.05",
                (tid, round(item.bore, 1), round(item.bore2, 1)))
        self.load()

    def delete_type(self, item: MaterialItem) -> None:
        """删除整个型号（含全部管径行与等级关联）。"""
        with self._connect() as conn:
            tid = self._type_id(conn, item, create=False)
            if tid is not None:
                conn.execute("DELETE FROM types WHERE id=?", (tid,))
        self.load()

    # -- 等级（等级 = 型号子集）----------------------------------------------

    def specs(self) -> list[str]:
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

    def spec_members(self, name: str) -> list[MaterialItem]:
        """等级成员：该等级全部型号的全部管径行（展平视图）。"""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT t.id,t.category,t.item_code,t.description,t.skey,"
                "t.connection,t.piping_spec,s.bore,s.bore2,s.thickness,"
                "s.bend_radius,s.c_len,s.m_len,s.ecc_drop,s.weight "
                "FROM spec_types st JOIN specs sp ON sp.id=st.spec_id "
                "JOIN types t ON t.id=st.type_id "
                "JOIN sizes s ON s.type_id=t.id WHERE sp.name=? "
                "ORDER BY t.category,t.item_code,s.bore,s.bore2",
                (name,)).fetchall()
        return [MaterialItem(
            type_id=r[0], category=r[1], item_code=r[2], description=r[3],
            skey=r[4], connection=r[5], piping_spec=r[6], bore=float(r[7]),
            bore2=float(r[8]), thickness=float(r[9]),
            bend_radius=float(r[10]), c_len=float(r[11]), m_len=float(r[12]),
            ecc_drop=float(r[13]), weight=float(r[14])) for r in rows]

    def add_to_spec(self, name: str, item: MaterialItem) -> None:
        """等级关联按型号（同型号全部管径一并入级）。"""
        with self._connect() as conn:
            tid = self._type_id(conn, item, create=False)
            sid = conn.execute(
                "SELECT id FROM specs WHERE name=?", (name,)).fetchone()
            if tid and sid:
                conn.execute(
                    "INSERT OR IGNORE INTO spec_types(spec_id,type_id) "
                    "VALUES(?,?)", (sid[0], tid))

    def remove_from_spec(self, name: str, item: MaterialItem) -> None:
        with self._connect() as conn:
            tid = self._type_id(conn, item, create=False)
            sid = conn.execute(
                "SELECT id FROM specs WHERE name=?", (name,)).fetchone()
            if tid and sid:
                conn.execute(
                    "DELETE FROM spec_types WHERE spec_id=? AND type_id=?",
                    (sid[0], tid))

    # -- 导入 ---------------------------------------------------------------

    @staticmethod
    def from_document(doc) -> list[MaterialItem]:
        """从已解析 PCF 聚合出 型号档案+管径尺寸行（展平视图）。

        虚件不入库：Non-Reportable / MATERIAL-LIST EXCLUDE / 无料号；
        尺寸全部实测：占距=|P2-P1|、弯径=|P1-C|、三通 C/M=|P1-C|/|C-B1|、
        偏心落差=|Δz|；同 (类别,料号,主径,副径) 重复件自然去重。
        """
        out: dict[tuple, MaterialItem] = {}
        for pl in doc.pipelines:
            for c in pl.components:
                cat = c.type.upper()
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
                if bore <= 0:
                    continue
                bore2 = 0.0
                if cat in ("REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC") \
                        and len(eps) >= 2 and eps[1].bore:
                    bore2 = float(eps[1].bore)
                elif cat in ("TEE", "OLET") and branches:
                    bore2 = float(branches[0].bore or 0)
                thk = c_len = m_len = ecc = 0.0
                if cat in ("FLANGE", "VALVE", "GASKET", "FLANGE-BLIND",
                           "CAP", "REDUCER-CONCENTRIC",
                           "REDUCER-ECCENTRIC") and len(eps) >= 2:
                    thk = round(math.dist(eps[0].xyz, eps[1].xyz))
                if cat == "TEE" and centres:
                    c_len = round(math.dist(eps[0].xyz, centres[0].xyz))
                    if branches:
                        m_len = round(math.dist(centres[0].xyz,
                                                branches[0].xyz))
                if cat == "OLET" and branches and centres:
                    m_len = round(math.dist(centres[0].xyz,
                                            branches[0].xyz))
                if cat == "ELBOW" and centres:
                    c_len = round(math.dist(eps[0].xyz, centres[0].xyz))
                if cat == "REDUCER-ECCENTRIC" and len(eps) >= 2:
                    ecc = round(abs(eps[1].z - eps[0].z))
                key = (cat, code, round(bore, 1), round(bore2, 1))
                if key not in out:
                    out[key] = MaterialItem(
                        category=cat, item_code=code,
                        description=c.get("ITEM-DESCRIPTION") or "",
                        skey=c.get("SKEY") or "", bore=bore, bore2=bore2,
                        connection=(eps[0].connection_type if eps else
                                    (branches[0].connection_type
                                     if branches else "")) or "",
                        piping_spec=c.get("PIPPING-SPEC") or "",
                        thickness=thk, bend_radius=(c_len if cat == "ELBOW"
                                                    else 0.0),
                        c_len=(c_len if cat == "TEE" else 0.0),
                        m_len=m_len, ecc_drop=ecc,
                        flat_dir=(c.get("FLAT-DIRECTION") or ""),
                        weight=weight)
        return list(out.values())


# ---------------------------------------------------------------------------
# 放置模型（分支式生长：每件接在已有开放端点/支管端上）


@dataclass
class ChainItem:
    """一个放置动作：材料引用 + 现场参数 + 接驳位置。

    parent=-1 表示顺序接在前一件末端（首件接起点）——纯链式拼装；
    parent>=0 表示显式接驳：接在指定序号元件的开放主末端（on_branch=
    False）或支管端（on_branch=True，TEE/OLET）。
    """

    material: MaterialItem
    length: float = 0.0         # PIPE：直管长度 mm（其余类固定尺寸入库）
    angle: float = 90.0         # ELBOW：出腿绕进方向轴旋转角（度，右手
                                # 定则；0° 基准=出腿朝上，立管 0°=朝东）
    branch_angle: float = 90.0  # TEE/OLET：支管方向绕主管轴旋转角
    parent: int = -1
    on_branch: bool = False     # True=接驳父件支管端


@dataclass
class PlacedItem:
    """build_chain 的落位结果：量化后的世界坐标与方向状态（向量）。"""

    item: ChainItem
    p1: tuple[int, int, int]
    p2: tuple[int, int, int]
    centre: tuple[int, int, int] | None = None
    in_vec: tuple = ()
    out_vec: tuple = ()
    turn_angle: float = 0.0
    branch_vec: tuple | None = None          # TEE/OLET 支管方向
    branch_point: tuple | None = None        # 支管开放端（接续点）
    end_closed: bool = False                 # 主管末端封死（盲板/管帽）


@dataclass
class ChainModel:
    """拼装模型：起点 + 首段方向向量 + 放置序列（3D 事实源）。

    start_vec 优先于 start_dir（向后兼容）：三分量方向向量（任意斜向）。
    """

    start: tuple[int, int, int] = (0, 0, 0)
    start_dir: str = "+X"
    start_vec: tuple | None = None
    items: list[ChainItem] = field(default_factory=list)


@dataclass
class OpenEnd:
    """开放端点：可放置位置（放置下拉框的一项）。"""

    pos: tuple[int, int, int]
    vec: tuple              # 向外生长的方向单位向量
    owner: int              # 所属 PlacedItem 序号（-1=管线起点）
    kind: str = "end"       # end=主末端 / branch=支管端
    label: str = ""


class ChainError(ValueError):
    """放置/重建校验失败，GUI 直接显示消息。"""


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


def rotate_about(v: tuple[float, float, float],
                 base: tuple[float, float, float],
                 deg: float) -> tuple[float, float, float]:
    """把基准方向 base 绕轴 v（单位向量、base⊥v）右手旋转 deg 度。"""
    t = math.radians(deg)
    k = _cross(v, base)
    c, s = math.cos(t), math.sin(t)
    return _norm(tuple(b * c + kk * s for b, kk in zip(base, k)))


def vec_label(v: tuple[float, float, float]) -> str:
    """方向向量 → 人类可读标签（近齐轴给轴向名，否则给分量文本）。"""
    for name, dv in DIRS.items():
        if all(abs(a - b) < 1e-6 for a, b in zip(v, dv)):
            zh = {"+X": "东", "-X": "西", "+Y": "北", "-Y": "南",
                  "+Z": "上", "-Z": "下"}[name]
            return f"{name} {zh}"
    return f"({v[0]:.2f}, {v[1]:.2f}, {v[2]:.2f})"


def _q(v) -> tuple[int, int, int]:
    """世界坐标 int mm 量化（3D 模型为唯一事实源）。"""
    return (int(round(v[0])), int(round(v[1])), int(round(v[2])))


def elbow_radius(mi) -> float:
    """弯头腿长：sizes bend_radius 优先，未录按 1.5×NPS（DN100→152.4）。"""
    if mi.bend_radius > 0:
        return mi.bend_radius
    from .units import bore_to_nps
    return ELBOW_RATIO * bore_to_nps(mi.bore, "MM") * 25.4


def _nps_mm(bore: float) -> float:
    """DN → NPS 英寸毫米数（三通 C/M 兜底用）。"""
    from .units import bore_to_nps
    return bore_to_nps(bore, "MM") * 25.4


def tee_c(mi) -> float:
    """三通主管端→中心 C 距：库值优先，0=1×NPS 兜底。"""
    return mi.c_len if mi.c_len > 0 else _nps_mm(mi.bore)


def tee_m(mi) -> float:
    """三通/支管台中心→支管端 M 距：库值优先，0=1×NPS(支径) 兜底。"""
    if mi.m_len > 0:
        return mi.m_len
    return _nps_mm(mi.bore2 if mi.bore2 > 0 else mi.bore)


def span_of(mi, length: float) -> float:
    """元件沿主管方向的占距（build_chain 每类一档）。"""
    cat = mi.category
    if cat == "PIPE":
        return length
    if cat == "ELBOW":
        return elbow_radius(mi)
    if cat == "TEE":
        return 2.0 * tee_c(mi)
    return mi.thickness     # FLANGE/VALVE/GASKET/BLIND/CAP/REDUCER


def ortho_examples(vec: tuple) -> list[tuple[float, str]]:
    """GUI 提示用：进方向向量下 0/90/180/270° 对应的出腿方向标签。"""
    if not vec or not any(vec):
        return []
    v = _norm(tuple(float(a) for a in vec))
    base = basis_for(v)
    return [(deg, vec_label(rotate_about(v, base, deg)))
            for deg in (0, 90, 180, 270)]


def build_chain(chain: ChainModel) -> list[PlacedItem]:
    """按放置序重建几何并逐件校验（每件必须接在开放主端/支管端上）。

    几何口径（对齐语料 2105-*）：直通占距类 p2=p1+dir×span；弯头
    C=p1+dir×R、p2=C+out×R；TEE 主管 2×C、支管端=centre+branch_vec×M；
    OLET 零占距（p2=p1）、支管端=centre+branch_vec×M；REDUCER-ECCENTRIC
    小端 z 加 ecc_drop 落差（FLAT-DIRECTION DOWN=负）；CAP/FLANGE-BLIND
    双端点数据但主管末端拓扑封死。
    """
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
    used_ends: set[tuple[int, bool]] = set()   # (父序号, 是否支端) 已接
    for i, it in enumerate(chain.items):
        mi = it.material
        cat = mi.category
        if cat not in CATEGORIES:
            raise ChainError(f"第 {i + 1} 件类别不支持：{cat}")
        if it.on_branch:
            if not (0 <= it.parent < len(placed)) \
                    or placed[it.parent].branch_point is None:
                raise ChainError(
                    f"第 {i + 1} 件接驳位置无效：#{it.parent + 1} 无支管端")
            if (it.parent, True) in used_ends:
                raise ChainError(f"#{it.parent + 1} 的支管端已被占用")
            parent = placed[it.parent]
            base, d, owner_kind = parent.branch_point, parent.branch_vec, \
                (it.parent, True)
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
        elif i == 0:
            base, owner_kind = chain.start, (-1, False)
        else:
            if (i - 1, False) in used_ends:
                raise ChainError(
                    f"#{i} 的末端已被占用：一个端点只能接一个元件")
            parent = placed[i - 1]
            base, d = parent.p2, parent.out_vec
            owner_kind = (i - 1, False)
        if cat == "PIPE" and it.length <= 0:
            raise ChainError(
                f"第 {i + 1} 件（{mi.item_code}）直管长度必须大于 0")
        if cat in ("VALVE", "GASKET", "FLANGE", "FLANGE-BLIND", "CAP",
                   "REDUCER-CONCENTRIC", "REDUCER-ECCENTRIC") \
                and mi.thickness <= 0:
            raise ChainError(
                f"第 {i + 1} 件（{mi.item_code}）占距无效："
                "请在材料库录入该管径行的尺寸")
        span = span_of(mi, it.length)
        if cat == "ELBOW":
            out = rotate_about(d, basis_for(d), it.angle)
            centre = (base[0] + d[0] * span, base[1] + d[1] * span,
                      base[2] + d[2] * span)
            p2 = (centre[0] + out[0] * span, centre[1] + out[1] * span,
                  centre[2] + out[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_vec=tuple(d), out_vec=out,
                                     turn_angle=it.angle))
            d = out
        elif cat == "TEE":
            bvec = rotate_about(d, basis_for(d), it.branch_angle)
            centre = (base[0] + d[0] * tee_c(mi), base[1] + d[1] * tee_c(mi),
                      base[2] + d[2] * tee_c(mi))
            p2 = (base[0] + d[0] * span, base[1] + d[1] * span,
                  base[2] + d[2] * span)
            bpt = (centre[0] + bvec[0] * tee_m(mi),
                   centre[1] + bvec[1] * tee_m(mi),
                   centre[2] + bvec[2] * tee_m(mi))
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_vec=tuple(d), out_vec=tuple(d),
                                     branch_vec=bvec, branch_point=_q(bpt)))
        elif cat == "OLET":
            bvec = rotate_about(d, basis_for(d), it.branch_angle)
            bpt = (base[0] + bvec[0] * tee_m(mi),
                   base[1] + bvec[1] * tee_m(mi),
                   base[2] + bvec[2] * tee_m(mi))
            placed.append(PlacedItem(it, _q(base), _q(base),
                                     centre=_q(base),
                                     in_vec=tuple(d), out_vec=tuple(d),
                                     branch_vec=bvec, branch_point=_q(bpt)))
        elif cat == "REDUCER-ECCENTRIC" and mi.ecc_drop:
            p2 = (base[0] + d[0] * span, base[1] + d[1] * span,
                  base[2] + d[2] * span
                  - (mi.ecc_drop if (mi.flat_dir or "DOWN").upper() == "DOWN"
                     else -mi.ecc_drop))
            placed.append(PlacedItem(it, _q(base), _q(p2),
                                     in_vec=tuple(d), out_vec=tuple(d)))
        else:
            p2 = (base[0] + d[0] * span, base[1] + d[1] * span,
                  base[2] + d[2] * span)
            placed.append(PlacedItem(
                it, _q(base), _q(p2), in_vec=tuple(d), out_vec=tuple(d),
                end_closed=cat in END_CLOSED_CATEGORIES))
        used_ends.add(owner_kind)
        if cat in END_CLOSED_CATEGORIES:
            used_ends.add((i, False))     # 盲板/管帽：主管末端封死
    return placed


def open_ends(chain: ChainModel, placed: list[PlacedItem]) -> list[OpenEnd]:
    """当前全部开放端点（主末端 + 支管端）+ 起点端点。

    每件实际接驳父 = parent>=0 ? parent : i-1（i=0 即起点）；被接过的
    端点关闭；CAP/FLANGE-BLIND 主管末端封死不列出。
    """
    taken = {(it.parent if (it.parent >= 0 and not it.on_branch) else i - 1,
              False) for i, it in enumerate(chain.items)}
    taken |= {(it.parent, True) for i, it in enumerate(chain.items)
              if it.on_branch}
    out: list[OpenEnd] = []
    if (-1, False) not in taken:
        sv = chain.start_vec
        v0 = _norm(tuple(float(a) for a in sv)) if sv else DIRS[chain.start_dir]
        out.append(OpenEnd(pos=chain.start, vec=v0 or (1.0, 0.0, 0.0),
                           owner=-1, kind="end", label="管线起点"))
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
