"""链式/分支管线建模（阶段1）：SQLite 材料库+等级 + 放置模型 + 几何重建。

设计定稿（2026-12-25 修订）：
- 3D 管段模型为唯一事实源，世界坐标 int mm 量化；画布只是投影视图
- 放置交互：管件（弯头/法兰）选放置端点+输入方向，直管再输长度；元件的
  固定尺寸（法兰面距、弯头半径）在材料库里维护，放置时不重复输入
- 等级管理：新建等级（管道等级）并从材料库选零件加入；放置时先选等级、
  再选管径，列出符合条件的零件；图面表现由零件 SKEY 驱动（渲染端符号库）
- 不允许管道中断：新件必须接在已有开放端点上（支持分支生长）；链式=全部
  parent=-1 的特例
- 阶段1 基础件：PIPE 直管 / ELBOW 90° 弯头（R=bend_radius 或 1.5×bore）/
  FLANGE 法兰；材料库存 SQLite（%APPDATA%\\PCF收集\\materials.db）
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

CATEGORIES = ("PIPE", "ELBOW", "FLANGE")

# 新建材料缺省 SKEY（PIPE 无 SKEY；与 S3D 方言常用值一致）
DEFAULT_SKEYS = {"PIPE": "", "ELBOW": "ELBW", "FLANGE": "FLWN"}

# 90° 长半径弯头缺省腿长系数：R = 1.5 × bore（与样本 2105-DWC-31006 一致）；
# 材料库条目带 bend_radius 时优先用库值
ELBOW_RATIO = 1.5

# 虚拟等级：不加入任何等级时按全库选料
ALL_SPEC = "（全部材料）"


def materials_db_path() -> str:
    """材料库位置：%APPDATA%\\PCF收集\\materials.db（不可写时退回用户目录）"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "PCF收集", "materials.db")


@dataclass
class MaterialItem:
    """一条材料库记录：从 PCF BOM 导入或手工录入的元件模板。

    固定尺寸入库（放置时不重复输入）：FLANGE 面距 thickness、ELBOW
    弯曲半径 bend_radius（0=按 1.5×bore 长半径）；PIPE 长度现场输入。"""

    category: str = "PIPE"       # PIPE / ELBOW / FLANGE
    item_code: str = ""          # ITEM-CODE（同料号可配多口径）
    description: str = ""        # ITEM-DESCRIPTION
    skey: str = ""               # SKEY（PIPE 无）
    bore: float = 0.0            # 公称口径 DN，mm
    connection: str = ""         # END-POINT 尾连接码 BW/FL/PL/SC/SW...
    piping_spec: str = ""        # PIPING-SPEC
    thickness: float = 0.0       # FLANGE 面距（|P2-P1|），mm
    bend_radius: float = 0.0     # ELBOW 弯曲半径 mm（0=1.5×bore 长半径）
    weight: float = 0.0          # 单件重量 kg（仅展示）

    @property
    def key(self) -> tuple[str, str, float]:
        return (self.category, self.item_code, round(self.bore, 1))

    @property
    def display(self) -> str:
        """下拉框/列表单行显示文本。"""
        code = self.item_code or "（无料号）"
        return f"[{self.category}] DN{self.bore:g}  {code}"

    def to_row(self) -> tuple:
        return (self.category, self.item_code, self.description, self.skey,
                self.bore, self.connection, self.piping_spec,
                self.thickness, self.bend_radius, self.weight)


def default_thickness(category: str, bore: float) -> float:
    """手工新建时的缺省面距：法兰取 0.6×DN（HG/T 近似），其余 0。"""
    return round(0.6 * bore) if category == "FLANGE" else 0.0


class MaterialLibrary:
    """SQLite 材料库 + 等级（管道等级 = 零件子集，多对多）。

    连接短开短闭（GUI 单用户，无并发竞争）；条目即改即存；items 为
    load 后的内存副本，供列表展示与选料过滤。
    """

    def __init__(self, path: str | None = None):
        self.path = path or materials_db_path()
        self.items: list[MaterialItem] = []

    # -- 连接与建表 --------------------------------------------------------

    def _connect(self) -> sqlite3.Connection:
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        conn = sqlite3.connect(self.path)
        conn.execute("PRAGMA foreign_keys=ON")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS materials (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                item_code TEXT NOT NULL DEFAULT '',
                description TEXT NOT NULL DEFAULT '',
                skey TEXT NOT NULL DEFAULT '',
                bore REAL NOT NULL DEFAULT 0,
                connection TEXT NOT NULL DEFAULT '',
                piping_spec TEXT NOT NULL DEFAULT '',
                thickness REAL NOT NULL DEFAULT 0,
                weight REAL NOT NULL DEFAULT 0,
                UNIQUE(category, item_code, bore)
            )""")
        # 旧库演进：bend_radius 列（0=长半径 1.5×bore）
        try:
            conn.execute(
                "ALTER TABLE materials ADD COLUMN bend_radius "
                "REAL NOT NULL DEFAULT 0")
        except sqlite3.OperationalError:
            pass
        conn.execute("""
            CREATE TABLE IF NOT EXISTS specs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE
            )""")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS spec_items (
                spec_id INTEGER NOT NULL REFERENCES specs(id)
                    ON DELETE CASCADE,
                material_id INTEGER NOT NULL REFERENCES materials(id)
                    ON DELETE CASCADE,
                UNIQUE(spec_id, material_id)
            )""")
        return conn

    # -- 材料条目 -----------------------------------------------------------

    def load(self) -> None:
        """读全表进内存（按类别+料号+口径排序，列表展示稳定）。"""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT category,item_code,description,skey,bore,connection,"
                "piping_spec,thickness,bend_radius,weight FROM materials "
                "ORDER BY category,item_code,bore").fetchall()
        self.items = [MaterialItem(
            category=r[0], item_code=r[1], description=r[2], skey=r[3],
            bore=float(r[4]), connection=r[5], piping_spec=r[6],
            thickness=float(r[7]), bend_radius=float(r[8]),
            weight=float(r[9])) for r in rows]

    def add(self, item: MaterialItem) -> None:
        """新增/覆盖一条（同 类别+料号+口径 键即更新），即改即存。"""
        with self._connect() as conn:
            conn.execute(
                "INSERT OR REPLACE INTO materials(category,item_code,"
                "description,skey,bore,connection,piping_spec,thickness,"
                "bend_radius,weight) VALUES(?,?,?,?,?,?,?,?,?,?)",
                item.to_row())
        self.items = [it for it in self.items if it.key != item.key]
        self.items.append(item)
        self.items.sort(key=lambda it: (it.category, it.item_code, it.bore))

    def remove(self, item: MaterialItem) -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM materials WHERE category=? AND item_code=? "
                "AND ABS(bore-?)<0.05",
                (item.category, item.item_code, round(item.bore, 1)))
        self.items = [it for it in self.items if it.key != item.key]

    # -- 等级（管道等级 = 零件子集）-----------------------------------------

    def specs(self) -> list[str]:
        with self._connect() as conn:
            return [r[0] for r in conn.execute(
                "SELECT name FROM specs ORDER BY name").fetchall()]

    def add_spec(self, name: str) -> bool:
        """新建等级；同名已存在返回 False。"""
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
        """等级成员（按 load 排序）。"""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT m.category,m.item_code,m.description,m.skey,m.bore,"
                "m.connection,m.piping_spec,m.thickness,m.bend_radius,"
                "m.weight FROM spec_items si JOIN specs s ON s.id=si.spec_id "
                "JOIN materials m ON m.id=si.material_id WHERE s.name=? "
                "ORDER BY m.category,m.item_code,m.bore", (name,)).fetchall()
        return [MaterialItem(
            category=r[0], item_code=r[1], description=r[2], skey=r[3],
            bore=float(r[4]), connection=r[5], piping_spec=r[6],
            thickness=float(r[7]), bend_radius=float(r[8]),
            weight=float(r[9])) for r in rows]

    def add_to_spec(self, name: str, item: MaterialItem) -> None:
        with self._connect() as conn:
            mid = conn.execute(
                "SELECT id FROM materials WHERE category=? AND item_code=? "
                "AND ABS(bore-?)<0.05",
                (item.category, item.item_code, round(item.bore, 1))
            ).fetchone()
            sid = conn.execute(
                "SELECT id FROM specs WHERE name=?", (name,)).fetchone()
            if mid and sid:
                conn.execute(
                    "INSERT OR IGNORE INTO spec_items(spec_id,material_id) "
                    "VALUES(?,?)", (sid[0], mid[0]))

    def remove_from_spec(self, name: str, item: MaterialItem) -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM spec_items WHERE spec_id="
                "(SELECT id FROM specs WHERE name=?) AND material_id="
                "(SELECT id FROM materials WHERE category=? AND item_code=? "
                "AND ABS(bore-?)<0.05)",
                (name, item.category, item.item_code, round(item.bore, 1)))

    # -- 导入 -------------------------------------------------------------

    @staticmethod
    def from_document(doc) -> list[MaterialItem]:
        """从已解析 PCF 抽取基础件材料（阶段1：PIPE/ELBOW/FLANGE）。

        虚件不入库：Non-Reportable 假想件 / MATERIAL-LIST EXCLUDE 边界
        副本（画而不计料）/ 无料号实体；法兰面距取两端点实际距离；弯头
        半径取进腿实际长度（|P1-C|，即长半径实测）；同键重复件自然去重。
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
                if not eps:
                    continue
                try:
                    weight = float(c.get("WEIGHT") or 0)
                except ValueError:
                    weight = 0.0
                bend = 0.0
                if cat == "ELBOW" and c.centre_points:
                    bend = round(math.dist(eps[0].xyz,
                                           c.centre_points[0].xyz))
                mi = MaterialItem(
                    category=cat,
                    item_code=code,
                    description=c.get("ITEM-DESCRIPTION") or "",
                    skey=c.get("SKEY") or "",
                    bore=float(eps[0].bore or 0),
                    connection=eps[0].connection_type or "",
                    piping_spec=c.get("PIPPING-SPEC") or "",
                    thickness=(round(math.dist(eps[0].xyz, eps[1].xyz))
                               if cat == "FLANGE" and len(eps) >= 2 else 0.0),
                    bend_radius=float(bend),
                    weight=weight,
                )
                out.setdefault(mi.key, mi)
        return list(out.values())


# ---------------------------------------------------------------------------
# 放置模型（分支式生长：每件接在已有开放端点上）


@dataclass
class ChainItem:
    """一个放置动作：材料引用 + 现场参数 + 接驳位置。

    parent=-1 表示顺序接在前一件末端（首件接起点）——纯链式拼装；
    parent>=0 表示分支：接在指定序号元件的末端（该端点须仍开放）。
    """

    material: MaterialItem
    length: float = 0.0         # PIPE：直管长度 mm（弯头腿长为固定尺寸）
    turn: str = ""              # ELBOW：出方向名（须 ⊥ 进方向）
    parent: int = -1            # 接驳父件序号（-1=前一件；首件=起点）


@dataclass
class ChainModel:
    """拼装模型：起点 + 首段方向 + 放置序列（3D 管段模型唯一事实源）。"""

    start: tuple[int, int, int] = (0, 0, 0)
    start_dir: str = "+X"
    items: list[ChainItem] = field(default_factory=list)


@dataclass
class PlacedItem:
    """build_chain 的落位结果：量化后的世界坐标与方向状态。"""

    item: ChainItem
    p1: tuple[int, int, int]                     # 接入端
    p2: tuple[int, int, int]                     # 甩出端
    centre: tuple[int, int, int] | None = None   # ELBOW 角点（两腿轴线交点）
    in_dir: str = ""                             # 进方向名
    out_dir: str = ""                            # 甩出方向名（弯头=转向）


@dataclass
class OpenEnd:
    """开放端点：可放置位置（放置下拉框的一项）。"""

    pos: tuple[int, int, int]
    dir: str            # 该端点向外生长的方向名
    owner: int          # 所属 PlacedItem 序号（-1=管线起点）
    label: str = ""     # 显示文本（GUI 组装）


class ChainError(ValueError):
    """放置/重建校验失败，GUI 直接显示消息。"""


def dir_name(v: tuple[float, float, float]) -> str:
    """方向向量 → "+X" 等名称（未匹配返回空串）。"""
    for name, dv in DIRS.items():
        if tuple(dv) == (int(round(v[0])), int(round(v[1])),
                         int(round(v[2]))):
            return name
    return ""


def _q(v: tuple[float, float, float]) -> tuple[int, int, int]:
    """世界坐标 int mm 量化（定稿：3D 模型为唯一事实源）。"""
    return (int(round(v[0])), int(round(v[1])), int(round(v[2])))


def legal_turns(in_dir: str) -> list[str]:
    """弯头合法转向集：与进方向垂直的 4 个轴向（直通/回头不合法）。"""
    base = DIRS.get(in_dir)
    if base is None:
        return list(DIRS)
    return [name for name, dv in DIRS.items()
            if sum(a * b for a, b in zip(base, dv)) == 0]


def elbow_radius(mi) -> float:
    """弯头腿长：材料库 bend_radius 优先，未录则按 1.5×bore 长半径。"""
    return mi.bend_radius if mi.bend_radius > 0 else ELBOW_RATIO * mi.bore


def build_chain(chain: ChainModel) -> list[PlacedItem]:
    """按放置序重建几何并逐件校验（保连通：每件必须接在开放端点上）。

    弯头几何（对齐 S3D 样本方言）：进腿端 P1，角点 C = P1 + 进方向×R，
    出腿端 P2 = C + 转向×R，R = 库值或 1.5×bore；法兰顺延端点方向占
    面距厚度；直管顺延端点方向占输入长度。同一端点被接两次即报错。
    """
    if not chain.items:
        raise ChainError("管线为空：请先放置元件")
    d = DIRS.get(chain.start_dir)
    if d is None:
        raise ChainError(f"非法首段方向：{chain.start_dir}")
    pos = (float(chain.start[0]), float(chain.start[1]), float(chain.start[2]))
    placed: list[PlacedItem] = []
    used_ends: set[int] = set()     # 已被接驳的父件序号（p2 端关闭）
    for i, it in enumerate(chain.items):
        mi = it.material
        cat = mi.category
        if cat not in CATEGORIES:
            raise ChainError(f"第 {i + 1} 件类别不支持：{cat}")
        # 接驳定位：显式分支 parent 或顺序前一件/起点
        if it.parent >= 0:
            if it.parent >= len(placed):
                raise ChainError(
                    f"第 {i + 1} 件接驳位置无效：#{it.parent + 1} 尚未放置")
            if it.parent in used_ends:
                raise ChainError(
                    f"#{it.parent + 1} 的末端已被占用：一个端点只能接一个元件"
                    "（支管分支需三通类元件，阶段2 开放）")
            parent = placed[it.parent]
            base, d, owner = parent.p2, parent.out_dir, it.parent
        elif i == 0:
            base, d, owner = chain.start, chain.start_dir, -1
        else:
            if i - 1 in used_ends:
                raise ChainError(
                    f"#{i} 的末端已被占用：一个端点只能接一个元件")
            parent = placed[i - 1]
            base, d, owner = parent.p2, parent.out_dir, i - 1
        if cat == "FLANGE":
            if mi.thickness <= 0:
                raise ChainError(
                    f"第 {i + 1} 件（{mi.item_code}）法兰面距无效："
                    "请在材料库录入面距")
            span = mi.thickness
        elif cat == "PIPE":
            if it.length <= 0:
                raise ChainError(
                    f"第 {i + 1} 件（{mi.item_code}）直管长度必须大于 0")
            span = it.length
        else:  # ELBOW
            if mi.bore <= 0:
                raise ChainError(
                    f"第 {i + 1} 件（{mi.item_code}）弯头口径无效：{mi.bore}")
            span = elbow_radius(mi)
        if cat == "ELBOW":
            turn = DIRS.get(it.turn)
            if turn is None:
                raise ChainError(f"第 {i + 1} 件弯头未选转向")
            dv = DIRS[d]
            if sum(a * b for a, b in zip(dv, turn)) != 0:
                raise ChainError(
                    f"第 {i + 1} 件弯头转向 {it.turn} 与进方向 {d} 不垂直")
            centre = (base[0] + dv[0] * span, base[1] + dv[1] * span,
                      base[2] + dv[2] * span)
            p2 = (centre[0] + turn[0] * span, centre[1] + turn[1] * span,
                  centre[2] + turn[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2), centre=_q(centre),
                                     in_dir=d, out_dir=it.turn))
        else:
            dv = DIRS[d]
            p2 = (base[0] + dv[0] * span, base[1] + dv[1] * span,
                  base[2] + dv[2] * span)
            placed.append(PlacedItem(it, _q(base), _q(p2),
                                     in_dir=d, out_dir=d))
        used_ends.add(owner)
    return placed


def open_ends(chain: ChainModel, placed: list[PlacedItem]) -> list[OpenEnd]:
    """当前全部开放端点（放置下拉框选项）+ 起点端点（首件用）。

    每件的实际接驳父 = parent>=0 ? parent : i-1（i=0 即起点）；被接过的
    端点关闭。placed=None（校验失败）时仅返回起点，放置由 GUI 禁用。
    """
    taken = {(it.parent if it.parent >= 0 else i - 1)
             for i, it in enumerate(chain.items)}
    out: list[OpenEnd] = []
    if -1 not in taken:
        out.append(OpenEnd(pos=chain.start, dir=chain.start_dir, owner=-1,
                           label="管线起点"))
    for i, p in enumerate(placed or []):
        if i in taken:
            continue
        out.append(OpenEnd(pos=p.p2, dir=p.out_dir, owner=i,
                           label=f"#{i + 1} {p.item.material.item_code} 末端"))
    return out
