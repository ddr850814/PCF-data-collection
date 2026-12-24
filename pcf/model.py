"""Data model for Piping Component Files.

The model is deliberately *lossless*: every line of the source file is kept
verbatim (``AttrLine.raw``) so a parsed document can be re-emitted
byte-identically. Typed accessors (points, SKEY, item codes...) parse on
demand from the raw lines; edits go through helpers that rewrite the raw
line so the round-trip guarantee survives modification.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field

INDENT = "    "

# Component types whose records occupy a single point in space.
CO_ORDS_KEY = "CO-ORDS"
POINT_KEYS = (
    "END-POINT",
    "CENTRE-POINT",
    "BRANCH1-POINT",
    "BRANCH2-POINT",
    "CO-ORDS",
)
_PORT_POINT_RE = re.compile(r"^PORT-POINT\d*$", re.IGNORECASE)

# END-POINT trailing connection-type codes (PCF Reference Guide V13).
CONNECTION_TYPES = {"BW", "CP", "FL", "PL", "SC", "SW", "LN", "MP", "LC", "LR"}

# Record keywords that start a pseudo-component inside a pipeline (they may
# legally appear at column 1 and carry indented CO-ORDS children).
CONNECTION_RECORD_PREFIXES = (
    "END-CONNECTION-",
    "END-POSITION-",
    "TAP-CONNECTION",
    "NOZZLE",
    "MESSAGE",
    "TML",
)


@dataclass(frozen=True, slots=True)
class Point:
    """A parsed coordinate record: position, optional bore, trailing flags.

    每个坐标属性行解析即新建（一次出图数十万实例），slots 去实例 dict：
    省内存、属性访问更快；无可变属性、外部无动态附加，冻结语义不变。
    """

    key: str
    x: float
    y: float
    z: float
    bore: float | None = None
    flags: tuple[str, ...] = ()

    @property
    def xyz(self) -> tuple[float, float, float]:
        return (self.x, self.y, self.z)

    @property
    def connection_type(self) -> str | None:
        for flag in self.flags:
            if flag.upper() in CONNECTION_TYPES:
                return flag.upper()
        return None

    def distance_to(self, other: "Point | tuple[float, float, float]") -> float:
        ox, oy, oz = other.xyz if isinstance(other, Point) else other
        return math.dist((self.x, self.y, self.z), (ox, oy, oz))


def parse_point(raw: str) -> Point | None:
    """Parse an indented coordinate attribute line into a Point."""
    tokens = raw.split()
    if len(tokens) < 4:
        return None
    key = tokens[0].upper()
    try:
        x, y, z = float(tokens[1]), float(tokens[2]), float(tokens[3])
    except ValueError:
        return None
    if not (math.isfinite(x) and math.isfinite(y) and math.isfinite(z)):
        # NAN/INF 脏数据：静默入模型会让容差桶的 round(nan) 直接崩
        return None
    bore: float | None = None
    flags: list[str] = []
    for tok in tokens[4:]:
        if bore is None:
            try:
                bore = float(tok)
                continue
            except ValueError:
                pass
        flags.append(tok)
    if bore is not None and not math.isfinite(bore):
        bore = None
    return Point(key=key, x=x, y=y, z=z, bore=bore, flags=tuple(flags))


@dataclass(slots=True)
class AttrLine:
    """One attribute line of a component or pipeline header, kept verbatim.

    与文件行一一对应（一图十几万实例），slots 去实例 dict；派生字段
    _key/_value 已是声明槽，动态附加不存在。
    """

    raw: str
    # key/value 派生自 raw：渲染一次出图要读几十万次（get/_points/
    # classify 全走这），每次重 split 纯浪费，构造/set_value/refresh 时
    # 算一次缓存。绕过 set_value 直改 raw 的调用方须补 refresh()。
    _key: str = field(init=False, repr=False, compare=False, default="")
    _value: str = field(init=False, repr=False, compare=False, default="")

    def __post_init__(self) -> None:
        self.refresh()

    def refresh(self) -> None:
        """raw 变更后重建派生字段（key/value）。"""
        toks = self.raw.split()
        self._key = toks[0].upper() if toks else ""
        parts = self.raw.strip().split(None, 1)
        self._value = parts[1] if len(parts) > 1 else ""

    @property
    def key(self) -> str:
        return self._key

    @property
    def value(self) -> str:
        return self._value

    def set_value(self, value: str) -> None:
        key_text = self.raw.strip().split(None, 1)[0]
        self.raw = f"{INDENT}{key_text}  {value}".rstrip()
        self.refresh()


@dataclass(slots=True)
class Component:
    """One component (or connection/information) record and its attributes."""

    type: str
    attributes: list[AttrLine] = field(default_factory=list)
    # 坐标解析缓存槽（slots 化后显式声明，替代原动态附加）：渲染链一次
    # 出图要反复取同一批点（ConnectivityGraph 每文档重建多次），逐次重
    # 解析属性字符串是纯浪费；set/remove 时置 None 失效。
    _pcache: dict[str, list] | None = field(
        default=None, init=False, repr=False, compare=False)
    # 分页切管的文档序标号（splitmerge 打标、render.page_of 归格用；-1=未打标）
    _orig_idx: int = field(default=-1, init=False, repr=False, compare=False)

    # -- typed accessors -------------------------------------------------

    def _cached_points(self, kind: str, compute) -> list[Point]:
        cache = self._pcache
        if cache is None:
            cache = self._pcache = {}
        pts = cache.get(kind)
        if pts is None:
            pts = compute()
            cache[kind] = pts
        return pts

    def _points(self, key: str) -> list[Point]:
        return list(self._cached_points(key, lambda: self._parse_points(key)))

    def _parse_points(self, key: str) -> list[Point]:
        out = []
        for attr in self.attributes:
            if attr.key == key:
                pt = parse_point(attr.raw)
                if pt is not None:
                    out.append(pt)
        return out

    @property
    def end_points(self) -> list[Point]:
        return self._points("END-POINT")

    @property
    def centre_points(self) -> list[Point]:
        return self._points("CENTRE-POINT")

    @property
    def branch1_points(self) -> list[Point]:
        return self._points("BRANCH1-POINT")

    @property
    def branch2_points(self) -> list[Point]:
        return self._points("BRANCH2-POINT")

    @property
    def co_ords(self) -> list[Point]:
        return self._points("CO-ORDS")

    @property
    def port_points(self) -> list[Point]:
        return list(self._cached_points(
            "_PORT_", lambda: self._filter_points(_PORT_POINT_RE.match)))

    def all_points(self) -> list[Point]:
        """Every coordinate this component carries, in file order."""
        return list(self._cached_points("_ALL_", lambda: self._filter_points(
            lambda k: k in POINT_KEYS or _PORT_POINT_RE.match(k))))

    def _filter_points(self, want) -> list[Point]:
        """Parse points from every attribute line whose key passes ``want``."""
        out = []
        for attr in self.attributes:
            if want(attr.key):
                pt = parse_point(attr.raw)
                if pt is not None:
                    out.append(pt)
        return out

    def connection_points(self) -> list[Point]:
        """External keypoints: where this component joins its neighbours."""
        return list(self._cached_points("_CONN_", lambda: self._compute_conn_points()))

    def _compute_conn_points(self) -> list[Point]:
        """Connection keypoints, falling back to CO-ORDS when the part has none."""
        out = []
        for attr in self.attributes:
            if attr.key in ("END-POINT", "BRANCH1-POINT", "BRANCH2-POINT") or _PORT_POINT_RE.match(
                attr.key
            ):
                pt = parse_point(attr.raw)
                if pt is not None:
                    out.append(pt)
        if not out:
            out = self._parse_points("CO-ORDS")
        return out

    # -- scalar attribute helpers ----------------------------------------

    def get(self, key: str, default: str | None = None) -> str | None:
        key = key.upper()
        for attr in self.attributes:
            if attr.key == key:
                return attr.value
        return default

    def get_all(self, key: str) -> list[str]:
        """All values of a (possibly repeated) scalar attribute, in file order."""
        key = key.upper()
        return [attr.value for attr in self.attributes if attr.key == key]

    def has(self, key: str) -> bool:
        return self.get(key) is not None

    def material_excluded(self) -> bool:
        """MATERIAL-LIST EXCLUDE：本图只画不计料。

        距离拆分导出把边界段（支管台/三通/直管及其法兰副料、焊缝）双写
        进两侧文件，客侧副本带此标记——ISOGEN 惯例是画示意但不进本图
        BOM/切割表/焊表，归属侧无标记、正常计量。
        """
        return (self.get("MATERIAL-LIST") or "").strip().upper() == "EXCLUDE"

    def is_continuation_copy(self) -> bool:
        """CONTINUATION：对侧图纸边界件在本图的副本（画虚线示意）。"""
        return self.has("CONTINUATION")

    def set(self, key: str, value: str) -> None:
        """Set (or add) a scalar attribute, preserving other lines verbatim."""
        key_u = key.upper()
        for attr in self.attributes:
            if attr.key == key_u:
                attr.set_value(value)
                self._pcache = None  # 坐标缓存失效
                return
        self.attributes.append(AttrLine(f"{INDENT}{key.upper()}  {value}"))
        self._pcache = None

    def remove(self, key: str) -> int:
        """Delete every line carrying ``key``; return how many went."""
        key_u = key.upper()
        before = len(self.attributes)
        self.attributes = [a for a in self.attributes if a.key != key_u]
        self._pcache = None
        return before - len(self.attributes)

    @property
    def skey(self) -> str | None:
        return self.get("SKEY")

    @property
    def item_code(self) -> str | None:
        return self.get("ITEM-CODE")

    @property
    def description(self) -> str | None:
        return self.get("ITEM-DESCRIPTION")

    @property
    def tag_lines(self) -> list[str]:
        """TAG 文本按 $ 拆行（ISOGEN 约定 $ = 换行），如 'PDI$39002'
        → ['PDI', '39002']；无 TAG 返回空表。"""
        raw = self.get("TAG")
        if not raw:
            return []
        return [seg.strip() for seg in raw.split("$") if seg.strip()]

    @property
    def uci(self) -> str | None:
        return self.get("UNIQUE-COMPONENT-IDENTIFIER") or self.get("UCI")

    @property
    def weight(self) -> float | None:
        raw = self.get("WEIGHT")
        if raw is None:
            return None
        try:
            return float(raw)
        except ValueError:
            return None

    @property
    def bore(self) -> float | None:
        """Largest bore found on any keypoint (main-run size)."""
        bores = [p.bore for p in self.all_points() if p.bore is not None]
        return max(bores) if bores else None

    @property
    def is_connection_record(self) -> bool:
        return self.type.upper().startswith(CONNECTION_RECORD_PREFIXES)

    @property
    def is_fabrication(self) -> bool:
        if self.has("FABRICATION-ITEM"):
            return True
        category = self.get("CATEGORY")
        return category is not None and category.upper().startswith("FAB")

    @property
    def is_erection(self) -> bool:
        if self.has("ERECTION-ITEM") or self.has("OFFSHORE-ITEM"):
            return True
        category = self.get("CATEGORY")
        return category is not None and category.upper().startswith(("EREC", "OFF"))

    def __repr__(self) -> str:  # pragma: no cover - debugging nicety
        return f"Component({self.type!r}, skey={self.skey!r}, item={self.item_code!r})"


@dataclass
class Pipeline:
    """One PIPELINE-REFERENCE block: header attributes plus its components."""

    reference: str
    header_lines: list[AttrLine] = field(default_factory=list)
    components: list[Component] = field(default_factory=list)
    raw_line: str | None = None

    def real_components(self) -> list[Component]:
        """Components that are physical items (not END-CONNECTION/MESSAGE...)."""
        return [c for c in self.components if not c.is_connection_record]


@dataclass
class PcfDocument:
    """A whole PCF file: header, pipelines, and the MATERIALS section."""

    header_lines: list[str] = field(default_factory=list)
    pipelines: list[Pipeline] = field(default_factory=list)
    materials_lines: list[str] = field(default_factory=list)
    newline: str = "\r\n"
    source_path: str | None = None
    # 文档级告警（如未识别的单位声明）：解析时收集，渲染时并入
    # RenderResult.warnings，保证 GUI/CLI 都能看到
    warnings: list[str] = field(default_factory=list)
    # header_get 的 key→value 索引缓存（init=False 不入构造）：units 等
    # 属性每图数千次读取，逐次全表 split 纯浪费。(列表身份, 长度) 双守卫
    # ——parser 追加变长度、splitmerge/合并整表替换变身份，均触发重建；
    # 头行就地改文本不存在（只回写不编辑），无损回写不受影响。
    _header_idx_cache: tuple[list, int, dict] | None = field(
        default=None, init=False, repr=False, compare=False)

    def _header_index(self) -> dict[str, str]:
        """header_lines 的 key→value 索引，首见行优先（线性扫描同语义）。"""
        cache = self._header_idx_cache
        lines = self.header_lines
        if cache is not None and cache[0] is lines and cache[1] == len(lines):
            return cache[2]
        idx: dict[str, str] = {}
        for line in lines:
            tokens = line.split()
            if tokens:
                k = tokens[0].upper()
                if k not in idx:
                    idx[k] = (line.strip().split(None, 1)[1]
                              if len(tokens) > 1 else "")
        self._header_idx_cache = (lines, len(lines), idx)
        return idx

    def header_get(self, key: str, default: str | None = None) -> str | None:
        return self._header_index().get(key.upper(), default)

    @property
    def units_coords(self) -> str:
        return (self.header_get("UNITS-CO-ORDS") or "INCH").upper()

    @property
    def units_bore(self) -> str:
        return (self.header_get("UNITS-BORE") or "INCH").upper()

    def all_components(self) -> list[Component]:
        """Every component record across all pipelines, records included."""
        return [c for p in self.pipelines for c in p.components]

    def real_components(self) -> list[Component]:
        """Physical components across all pipelines (records excluded)."""
        return [c for p in self.pipelines for c in p.real_components()]

    def materials_descriptions(self) -> dict[str, str]:
        """Map ITEM-CODE (or MATERIAL-IDENTIFIER) -> DESCRIPTION.

        同码多行 DESCRIPTION 按 Isogen 语义拼接（规范 p13：拼接使用），
        而非覆盖丢失前几条（Pipe Support 一码挂多个图号即此形态）。
        """
        out: dict[str, str] = {}
        current: str | None = None
        for raw in self.materials_lines:
            stripped = raw.strip()
            if not stripped:
                continue
            tokens = stripped.split(None, 1)
            key = tokens[0].upper()
            value = tokens[1].strip() if len(tokens) > 1 else ""
            if key in ("ITEM-CODE", "MATERIAL-IDENTIFIER"):
                current = value
                out.setdefault(current, "")
            elif key == "DESCRIPTION" and current is not None:
                prev = out[current]
                out[current] = f"{prev}, {value}" if prev else value
        return out
