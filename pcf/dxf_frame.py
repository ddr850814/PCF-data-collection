# -*- coding: utf-8 -*-
"""外部 DXF 图框导入：轻量解析器（零第三方依赖）+ 实体归一化。

解析方法移植自管架册项目 dxf_canvas.DXFDocument（纯文本分组码解析），
剥离 tk/PIL 渲染依赖，输出供 fpdf2 重放的精简实体列表。

支持实体: LINE / CIRCLE / ARC / LWPOLYLINE(含 bulge) / POLYLINE(旧式
VERTEX/SEQEND, 含 bulge) / HATCH(SOLID 实心填充→填充多边形, 孔洞白底
擦除; 折线路径与线/弧/椭圆/样条边路径, 顺时针弧补角换算同 ezdxf) /
SPLINE(控制点+节点 Cox-de Boor 插值近似) / TEXT(含 41 宽度因子) /
MTEXT / SOLID / LEADER / INSERT(递归展开块, 含 MINSERT 阵列 70/71/44/45)
/ DIMENSION(按块展开) / ACAD_TABLE(按匿名块展开, 同 DIMENSION) /
ELLIPSE(参数角采样) / WIPEOUT(u/v 向量+像素边界→白底擦除)。
颜色: 62 ACI 索引 + 420 真彩(实体级与图层级, BYBLOCK 色随宿主 INSERT)。
线宽: 370 实体级与图层级(BYLAYER -1 查 LAYER 表)。

归一化：全部几何点平移到包围盒左下角 = (0, 0)，渲染端按原尺寸(mm)
铺到页面原点，不缩放。

存档实体格式（JSON 可序列化，短键省体积）:
  {"t":"l","p":[x1,y1,x2,y2],"c":aci,"lt":"线型"}          直线
  {"t":"c","p":[cx,cy,r],"c","lt"}                          圆
  {"t":"a","p":[cx,cy,r,a0,a1],"c","lt"}                    圆弧(度,CCW)
  {"t":"p","v":[x,y,...],"o":0/1,"c","lt"}                  折线(o=闭合)
  {"t":"s","v":[x,y ×N(N≥3)],"c"[,"w":1 孔洞白底擦除]}      SOLID/HATCH 填充
  {"t":"t","p":[x,y],"s":文字,"h":字高mm,"r":角度,"ha":0/1/2,"va":0/1/2/3,"c":aci
     [,"f":字体提示=已装字体文件主干或规范词（中英文都按原样式还原，
      渲染端探测系统字体目录，缺字体回退原链）]
     [,"wf":41宽度因子,"va":73垂直对齐0基线/1底/2中/3顶(基线按盒反推)]}
"""
import math
import re

_TWO_PI = 2.0 * math.pi

# ---------- CAD 转义码 ----------
_CAD_ESCAPE = [
    ("%%C", "\u03A6"), ("%%c", "\u03A6"),
    ("%%D", "\u00B0"), ("%%d", "\u00B0"),
    ("%%P", "\u00B1"), ("%%p", "\u00B1"),
    ("%%U", ""), ("%%u", ""),
    ("%%O", ""), ("%%o", ""),
    ("%%%", "%"),
]


def _clean_text(text: str) -> str:
    """CAD 转义码 → Unicode，去掉 MTEXT 格式码（字体/字高/宽度因子/
    倾斜/颜色/字距等带分号的切换码 + 单字符开关码）。"""
    for code, ch in _CAD_ESCAPE:
        text = text.replace(code, ch)
    text = re.sub(r"\\[AaPpFfHhWwTtQqCcDdBbIiSs][^;]*;", "", text)
    text = re.sub(r"\\[LOKlok]", "", text)
    text = text.replace("\\P", " ").replace("\\~", " ")
    text = text.replace("{", "").replace("}", "")
    return text


# DXF 文字样式 → 字体提示（渲染端按提示探测系统字体；中英文都按 CAD
# 原样式还原）。两路：①STYLE font/big 组是已安装字体文件名（.ttf/.ttc/
# .otf）→ 文件主干直接作提示，任意系统字体都还原；②文件名组为空或 shx
# （AutoCAD 中文样式常态）→ 关键词表兜底（样式名即字体名）。shx 单线体
# （txt/romans 等）系统无对应 TTF，不产提示走 Helvetica；scidi 船体
# 单线字体有 TTF 转化版常按用户级安装（AppData\...\Fonts + HKCU 注册，
# 渲染端查注册表），故入关键词表。
# 关键词专有词在前（gbcbig 含 gb、arialn 含 arial，必须先于通用词命中）。
_FONT_HINT_KEYWORDS = (
    ("fangsong", ("gbcbig", "hzfs", "gbfs", "simfang", "fangsong", "仿宋")),
    ("kaiti", ("simkai", "kaiti", "楷体", "hzk")),
    ("simsun", ("simsun", "songti", "宋体")),
    ("msyh", ("msyh", "yahei", "微软雅黑", "雅黑")),
    ("simhei", ("simhei", "heiti", "黑体", "simh")),
    ("arialn", ("arialn", "arial narrow", "arieln")),
    ("arial", ("arial",)),
    ("times", ("times", "timesnr")),
    ("courier", ("cour",)),
    ("scidi", ("scidi",)),
)
_FONT_HINT_RE = re.compile(r"^[a-z0-9_\-]{1,32}$")


def _font_hint(style: str, styles: dict) -> str:
    """DXF 文字样式名 → 字体提示（""=无提示，走原字体链）。

    候选顺序大字体→主字体→样式名；每个候选先试 TTF 文件名直配再试
    关键词表。粗斜变体（Arial-i 等）统一按 regular 还原，不区分变体。"""
    st = styles.get((style or "").strip().upper()) or {}
    for cand in (st.get("big", ""), st.get("font", ""), style or ""):
        low = str(cand).strip().lower()
        if not low:
            continue
        base = low.rsplit(".", 1)[0].rsplit("\\", 1)[-1].rsplit("/", 1)[-1]
        if low.rsplit(".", 1)[-1] in ("ttf", "ttc", "otf") and base:
            return base[:32]           # ①已安装字体文件名 → 主干直配
        for hint, keys in _FONT_HINT_KEYWORDS:
            for k in keys:
                if k in base or k in low:
                    return hint        # ②关键词兜底（空文件名组样式）
        # ③shx 等无对应 → 继续下一候选
    return ""


# ---------- 图层/线型 ----------
_MAX_INSERT_DEPTH = 8


def _fmt(v, nd=3):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return 0.0
    return round(f, nd) if math.isfinite(f) else 0.0


class _Parser:
    def __init__(self):
        self.entities = []
        self.blocks = {}
        self.layer_colors = {}
        self.styles = {}      # 文字样式名 → {"font":主字体,"big":大字体}
        self.layer_linetypes = {}
        self.layer_rgb = {}   # 图层 420 真彩（int 0xRRGGBB）
        self.layer_lws = {}   # 图层 370 线宽（0.01mm 单位）

    # -- 文件读取（自动编码探测）--
    @staticmethod
    def _read(filepath):
        for enc in ("utf-8", "gbk", "latin-1"):
            try:
                with open(filepath, "r", encoding=enc) as f:
                    return f.read()
            except UnicodeDecodeError:
                continue
        # latin-1 可解码任意字节序列，循环必有一次成功返回（原
        # errors="replace" 兜底读取不可达，已删）
        raise OSError(f"cannot decode {filepath}")

    # -- 顶层：按 SECTION 分发 --
    def parse(self, filepath):
        text = self._read(filepath)
        lines = text.split("\n")
        pairs = []
        for i in range(0, len(lines) - 1, 2):
            try:
                code = int(lines[i].strip())
            except ValueError:
                continue
            pairs.append((code, lines[i + 1].rstrip("\r\n")))

        i, n = 0, len(pairs)
        while i < n:
            code, value = pairs[i]
            if code == 0 and value == "SECTION" and i + 1 < n:
                name = pairs[i + 1][1]
                j = i + 2
                sec = []
                while j < n and not (pairs[j][0] == 0
                                     and pairs[j][1] == "ENDSEC"):
                    sec.append(pairs[j])
                    j += 1
                if name == "TABLES":
                    self._tables(sec)
                elif name == "BLOCKS":
                    self._blocks(sec)
                elif name == "ENTITIES":
                    self._entities(sec)
                i = j + 1
            else:
                i += 1

    # -- TABLES：图层颜色 / 线型 --
    def _tables(self, pairs):
        i, n = 0, len(pairs)
        while i < n:
            code, value = pairs[i]
            if code == 0 and value == "LAYER":
                groups = {}
                j = i + 1
                while j < n and pairs[j][0] != 0:
                    groups[pairs[j][0]] = pairs[j][1]
                    j += 1
                name = groups.get(2, "")
                try:
                    color = int(groups.get(62, 7))
                except ValueError:
                    color = 7
                if name:
                    self.layer_colors[name] = color
                    self.layer_linetypes[name] = groups.get(6,
                                                            "CONTINUOUS")
                    try:      # 图层 370 线宽（0.01mm；BYLAYER/BYBLOCK 视默认）
                        lwv = int(str(groups.get(370, 0)).strip())
                    except (TypeError, ValueError):
                        lwv = 0
                    self.layer_lws[name] = lwv if lwv > 0 else 0
                    try:      # 图层 420 真彩
                        rgbi = int(str(groups.get(420, "")).strip())
                    except (TypeError, ValueError):
                        rgbi = -1
                    self.layer_rgb[name] = rgbi if 0 <= rgbi <= 0xFFFFFF \
                        else -1
                i = j
            elif code == 0 and value == "STYLE":
                # 文字样式：2=样式名 3=主字体文件 4=大字体文件（AutoCAD
                # 中文 TTF 样式的文件名组常为空、样式名即字体名）
                groups = {}
                j = i + 1
                while j < n and pairs[j][0] != 0:
                    groups[pairs[j][0]] = pairs[j][1]
                    j += 1
                name = groups.get(2, "").strip().upper()
                if name:
                    self.styles[name] = {
                        "font": (groups.get(3, "") or "").strip(),
                        "big": (groups.get(4, "") or "").strip(),
                    }
                i = j
            else:
                i += 1

    # -- BLOCKS：块定义 --
    def _blocks(self, pairs):
        i, n = 0, len(pairs)
        while i < n:
            code, value = pairs[i]
            if code == 0 and value == "BLOCK":
                groups = {}
                j = i + 1
                while j < n and pairs[j][0] != 0:
                    groups[pairs[j][0]] = pairs[j][1]
                    j += 1
                name = groups.get(2, "")
                try:
                    base = (float(groups.get(10, 0)),
                            float(groups.get(20, 0)))
                except ValueError:
                    base = (0.0, 0.0)
                ents = []
                while j < n:
                    if pairs[j][0] == 0 and pairs[j][1] == "ENDBLK":
                        j += 1
                        break
                    if pairs[j][0] == 0:
                        ent, j = self._one(pairs, j)
                        if ent:
                            ents.append(ent)
                    else:
                        j += 1
                if name:
                    self.blocks[name] = {"base": base, "entities": ents}
                i = j
            else:
                i += 1

    # -- ENTITIES：模型空间实体 --
    def _entities(self, pairs):
        i, n = 0, len(pairs)
        while i < n:
            if pairs[i][0] == 0:
                ent, i = self._one(pairs, i)
                if ent:
                    self.entities.append(ent)
            else:
                i += 1

    def _one(self, pairs, start):
        etype = pairs[start][1]
        if etype in ("ENDSEC", "ENDBLK", "ENDTAB", "EOF"):
            return None, start + 1
        groups = {}
        multi = {}
        i = start + 1
        n = len(pairs)
        while i < n and pairs[i][0] != 0:
            code, value = pairs[i]
            groups[code] = value
            multi.setdefault(code, []).append(value)
            i += 1
        if etype == "POLYLINE":
            ent = self._polyline(groups, pairs, i)
        else:
            ent = self._build(etype, groups, multi, pairs[start + 1:i])
        if ent is not None and etype not in ("DIMENSION", "ACAD_TABLE"):
            # INSERT 自身 420 也注入（供 BYBLOCK 子色继承）；DIMENSION/
            # ACAD_TABLE 图形来自块内实体，不注入
            rgb = self._entity_rgb(groups)
            if rgb is not None:
                ent["rgb"] = rgb
        return ent, i

    def _polyline(self, g, pairs, i):
        """旧式 POLYLINE：顺序消费 VERTEX 子实体直到 SEQEND。"""
        n = len(pairs)
        xs, ys, bulges = [], [], []
        while i < n and pairs[i][0] == 0 and pairs[i][1] == "VERTEX":
            j = i + 1
            vg = {}
            while j < n and pairs[j][0] != 0:
                vg[pairs[j][0]] = pairs[j][1]
                j += 1
            try:
                flag = int(vg.get(70, 0))
            except (TypeError, ValueError):
                flag = 0
            # 跳过样条控制框(16)/多面网格(128)/网格顶点(64)
            if not flag & (16 | 64 | 128):
                try:
                    xs.append(float(vg.get(10, 0)))
                    ys.append(float(vg.get(20, 0)))
                    bulges.append(float(vg.get(42, 0) or 0))
                except (TypeError, ValueError):
                    pass
            i = j
        if i < n and pairs[i][0] == 0 and pairs[i][1] == "SEQEND":
            i += 1
        try:
            closed = bool(int(str(g.get(70, 0) or 0)) & 1)
        except (TypeError, ValueError):
            closed = False
        verts = list(zip(xs, ys))
        if len(verts) < 2:
            return None
        return {"type": "LWPOLYLINE", "vertices": verts, "bulges": bulges,
                "closed": closed, "color": self._color(g),
                "lt": self._linetype(g), "lw": self._lineweight(g)}

    def _color(self, groups):
        raw = groups.get(62)
        try:
            aci = 256 if raw is None else int(raw)
        except ValueError:
            aci = 256
        if aci == 256:
            aci = self.layer_colors.get(groups.get(8, ""), 7)
        return aci

    def _entity_rgb(self, groups):
        """实体级 420 真彩 → (r,g,b)。回退层级同 ezdxf（rgb 优先于 aci）：
        仅实体 62 缺省/BYLAYER(256) 时落图层 420——62 显式(1..255)用 ACI、
        62=0 BYBLOCK 色随宿主(_flatten 处理)，均不得被图层 420 抢色。
        无真彩 None（渲染端回退 ACI 索引色）。"""
        raw = groups.get(420)
        v = -1
        if raw is not None:
            try:
                v = int(str(raw).strip())
            except (TypeError, ValueError):
                v = -1
        if not (0 <= v <= 0xFFFFFF):
            try:
                aci = int(groups.get(62))
            except (TypeError, ValueError):
                aci = 256
            if aci == 256:
                v = self.layer_rgb.get(groups.get(8, ""), -1)
        if 0 <= v <= 0xFFFFFF:
            return ((v >> 16) & 255, (v >> 8) & 255, v & 255)
        return None

    def _linetype(self, groups):
        lt = groups.get(6, "").upper()
        if not lt or lt in ("BYLAYER", "BYBLOCK"):
            lt = self.layer_linetypes.get(groups.get(8, ""),
                                          "CONTINUOUS").upper()
        return lt or "CONTINUOUS"

    def _lineweight(self, groups):
        """370 线宽（0.01mm 单位）→ mm。缺省与 -1 BYLAYER、-2 BYBLOCK
        → 查 LAYER 表 370（图层未设仍 DEFAULT）；-3/0 = DEFAULT 0.25mm
        （ezdxf：lineweight 组码缺省即 BYLAYER，0 才是 kLnWtDefault）。"""
        try:
            v = int(str(groups.get(370, -1)).strip())
        except (TypeError, ValueError):
            v = -1
        if v in (-1, -2):
            v = self.layer_lws.get(groups.get(8, ""), 0)
        if v <= 0:
            return 0.25
        return max(0.05, min(2.11, v / 100.0))

    def _build(self, etype, g, m, sub=None):
        def f(key, default=0.0):
            try:
                return float(g.get(key, default))
            except (TypeError, ValueError):
                return default

        def iv(key, default=0):
            try:
                return int(g.get(key, default))
            except (TypeError, ValueError):
                return default

        color = self._color(g)
        lt = self._linetype(g)
        lw = self._lineweight(g)

        if etype == "LINE":
            return {"type": "LINE", "start": (f(10), f(20)),
                    "end": (f(11), f(21)), "color": color, "lt": lt, "lw": lw}

        if etype == "CIRCLE":
            return {"type": "CIRCLE", "center": (f(10), f(20)),
                    "radius": f(40), "color": color, "lt": lt, "lw": lw}

        if etype == "ARC":
            return {"type": "ARC", "center": (f(10), f(20)),
                    "radius": f(40), "a0": f(50), "a1": f(51),
                    "color": color, "lt": lt, "lw": lw}

        if etype == "LWPOLYLINE":
            xs = [float(x) for x in m.get(10, []) if _isnum(x)]
            ys = [float(y) for y in m.get(20, []) if _isnum(y)]
            bulges = [float(b) for b in m.get(42, []) if _isnum(b)]
            verts = list(zip(xs, ys))
            return {"type": "LWPOLYLINE", "vertices": verts,
                    "bulges": bulges, "closed": bool(iv(70, 0) & 1),
                    "color": color, "lt": lt, "lw": lw}

        if etype == "TEXT":
            return {"type": "TEXT", "insert": (f(10), f(20)),
                    "align": (f(11), f(21)),
                    "text": _clean_text(g.get(1, "")), "height": f(40, 2.5),
                    "rotation": f(50), "halign": iv(72), "valign": iv(73),
                    "color": color, "style": g.get(7, "STANDARD"),
                    "width_factor": f(41, 1.0)}

        if etype == "MTEXT":
            full = "".join(m.get(3, [])) + g.get(1, "")
            rot = f(50)
            dx, dy = f(11, 0), f(21, 0)
            mag = math.hypot(dx, dy)
            if mag > 1e-10:
                rot = math.degrees(math.atan2(dy, dx))
            return {"type": "TEXT", "insert": (f(10), f(20)),
                    "align": (f(10), f(20)), "text": _clean_text(full),
                    "height": f(40, 2.5), "rotation": rot,
                    "halign": iv(71) if iv(71) in (1, 2) else 0,
                    "valign": 0, "color": color,
                    "style": g.get(7, "STANDARD")}

        if etype == "INSERT":
            # MINSERT 阵列：70 列数 71 行数 44 列距 45 行距（普通 INSERT
            # 无这些组码 = 1x1）。间距沿父坐标系平移插入点（嵌套块内按
            # OCS 近似，图框场景顶层即 WCS）。
            return {"type": "INSERT", "block": g.get(2, ""),
                    "insert": (f(10), f(20)), "xscale": f(41, 1),
                    "yscale": f(42, 1), "rotation": f(50),
                    "cols": max(1, iv(70, 1)), "rows": max(1, iv(71, 1)),
                    "coldx": f(44, 0.0), "rowdy": f(45, 0.0),
                    "color": color, "lt": lt}

        if etype == "SOLID":
            return {"type": "SOLID",
                    "points": [(f(10), f(20)), (f(11), f(21)),
                               (f(12), f(22)), (f(13), f(23))],
                    "color": color, "lt": lt}

        if etype == "LEADER":
            xs = [float(x) for x in m.get(10, []) if _isnum(x)]
            ys = [float(y) for y in m.get(20, []) if _isnum(y)]
            return {"type": "LEADER", "vertices": list(zip(xs, ys)),
                    "color": color, "lt": lt}

        if etype == "DIMENSION":
            return {"type": "INSERT", "block": g.get(2, ""),
                    "insert": (f(10), f(20)), "xscale": 1.0, "yscale": 1.0,
                    "rotation": f(50), "color": color, "lt": lt}

        if etype == "ACAD_TABLE":
            # 表格实体自带匿名块（*T）承载图形表现（ezdxf acad_table.py
            # 语义），同 DIMENSION 按块展开；块缺失则表格丢失
            return {"type": "INSERT", "block": g.get(2, ""),
                    "insert": (f(10), f(20)), "xscale": 1.0, "yscale": 1.0,
                    "rotation": 0.0, "color": color, "lt": lt}

        if etype == "ELLIPSE":
            # 10/20 中心；11/21 长轴端点向量（模=半长轴）；40 短长轴比；
            # 41/42 起/终参数角（整椭圆 0..2π），参数角直接采样无需几何换算
            ratio = f(40, 1.0)
            return {"type": "ELLIPSE", "center": (f(10), f(20)),
                    "major": (f(11), f(21)),
                    "ratio": ratio if ratio > 1e-6 else 1e-6,
                    "t0": f(41, 0.0), "t1": f(42, 6.283185307),
                    "color": color, "lt": lt, "lw": lw}

        if etype == "WIPEOUT":
            # 遮白区域（ezdxf Wipeout 语义）：10/20 插入点、11/12 u/v 像素
            # 向量（模=区域宽/高）、14/24 像素坐标边界（缺省矩形 ±0.5）
            bxs = [_fnum(x) for x in m.get(14, []) if _isnum(x)]
            bys = [_fnum(y) for y in m.get(24, []) if _isnum(y)]
            bpts = list(zip(bxs, bys))
            if len(bpts) < 2:
                bpts = [(-0.5, -0.5), (0.5, -0.5), (0.5, 0.5), (-0.5, 0.5)]
            return {"type": "WIPEOUT", "insert": (f(10), f(20)),
                    "u": (f(11), f(21)), "v": (f(12), f(22)),
                    "bpts": bpts, "color": 7, "lt": lt}

        if etype == "SPLINE":
            xs = [float(x) for x in m.get(10, []) if _isnum(x)]
            ys = [float(y) for y in m.get(20, []) if _isnum(y)]
            ctrl = list(zip(xs, ys))
            if len(ctrl) < 2:
                return None
            knots = [float(k) for k in m.get(40, []) if _isnum(k)]
            try:
                degree = iv(71, 3)
            except (TypeError, ValueError):
                degree = 3
            flag = iv(70, 0)
            return {"type": "SPLINE", "ctrl": ctrl, "knots": knots,
                    "degree": max(1, degree), "closed": bool(flag & 1),
                    "color": color, "lt": lt, "lw": lw}

        if etype == "HATCH":
            loops = _hatch_paths(sub)
            if not loops:
                return None
            solid = (str(g.get(2, "")).strip().upper() == "SOLID"
                     or iv(70, 0) == 1)
            return {"type": "HATCH", "loops": loops, "solid": solid,
                    "color": color, "lt": lt}

        return None


def _isnum(v):
    try:
        float(v)
        return True
    except (TypeError, ValueError):
        return False


def _fnum(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


# ---------- HATCH / SPLINE（解析法参考 ezdxf，零依赖实现）----------

def _hatch_paths(sub):
    """从 HATCH 组码流提取边界环：按 92 分路径，遇到填充样式/种子点码结束。

    路径类型标志（ezdxf const）：bit0=外部(1)、bit1=折线路径(2)、bit4=最外(16)。
    """
    paths = []
    cur = None
    for code, value in sub:
        if code in (75, 76, 47, 98, 450):    # 填充样式/图案/像素/种子点
            break
        if code == 92:
            if cur:
                paths.append(cur)
            cur = {"flags": int(_fnum(value)), "items": []}
        elif cur is not None:
            cur["items"].append((code, value))
    if cur:
        paths.append(cur)
    loops = []
    for p in paths:
        ring = _hatch_ring(p)
        if len(ring) >= 3:
            loops.append(ring)
    return loops


def _hatch_ring(path):
    """单个边界路径 → 环顶点列表。"""
    flags = path["flags"]
    if flags & 2:                            # 折线路径：10/20 顶点 + 42 bulge
        pts, closes = [], 0
        for code, value in path["items"]:
            if code == 10:
                pts.append([_fnum(value), None])
            elif code == 20:
                if pts and pts[-1][1] is None:
                    pts[-1][1] = _fnum(value)
            elif code == 42:
                if pts:
                    pts[-1].append(_fnum(value))
            elif code == 73:
                closes = int(_fnum(value))
        verts, bulges = [], []
        for p in pts:
            if p[1] is not None:
                verts.append((p[0], p[1]))
                bulges.append(p[2] if len(p) > 2 else 0.0)
        return _ring_from_polyline(verts, bulges, closes)
    # 边路径：按 72 分边（1 线 / 2 弧 / 3 椭圆 / 4 样条）
    edges, cur = [], None
    for code, value in path["items"]:
        if code == 72:
            if cur:
                edges.append(cur)
            cur = {"type": int(_fnum(value))}
        elif cur is not None:
            cur.setdefault(code, []).append(value)
    if cur:
        edges.append(cur)
    ring = []
    for e in edges:
        pts = _edge_points(e)
        if not pts:
            continue
        if ring and math.hypot(pts[0][0] - ring[-1][0],
                               pts[0][1] - ring[-1][1]) <= 1e-6:
            ring.extend(pts[1:])
        else:
            ring.extend(pts)
    return ring


def _ring_from_polyline(verts, bulges, closes):
    """折线路径顶点 + bulge → 环顶点（含弧插值）。"""
    pts = []
    nseg = len(verts) - (0 if closes else 1)
    for k in range(len(verts)):
        pts.append(verts[k])
        if k < nseg and k < len(bulges) and abs(bulges[k]) > 1e-9:
            _arc_points(verts[k], verts[(k + 1) % len(verts)],
                        bulges[k], pts)
    return pts


def _edge_g1(edge, code, default=0.0):
    vals = edge.get(code)
    return _fnum(vals[0], default) if vals else default


def _edge_points(edge):
    """单条边界边 → 折线点列（含首尾）。"""
    et = edge.get("type")
    if et == 1:                              # 线
        return [(_edge_g1(edge, 10), _edge_g1(edge, 20)),
                (_edge_g1(edge, 11), _edge_g1(edge, 21))]
    if et == 2:                              # 弧：顺时针存补角，换算逆时针
        a0, a1 = _edge_g1(edge, 50), _edge_g1(edge, 51)
        if int(_edge_g1(edge, 73)) == 0:
            a0, a1 = 360.0 - a1, 360.0 - a0
        return _arc_pts((_edge_g1(edge, 10), _edge_g1(edge, 20)),
                        _edge_g1(edge, 40), a0, a1)
    if et == 3:                              # 椭圆：同上补角换算
        a0, a1 = _edge_g1(edge, 50), _edge_g1(edge, 51)
        if int(_edge_g1(edge, 73)) == 0:
            a0, a1 = 360.0 - a1, 360.0 - a0
        return _ellipse_pts((_edge_g1(edge, 10), _edge_g1(edge, 20)),
                            (_edge_g1(edge, 11), _edge_g1(edge, 21)),
                            _edge_g1(edge, 40, 1.0), a0, a1)
    if et == 4:                              # 样条边（控制点+节点）
        ctrl = list(zip([float(v) for v in edge.get(10, []) if _isnum(v)],
                        [float(v) for v in edge.get(20, []) if _isnum(v)]))
        knots = [float(v) for v in edge.get(40, []) if _isnum(v)]
        degree = int(_edge_g1(edge, 94, 3))
        if len(ctrl) > degree and len(knots) >= len(ctrl) + degree + 1:
            return _bspline(ctrl, knots, degree)
        fit = list(zip([float(v) for v in edge.get(11, []) if _isnum(v)],
                       [float(v) for v in edge.get(21, []) if _isnum(v)]))
        return fit if len(fit) >= 2 else []
    return []


def _arc_pts(center, radius, a0, a1):
    """圆弧边采样（角度单位度，逆时针）。"""
    if radius <= 1e-12:
        return []
    a1 = a1 if a1 > a0 else a1 + 360.0
    n = max(4, min(96, int((a1 - a0) / 4.0) + 1))
    return [(center[0] + radius * math.cos(math.radians(a0 + (a1 - a0) * k / n)),
             center[1] + radius * math.sin(math.radians(a0 + (a1 - a0) * k / n)))
            for k in range(n + 1)]


def _ellipse_pts(center, major, ratio, a0, a1):
    """椭圆边采样；几何角→参数角换算（同 ezdxf angle_to_param）。"""
    ratio = max(1e-6, min(1.0, abs(ratio)))
    mx, my = major
    nx, ny = -my, mx                         # 短轴方向 = 长轴旋转 90°
    t0 = math.atan2(math.sin(math.radians(a0)) / ratio,
                    math.cos(math.radians(a0)))
    t1 = math.atan2(math.sin(math.radians(a1)) / ratio,
                    math.cos(math.radians(a1)))
    if t1 <= t0:
        t1 += 2.0 * math.pi
    n = max(4, min(96, int((t1 - t0) / math.radians(4.0)) + 1))
    pts = []
    for k in range(n + 1):
        tk = t0 + (t1 - t0) * k / n
        ct, st = math.cos(tk), math.sin(tk)
        pts.append((center[0] + mx * ct + nx * ratio * st,
                    center[1] + my * ct + ny * ratio * st))
    return pts


def _bspline(ctrl, knots, degree):
    """B 样条曲线采样（Cox-de Boor 递推）。端点重节点(=次数+1)夹持时
    首末点直接取控制点，避免奇点；非夹持端用近端小步长估值。"""
    nc = len(ctrl)
    if degree < 1 or nc <= degree or len(knots) < nc + degree + 1:
        return list(ctrl)
    u0, u1 = knots[degree], knots[nc]
    if u1 <= u0:
        return list(ctrl)
    n = max(8, min(240, nc * 6))
    span = u1 - u0
    pts = [_deboor(ctrl, knots, degree, u0 + span * k / n)
           for k in range(1, n)]

    def clamped(tail):
        seg = knots[-(degree + 1):] if tail else knots[:degree + 1]
        ref = seg[-1] if tail else seg[0]
        return sum(1 for v in seg if abs(v - ref) <= 1e-9) == degree + 1

    head = list(ctrl[0]) if clamped(False) else \
        _deboor(ctrl, knots, degree, u0 + span * 1e-7)
    tail_pt = list(ctrl[-1]) if clamped(True) else \
        _deboor(ctrl, knots, degree, u1 - span * 1e-7)
    pts = [head] + pts + [tail_pt]
    out = [pts[0]]
    for p in pts[1:]:
        if math.hypot(p[0] - out[-1][0], p[1] - out[-1][1]) > 1e-9:
            out.append(p)
    return out


def _deboor(ctrl, knots, degree, u):
    """单点 Cox-de Boor 递推（非均匀节点向量）。"""
    lo, hi = degree, len(ctrl) - 1
    k = lo
    for j in range(lo, hi + 1):
        if knots[j] <= u:
            k = j
        else:
            break
    d = list(ctrl[k - degree:k + 1])
    for r in range(1, degree + 1):
        for j in range(degree, r - 1, -1):
            den = knots[j + 1 + k - r] - knots[j + k - degree]
            if den <= 1e-12:
                continue
            alpha = (u - knots[j + k - degree]) / den
            x0, y0 = d[j - 1]
            x1, y1 = d[j]
            d[j] = (x0 + alpha * (x1 - x0), y0 + alpha * (y1 - y0))
    return d[degree]


def _ring_area_abs(ring):
    """环绝对面积（鞋带公式），用于外环排序与孔洞判定。"""
    s = 0.0
    for k in range(len(ring)):
        x1, y1 = ring[k]
        x2, y2 = ring[(k + 1) % len(ring)]
        s += x1 * y2 - x2 * y1
    return abs(s) * 0.5


def _ring_bbox(ring):
    xs = [p[0] for p in ring]
    ys = [p[1] for p in ring]
    return (min(xs), min(ys), max(xs), max(ys))


def _bbox_contains(a, b):
    return (a[0] <= b[0] + 1e-9 and a[1] <= b[1] + 1e-9
            and a[2] >= b[2] - 1e-9 and a[3] >= b[3] - 1e-9)


# ---------- 展开与归一化 ----------

def _xform(pt, mat):
    """mat = (sx, sy, cos_r, sin_r, tx, ty)：先缩放再旋转再平移。"""
    sx, sy, cr, sr, tx, ty = mat
    x, y = pt
    return (x * sx * cr - y * sy * sr + tx,
            x * sx * sr + y * sy * cr + ty)


def _xform_angle(ang_deg, rot_deg):
    return (ang_deg + rot_deg) % 360.0


def _flatten(entities, blocks, mat, rot_extra, depth, out, byblock=None):
    """把实体列表按变换矩阵展开为最终几何实体，追加到 out。

    byblock=(aci, rgb)：最近宿主 INSERT 的颜色——子实体 color=0
    (BYBLOCK) 时按宿主色渲染（copy-on-write，不改块缓存）。"""
    if depth > _MAX_INSERT_DEPTH:
        return

    def emit(e, ent):
        rgb = ent.get("rgb")
        if rgb is not None:
            e["rgb"] = [int(rgb[0]), int(rgb[1]), int(rgb[2])]
        out.append(e)

    for ent in entities:
        t = ent["type"]
        rot = ent.get("rotation", 0.0) if t == "INSERT" else 0.0
        if t == "INSERT":
            blk = blocks.get(ent.get("block", ""))
            if not blk:
                continue
            base = blk["base"]
            sx = ent.get("xscale", 1.0) * mat[0]
            sy = ent.get("yscale", 1.0) * mat[1]
            rr = (rot + rot_extra) % 360.0
            rad = math.radians(rr)
            cr, sr = math.cos(rad), math.sin(rad)
            # MINSERT 阵列：列/行距沿父坐标系平移插入点（规范为 WCS，
            # 图框顶层即 WCS；嵌套块内按 OCS 近似）
            cols = max(1, int(ent.get("cols", 1) or 1))
            rows = max(1, int(ent.get("rows", 1) or 1))
            coldx = ent.get("coldx", 0.0) or 0.0
            rowdy = ent.get("rowdy", 0.0) or 0.0
            ins0 = ent["insert"]
            # 子 BYBLOCK(0) 色取最近宿主 INSERT 色；宿主自身 BYBLOCK(0)
            # 时继续向上取父宿主色
            host_color = ent.get("color", 7)
            if host_color == 0:
                child_bb = byblock
            else:
                child_bb = (host_color, ent.get("rgb"))
            for ci in range(cols):
                for ri in range(rows):
                    ins = _xform((ins0[0] + ci * coldx,
                                  ins0[1] + ri * rowdy), mat)
                    # 子矩阵 = 父平移(含子 insert 相对 base 的旋转缩放偏移)
                    off = (ins[0] - (base[0] * sx * cr - base[1] * sy * sr),
                           ins[1] - (base[0] * sx * sr + base[1] * sy * cr))
                    sub = (sx, sy, cr, sr, off[0], off[1])
                    _flatten(blk["entities"], blocks, sub, rr, depth + 1,
                             out, child_bb)
            continue

        if byblock and ent.get("color", 7) == 0:
            # BYBLOCK 色随宿主（自身 420 真彩仍优先，不覆盖）
            ent = dict(ent, color=byblock[0])
            if byblock[1] and "rgb" not in ent:
                ent["rgb"] = byblock[1]

        color = ent.get("color", 7)
        lt = ent.get("lt", "CONTINUOUS")
        lw = round(float(ent.get("lw", 0.25)), 3)

        if t == "LINE":
            p0 = _xform(ent["start"], mat)
            p1 = _xform(ent["end"], mat)
            emit({"t": "l", "p": [_fmt(p0[0]), _fmt(p0[1]),
                                  _fmt(p1[0]), _fmt(p1[1])],
                  "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "CIRCLE":
            c = _xform(ent["center"], mat)
            r = ent.get("radius", 0.0) * abs(mat[0])
            emit({"t": "c", "p": [_fmt(c[0]), _fmt(c[1]), _fmt(r)],
                  "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "ARC":
            c = _xform(ent["center"], mat)
            r = ent.get("radius", 0.0) * abs(mat[0])
            blk_rot = (math.degrees(math.atan2(mat[3], mat[2]))
                       if (mat[2] or mat[3]) else 0.0)
            emit({"t": "a",
                  "p": [_fmt(c[0]), _fmt(c[1]), _fmt(r),
                        _fmt(_xform_angle(ent.get("a0", 0.0), blk_rot)),
                        _fmt(_xform_angle(ent.get("a1", 0.0), blk_rot))],
                  "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "ELLIPSE":
            # 参数角直接采样：短轴方向 = 长轴旋转 90° 缩 ratio（向量式
            # 定义经 _xform 自动继承块旋转缩放）
            cx, cy = ent["center"]
            mx, my = ent["major"]
            ratio = ent.get("ratio", 1.0)
            t0 = ent.get("t0", 0.0)
            t1 = ent.get("t1", 6.283185307)
            full = (t1 - t0) >= _TWO_PI - 1e-9
            if t1 <= t0:
                t1 = t0 + _TWO_PI
                full = True
            n = max(16, min(128,
                            int(abs(t1 - t0) / math.radians(5.0)) + 1))
            nx, ny = -my * ratio, mx * ratio
            pts = [(cx + mx * math.cos(a) + nx * math.sin(a),
                    cy + my * math.cos(a) + ny * math.sin(a))
                   for a in (t0 + (t1 - t0) * k / n for k in range(n + 1))]
            pts = [_xform(p, mat) for p in pts]
            if len(pts) >= 2:
                emit({"t": "p",
                      "v": [_c for pt in pts for _c in
                            (_fmt(pt[0]), _fmt(pt[1]))],
                      "o": 1 if full else 0,
                      "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "WIPEOUT":
            # 像素边界（原点=区域左上、y 向下）→ 物理点：区域中心 +
            # u*px - v*py。缺省 ±0.5 矩形恰覆盖 [insert, insert+u/v]
            ix, iy = ent["insert"]
            ux, uy = ent["u"]
            vx, vy = ent["v"]
            ccx = ix + (ux + vx) * 0.5
            ccy = iy + (uy + vy) * 0.5
            pts = [_xform((ccx + ux * px - vx * py,
                           ccy + uy * px - vy * py), mat)
                   for px, py in ent.get("bpts", [])]
            if len(pts) >= 3:
                emit({"t": "s",
                      "v": [_c for pt in pts for _c in
                            (_fmt(pt[0]), _fmt(pt[1]))],
                      "c": 7, "lt": "CONTINUOUS", "lw": 0.25, "w": 1}, ent)
        elif t in ("LWPOLYLINE", "LEADER"):
            verts = ent.get("vertices", [])
            bulges = ent.get("bulges") or []
            pts = []
            nseg = len(verts) - (0 if ent.get("closed") else 1)
            for k in range(len(verts)):
                pts.append(_xform(verts[k], mat))
                if k < nseg and k < len(bulges) and abs(bulges[k]) > 1e-6:
                    # bulge 圆弧段：当前点→下一点的弧中插值
                    p0 = pts[-1]
                    nx = verts[(k + 1) % len(verts)]
                    p1 = _xform((nx[0], nx[1]), mat)
                    _arc_points(p0, p1, bulges[k], pts)
            if len(pts) >= 2:
                emit({"t": "p",
                      "v": [_c for pt in pts for _c in
                            (_fmt(pt[0]), _fmt(pt[1]))],
                      "o": 1 if ent.get("closed") else 0,
                      "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "SOLID":
            pts = [_xform(p, mat) for p in ent.get("points", [])]
            emit({"t": "s",
                  "v": [_c for pt in pts for _c in
                        (_fmt(pt[0]), _fmt(pt[1]))],
                  "c": color}, ent)
        elif t == "SPLINE":
            pts = _bspline(ent["ctrl"], ent.get("knots", []),
                           ent.get("degree", 3))
            pts = [_xform(p, mat) for p in pts]
            if len(pts) >= 2:
                emit({"t": "p",
                      "v": [_c for pt in pts for _c in
                            (_fmt(pt[0]), _fmt(pt[1]))],
                      "o": 1 if ent.get("closed") else 0,
                      "c": color, "lt": lt, "lw": lw}, ent)
        elif t == "HATCH":
            rings = [[_xform(p, mat) for p in loop]
                     for loop in ent.get("loops", [])]
            rings = [r for r in rings if len(r) >= 3]
            if not rings:
                continue
            if not ent.get("solid", True):
                # 图案填充：仅描边
                for ring in rings:
                    emit({"t": "p",
                          "v": [_c for p in ring for _c in
                                (_fmt(p[0]), _fmt(p[1]))],
                          "o": 1, "c": color, "lt": lt}, ent)
                continue
            # 实心填充：外环按面积降序先画，嵌套内环（孔洞）白底擦除
            rings.sort(key=_ring_area_abs, reverse=True)
            painted = []
            for ring in rings:
                bb = _ring_bbox(ring)
                hole = any(_bbox_contains(pb, bb) for pb in painted)
                e = {"t": "s",
                     "v": [_c for p in ring for _c in
                           (_fmt(p[0]), _fmt(p[1]))],
                     "c": color}
                if hole:
                    e["w"] = 1
                painted.append(bb)
                emit(e, ent)
        elif t == "TEXT":
            ha = ent.get("halign", 0) or 0
            va = ent.get("valign", 0) or 0
            pos = ent["insert"]
            # DXF 规范：72/73 任一非零即用第二对齐点(11/21)作锚（曾只看
            # ha——va=3 时 insert 是基线左端而非盒顶，94 条 TOP 文字整列
            # 偏低一个字高；HQSH 实测 align−insert=cap=h、rot=90 位移沿 x，
            # 修正后 TOP 基线恰落回组码 10 基线真值）
            if ha in (1, 2, 3, 4, 5) or va in (1, 2, 3):
                pos = ent.get("align", pos)
            p = _xform(pos, mat)
            text = ent.get("text", "")
            if not text:
                continue
            # 块内文字旋转 = 文字自身角度 + 块旋转
            rr = _xform_angle(ent.get("rotation", 0.0),
                              math.degrees(math.atan2(mat[3], mat[2]))
                              if (mat[2] or mat[3]) else 0.0)
            e = {"t": "t", "p": [_fmt(p[0]), _fmt(p[1])],
                 "s": str(text), "h": _fmt(ent.get("height", 2.5)),
                 "r": _fmt(rr, 1),
                 # 4=Middle 水平居中；3=Aligned/5=Fit 是两端拉伸对齐，
                 # 无拉伸数据暂按 LEFT+对齐点画（HQSH 语料无 3/5）
                 "ha": 1 if ha in (1, 4) else (2 if ha == 2 else 0),
                 "va": min(3, max(0, int(ent.get("valign", 0) or 0))),
                 "c": color,
                 "style": str(ent.get("style", "STANDARD") or
                              "STANDARD")}
            wf = ent.get("width_factor", 1.0)
            if 0.1 <= wf <= 10.0 and abs(wf - 1.0) > 0.01:
                e["wf"] = round(wf, 3)
            emit(e, ent)


def _arc_points(p0, p1, bulge, pts):
    """LWPOLYLINE bulge 段：往 pts 里补弧上中间点。"""
    dx, dy = p1[0] - p0[0], p1[1] - p0[1]
    chord = math.hypot(dx, dy)
    if chord < 1e-9:
        return
    theta = 4.0 * math.atan(bulge)          # 弧心角
    r = chord / (2.0 * math.sin(abs(theta) / 2.0))
    n = max(4, min(48, int(abs(theta) / math.radians(4)) + 1))
    # 起点处弦方向
    ux, uy = dx / chord, dy / chord
    mid = ((p0[0] + p1[0]) / 2.0, (p0[1] + p1[1]) / 2.0)
    # 弧心垂直偏移
    h = math.copysign(r * math.cos(theta / 2.0), bulge)
    cx = mid[0] - uy * h
    cy = mid[1] + ux * h
    a0 = math.atan2(p0[1] - cy, p0[0] - cx)
    step = theta / n
    for k in range(1, n):
        a = a0 + step * k
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))


def read_frame(path: str) -> list[dict]:
    """解析 DXF 并归一化（bbox 左下角 → 原点）。返回精简实体列表。"""
    parser = _Parser()
    parser.parse(path)
    raw: list[dict] = []
    identity = (1.0, 1.0, 1.0, 0.0, 0.0, 0.0)
    _flatten(parser.entities, parser.blocks, identity, 0.0, 0, raw)
    if not raw:
        raise ValueError("DXF 中没有可识别的图框实体")
    # 文字样式名 → 规范字体提示（无提示则剔除 style 键保持紧凑）
    for ent in raw:
        if ent.get("t") == "t" and ent.get("style"):
            hint = _font_hint(ent["style"], parser.styles)
            ent.pop("style", None)
            if hint:
                ent["f"] = hint
    # bbox（仅统计几何点）
    xs, ys = [], []
    for ent in raw:
        vals = ent.get("p", ent.get("v", []))
        if ent["t"] == "c" or ent["t"] == "a":
            cx, cy, r = ent["p"][0], ent["p"][1], ent["p"][2]
            xs += [cx - r, cx + r]
            ys += [cy - r, cy + r]
            continue
        for k in range(0, len(vals) - 1, 2):
            xs.append(vals[k])
            ys.append(vals[k + 1])
    if not xs:
        raise ValueError("DXF 中没有几何点")
    dx, dy = min(xs), min(ys)
    if abs(dx) < 1e-9 and abs(dy) < 1e-9:
        return raw
    for ent in raw:
        vals = ent.get("p")
        if vals is not None:
            if ent["t"] in ("c", "a"):
                vals[0] = _fmt(vals[0] - dx)
                vals[1] = _fmt(vals[1] - dy)
            else:
                for k in range(0, len(vals) - 1, 2):
                    vals[k] = _fmt(vals[k] - dx)
                    vals[k + 1] = _fmt(vals[k + 1] - dy)
        v = ent.get("v")
        if v:
            for k in range(0, len(v) - 1, 2):
                v[k] = _fmt(v[k] - dx)
                v[k + 1] = _fmt(v[k + 1] - dy)
    return raw


# ---------- 存档清洗 ----------

_T_KEYS = {"l": 1, "c": 1, "a": 1, "p": 1, "s": 1, "t": 1}


def sanitize_entities(data) -> list[dict] | None:
    """清洗导入的实体列表（从项目存档读回时防脏数据）。"""
    if not isinstance(data, list) or not data:
        return None
    out = []
    # 消费端索引数（渲染重放 p[0..n-1] 直取）：短于该数的实体直接丢弃，
    # 防手改/损坏存档读回时 IndexError 崩渲染
    _P_LEN = {"l": 4, "c": 3, "a": 5, "t": 2}
    for ent in data:
        if not isinstance(ent, dict):
            continue
        t = ent.get("t")
        if t not in _T_KEYS:
            continue
        try:
            if t in ("l", "c", "a", "t"):
                p = [_fmt(v) for v in ent.get("p", [])]
                if len(p) < _P_LEN[t]:
                    continue
            else:
                p = None
            if t in ("p", "s"):
                v = [_fmt(x) for x in ent.get("v", [])]
                if len(v) < 4 or len(v) % 2:
                    continue
            else:
                v = None
        except (TypeError, ValueError):
            continue
        clean = {"t": t}
        if p is not None:
            clean["p"] = p
        if v is not None:
            clean["v"] = v
        if t in ("l", "c", "a", "p", "s"):
            try:
                clean["c"] = int(ent.get("c", 7))
            except (TypeError, ValueError):
                clean["c"] = 7
            clean["lt"] = str(ent.get("lt", "CONTINUOUS"))[:32]
            try:
                lwv = float(ent.get("lw", 0.25))
            except (TypeError, ValueError):
                lwv = 0.25
            clean["lw"] = round(max(0.05, min(2.11, lwv)), 3)  # 线宽 mm
            if t == "p":
                try:
                    clean["o"] = 1 if int(ent.get("o", 0)) else 0
                except (TypeError, ValueError):
                    clean["o"] = 0          # 闭合标志（LWPOLYLINE/SPLINE/
                # closed、ELLIPSE 整圈——丢失则渲染端缺最后一条闭合边）
            if t == "s" and ent.get("w"):
                clean["w"] = 1          # 孔洞白底擦除标记
        if t == "t":
            clean["s"] = str(ent.get("s", ""))[:256]
            clean["h"] = _fmt(ent.get("h", 2.5))
            clean["r"] = _fmt(ent.get("r", 0.0), 1)
            try:
                clean["ha"] = min(2, max(0, int(ent.get("ha", 0))))
            except (TypeError, ValueError):
                clean["ha"] = 0
            try:
                clean["va"] = min(3, max(0, int(ent.get("va", 0))))
            except (TypeError, ValueError):
                clean["va"] = 0
            f = str(ent.get("f", "")).strip().lower()[:32]
            if _FONT_HINT_RE.fullmatch(f):
                clean["f"] = f           # 字体提示（渲染端探测系统字体还原）
            try:
                wf = float(ent.get("wf", 1.0))
            except (TypeError, ValueError):
                wf = 1.0
            if 0.1 <= wf <= 10.0 and abs(wf - 1.0) > 0.01:
                clean["wf"] = round(wf, 3)   # 41 宽度因子
        raw_rgb = ent.get("rgb")
        if isinstance(raw_rgb, (list, tuple)) and len(raw_rgb) == 3:
            try:
                rgb = [min(255, max(0, int(v))) for v in raw_rgb]
                clean["rgb"] = rgb          # 420 真彩
            except (TypeError, ValueError):
                pass
        out.append(clean)
    return out or None
