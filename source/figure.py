"""図解とグラフを、PowerPointで編集できる図形・グラフとして描く。

図解は 460×180 の座標で要素(box / icon / arrow / line / beam / text)を並べて指定する。
アイコンは基本図形の組み合わせで自作しており、外部の画像は使わない。
"""
import io
import math
import re
import unicodedata
from xml.sax.saxutils import escape, quoteattr

W, H = 460.0, 180.0
SCHEME = ('<a:schemeClr val="{}"/>', '<a:schemeClr val="{}"><a:lumMod val="{}"/></a:schemeClr>',
          '<a:schemeClr val="{}"><a:lumMod val="{}"/><a:lumOff val="{}"/></a:schemeClr>')
COLORS = {
    "main": SCHEME[0].format("accent1"), "pale": SCHEME[2].format("accent1", 20000, 80000),
    "gray": SCHEME[1].format("bg1", 75000), "light": SCHEME[1].format("bg1", 95000),
    "dark": SCHEME[2].format("tx1", 75000, 25000), "white": SCHEME[0].format("bg1"),
    "red": '<a:srgbClr val="D64541"/>', "orange": '<a:srgbClr val="E67E22"/>',
    "yellow": '<a:srgbClr val="F2B705"/>', "green": '<a:srgbClr val="2E9E5B"/>',
    "purple": '<a:srgbClr val="7D4FB0"/>',
    "pale_red": '<a:srgbClr val="FBE3E1"/>', "pale_orange": '<a:srgbClr val="FDEBD8"/>',
    "pale_yellow": '<a:srgbClr val="FFF4CC"/>', "pale_green": '<a:srgbClr val="DDF2E4"/>',
    "pale_purple": '<a:srgbClr val="ECE3F6"/>',
}
STRONG = ("main", "dark", "red", "orange", "green", "purple")
BOXES = {"rect": "rect", "round": "roundRect", "ellipse": "ellipse", "cube": "cube",
         "cylinder": "can", "chevron": "chevron", "pentagon": "homePlate", "cloud": "cloud",
         "hexagon": "hexagon", "triangle": "triangle", "arrow_right": "rightArrow",
         "arrow_down": "downArrow"}


def _sine(n=2.5, amp=42, y0=50):
    pts = [(100.0 * i / 40, y0 - amp * math.sin(2 * math.pi * n * i / 40)) for i in range(41)]
    return "M" + " L".join("{:.1f} {:.1f}".format(*p) for p in pts)


def _curve(f):
    return "M" + " L".join("{:.1f} {:.1f}".format(x * 2.5, 95 - 90 * f(x * 2.5)) for x in range(41))


def _gauss(c, s):
    return lambda x: math.exp(-((x - c) / s) ** 2)


# アイコン: 0〜100の座標で (図形, x, y, 幅, 高さ, 塗り, 線, 回転) または ("path", 経路, 塗り, 線, 太さ)
# 塗りの c は指定色、p は淡い指定色。
ICONS = {
    "laser": [("roundRect", 0, 25, 78, 50, "c", None, 0), ("rect", 78, 38, 14, 24, "dark", None, 0),
              ("rect", 10, 42, 48, 6, "white", None, 0)],
    "lens": [("path", "M50 0 Q104 50 50 100 Q-4 50 50 0 Z", "p", "c", 1.5)],
    "concave_lens": [("path", "M22 0 L78 0 Q46 50 78 100 L22 100 Q54 50 22 0 Z", "p", "c", 1.5)],
    "mirror": [("rect", 34, 0, 14, 100, "c", None, 0), ("rect", 48, 0, 18, 100, "gray", None, 0)],
    "curved_mirror": [("path", "M35 0 Q85 50 35 100 L55 100 Q108 50 55 0 Z", "c", None, 0)],
    "prism": [("triangle", 0, 0, 100, 100, "p", "c", 0)],
    "beamsplitter": [("rect", 0, 0, 100, 100, "p", "c", 0), ("path", "M0 100 L100 0", None, "c", 1.5)],
    "grating": [("rect", 0, 60, 100, 40, "c", None, 0)] + [
        ("rect", 2 + 17 * i, 22, 9, 38, "c", None, 0) for i in range(6)],
    "metasurface": [("rect", 0, 70, 100, 30, "p", "c", 0)] + [
        ("rect", x, 70 - h, w, h, "c", None, 0)
        for x, w, h in ((3, 6, 52), (18, 9, 52), (35, 12, 52), (55, 12, 52), (75, 9, 52), (91, 6, 52))],
    "film": [("rect", 0, 10, 100, 24, "p", "c", 0), ("rect", 0, 34, 100, 18, "c", None, 0),
             ("rect", 0, 52, 100, 38, "gray", None, 0)],
    "detector": [("flowChartDelay", 0, 10, 80, 80, "c", None, 0), ("rect", 80, 32, 20, 6, "dark", None, 0),
                 ("rect", 80, 62, 20, 6, "dark", None, 0)],
    "camera": [("rect", 32, 8, 36, 20, "c", None, 0), ("roundRect", 0, 20, 100, 72, "c", None, 0),
               ("ellipse", 28, 32, 44, 48, "white", None, 0), ("ellipse", 38, 43, 24, 26, "dark", None, 0)],
    "microscope": [("path", "M20 98 L85 98 M35 80 L70 80", None, "dark", 3),
                   ("path", "M62 98 Q98 62 58 34", None, "c", 4), ("rect", 38, 2, 16, 52, "c", None, 0),
                   ("rect", 42, 54, 8, 14, "dark", None, 0)],
    "eye": [("path", "M0 50 Q50 -20 100 50 Q50 120 0 50 Z", "white", "c", 2),
            ("ellipse", 31, 24, 38, 52, "c", None, 0), ("ellipse", 42, 39, 16, 22, "dark", None, 0)],
    "fiber": [("path", "M0 72 C25 72 25 20 50 20 C75 20 75 72 100 72", None, "c", 7),
              ("path", "M0 72 C25 72 25 20 50 20 C75 20 75 72 100 72", None, "white", 2)],
    "chip": [("rect", x, y, w, h, "dark", None, 0) for i in range(3) for x, y, w, h in (
        (24 + 22 * i, 0, 8, 100), (0, 24 + 22 * i, 100, 8))] + [
        ("roundRect", 12, 12, 76, 76, "c", None, 0), ("rect", 32, 32, 36, 36, "p", None, 0)],
    "wafer": [("ellipse", 0, 0, 100, 100, "p", "c", 0),
              ("path", "M28 6 L28 94 M50 0 L50 100 M72 6 L72 94 M6 28 L94 28 M0 50 L100 50 M6 72 L94 72",
               None, "c", 0.75)],
    "wave": [("path", _sine(), None, "c", 2.25)],
    "pulse": [("path", _curve(_gauss(50, 13)), None, "c", 2.25)],
    "spectrum": [("path", _curve(lambda x: 0.6 * _gauss(20, 5)(x) + _gauss(50, 5)(x) + 0.4 * _gauss(80, 5)(x)),
                  None, "c", 2.25), ("path", "M0 97 L100 97", None, "dark", 1)],
    "comb": [("path", " ".join("M{0} 96 L{0} {1}".format(6 + 11 * i, 96 - 90 * _gauss(4, 3.4)(i))
                               for i in range(9)), None, "c", 2.25), ("path", "M0 97 L100 97", None, "dark", 1)],
    "light": [("sun", 0, 0, 100, 100, "c", None, 0)],
    "bolt": [("lightningBolt", 0, 0, 100, 100, "c", None, 0)],
    "heat": [("path", "M{0} 98 C{1} 75 {2} 72 {0} 50 C{1} 28 {2} 25 {0} 2".format(x, x - 16, x + 16),
              None, "c", 2.5) for x in (20, 50, 80)],
    "gear": [("gear6", 0, 0, 100, 100, "c", None, 0), ("ellipse", 36, 36, 28, 28, "white", None, 0)],
    "cloud": [("cloud", 0, 8, 100, 84, "p", "c", 0)],
    "clock": [("ellipse", 0, 0, 100, 100, "white", "c", 0),
              ("path", "M50 18 L50 50 L72 62", None, "dark", 2.25)],
    "atom": [("ellipse", 0, 32, 100, 36, None, "c", r) for r in (0, 60, 120)] + [
        ("ellipse", 41, 41, 18, 18, "c", None, 0)],
    "atoms": [("ellipse", 3 + 25 * i, 40, 18, 20, "c", None, 0) for i in range(4)],
    "molecule": [("path", "M22 66 L50 32 L80 60", None, "dark", 2.5), ("ellipse", 8, 52, 28, 28, "c", None, 0),
                 ("ellipse", 36, 16, 28, 28, "red", None, 0), ("ellipse", 66, 46, 28, 28, "c", None, 0)],
    "satellite": [("rect", 0, 34, 32, 32, "p", "c", 0), ("rect", 68, 34, 32, 32, "p", "c", 0),
                  ("rect", 32, 46, 36, 8, "dark", None, 0), ("roundRect", 38, 24, 24, 52, "c", None, 0)],
    "car": [("path", "M2 72 L2 50 Q4 44 20 42 L34 20 L68 20 L82 42 Q98 44 98 54 L98 72 Z", "c", None, 0),
            ("path", "M30 42 L39 27 L50 27 L50 42 Z M55 42 L55 27 L64 27 L73 42 Z", "white", None, 0),
            ("ellipse", 15, 60, 20, 26, "dark", None, 0), ("ellipse", 66, 60, 20, 26, "dark", None, 0)],
    "building": [("rect", 18, 0, 64, 100, "c", None, 0)] + [
        ("rect", x, y, 12, 13, "white", None, 0) for x in (28, 44, 60) for y in (12, 34, 56, 78)],
    "person": [("ellipse", 30, 0, 40, 42, "c", None, 0),
               ("path", "M8 100 Q8 50 50 50 Q92 50 92 100 Z", "c", None, 0)],
    "magnifier": [("path", "M66 66 L96 96", None, "dark", 4), ("ellipse", 2, 2, 72, 72, "p", "c", 0)],
    "monitor": [("roundRect", 0, 4, 100, 68, "c", None, 0), ("rect", 7, 12, 86, 50, "white", None, 0),
                ("rect", 43, 72, 14, 16, "dark", None, 0), ("rect", 26, 88, 48, 7, "dark", None, 0)],
    "server": [("roundRect", 8, 33 * i, 84, 28, "c", None, 0) for i in range(3)] + [
        ("ellipse", 74, 10 + 33 * i, 8, 8, "white", None, 0) for i in range(3)],
    "battery": [("rect", 0, 20, 90, 60, "white", "c", 0), ("rect", 90, 38, 10, 24, "c", None, 0),
                ("rect", 6, 28, 48, 44, "c", None, 0)],
    "network": [("path", "M15 20 L50 50 L85 18 M50 50 L20 85 M50 50 L85 82", None, "dark", 1.5)] + [
        ("ellipse", x, y, 22, 22, "c", None, 0) for x, y in ((4, 9), (39, 39), (74, 7), (9, 74), (74, 71))],
    "crystal": [("path", "M50 0 L95 28 L95 72 L50 100 L5 72 L5 28 Z", "p", "c", 1.5),
                ("path", "M5 28 L50 52 L95 28 M50 52 L50 100", None, "c", 1.5)],
    "sample": [("cube", 0, 0, 100, 100, "p", "c", 0)],
    "press": [("rect", 20, 0, 60, 30, "c", None, 0), ("downArrow", 40, 32, 20, 26, "dark", None, 0),
              ("rect", 8, 62, 84, 8, "orange", None, 0), ("rect", 20, 72, 60, 28, "c", None, 0)],
    "check": [("path", "M8 54 L38 84 L94 16", None, "c", 5)],
    "cross": [("path", "M14 14 L86 86 M86 14 L14 86", None, "c", 5)],
    "question": [("ellipse", 0, 0, 100, 100, "p", "c", 0),
                 ("path", "M34 38 Q34 20 50 20 Q68 20 68 36 Q68 48 50 54 L50 64 M50 74 L50 78", None, "c", 3)],
}


def emu(pt):
    return int(round(pt * 12700))


def width(text):
    return sum(1.0 if unicodedata.east_asian_width(c) in "WFA" else 0.6 for c in text)


def color(name):
    if name not in COLORS:
        raise ValueError("色 {} はありません。使える色: {}".format(name, ", ".join(COLORS)))
    return COLORS[name]


def _fill(name):
    return "<a:solidFill>{}</a:solidFill>".format(color(name)) if name else "<a:noFill/>"


def _line(name, w=1.0, extra=""):
    if not name:
        return "<a:ln><a:noFill/></a:ln>"
    return '<a:ln w="{}" cap="rnd">{}{}<a:round/>{}</a:ln>'.format(
        emu(w), _fill(name), '<a:prstDash val="dash"/>' if extra == "dash" else "",
        extra if extra != "dash" else "")


def path_geom(d, sx, sy, filled):
    """SVG風の経路(M L Q C Z、絶対座標)を図形にする。座標に sx, sy を掛けてptにする。"""
    def pts(nums):
        return "".join('<a:pt x="{}" y="{}"/>'.format(emu(nums[i] * sx), emu(nums[i + 1] * sy))
                       for i in range(0, len(nums), 2))
    out = ""
    for cmd, args in re.findall(r"([MLQCZ])([^MLQCZ]*)", d):
        n = [float(v) for v in args.split()]
        out += {"M": lambda: "<a:moveTo>" + pts(n) + "</a:moveTo>",
                "L": lambda: "<a:lnTo>" + pts(n) + "</a:lnTo>",
                "Q": lambda: "<a:quadBezTo>" + pts(n) + "</a:quadBezTo>",
                "C": lambda: "<a:cubicBezTo>" + pts(n) + "</a:cubicBezTo>",
                "Z": lambda: "<a:close/>"}[cmd]()
    return ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
            '<a:pathLst><a:path{}>{}</a:path></a:pathLst></a:custGeom>').format(
                "" if filled else ' fill="none"', out)


def _hits(p, q, r):
    """線分pqが長方形r(x0, y0, x1, y1)を通るか。"""
    t0, t1 = 0.0, 1.0
    for a, b, lo, hi in ((p[0], q[0], r[0], r[2]), (p[1], q[1], r[1], r[3])):
        d = b - a
        if abs(d) < 1e-9:
            if not lo < a < hi:
                return False
            continue
        s, e = sorted(((lo - a) / d, (hi - a) / d))
        t0, t1 = max(t0, s), min(t1, e)
    return t0 < t1


def _overlap(a, b):
    w, h = min(a[2], b[2]) - max(a[0], b[0]), min(a[3], b[3]) - max(a[1], b[1])
    return w > 1.5 and h > 1.5


class Figure:
    """elements を検査しながら図形にする。owner は build_pptx.Slide(IDと文字の書式を借りる)。"""

    def __init__(self, owner, x, y, w, h):
        self.owner, self.k = owner, min(w / W, h / H)
        self.x, self.y = x + (w - W * self.k) / 2, y + (h - H * self.k) / 2
        self.out, self.texts, self.solids, self.segments = [], [], [], []

    def problem(self, text):
        self.owner.problems.append("figure: " + text)

    def shape(self, name, x, y, w, h, geom, fill=None, line="", paras="", rot=0, anchor="ctr"):
        k = self.k
        if "<" not in geom:
            geom = '<a:prstGeom prst="{}"><a:avLst/></a:prstGeom>'.format(geom)
        self.out.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="{}" name={}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>'
            '<a:xfrm{}><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm>{}{}{}</p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{}">'
            '<a:noAutofit/></a:bodyPr><a:lstStyle/>{}</p:txBody></p:sp>'.format(
                self.owner.new_id(), quoteattr(name), ' rot="{}"'.format(int(rot * 60000)) if rot else "",
                emu(self.x + x * k), emu(self.y + y * k), emu(w * k), emu(h * k), geom, _fill(fill),
                line or _line(None), anchor, paras or '<a:p><a:endParaRPr lang="ja-JP"/></a:p>'))

    def text(self, what, text, x, y, w, h, size, bold, col, align, anchor):
        """段落XMLを返し、文字が実際に占める範囲を重なり検査用に記録する。"""
        lines = str(text).split("\n")
        used = sum(max(1, int(math.ceil(width(t) * size * 1.02 / max(w, 1)))) for t in lines)
        th, tw = used * size * 1.22, min(w, max(width(t) for t in lines) * size)
        if th > h + 2:
            self.problem("{}「{}」が枠に収まりません({}行必要、高さ{:.0f}に対し{:.0f})".format(
                what, lines[0][:14], used, h, th))
        ty = {"t": y, "ctr": y + (h - th) / 2, "b": y + h - th}[anchor]
        tx = {"l": x, "ctr": x + (w - tw) / 2, "r": x + w - tw}[align]
        self.texts.append((len(self.solids), (tx, ty, tx + tw, ty + th), lines[0][:14]))
        return "".join('<a:p><a:pPr algn="{}"/>{}</a:p>'.format(
            align, self.owner.run(t, size * self.k, bold, color(col))) for t in lines)

    # ------------------------------------------------------------ 要素

    def add(self, e):
        kind = e["type"]
        if kind in ("arrow", "line", "beam"):
            return self.polyline(kind, e)
        x, y, w, h = (float(e[k]) for k in ("x", "y", "w", "h"))
        if x < -0.5 or y < -0.5 or x + w > W + 0.5 or y + h > H + 0.5:
            self.problem("{}「{}」が 460×180 の外に出ています".format(kind, e.get("text") or e.get("name") or ""))
        size = float(e.get("size", 12))
        if (e.get("text") or e.get("label")) and size < 10.5:
            self.problem("文字は10.5以上にしてください: " + str(e.get("text") or e.get("label")))
        if kind == "text":
            align = {"left": "l", "center": "ctr", "right": "r"}[e.get("align", "center")]
            self.shape("説明", x, y, w, h, "rect", paras=self.text(
                "text", e["text"], x, y, w, h, size, bool(e.get("bold")), e.get("color", "dark"),
                align, "ctr"))
        elif kind == "box":
            fill = e.get("color", "pale")
            top = e.get("valign") == "top"
            paras = ""
            self.solids.append((x, y, x + w, y + h))
            if e.get("text"):
                pad = 0.12 * w if e.get("shape") in ("ellipse", "cloud", "hexagon", "chevron", "triangle") else 3
                paras = self.text("box", e["text"], x + pad, y + (3 if top else 1), w - 2 * pad, h - 3,
                                  size, bool(e.get("bold")), "white" if fill in STRONG else "dark",
                                  "ctr", "t" if top else "ctr")
            shape = e.get("shape", "round")
            if shape not in BOXES:
                raise ValueError("box の shape は {} から選んでください".format(", ".join(BOXES)))
            geom = BOXES[shape]
            if geom == "roundRect":
                geom = ('<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {}"/></a:avLst>'
                        '</a:prstGeom>').format(int(min(16667, 6.0 / max(1, min(w, h)) * 100000)))
            self.shape("枠", x, y, w, h, geom, fill,
                       _line(e.get("outline"), 1.25, "dash" if e.get("dash") else ""), paras,
                       anchor="t" if top else "ctr")
        elif kind == "icon":
            self.icon(e, x, y, w, h, size)
        else:
            raise ValueError("type {} はありません(box / icon / text / arrow / line / beam)".format(kind))

    def icon(self, e, x, y, w, h, size):
        name = e.get("name")
        if name not in ICONS:
            raise ValueError("アイコン {} はありません。使えるもの: {}".format(name, ", ".join(sorted(ICONS))))
        c = e.get("color", "main")
        pale = {"main": "pale", "dark": "light", "gray": "light"}.get(c, "pale_" + c)
        pick = lambda f: {"c": c, "p": pale if pale in COLORS else "light"}.get(f, f)  # noqa: E731
        rot = float(e.get("rotate", 0))
        self.solids.append((x, y, x + w, y + h))
        start = len(self.out)
        for p in ICONS[name]:
            if p[0] == "path":
                self.shape(name, x, y, w, h, path_geom(p[1], w * self.k / 100, h * self.k / 100, bool(p[2])),
                           pick(p[2]), _line(pick(p[3]), p[4]) if p[3] else "")
            else:
                g, px, py, pw, ph, fill, line, r = p
                self.shape(name, x + px * w / 100, y + py * h / 100, pw * w / 100, ph * h / 100, g,
                           pick(fill), _line(pick(line), 1.5) if line else "", rot=r)
        body, k = "".join(self.out[start:]), self.k  # 部品をまとめ、まとめて回転・移動できるようにする
        frame = 'x="{}" y="{}"/><a:{} cx="{}" cy="{}"/>'
        a = (emu(self.x + x * k), emu(self.y + y * k)), (emu(w * k), emu(h * k))
        self.out[start:] = [
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{}" name={}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm{}><a:off {}<a:chOff {}</a:xfrm></p:grpSpPr>{}</p:grpSp>'.format(
                self.owner.new_id(), quoteattr("アイコン " + name),
                ' rot="{}"'.format(int(rot * 60000)) if rot else "",
                frame.format(a[0][0], a[0][1], "ext", *a[1]),
                frame.format(a[0][0], a[0][1], "chExt", *a[1]), body)]
        if e.get("label"):
            lines = e["label"].split("\n")
            lw, lh = max(w, max(width(t) for t in lines) * size * 1.06 + 2), len(lines) * size * 1.22 + 1
            lx, ly = x + (w - lw) / 2, y + h + 2
            if lx < 0 or lx + lw > W or ly + lh > H:
                self.problem("アイコン {} のラベル「{}」が図の外に出ます".format(name, lines[0]))
            self.shape("ラベル", lx, ly, lw, lh, "rect", paras=self.text(
                "ラベル", e["label"], lx, ly, lw, lh, size, False, "dark", "ctr", "t"), anchor="t")

    def polyline(self, kind, e):
        pts = [(float(a), float(b)) for a, b in e["points"]]
        if len(pts) < 2:
            raise ValueError(kind + " の points は2点以上にしてください")
        if any(not (-0.5 <= a <= W + 0.5 and -0.5 <= b <= H + 0.5) for a, b in pts):
            self.problem(kind + " が 460×180 の外に出ています")
        self.segments += [(kind, p, q) for p, q in zip(pts, pts[1:])]
        x0, y0 = min(p[0] for p in pts), min(p[1] for p in pts)
        w, h = max(p[0] for p in pts) - x0, max(p[1] for p in pts) - y0
        d = "M" + " L".join("{} {}".format(a - x0, b - y0) for a, b in pts)
        head = '<a:headEnd type="{}"/><a:tailEnd type="{}"/>'.format(
            "triangle" if e.get("both") else "none", "triangle" if kind == "arrow" else "none")
        lw = float(e.get("width", {"beam": 4, "arrow": 2, "line": 1.25}[kind]))
        line = _line(e.get("color", {"beam": "red", "arrow": "dark", "line": "dark"}[kind]), lw)
        if e.get("dash"):
            line = line.replace("<a:round/>", '<a:prstDash val="dash"/><a:round/>')
        line = line.replace("</a:ln>", head + "</a:ln>")
        self.shape({"beam": "光線", "arrow": "矢印", "line": "線"}[kind], x0, y0, w, h,
                   path_geom(d, self.k, self.k, False), None, line)

    # ------------------------------------------------------------ 全体

    def check(self):
        for i, (order, r, name) in enumerate(self.texts):
            for _, r2, name2 in self.texts[i + 1:]:
                if _overlap(r, r2):
                    self.problem("文字「{}」と「{}」が重なります".format(name, name2))
            for s in self.solids[order:]:
                if _overlap(r, s):
                    self.problem("文字「{}」が、後から描く図形に隠れます".format(name))
            inner = (r[0] + 2, r[1] + 2, r[2] - 2, r[3] - 2)
            for kind, p, q in self.segments:
                if _hits(p, q, inner):
                    self.problem("{} が文字「{}」を横切ります".format(kind, name))

    def xml(self, elements, title):
        if len(elements) < 4:
            self.problem("要素が少なすぎます。絵として伝わる図にしてください")
        if not any(e.get("type") == "icon" for e in elements):
            self.problem("文字の箱だけの図です。icon を使い、装置・光・物質などを絵で示してください")
        for e in elements:
            try:
                self.add(e)
            except KeyError as x:
                self.problem("{} に {} がありません".format(e.get("type", "要素"), x))
            except ValueError as x:
                self.problem(str(x))
        self.check()
        box = 'x="{}" y="{}"/><a:{} cx="{}" cy="{}"/>'
        a = emu(self.x), emu(self.y)
        size = emu(W * self.k), emu(H * self.k)
        return ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{}" name="図解" descr={}/><p:cNvGrpSpPr/><p:nvPr/>'
                '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off {}<a:chOff {}</a:xfrm></p:grpSpPr>{}</p:grpSp>').format(
                    self.owner.new_id(), quoteattr(title), box.format(a[0], a[1], "ext", *size),
                    box.format(a[0], a[1], "chExt", *size), "".join(self.out))


# ---------------------------------------------------------------- グラフ


def check_chart(c):
    """グラフの指定を確かめ、問題点を返す。"""
    out = []
    if c.get("type") not in ("bar", "column", "line"):
        out.append("chart.type は bar / column / line から選んでください")
    cats, series = c.get("categories") or [], c.get("series") or []
    if not 2 <= len(cats) <= 8:
        out.append("chart.categories は2〜8個にしてください")
    if not 1 <= len(series) <= 3:
        out.append("chart.series は1〜3本にしてください")
    for s in series:
        v = s.get("values") or []
        if len(v) != len(cats) or not all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in v):
            out.append("chart の values は categories と同じ個数の数値にしてください")
        elif c.get("log") and min(v) <= 0:
            out.append("対数軸では値を正にしてください")
    if any(width(str(t)) > 12 for t in cats):
        out.append("chart.categories は全角12字以内にしてください")
    return out


def chart_parts(c):
    """(グラフのXML, 埋め込みExcel)を返す。Excelを埋め込むので、PowerPointで数値を編集できる。"""
    import openpyxl
    cats, series = [str(t) for t in c["categories"]], c["series"]
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Sheet1"
    sheet.append([""] + [s.get("name") or c.get("unit") or "値" for s in series])
    for i, t in enumerate(cats):
        sheet.append([t] + [s["values"][i] for s in series])
    buf = io.BytesIO()
    book.save(buf)

    def tx(size, col="dark", bold=False):
        return ('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{}" b="{}">{}'
                '<a:latin typeface="Meiryo UI"/><a:ea typeface="Meiryo UI"/></a:defRPr></a:pPr>'
                '<a:endParaRPr lang="ja-JP"/></a:p></c:txPr>').format(size * 100, int(bold), _fill(col))

    n, line, ser = len(cats), c["type"] == "line", ""
    for i, s in enumerate(series):
        col = "ABCDEFG"[i + 1]
        tone = ("main", "orange", "green")[i]
        style = '<c:spPr>{}</c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>{}</c:spPr></c:marker>'.format(
            _line(tone, 2.25), _fill(tone)) if line else '<c:spPr>{}</c:spPr><c:invertIfNegative val="0"/>'.format(
                _fill("gray" if len(series) == 1 and isinstance(c.get("highlight"), int) else tone))
        if not line and len(series) == 1 and isinstance(c.get("highlight"), int) and 0 <= c["highlight"] < n:
            style += ('<c:dPt><c:idx val="{}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>'
                      '<c:spPr>{}</c:spPr></c:dPt>').format(c["highlight"], _fill("main"))
        labels = ('<c:dLbls><c:numFmt formatCode="General" sourceLinked="0"/><c:spPr><a:noFill/></c:spPr>{}'
                  '<c:dLblPos val="{}"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>'
                  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>').format(
                      tx(11, "dark", True), "t" if line else "outEnd")
        ser += ('<c:ser><c:idx val="{0}"/><c:order val="{0}"/><c:tx><c:strRef><c:f>Sheet1!${1}$1</c:f><c:strCache>'
                '<c:ptCount val="1"/><c:pt idx="0"><c:v>{2}</c:v></c:pt></c:strCache></c:strRef></c:tx>{3}{4}'
                '<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${5}</c:f><c:strCache><c:ptCount val="{6}"/>{7}</c:strCache>'
                '</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!${1}$2:${1}${5}</c:f><c:numCache>'
                '<c:formatCode>General</c:formatCode><c:ptCount val="{6}"/>{8}</c:numCache></c:numRef></c:val>'
                '{9}</c:ser>').format(
                    i, col, escape(str(s.get("name") or c.get("unit") or "値")), style, labels, n + 1, n,
                    "".join('<c:pt idx="{}"><c:v>{}</c:v></c:pt>'.format(j, escape(t)) for j, t in enumerate(cats)),
                    "".join('<c:pt idx="{}"><c:v>{}</c:v></c:pt>'.format(j, v) for j, v in enumerate(s["values"])),
                    '<c:smooth val="0"/>' if line else "")
    if line:
        plot = ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{}<c:marker val="1"/>'
                '<c:axId val="1001"/><c:axId val="1002"/></c:lineChart>').format(ser)
    else:
        plot = ('<c:barChart><c:barDir val="{}"/><c:grouping val="clustered"/><c:varyColors val="0"/>{}'
                '<c:gapWidth val="45"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>').format(
                    "bar" if c["type"] == "bar" else "col", ser)
    horizontal = c["type"] == "bar"
    axes = ('<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="{}"/></c:scaling><c:delete val="0"/>'
            '<c:axPos val="{}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/>'
            '<c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr>{}</c:spPr>{}<c:crossAx val="1002"/>'
            '<c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="60"/>'
            '<c:noMultiLvlLbl val="0"/></c:catAx>'
            '<c:valAx><c:axId val="1002"/><c:scaling>{}<c:orientation val="minMax"/>{}</c:scaling>'
            '<c:delete val="1"/><c:axPos val="{}"/><c:numFmt formatCode="General" sourceLinked="0"/>'
            '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            '<c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>').format(
                "maxMin" if horizontal else "minMax", "l" if horizontal else "b", _line("gray", 1), tx(11),
                '<c:logBase val="10"/>' if c.get("log") else "",
                '<c:min val="0"/>' if not c.get("log") and not line
                and min(min(s["values"]) for s in series) >= 0 else "", "b" if horizontal else "l")
    legend = ('<c:legend><c:legendPos val="r"/><c:overlay val="0"/>' + tx(10) + "</c:legend>"
              if len(series) > 1 else "")
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           '<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>{}{}'
           '</c:plotArea>{}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
           '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
           '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>').format(
               plot, axes, legend)
    return xml.encode("utf-8"), buf.getvalue()
