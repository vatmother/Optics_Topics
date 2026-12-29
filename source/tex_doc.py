"""content.json からA4縦のTeX文書(.tex と、それを組んだPDF)を作る。

使い方:
    python tex_doc.py content.json output.tex

内容の形式はパワポ(build_pptx.py)と共通。図解は figure.py が作る図形をTikZに置き換えるので、
どちらの形式でも同じ絵になる。グラフは pgfplots で描く。
1件は1ページ(detail があれば2ページ)で、収まらなければ問題点として返す。

原文や Claude の文章は、必ず tex() か tex_url() を通して命令として働かない形にする。
"""
import argparse
import glob
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
from datetime import datetime

from build_pptx import A, KINDS, P, REF_LABELS, SECTIONS, Slide
from figure import COLORS, H, W, Figure, check_chart

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
SCALE = 481.9 / W  # 図解の座標1が何bpか(本文の幅170mmにそろえる)

PREAMBLE = r"""% !TEX program = lualatex
% Optics_Topics が作成。文章・図・グラフは、このファイルで直せる。
% PDFの作り直し: lualatex "このファイル名"
\documentclass[a4paper,11pt]{ltjsarticle}
\usepackage[a4paper,left=20mm,right=20mm,top=17mm,bottom=17mm,footskip=9mm]{geometry}
\usepackage{fontspec}
\usepackage[haranoaji,deluxe]{luatexja-preset}
\setmainfont{SourceSans3}[Extension=.otf,UprightFont=*-Regular,BoldFont=*-Bold,ItalicFont=*-RegularIt,BoldItalicFont=*-BoldIt]
\renewcommand{\kanjifamilydefault}{\gtdefault}
% ギリシャ文字と °、±、×、µ などは、欧文フォントで組む
\ltjdefcharrange{100}{"80-"FF,"370-"3FF,"2010-"2015,"2212}
\ltjsetparameter{jacharrange={-1,-2,-8,-100}}
\usepackage{xcolor,tikz,pgfplots,array,booktabs,enumitem}
\pgfplotsset{compat=1.18}
\usetikzlibrary{arrows.meta}
\usepackage[hidelinks,unicode]{hyperref}
\urlstyle{same}
\tracinglostchars=2

% 色(ここを変えると、図・グラフ・見出しがまとめて変わる)
\definecolor{main}{HTML}{1F5FA8}
\colorlet{pale}{main!20}
\definecolor{gray}{HTML}{BFBFBF}
\definecolor{light}{HTML}{F2F2F2}
\definecolor{dark}{HTML}{404040}
\definecolor{red}{HTML}{D64541}
\definecolor{orange}{HTML}{E67E22}
\definecolor{yellow}{HTML}{F2B705}
\definecolor{green}{HTML}{2E9E5B}
\definecolor{purple}{HTML}{7D4FB0}
\definecolor{pale_red}{HTML}{FBE3E1}
\definecolor{pale_orange}{HTML}{FDEBD8}
\definecolor{pale_yellow}{HTML}{FFF4CC}
\definecolor{pale_green}{HTML}{DDF2E4}
\definecolor{pale_purple}{HTML}{ECE3F6}

\setlength{\parindent}{0pt}
\setlength{\fboxsep}{6pt}
\setlist[itemize]{leftmargin=1.2em,itemsep=2pt,topsep=2pt,parsep=0pt,label={\textcolor{main}{\textbullet}}}
% 種別と発表元 / 日付 / ページの表示 / 題名
\newcommand{\TopicHead}[4]{{\small #1（#2）\hfill #3\par}\vspace{1mm}{\LARGE\bfseries\textcolor{main}{#4}\par}\vspace{1mm}}
% 原文のURL(「作成済み」の判定にも使う) / 表示する文字
\newcommand{\SourceLink}[2]{{\footnotesize 原文：\href{#1}{\textcolor{main}{#2}}\par}\vspace{2mm}}
\newcommand{\Lead}[1]{{\large #1\par}\vspace{2mm}}
\newcommand{\Heading}[1]{\par\vspace{2.2mm}{\bfseries\textcolor{main}{#1}\par}\nopagebreak\vspace{0.8mm}}
\newcommand{\Conclusion}[1]{\par\vspace{2.5mm}\colorbox{pale}{\parbox{\dimexpr\linewidth-2\fboxsep}{\centering\bfseries #1}}\par}
\newcommand{\Stat}[3]{\colorbox{light}{\parbox[c][13mm][c]{\dimexpr #1-2\fboxsep}{\centering{\Large\bfseries\textcolor{main}{#2}}\\[0.5mm]{\footnotesize #3}}}}
% 各ページの最後の位置を記録する(1ページに収まったかを、作成時に確かめるため)
\newcommand{\PageEnd}[1]{\par\nointerlineskip\savepos\write16{OT-END #1 \the\value{page} \the\lastypos}}
\newcommand{\FigText}[2]{\fontsize{#1bp}{#2bp}\selectfont}
"""


class TexError(Exception):
    pass


# ---------------------------------------------------------------- 文字


SPECIAL = {"\\": r"\textbackslash{}", "{": r"\{", "}": r"\}", "$": r"\$", "&": r"\&", "#": r"\#",
           "%": r"\%", "_": r"\_", "^": r"\textasciicircum{}", "~": r"\textasciitilde{}",
           "\u00a0": "~", "\u2212": r"\ensuremath{-}", "<": r"\textless{}", ">": r"\textgreater{}",
           "|": r"\textbar{}", '"': r"\textquotedbl{}", "-": "{-}", "`": r"\textasciigrave{}", "'": "{'}"}


def tex(text):
    """文章を、TeXの命令として働かない形にする。上付き・下付きの文字は命令に直す。"""
    text = re.sub(r"\s+", lambda m: m.group(0) if m.group(0) == "\u00a0" else " ", str(text)).strip()
    text = re.sub(r"(\d) (?=[A-Za-zμµ℃])", "\\1\u00a0", text)  # 数値と単位を行末で分けない
    out = ""
    for c in text:
        kind = unicodedata.decomposition(c).split(" ")
        if c in SPECIAL:
            out += SPECIAL[c]
        elif kind[0] in ("<super>", "<sub>"):
            out += r"\text{}script{{{}}}".format(kind[0][1:-1], tex(unicodedata.normalize("NFKC", c)))
        elif unicodedata.category(c)[0] != "C":
            out += c
    return out


def tex_url(url):
    """URLを \\href に渡せる形にする。命令になりうる文字は%表記にし、残る記号を保護する。"""
    if not re.match(r"https?://[^\s]+$", url):
        raise ValueError("URLが不正: " + url)
    url = "".join(
        c if ord(c) < 128 and c not in "\\{}^`\"<>|$~" else "".join("%{:02X}".format(b) for b in c.encode("utf-8"))
        for c in url)
    return re.sub(r"([#%&_])", r"\\\1", url)


def read_url(text):
    """tex_url の逆。"""
    return re.sub(r"\\([#%&_])", r"\1", text)


# ---------------------------------------------------------------- 図解


def color_key(node):
    """色の指定を、名前を引くための組にする。"""
    c = next(iter(node), None)
    return None if c is None else (c.get("val"),) + tuple((m.tag.split("}")[1], m.get("val")) for m in c)


COLOR_NAMES = {color_key(ET.fromstring("<x {}>{}</x>".format(NS, v))): k for k, v in COLORS.items()}


class Owner:
    """figure.Figure に貸す、IDと文字の書式。"""
    run = Slide.run

    def __init__(self):
        self.problems, self.next_id = [], 0

    def new_id(self):
        self.next_id += 1
        return self.next_id


def num(v):
    s = "{:.2f}".format(v).rstrip("0").rstrip(".")
    return "0" if s == "-0" else s


def pt(x, y):
    return "({},{})".format(num(x), num(y))


def fill_name(node):
    f = node.find(A + "solidFill") if node is not None else None
    return COLOR_NAMES[color_key(f)] if f is not None else None


def emus(node, a, b):
    return int(node.get(a)) / 12700.0, int(node.get(b)) / 12700.0


def outline(kind, x, y, w, h, adj):
    """基本図形を [(TikZの経路, 塗りに混ぜる黒の割合)] にする。座標は図解と同じ(下向きが正)。"""
    s, cx, cy = min(w, h), x + w / 2, y + h / 2

    def poly(points):
        return " -- ".join(pt(x + w * a, y + h * b) for a, b in points) + " -- cycle"

    def arc(ox, oy, rx, ry, a0, a1, n=16):
        return [pt(ox + rx * math.cos(math.radians(a0 + (a1 - a0) * i / n)),
                   oy + ry * math.sin(math.radians(a0 + (a1 - a0) * i / n))) for i in range(n + 1)]

    def ellipse(ox, oy, rx, ry):
        return "{} ellipse [x radius={}, y radius={}]".format(pt(ox, oy), num(rx), num(ry))

    if kind == "rect":
        return [("{} rectangle {}".format(pt(x, y), pt(x + w, y + h)), 0)]
    if kind == "roundRect":
        return [("[rounded corners={}bp] {} rectangle {}".format(
            num(s * (adj or 16667) / 100000.0 * SCALE), pt(x, y), pt(x + w, y + h)), 0)]
    if kind == "ellipse":
        return [(ellipse(cx, cy, w / 2, h / 2), 0)]
    if kind == "triangle":
        return [(poly([(0.5, 0), (1, 1), (0, 1)]), 0)]
    if kind == "hexagon":
        d = 0.25 * s / w
        return [(poly([(d, 0), (1 - d, 0), (1, 0.5), (1 - d, 1), (d, 1), (0, 0.5)]), 0)]
    if kind in ("chevron", "homePlate"):
        d = 0.5 * s / w
        return [(poly([(0, 0), (1 - d, 0), (1, 0.5), (1 - d, 1), (0, 1)] + ([(d, 0.5)] if kind == "chevron" else [])), 0)]
    if kind == "rightArrow":
        d = 0.5 * s / w
        return [(poly([(0, .25), (1 - d, .25), (1 - d, 0), (1, .5), (1 - d, 1), (1 - d, .75), (0, .75)]), 0)]
    if kind == "downArrow":
        d = 0.5 * s / h
        return [(poly([(.25, 0), (.25, 1 - d), (0, 1 - d), (.5, 1), (1, 1 - d), (.75, 1 - d), (.75, 0)]), 0)]
    if kind == "cube":
        d = 0.25 * s
        a, b = d / w, d / h
        return [(poly([(0, b), (a, 0), (1, 0), (1 - a, b)]), -20),
                (poly([(1 - a, b), (1, 0), (1, 1 - b), (1 - a, 1)]), 20), (poly([(0, b), (1 - a, b), (1 - a, 1), (0, 1)]), 0)]
    if kind == "can":
        r = 0.125 * s
        side = arc(cx, y + h - r, w / 2, r, 0, 180) + [pt(x, y + r), pt(x + w, y + r)]
        return [(" -- ".join(side) + " -- cycle", 0), (ellipse(cx, y + r, w / 2, r), -20)]
    if kind == "flowChartDelay":
        return [(" -- ".join([pt(x, y)] + arc(cx, cy, w / 2, h / 2, -90, 90) + [pt(x, y + h)]) + " -- cycle", 0)]
    if kind == "sun":
        rays = [" -- ".join([pt(cx + w / 2 * math.cos(t), cy + h / 2 * math.sin(t))] + [
            pt(cx + w * .32 * math.cos(t + d), cy + h * .32 * math.sin(t + d)) for d in (.25, -.25)]) + " -- cycle"
            for t in (math.pi / 4 * i for i in range(8))]
        return [(" ".join(rays + [ellipse(cx, cy, w / 4, h / 4)]), 0)]
    if kind == "lightningBolt":
        p = [(8472, 0), (12860, 6080), (11050, 6797), (16577, 12007), (14767, 12877), (21600, 21600), (10012, 14915),
             (12222, 13987), (5022, 9705), (7602, 8382), (0, 3890)]
        return [(poly([(a / 21600.0, b / 21600.0) for a, b in p]), 0)]
    if kind == "gear6":
        pts = [(0.5 + r * math.cos(math.radians(60 * i + d)), 0.5 + r * math.sin(math.radians(60 * i + d)))
               for i in range(6) for d, r in ((-19, .36), (-12, .5), (12, .5), (19, .36))]
        return [(poly(pts), 0)]
    if kind == "cloud":  # 円を重ねる。縁を先に描き、内側を塗りで隠す
        return [(" ".join(ellipse(x + w * a, y + h * b, w * r, h * q) for a, b, r, q in (
            (.22, .45, .2, .24), (.42, .28, .2, .27), (.67, .28, .2, .25), (.82, .52, .17, .24),
            (.65, .72, .2, .26), (.38, .75, .2, .24), (.18, .65, .16, .2), (.5, .5, .32, .3))), 0)]
    raise ValueError("TeXにできない図形です: " + kind)


def custom(geom, x, y):
    """自由曲線(custGeom)をTikZの経路にする。"""
    out, now = "", (0, 0)
    for c in geom.find("{0}pathLst/{0}path".format(A)):
        kind = c.tag.split("}")[1]
        p = [tuple(a + b for a, b in zip(emus(q, "x", "y"), (x, y))) for q in c.iter(A + "pt")]
        if kind == "moveTo":
            out += " " + pt(*p[0])
        elif kind == "lnTo":
            out += " -- " + pt(*p[0])
        elif kind == "close":
            out += " -- cycle"
        else:
            if kind == "quadBezTo":  # 2次曲線を3次に直す
                a, b = p
                p = [tuple(s + 2 / 3.0 * (m - s) for s, m in zip(now, a)),
                     tuple(e + 2 / 3.0 * (m - e) for e, m in zip(b, a)), b]
            out += " .. controls {} and {} .. {}".format(*[pt(*q) for q in p])
        now = p[-1] if p else now
    return out.strip()


def tikz_shape(sp):
    pr = sp.find(P + "spPr")
    xf = pr.find(A + "xfrm")
    (x, y), (w, h) = emus(xf.find(A + "off"), "x", "y"), emus(xf.find(A + "ext"), "cx", "cy")
    fill, ln, opts, out = fill_name(pr), pr.find(A + "ln"), [], []
    line = fill_name(ln)
    if line:
        opts += ["draw=" + line, "line width={}bp".format(num(int(ln.get("w")) / 12700.0)), "line join=round"]
        if ln.find(A + "prstDash") is not None:
            opts.append("dashed")
        ends = [ln.find(A + t) for t in ("headEnd", "tailEnd")]
        ends = [e is not None and e.get("type") == "triangle" for e in ends]
        if any(ends):
            opts.append("{}-{}".format(*["{Triangle}" if e else "" for e in ends]))
        else:
            opts.append("line cap=round")
    if xf.get("rot"):
        opts.append("rotate around={{{}:{}}}".format(num(-int(xf.get("rot")) / 60000.0), pt(x + w / 2, y + h / 2)))
    prst = pr.find(A + "prstGeom")
    if prst is None:
        paths = [(custom(pr.find(A + "custGeom"), x, y), 0)]
    else:
        gd = prst.find(".//" + A + "gd")
        paths = outline(prst.get("prst"), x, y, w, h, int(gd.get("fmla").split()[1]) if gd is not None else None)
    for i, (path, shade) in enumerate(paths):
        o = list(opts)
        if fill:
            o.insert(0, "fill=" + fill + ("!{}!{}".format(100 - abs(shade), "black" if shade > 0 else "white") if shade else ""))
        if o:
            out.append("\\path[{}] {};".format(", ".join(o), path))
    if prst is not None and prst.get("prst") == "cloud" and fill and line:
        out.append("\\path[fill={}] {};".format(fill, paths[0][0]))
    runs = [r for r in sp.iter(A + "r")]
    if runs:
        rp = runs[0].find(A + "rPr")
        size = int(rp.get("sz")) / 100.0 * SCALE
        algn = sp.find(".//" + A + "pPr").get("algn")
        top = sp.find(P + "txBody/" + A + "bodyPr").get("anchor") == "t"
        lines = [tex("".join(t.text or "" for t in p.iter(A + "t"))) for p in sp.iter(A + "p")]
        inset = 0.12 * w if prst is not None and prst.get("prst") in ("ellipse", "cloud", "hexagon", "chevron", "triangle") else 0
        out.append("\\node[anchor={}, inner sep=0, text width={}bp, align={}, text={}, font=\\FigText{{{}}}{{{}}}{}] at {} {{{}}};".format(
            "north" if top else "center", num((w - 2 * inset) * SCALE), {"l": "flush left", "ctr": "flush center", "r": "flush right"}[algn],
            COLOR_NAMES[color_key(rp.find(A + "solidFill"))], num(size), num(size * 1.22),
            "\\bfseries" if rp.get("b") == "1" else "", pt(x + w / 2, y + (3 if top and fill else 0) if top else y + h / 2),
            "\\\\ ".join(lines)))
    return out


def tikz(elements, title):
    """図解を (TikZの図, 問題点) にする。検査はパワポと同じものを使う。"""
    owner = Owner()
    xml = Figure(owner, 0, 0, W, H).xml(elements, title)
    out = []

    def walk(node, depth):
        for c in node:
            if c.tag == P + "sp":
                out.extend("  " * depth + s for s in tikz_shape(c))
            elif c.tag == P + "grpSp":
                xf = c.find(P + "grpSpPr/" + A + "xfrm")
                rot = int(xf.get("rot") or 0) / 60000.0
                if rot:
                    (x, y), (w, h) = emus(xf.find(A + "off"), "x", "y"), emus(xf.find(A + "ext"), "cx", "cy")
                    out.append("  " * depth + "\\begin{{scope}}[rotate around={{{}:{}}}]".format(
                        num(-rot), pt(x + w / 2, y + h / 2)))
                walk(c, depth + bool(rot))
                if rot:
                    out.append("  " * depth + "\\end{scope}")

    walk(ET.fromstring("<x {}>{}</x>".format(NS, xml))[0], 1)
    return ("% 図解: 横460×縦180の座標。左上が(0,0)で、下向きが正\n"
            "\\begin{{tikzpicture}}[x={0}bp,y=-{0}bp]\n  \\useasboundingbox (0,0) rectangle ({1},{2});\n{3}\n"
            "\\end{{tikzpicture}}\\par").format(num(SCALE), num(W), num(H), "\n".join(out)), owner.problems


# ---------------------------------------------------------------- グラフ


def chart(c, width):
    """pgfplotsのグラフ。width は mm。"""
    cats, series, kind, log = c["categories"], c["series"], c["type"], bool(c.get("log"))
    n, flat, bar = len(cats), kind == "bar", kind != "line"
    v, k = ("x", "y") if flat else ("y", "x")  # 値の軸, 項目の軸
    values = [x for s in series for x in s["values"]]
    lo, hi = min(values), max(values)
    opts = ["width={}mm".format(num(width)), "height={}mm".format(num(max(28, 12 + n * (4 + 4.5 * len(series))) if flat else 42)),
            "scale only axis=false", "axis lines*=left", "axis line style={gray}", "{} axis line style={{draw=none}}".format(v),
            v + "tick=\\empty", k + "tick={" + ",".join(map(str, range(n))) + "}",
            k + "ticklabels={" + ",".join("{" + tex(t) + "}" for t in cats) + "}",
            k + "min=-0.6", k + "max={}".format(n - 0.4), "tick style={draw=none}", "ticklabel style={font=\\footnotesize}",
            "clip=false"]
    if bar:
        opts += ["nodes near coords", "nodes near coords style={font=\\footnotesize\\bfseries,text=dark}",
                 "point meta=explicit symbolic"]
    if not flat:
        opts.append("xticklabel style={{align=center,text width={}mm}}".format(num(width * 0.9 / n)))
    if flat:
        opts.append("y dir=reverse")
    if log:
        span = max(hi / lo, 10) ** 0.12
        opts += [v + "mode=log", "log origin=infty", "{}min={:g}".format(v, lo / (span if not bar else 10)),
                 "{}max={:g}".format(v, hi * span * (3 if flat else 1.5))]
    else:
        span = (hi - min(lo, 0 if bar else lo)) or abs(hi) or 1
        opts += ["{}min={:g}".format(v, min(lo - (0.15 * span if lo < 0 else 0), 0) if bar else lo - 0.2 * span),
                 "{}max={:g}".format(v, max(hi, 0) + (0.22 if flat else 0.2) * span)]
    if flat and lo < 0:  # 負の値は、棒の左に書く
        opts += ["visualization depends on={x \\as \\barx}",
                 "every node near coord/.append style={anchor={\\ifdim\\barx pt<0pt east\\else west\\fi}}"]
    elif flat:
        opts.append("every node near coord/.append style={anchor=west}")
    if flat and len(series) > 1:
        opts.append("reverse legend")  # 縦軸が下向きなので、系列は後ろから描く
    if bar:
        opts += [v + "bar", "bar width={}mm".format("4.5" if len(series) == 1 and flat else "3.2" if flat else num(min(9, width * 0.5 / n / len(series))))]
    if len(series) > 1:
        opts.append("legend style={draw=none,font=\\footnotesize,at={(0.5,1.03)},anchor=south,legend columns=-1}")

    def label(x):
        m = re.match(r"(-?[\d.]+)e([+-]\d+)$", str(x))
        return tex(x) if not m else "{}×10\\textsuperscript{{{}}}".format(tex(m.group(1)), int(m.group(2)))

    def plot(points, color):
        style = "fill={0},draw={0}".format(color) if bar else "{0},line width=1.6pt,mark=*,mark options={{fill={0}}}".format(color)
        if bar and len(series) == 1:
            style += ",bar shift=0pt"
        return "\\addplot[{}] coordinates {{{}}};".format(style, " ".join(
            "({},{})".format(*((x, i) if flat else (i, x))) + (" [{" + label(x) + "}]" if bar else "") for i, x in points))

    body = []
    mark = c.get("highlight")
    for i, s in list(enumerate(series))[::-1 if flat else 1]:
        points = list(enumerate(s["values"]))
        if bar and len(series) == 1 and isinstance(mark, int):
            body.append(plot([p for p in points if p[0] != mark], "gray"))
            if 0 <= mark < n:
                body.append(plot([points[mark]], "main"))
        else:
            body.append(plot(points, ("main", "orange", "green")[i]))
            if len(series) > 1:
                body.append("\\addlegendentry{" + tex(s.get("name") or "値") + "}")
    if not bar:  # 折れ線の値。同じ項目の中で一番下の値は点の下、ほかは上に書く
        for j in range(n):
            column = [s["values"][j] for s in series]
            low = column.index(min(column)) if len(series) > 1 else -1
            body += ["\\node[anchor={},font=\\footnotesize\\bfseries,text=dark,inner sep=4pt] at (axis cs:{},{}) {{{}}};".format(
                "north" if i == low else "south", j, x, label(x)) for i, x in enumerate(column)]
    return "\\begin{{tikzpicture}}\n\\begin{{axis}}[\n  {}]\n{}\n\\end{{axis}}\n\\end{{tikzpicture}}\\par".format(
        ",\n  ".join(opts), "\n".join(body))


# ---------------------------------------------------------------- 本文


class Page:
    """1ページ分。sections は載せる項目。"""

    def __init__(self, data, sections, page=""):
        self.d, self.page, self.problems, self.out = data, page, [], []
        have = dict(data, numbers=data.get("chart") or data.get("stats"))
        self.sections = [s for s in SECTIONS if have.get(s) and (sections is None or s in sections)]

    def add(self, *lines):
        self.out += lines

    def head(self, bookmark):
        d = self.d
        if bookmark:
            self.add("\\pdfbookmark[1]{{{}}}{{topic-\\thepage}}".format(tex(d["title"])))
        self.add("\\TopicHead{{{}：{}}}{{{}}}{{{}}}{{{}}}".format(
            REF_LABELS.get(d.get("kind"), "発表"), tex(d["org"]), tex(d["date"].replace("-", "/")), tex(self.page), tex(d["title"])))
        label = d.get("url_label") or re.sub(r"^https?://(www\.)?", "", d["url"])
        self.add("\\SourceLink{{{}}}{{{}}}".format(tex_url(d["url"]), tex(label[:85] + "…" if len(label) > 86 else label)))
        self.add("\\Lead{" + tex(d["overview"]) + "}")

    def figure(self, default):
        title = re.sub(r"[（(]模式図[）)]$", "", self.d.get("figure_title", default))
        code, bad = tikz(self.d["figure"], title)
        self.problems += bad
        self.add("\\Heading{" + tex(title) + "（模式図）}", code)

    def points(self, key, title):
        self.add("\\Heading{" + tex(title) + "}", "\\begin{itemize}")
        for p in self.d[key]:
            self.add("  \\item \\textbf{" + tex(p["label"]) + "：}" + tex(p["text"]))
        self.add("\\end{itemize}")

    def chart(self, width):
        c = self.d["chart"]
        bad = check_chart(c)
        self.problems += bad
        self.add("\\Heading{" + tex(c["title"] + ("（{}）".format(c["unit"]) if c.get("unit") else "")) + "}")
        if not bad:
            self.add(chart(c, width))

    def stats(self):
        stats = self.d["stats"]
        w = "{:.3f}\\linewidth".format((1 - 0.02 * (len(stats) - 1)) / len(stats))
        self.add("\\Heading{" + tex(self.d.get("stats_title", "主要な数値")) + "}",
                 "\\hfill\n".join("\\Stat{{{}}}{{{}}}{{{}}}%\n".format(w, tex(s["value"]), tex(s["label"])) for s in stats)
                 + "\\par")

    def side(self, left, right, ratio):
        """左右に並べる。left と right は、その欄を書く処理。"""
        for i, (f, r) in enumerate(((left, ratio), (right, 0.965 - ratio))):
            self.add(("\\hfill" if i else "\\par\\noindent") + "\\begin{{minipage}}[t]{{{:.3f}\\linewidth}}".format(r))
            f()
            self.add("\\end{minipage}" + ("\\par" if i else "%"))

    def terms(self):
        self.add("\\Heading{用語}", "{\\small")
        for t in self.d["terms"]:
            self.add("\\textbf{\\textcolor{main}{" + tex(t["term"]) + "}}　" + tex(t["text"]) + "\\par")
        self.add("}")

    def related(self):
        rows, note = self.d["related"], self.d.get("related_note")
        if not (1 if note else 2) <= len(rows) <= 3:
            self.problems.append("related: 2〜3件にしてください(現在{}件)".format(len(rows)))
        for k, name in KINDS.items():
            if not any(r["kind"] == k for r in rows) and not note:
                self.problems.append("related: {}がありません(見つからないときは related_note に理由)".format(name))
        self.add("\\Heading{関連する過去の発表（題名は一次情報へのリンク）}")
        self.add("{\\footnotesize\\setlength{\\tabcolsep}{3pt}",
                 "\\begin{tabular}{@{}>{\\centering}p{15mm}p{18mm}>{\\raggedright}p{27mm}>{\\raggedright}p{52mm}"
                 ">{\\raggedright\\arraybackslash}p{49mm}@{}}", "\\toprule",
                 "区分 & 発表日 & 発表元 & 題名 & 今回との関係 \\\\", "\\midrule")
        for r in sorted(rows, key=lambda r: (r["kind"] == "same", r["date"]), reverse=True):
            self.add("{} & {} & {} & \\href{{{}}}{{\\textcolor{{main}}{{{}}}}} & {} \\\\[0.8mm]".format(
                KINDS[r["kind"]], tex(r["date"].replace("-", "/")), tex(r["org"]), tex_url(r["url"]), tex(r["title"]),
                tex(r["relation"])))
        self.add("\\bottomrule", "\\end{tabular}\\par" + ("\n※" + tex(note) + "\\par" if note else "") + "}")

    def numbers(self, width):
        d = self.d
        if d.get("chart") and d.get("stats"):
            self.problems.append("chart と stats はどちらか一方にしてください")
        self.chart(width) if d.get("chart") else self.stats()

    def build(self):
        d, has = self.d, self.sections.__contains__
        self.head(True)
        if has("figure"):
            self.figure("しくみ")
        points = lambda: self.points("points", d.get("points_title", "ポイント"))  # noqa: E731
        if has("numbers") and d.get("chart"):
            self.side(points, lambda: self.numbers(66), 0.565)
        else:
            points()
            if has("numbers"):
                self.numbers(170)
        self.add("\\Conclusion{" + tex(d["conclusion"]) + "}")
        if has("terms"):
            self.terms()
        if has("related"):
            self.related()
        return self

    def build_detail(self):
        d, has = self.d, self.sections.__contains__
        self.head(False)
        if not (has("figure") or has("numbers")):
            self.problems.append("図もグラフ・数値もありません。2ページ目には少なくとも一方が必要です")
        if has("figure"):
            self.figure("詳しいしくみ")
            self.points("figure_points", d.get("figure_points_title", "図の見方"))
        if has("numbers"):
            reading = lambda: self.points("data_points", d.get("data_points_title", "データの読み方"))  # noqa: E731
            if d.get("stats"):
                self.stats()
            if d.get("chart"):
                self.side(lambda: self.chart(88), reading, 0.52)
            else:
                reading()
        self.add("\\Conclusion{" + tex(d["conclusion"]) + "}")
        if has("terms"):
            self.terms()
        return self


def make_pages(data, sections=None):
    """1件分の(ページごとのTeXの一覧, 問題点の一覧)。"""
    detail = data.get("detail")
    if detail and not isinstance(detail, dict):
        return [], ["detail の形式が違います"]
    if not detail:
        jobs = [(data, "", False)]
    else:
        common = {k: data[k] for k in ("kind", "title", "org", "date", "url", "url_label") if k in data}
        jobs = [(data, "1/2 概要", False), (dict(detail, **common), "2/2 詳細", True)]
    pages, problems = [], []
    if detail and (data.get("chart") or data.get("stats")):
        problems.append("1ページ目: chart と stats は detail の中に入れてください")
    for i, (d, name, second) in enumerate(jobs, 1):
        page = Page(d, sections, name)
        try:
            page.build_detail() if second else page.build()
        except KeyError as e:
            page.problems.append("必須項目がありません: {}".format(e))
        except (TypeError, AttributeError, ValueError, ZeroDivisionError, ET.ParseError) as e:
            page.problems.append("項目の形式が違います: {}".format(e))
        pages.append("\n".join(page.out))
        problems += [("{}ページ目: ".format(i) if detail else "") + p for p in page.problems]
    return pages, problems


def document(pages):
    r"""全ページをつないで1つの .tex にする。\PageEnd は、1ページに収まったかを調べるための記録。"""
    body = "\n\n\\newpage\n".join(
        "% ======== {0}ページ目 ========\n{1}\n\\PageEnd{{{0}}}".format(i, p)
        for i, p in enumerate(pages, 1))
    return PREAMBLE + "\\hypersetup{{pdftitle={{光学トピックス {:%Y/%m/%d}}}}}\n\n\\begin{{document}}\n{}\n\\end{{document}}\n".format(
        datetime.now(), body)


# ---------------------------------------------------------------- PDFにする


def find_lualatex():
    found = shutil.which("lualatex")
    if found:
        return found
    for pattern in (r"C:\texlive\*\bin\win*\lualatex.exe",
                    os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Programs\MiKTeX\miktex\bin\x64\lualatex.exe"),
                    r"C:\Program Files\MiKTeX\miktex\bin\x64\lualatex.exe"):
        hits = sorted(glob.glob(pattern))
        if hits:
            return hits[-1]
    return None


def compile_tex(source, folder, timeout=200):
    """folder で組み、(PDFの場所, 問題点)を返す。外部コマンドの実行は許さない。"""
    exe = find_lualatex()
    if not exe:
        raise TexError("LuaLaTeX(TeX Live)が見つかりません")
    with open(os.path.join(folder, "doc.tex"), "w", encoding="utf-8", newline="\n") as f:
        f.write(source)
    env = dict(os.environ, max_print_line="2000", PATH=os.path.dirname(exe) + os.pathsep + os.environ.get("PATH", ""))
    p = subprocess.Popen([exe, "-no-shell-escape", "-interaction=nonstopmode", "-halt-on-error", "doc.tex"],
                         cwd=folder, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, creationflags=NO_WINDOW)
    try:
        log = p.communicate(timeout=timeout)[0].decode("utf-8", "replace").replace("\r", "")
    except subprocess.TimeoutExpired:
        subprocess.run(["taskkill", "/T", "/F", "/PID", str(p.pid)], stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL, creationflags=NO_WINDOW)
        p.communicate()
        raise TexError("PDFを作る処理が{}秒で終わりませんでした".format(timeout))
    pdf = os.path.join(folder, "doc.pdf")
    if p.returncode != 0 or not os.path.exists(pdf):
        at = log.find("\n!")
        raise TexError("TeXのエラーでPDFを作れませんでした:\n" + (log[at:at + 700] if at >= 0 else log[-700:]).strip())
    problems, extra = [], 0
    for no, page, y in re.findall(r"OT-END (\d+) (\d+) (\d+)", log):
        over = int(page) - int(no) - extra
        if over > 0:
            extra += over
            problems.append("{}ページ目: 1ページに収まりません(約{}mmぶん多い)。文章を短くするか、件数を減らしてください".format(
                no, max(1, int(297 - 17 - int(y) / 65536.0 * 0.35146) + 1)))
    lost = sorted(set(re.findall(r"Missing character: There is no (\S+)", log)))
    if lost:
        problems.append("このフォントにない文字があります。別の書き方にしてください: " + " ".join(lost))
    return pdf, problems


def check_fit(pages):
    """1件分を実際に組んで、ページに収まるかなどの問題点を返す。TeXがなければ調べない。"""
    if not find_lualatex():
        return []
    with tempfile.TemporaryDirectory() as tmp:
        try:
            return compile_tex(document(pages), tmp)[1]
        except TexError as e:
            return [str(e)]


def write_document(pages, path):
    """path(.tex)と、同じ名前のPDFを保存する。PDFを作れなければ .tex だけ残して TexError を出す。"""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    source, pdf = document(pages), os.path.splitext(path)[0] + ".pdf"
    with open(path + ".tmp", "w", encoding="utf-8", newline="\n") as f:
        f.write(source)
    os.replace(path + ".tmp", path)
    with tempfile.TemporaryDirectory() as tmp:
        made, problems = compile_tex(source, tmp)
        try:
            shutil.copyfile(made, pdf + ".tmp")
            os.replace(pdf + ".tmp", pdf)
        except OSError as e:
            raise TexError("PDFを保存できませんでした。開いているPDFを閉じてください: {}".format(e))
    return pdf, problems


def pdf_images(pdf, folder, dpi=100):
    """PDFをページごとのPNGにする(TeX Liveに入っている pdftoppm を使う)。"""
    near = os.path.join(os.path.dirname(find_lualatex() or ""), "pdftoppm.exe")
    exe = near if os.path.exists(near) else shutil.which("pdftoppm")
    if not exe:
        raise TexError("PDFを画像にする pdftoppm が見つかりません")
    p = subprocess.run([exe, "-png", "-r", str(dpi), pdf, os.path.join(folder, "page")], stdin=subprocess.DEVNULL,
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120, creationflags=NO_WINDOW)
    if p.returncode != 0:
        raise TexError("PDFを画像にできませんでした: " + p.stdout.decode("utf-8", "replace")[-300:])
    return [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.startswith("page") and n.endswith(".png")]


def read_sources(path):
    """.tex の各件が扱う発表の原文URLを返す。"""
    with open(path, encoding="utf-8") as f:
        return [read_url(u) for u in re.findall(r"^\\SourceLink\{([^{}]*)\}", f.read(), re.M)]


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="content.json からTeX文書とPDFを作る")
    ap.add_argument("content")
    ap.add_argument("output")
    args = ap.parse_args()
    if not args.output.lower().endswith(".tex"):
        ap.error("出力ファイルは .tex にしてください")
    with open(args.content, encoding="utf-8") as f:
        content = json.load(f)
    made, bad = [], 0
    for i, d in enumerate(content["slides"], 1):
        pages, problems = make_pages(d)
        for p in problems:
            print("[{}件目 {}] {}".format(i, d.get("title", ""), p))
        bad += len(problems)
        made += pages
    if bad:
        print("{}か所を直してください。TeXは作成していません。".format(bad))
        return 1
    try:
        pdf, problems = write_document(made, args.output)
    except TexError as e:
        print("{}\n.tex だけ保存しました: {}".format(e, args.output))
        return 1
    for p in problems:
        print("注意: " + p)
    print("作成: {} と {} ({}ページ)".format(args.output, os.path.basename(pdf), len(made)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
