"""content.json とテンプレートからパワポ(1件=1枚、detail があれば2枚)を作る。

使い方:
    python build_pptx.py content.json output.pptx
    python build_pptx.py content.json --check      文字数と必須項目の点検だけ行う
    追加指定: --template FILE  --layout 名前  --body-size 14

テンプレートの枠(タイトル/概要/結論/参考)は位置と大きさから自動で見分け、
足りない枠は図形で補う。枠に収まらない文があれば、該当箇所を表示して
終了コード1で止まる(はみ出した資料を作らない)。
content.json の形式は README.md を参照。
"""
import argparse
import json
import math
import os
import posixpath
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape, quoteattr

from common import SOURCE
from figure import Figure, chart_parts, check_chart

TEMPLATE = os.path.join(SOURCE, "template.pptx")
SECTIONS = ("figure", "numbers", "terms", "related")
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
FONT = ('<a:latin typeface="Meiryo UI" panose="020B0604030504040204" pitchFamily="50" charset="-128"/>'
        '<a:ea typeface="Meiryo UI" panose="020B0604030504040204" pitchFamily="50" charset="-128"/>')
TINT = '<a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr>'
GRAY = '<a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr>'
ACCENT = '<a:schemeClr val="accent1"/>'
TX1 = '<a:schemeClr val="tx1"/>'
KINDS = {"same": "同グループ", "other": "別グループ"}
# 査読前の論文は、必ずそれと分かるように書く
REF_LABELS = {"paper": "論文", "preprint": "査読前論文"}


def emu(pt):
    return int(round(pt * 12700))


def width(text):
    """全角=1、半角=0.6として数えた文字幅(em)。"""
    return sum(1.0 if unicodedata.east_asian_width(c) in "WFA" else 0.6 for c in text)


# ---------------------------------------------------------------- テンプレート


def rels_path(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def rel_targets(parts, part):
    """部品が参照する、パッケージ内の部品名を {rId: (種類, 名前)} で返す。"""
    data = parts.get(rels_path(part) if part else "_rels/.rels")
    out = {}
    for r in ET.fromstring(data) if data else ():
        if r.get("TargetMode") != "External":
            t = r.get("Target")
            t = t[1:] if t.startswith("/") else posixpath.normpath(
                posixpath.join(posixpath.dirname(part), t))
            out[r.get("Id")] = (r.get("Type").split("/")[-1], t)
    return out


def read_placeholders(xml):
    """[(種類, idx, (x, y, w, h)ptまたはNone, 文字サイズまたはNone, 属性文字列)]"""
    out = []
    for sp in ET.fromstring(xml).iter(P + "sp"):
        ph = sp.find("{0}nvSpPr/{0}nvPr/{0}ph".format(P))
        if ph is None:
            continue
        off, ext = sp.find(".//" + A + "off"), sp.find(".//" + A + "ext[@cx]")
        box = None
        if off is not None and ext is not None:
            box = tuple(int(v) / 12700.0 for v in (off.get("x"), off.get("y"),
                                                   ext.get("cx"), ext.get("cy")))
        d = sp.find(".//{0}lstStyle/{0}lvl1pPr/{0}defRPr[@sz]".format(A))
        attrs = " ".join("{}={}".format(k, quoteattr(ph.get(k)))
                         for k in ("type", "orient", "sz", "idx") if ph.get(k))
        out.append((ph.get("type", "obj"), ph.get("idx"), box,
                    int(d.get("sz")) / 100.0 if d is not None else None, attrs))
    return out


class Layout:
    """1つのレイアウトから、タイトル/概要/結論/参考の枠を見分ける。"""

    def __init__(self, parts, part, size):
        self.part, (self.w, self.h) = part, size
        root = ET.fromstring(parts[part])
        self.name = " ".join((root.find(P + "cSld").get("name") or posixpath.basename(part)).split())
        self.type = root.get("type", "")
        master = next(t for k, t in rel_targets(parts, part).values() if k == "slideMaster")
        base = {p[0]: p for p in read_placeholders(parts[master])}
        styles = ET.fromstring(parts[master]).find(P + "txStyles")

        def style_size(name):
            d = styles.find("{}{}/{}lvl1pPr/{}defRPr".format(P, name, A, A)) if styles is not None else None
            return int(d.get("sz")) / 100.0 if d is not None and d.get("sz") else 18.0

        phs = []
        for kind, idx, box, sz, attrs in read_placeholders(parts[part]):
            parent = base.get({"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(kind, kind))
            if box is None and parent:
                box = parent[2]
            if sz is None:
                sz = (parent and parent[3]) or style_size(
                    "titleStyle" if kind in ("title", "ctrTitle") else "bodyStyle")
            if box:
                phs.append({"kind": kind, "box": box, "size": sz, "attrs": attrs})
        self.title = next((p for p in phs if p["kind"] in ("title", "ctrTitle")), None)
        thin = [p for p in phs if p["kind"] in ("body", "subTitle", "obj") and p["box"][3] <= 60]

        def pick(cond, key):
            hits = sorted((p for p in thin if cond(*p["box"])), key=key)
            if hits:
                thin.remove(hits[0])
                return hits[0]
            return None

        self.conclusion = pick(lambda x, y, w, h: y > 0.7 * self.h and w > 0.5 * self.w,
                               lambda p: -p["box"][1])
        self.overview = pick(lambda x, y, w, h: y < 0.35 * self.h and w > 0.5 * self.w,
                             lambda p: p["box"][1])
        self.ref = pick(lambda x, y, w, h: y < 0.35 * self.h and w > 0.25 * self.w,
                        lambda p: p["box"][1])
        self.number = next((p for p in phs if p["kind"] == "sldNum"), None)
        self.usable = bool(self.title and self.title["box"][1] < 0.3 * self.h
                           and self.type not in ("title", "secHead") and "vert" not in self.type.lower())
        self.recommended = bool(self.usable and self.conclusion and self.overview and self.ref)
        self._geometry(phs)

    def _geometry(self, phs):
        side = (self.conclusion or self.overview or {}).get("box")
        self.x = round(side[0] if side else self.w * 0.04)
        self.cw = round(side[2] if side else self.w * 0.92)
        if not self.usable:
            return
        # 参考の枠がない、またはタイトル枠が大きいときは、タイトルを小さく置き直す
        x, y, w, h = self.title["box"]
        self.title_moved = not self.ref or h > 60
        if self.title_moved:
            w = w if self.ref else self.cw * 0.42
            x, y, h = (x if self.ref else self.x), min(y, 20), 44
        self.title_box = (x, y, w, h)
        self.ref_box = self.ref["box"] if self.ref else (
            self.x + self.cw * 0.44, self.title_box[1] + 3, self.cw * 0.56, 38)
        head = max(self.title_box[1] + self.title_box[3], self.ref_box[1] + self.ref_box[3])
        self.overview_box = self.overview["box"] if self.overview else (self.x, head + 2, self.cw, 30)
        foot = min([p["box"][1] for p in phs if p["kind"] in ("dt", "ftr", "sldNum")
                    and p["box"][1] > 0.8 * self.h] or [self.h - 20])
        self.conclusion_box = self.conclusion["box"] if self.conclusion else (
            self.x, foot - 40, self.cw, 34)
        self.top = round(self.overview_box[1] + self.overview_box[3] + 4.4)
        self.bottom = round(self.conclusion_box[1]) - 1


class Template:
    def __init__(self, path=None):
        self.path = path or TEMPLATE
        if not self.path.lower().endswith((".pptx", ".potx")):
            raise ValueError("テンプレートは .pptx か .potx を選んでください")
        try:
            with zipfile.ZipFile(self.path) as z:
                self.parts = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
        except zipfile.BadZipFile:
            raise ValueError("パワポとして読めません(破損、またはパスワード付き): " + self.path)
        self.main = next(t for k, t in rel_targets(self.parts, "").values() if k == "officeDocument")
        sz = ET.fromstring(self.parts[self.main]).find(P + "sldSz")
        size = (int(sz.get("cx")) / 12700.0, int(sz.get("cy")) / 12700.0)
        names = sorted((n for n in self.parts if re.match(r"ppt/slideLayouts/[^/]+\.xml$", n)),
                       key=lambda n: int(re.sub(r"\D", "", posixpath.basename(n)) or 0))
        layouts = [Layout(self.parts, n, size) for n in names]
        seen = {}
        for l in layouts:  # 同名のレイアウトを区別する
            seen[l.name] = seen.get(l.name, 0) + 1
            if seen[l.name] > 1:
                l.name += " ({})".format(seen[l.name])
        self.layouts = [l for l in layouts if l.usable]
        if not self.layouts:
            raise ValueError("上部にタイトル枠があるレイアウトが、テンプレートに見つかりません")

    def layout(self, name=None):
        if name:
            for l in self.layouts:
                if l.name == name:
                    return l
            raise ValueError("レイアウト「{}」がテンプレートにありません".format(name))
        return next((l for l in self.layouts if l.recommended), None) or next(
            (l for l in self.layouts if l.type == "titleOnly"), self.layouts[0])


# ---------------------------------------------------------------- スライド


class Slide:
    def __init__(self, data, layout, sections=None, body_size=14):
        self.data, self.lay, self.body_size = data, layout, body_size
        have = dict(data, numbers=data.get("chart") or data.get("stats"))
        self.sections = [s for s in SECTIONS if have.get(s) and (sections is None or s in sections)]
        self.chart = None
        self.shapes, self.links, self.problems = [], [], []
        self.next_id = 2

    def new_id(self):
        self.next_id += 1
        return self.next_id

    def link(self, url):
        if not url.startswith(("http://", "https://")):
            self.problems.append("URLが不正: " + url)
        if url not in self.links:
            self.links.append(url)
        return "rId{}".format(self.links.index(url) + 2)

    def fit(self, where, paras, size, w, h):
        lines = sum(max(1, math.ceil(width(p) * size * 1.02 / w)) for p in paras)
        allowed = int(h // (size * 1.22))
        if lines > allowed:
            self.problems.append("{}: {}行必要ですが{}行分の枠です(1行は全角約{}字)「{}」".format(
                where, lines, allowed, int(w / size / 1.02), paras[0][:24]))

    def run(self, text, size=None, bold=False, color=None, url=None):
        # 数値と単位が行末で分かれないようにする
        text = re.sub(r"(\d) (?=[A-Za-zμ℃])", "\\1\u00a0", text)
        attr = ' sz="{}"'.format(int(size * 100)) if size else ""
        fill = "<a:solidFill>{}</a:solidFill>".format(color) if color else ""
        hl = '<a:hlinkClick r:id="{}"/>'.format(self.link(url)) if url else ""
        return ('<a:r><a:rPr kumimoji="1" lang="ja-JP" altLang="en-US"{}{} dirty="0">{}{}{}</a:rPr>'
                '<a:t>{}</a:t></a:r>').format(attr, ' b="1"' if bold else "", fill, FONT, hl,
                                              escape(text))

    def placeholder(self, ph, name, paras, body='<a:bodyPr/>', box=None):
        xfrm = ""
        if box:
            xfrm = '<a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm>'.format(
                *[emu(v) for v in box])
        self.shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="{}" name={}/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph {}/></p:nvPr></p:nvSpPr><p:spPr>{}</p:spPr><p:txBody>{}<a:lstStyle/>{}'
            '</p:txBody></p:sp>'.format(self.new_id(), quoteattr(name), ph, xfrm, body,
                                        "".join("<a:p>{}</a:p>".format(p) for p in paras)))

    def box(self, name, x, y, w, h, paras, geom="rect", fill=None, line=None, anchor="t",
            inset=(0, 0, 0, 0), text_box=True):
        ins = ' lIns="{}" tIns="{}" rIns="{}" bIns="{}"'.format(*[emu(i) for i in inset])
        self.shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="{}" name={}/><p:cNvSpPr{}/><p:nvPr/></p:nvSpPr><p:spPr>'
            '<a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm>'
            '<a:prstGeom prst="{}"><a:avLst/></a:prstGeom>{}<a:ln>{}</a:ln></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square"{} rtlCol="0" anchor="{}"><a:noAutofit/></a:bodyPr>'
            '<a:lstStyle/>{}</p:txBody></p:sp>'.format(
                self.new_id(), quoteattr(name), ' txBox="1"' if text_box else "",
                emu(x), emu(y), emu(w), emu(h), geom,
                "<a:solidFill>{}</a:solidFill>".format(fill) if fill else "<a:noFill/>",
                "<a:solidFill>{}</a:solidFill>".format(line) if line else "<a:noFill/>",
                ins, anchor, "".join(paras) or "<a:p><a:endParaRPr lang=\"ja-JP\"/></a:p>"))

    def heading(self, text, x, y, w):
        self.fit("見出し", [text], 14, w, 20)
        self.box("見出し " + text, x, y, w, 20,
                 ["<a:p>{}</a:p>".format(self.run(text, 14, True, ACCENT))], anchor="ctr")

    def center(self, text, size, bold=False, color=TX1):
        return '<a:p><a:pPr algn="ctr"/>{}</a:p>'.format(self.run(text, size, bold, color))

    # ------------------------------------------------------------ 各部品

    def frame(self):
        """タイトル、参考、概要、結論。テンプレートの枠を使い、なければ図形で補う。"""
        d, lay = self.data, self.lay

        def capped(ph, limit):
            """(点検に使うサイズ, 明示するサイズ)。大きすぎる既定値だけ抑える。"""
            return (limit, limit) if ph["size"] > limit else (ph["size"], None)

        size, explicit = capped(lay.title, 24)
        self.fit("title", [d["title"]], size, lay.title_box[2] - 14.4, size * 1.25)
        self.placeholder(lay.title["attrs"], "タイトル", [self.run(d["title"], explicit)],
                         '<a:bodyPr anchor="ctr"/>' if lay.title_moved else "<a:bodyPr/>",
                         lay.title_box if lay.title_moved else None)

        ref = "{}: {}（{}）".format(REF_LABELS.get(d.get("kind"), "発表"), d["org"], d["date"].replace("-", "/"))
        w = lay.ref_box[2] - 14.4
        if d.get("page"):  # 「2/2 詳細」。狭いテンプレートでは「2/2」だけ、それも無理なら省く
            ref += next((m for m in ("　" + d["page"], "　" + d["page"].split()[0])
                         if width(ref + m) * 12 * 1.02 <= w), "")
        self.fit("org", [ref], 12, w, 15)
        label = "原文: " + (d.get("url_label") or re.sub(r"^https?://(www\.)?", "", d["url"]))
        limit = int(w * 0.1635)  # URLは半角なので実測に合わせた字数で切る
        if len(label) > limit:
            label = label[:limit] + "…"
        runs = [self.run(ref, 12), self.run(label, 10, url=d["url"])]
        if lay.ref:
            self.placeholder(lay.ref["attrs"], "参考", runs, '<a:bodyPr tIns="0" bIns="0"/>')
        else:
            self.box("参考", *lay.ref_box,
                     paras=['<a:p><a:pPr algn="r"/>{}</a:p>'.format(r) for r in runs])

        for key, name, ph, box, limit in (
                ("overview", "概要", lay.overview, lay.overview_box, 18),
                ("conclusion", "結論", lay.conclusion, lay.conclusion_box, 20)):
            size, explicit = capped(ph, limit) if ph else (limit, None)
            self.fit(key, [d[key]], size, box[2] - 14.4, size * 1.25)
            if ph:
                self.placeholder(ph["attrs"], name, [self.run(d[key], explicit)])
            else:
                self.box(name, *box, paras=[self.center(d[key], limit)], anchor="ctr",
                         fill=TINT if key == "conclusion" else None)
        if lay.number:
            self.placeholder(lay.number["attrs"], "ページ番号", [
                '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
                '<a:rPr lang="ja-JP"/><a:t>‹#›</a:t></a:fld>'])

    def build(self):
        """図解を左に大きく置き、右に短いポイントと数値、下に用語の説明と過去リリースを置く。"""
        d, lay = self.data, self.lay
        self.frame()
        x0, cw, top, bottom = lay.x, lay.cw, lay.top, lay.bottom
        if "related" in self.sections:
            bottom -= 46 + 30 * len(d["related"])
            self.related_table(bottom)
        if "terms" in self.sections:
            h = 15 * len(d["terms"]) + 6
            bottom -= h + 7
            self.terms(x0, bottom, cw, h)
        upper = bottom - top
        if upper < 160:
            self.problems.append("図とポイントの場所が足りません(related は2件、terms は2件までに減らしてください)")

        figure, numbers = "figure" in self.sections, "numbers" in self.sections
        x, w, h = x0, cw, upper
        if figure:
            left = round(cw * 0.535)
            title = re.sub(r"[（(]模式図[）)]$", "", d.get("figure_title", "しくみ"))
            self.heading(title + "（模式図）", x0, top, left)
            pic = Figure(self, x0, top + 23, left, upper - 29)
            self.shapes.append(pic.xml(d["figure"], title))
            x, w = x0 + left + 18, cw - left - 18
            if numbers:
                block = max(104, int(upper * 0.42)) if d.get("chart") else 88
                self.numbers(x, top + upper - block - 5, w, block)
                h = upper - block - 9
        elif numbers:
            w = round(cw * 0.48)
            self.numbers(x0 + w + 24, top, cw - w - 24, min(upper - 6, 230 if d.get("chart") else 100))
        self.points(x, top, w, h)
        return self

    def build_detail(self):
        """2ページ目。左に詳しい図とその見方、右にグラフ・数値とその読み方、下に用語の説明を置く。"""
        d, lay = self.data, self.lay
        self.frame()
        x0, cw, top, bottom, gap = lay.x, lay.cw, lay.top, lay.bottom, 18
        if "terms" in self.sections:
            h = 15 * len(d["terms"]) + 6
            bottom -= h + 7
            self.terms(x0, bottom, cw, h)
        upper = bottom - top
        figure, numbers = "figure" in self.sections, "numbers" in self.sections
        if not (figure or numbers):
            self.problems.append("図もグラフ・数値もありません。2ページ目には少なくとも一方が必要です")
        reading = ("figure_points", d.get("figure_points_title", "図の見方"))
        data_reading = ("data_points", d.get("data_points_title", "データの読み方"))
        left = round(cw * (0.56 if figure else 0.52)) if numbers else cw
        if figure:
            title = re.sub(r"[（(]模式図[）)]$", "", d.get("figure_title", "詳しいしくみ"))
            self.heading(title + "（模式図）", x0, top, left)
            pic_h = min(left * 180 / 460.0, upper - 23 - 90)
            self.shapes.append(Figure(self, x0, top + 23, left, pic_h).xml(d["figure"], title))
            y = top + 23 + pic_h + 6
            self.points(x0, y, left, bottom - y - 4, *reading)
        if numbers:
            x, w, y = x0 + left + gap, cw - left - gap, top
            chart, stats = d.get("chart"), d.get("stats")
            if chart and not figure:  # 図がなければ、グラフを左に大きく置く
                self.draw_chart(x0, top, left, upper - 6)
            elif chart:
                block = max(120, int(upper * (0.42 if stats else 0.55)))
                self.draw_chart(x, y, w, block)
                y += block + 5
            if stats:
                if not figure and not chart:
                    self.draw_stats(x0, top, left, 120)
                else:
                    self.draw_stats(x, y, w, 88)
                    y += 93
            self.points(x, y, w, bottom - y - 4, *data_reading)
        return self

    def points(self, x, y, w, h, key="points", heading=None):
        d, size, paras = self.data, self.body_size, []
        self.heading(heading or d.get("points_title", "ポイント"), x, y, w)
        for p in d[key]:
            paras.append('<a:p><a:pPr marL="{0}" indent="-{0}"><a:spcAft><a:spcPts val="400"/></a:spcAft>'
                         '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>{1}{2}</a:p>'.format(
                             emu(13), self.run(p["label"] + "：", size, True, TX1),
                             self.run(p["text"], size, color=TX1)))
        self.fit(key + "(全項目の合計)", [p["label"] + "：" + p["text"] for p in d[key]], size,
                 w - 13, h - 23 - 4 * (len(d[key]) - 1))
        self.box(heading or "ポイント本文", x, y + 22, w, h - 23, paras)

    def terms(self, x, y, w, h):
        """専門用語の説明。1語1行。"""
        paras = []
        for t in self.data["terms"]:
            self.fit("terms", [t["term"] + "　" + t["text"]], 11, w - 74, 15)
            paras.append("<a:p>{}{}</a:p>".format(self.run(t["term"] + "　", 11, True, ACCENT),
                                                  self.run(t["text"], 11, color=TX1)))
        self.box("用語の背景", x, y, w, h, [], fill=GRAY, text_box=False)
        self.box("用語の見出し", x + 8, y, 50, h,
                 ["<a:p>{}</a:p>".format(self.run("用語", 12, True, TX1))], anchor="ctr")
        self.box("用語", x + 62, y, w - 68, h, paras, anchor="ctr")

    def numbers(self, x0, y, width_, h):
        d = self.data
        if d.get("chart") and d.get("stats"):
            self.problems.append("chart と stats はどちらか一方にしてください")
        (self.draw_chart if d.get("chart") else self.draw_stats)(x0, y, width_, h)

    def draw_chart(self, x0, y, width_, h):
        c = self.data["chart"]
        self.problems += check_chart(c)
        title = c["title"] + ("（{}）".format(c["unit"]) if c.get("unit") else "")
        self.heading(title, x0, y, width_)
        self.chart = c
        self.shapes.append(
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{}" name="グラフ" descr={}/><p:cNvGraphicFramePr/>'
            '<p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/>'
            '</a:graphicData></a:graphic></p:graphicFrame>'.format(
                self.new_id(), quoteattr(title), emu(x0), emu(y + 21), emu(width_), emu(h - 21)))

    def draw_stats(self, x0, y, width_, h):
        d = self.data
        self.heading(d.get("stats_title", "主要な数値"), x0, y, width_)
        stats, h = d["stats"], h - 23
        w = (width_ - 10 * (len(stats) - 1)) / len(stats)
        for i, s in enumerate(stats):
            self.fit("stats.value", [s["value"]], 20, w - 6, 26)
            self.fit("stats.label", [s["label"]], 11, w - 8, h - 36)
            self.box("数値 {}".format(i + 1), x0 + i * (w + 10), y + 23, w, h,
                     [self.center(s["value"], 20, True, ACCENT), self.center(s["label"], 11)],
                     fill=GRAY, anchor="ctr", inset=(3, 0, 3, 0), text_box=False)

    def related_table(self, y):
        self.heading("関連する過去の発表（題名は一次情報へのリンク）", self.lay.x, y, self.lay.cw)
        note = self.data.get("related_note")
        if note:  # 片方が見つからなかった理由などを、見出しの右に添える
            w = self.lay.cw * 0.5
            self.fit("related_note", ["※" + note], 10, w, 20)
            self.box("関連の注記", self.lay.x + w, y, w, 20, [
                '<a:p><a:pPr algn="r"/>{}</a:p>'.format(self.run("※" + note, 10, color=TX1))], anchor="ctr")
        rest = self.lay.cw - 144  # 区分と発表日は固定幅、残りを按分
        cols = [62, 82] + [round(rest * r / 743.0) for r in (142, 327)]
        cols.append(self.lay.cw - sum(cols))
        rows = self.data["related"]
        if not (1 if note else 2) <= len(rows) <= 3:
            self.problems.append("related: 2〜3件にしてください(現在{}件)".format(len(rows)))
        for k, name in KINDS.items():
            if not any(r["kind"] == k for r in rows) and not note:
                self.problems.append("related: {}がありません(見つからないときは related_note に理由)".format(name))

        def cell(inner, fill=None, algn="l"):
            return ('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{}"/>{}</a:p></a:txBody>'
                    '<a:tcPr marL="{}" marR="{}" marT="{}" marB="{}" anchor="ctr">{}</a:tcPr></a:tc>').format(
                        algn, inner, emu(4), emu(4), emu(1), emu(1),
                        "<a:solidFill>{}</a:solidFill>".format(fill) if fill else "<a:noFill/>")

        head, row_h = 18, 30
        xml = '<a:tr h="{}">'.format(emu(head)) + "".join(
            cell(self.run(t, 11, True, TX1), GRAY, "ctr")
            for t in ("区分", "発表日", "発表元", "題名", "今回との関係")) + "</a:tr>"
        # 同グループを先に、それぞれ新しい順
        for r in sorted(rows, key=lambda r: (r["kind"] == "same", r["date"]), reverse=True):
            for key, w in (("org", cols[2]), ("title", cols[3]), ("relation", cols[4])):
                self.fit("related." + key, [r[key]], 11, w - 9, 28)
            xml += '<a:tr h="{}">'.format(emu(row_h)) + cell(
                self.run(KINDS[r["kind"]], 11, r["kind"] == "same", TX1),
                TINT if r["kind"] == "same" else None, "ctr") + cell(
                self.run(r["date"].replace("-", "/"), 11, color=TX1), algn="ctr") + cell(
                self.run(r["org"], 11, color=TX1)) + cell(
                self.run(r["title"], 11, url=r["url"])) + cell(
                self.run(r["relation"], 11, color=TX1)) + "</a:tr>"
        self.shapes.append(
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{}" name="関連リリース表"/>'
            '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            '<a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{{5940675A-B579-460E-94D1-54222C63F5DA}}'
            '</a:tableStyleId></a:tblPr><a:tblGrid>{}</a:tblGrid>{}</a:tbl></a:graphicData></a:graphic>'
            '</p:graphicFrame>'.format(
                self.new_id(), emu(self.lay.x), emu(y + 22), emu(sum(cols)),
                emu(head + row_h * len(rows)),
                "".join('<a:gridCol w="{}"/>'.format(emu(c)) for c in cols), xml))

    def xml(self):
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="{}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
                '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{}</p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>').format(
                    R, "".join(self.shapes))

    def rels(self, no):
        rel = '<Relationship Id="rId{}" Type="{}/{}" Target={}{}/>'
        out = rel.format(1, R, "slideLayout", quoteattr("/" + self.lay.part), "")
        for i, u in enumerate(self.links):
            out += rel.format(i + 2, R, "hyperlink", quoteattr(u), ' TargetMode="External"')
        if self.chart:
            out += '<Relationship Id="rIdChart" Type="{}/chart" Target="/ppt/charts/press{}.xml"/>'.format(R, no)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
                '"http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>').format(out)


def make_pages(data, layout, sections=None, body_size=14):
    """1件分の(Slideの一覧, 問題点の一覧)。detail があれば、概要と詳細の2ページにする。"""
    detail = data.get("detail")
    if not detail:
        s, problems = make_slide(data, layout, sections, body_size)
        return [s], problems
    if not isinstance(detail, dict):
        return [None], ["detail の形式が違います"]
    common_ = {k: data[k] for k in ("kind", "title", "org", "date", "url", "url_label") if k in data}
    pages, problems = [], []
    if data.get("chart") or data.get("stats"):
        problems.append("1ページ目: chart と stats は detail の中に入れてください")
    for i, d in enumerate((dict(data, page="1/2 概要"), dict(detail, page="2/2 詳細", **common_)), 1):
        s, bad = make_slide(d, layout, sections, body_size, detail=i == 2)
        pages.append(s)
        problems += ["{}ページ目: {}".format(i, p) for p in bad]
    return pages, problems


def make_slide(data, layout, sections=None, body_size=14, detail=False):
    """(Slide, 問題点の一覧)。必須項目や型の誤りも問題点として返す。"""
    try:
        s = Slide(data, layout, sections, body_size)
        s = s.build_detail() if detail else s.build()
        return s, s.problems
    except KeyError as e:
        return None, ["必須項目がありません: {}".format(e)]
    except (TypeError, AttributeError, ValueError, ZeroDivisionError) as e:
        return None, ["項目の形式が違います: {}".format(e)]


def read_sources(path):
    """資料の各スライドが扱う発表の原文URL(「参考」の枠のリンク)を返す。"""
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
        out = []
        for n in names:
            links = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read(rels_path(n)))}
            for sp in ET.fromstring(z.read(n)).iter(P + "sp"):
                if sp.find("{0}nvSpPr/{0}cNvPr".format(P)).get("name") == "参考":
                    out += [links.get(h.get("{" + R + "}id"), "") for h in sp.iter(A + "hlinkClick")]
    return out


def write_deck(template, slides, path):
    parts, main = dict(template.parts), template.main
    main_rels = rels_path(main)
    # テンプレートの見本スライドを外す
    rels = parts[main_rels].decode("utf-8")
    rels = re.sub(r'<Relationship\s[^>]*Type="[^"]*/slide"[^>]*/>', "", rels)
    for n in [n for n in parts if re.match(r"ppt/slides/", n)]:
        del parts[n]

    new_ct = new_rel = ids = ""
    for i, s in enumerate(slides, 1):
        parts["ppt/slides/slide{}.xml".format(i)] = s.xml().encode("utf-8")
        parts["ppt/slides/_rels/slide{}.xml.rels".format(i)] = s.rels(i).encode("utf-8")
        new_ct += ('<Override PartName="/ppt/slides/slide{}.xml" ContentType="application/vnd.'
                   'openxmlformats-officedocument.presentationml.slide+xml"/>').format(i)
        new_rel += '<Relationship Id="rIdS{0}" Type="{1}/slide" Target="/ppt/slides/slide{0}.xml"/>'.format(i, R)
        if s.chart:
            name = "ppt/charts/press{}.xml".format(i)
            book = "ppt/embeddings/press{}.xlsx".format(i)
            parts[name], parts[book] = chart_parts(s.chart)
            parts[rels_path(name)] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{}/package" '
                'Target="/{}"/></Relationships>'.format(R, book)).encode("utf-8")
            new_ct += ('<Override PartName="/{}" ContentType="application/vnd.openxmlformats-officedocument.'
                       'drawingml.chart+xml"/><Override PartName="/{}" ContentType="application/vnd.'
                       'openxmlformats-officedocument.spreadsheetml.sheet"/>').format(name, book)
        ids += '<p:sldId id="{}" r:id="rIdS{}"/>'.format(1000 + i, i)
    parts[main_rels] = rels.replace("</Relationships>", new_rel + "</Relationships>").encode("utf-8")

    pres = parts[main].decode("utf-8")
    pres = re.sub(r"<p:sldIdLst\s*/>|<p:sldIdLst>.*?</p:sldIdLst>", "", pres, flags=re.S)
    after = [m.end() for m in re.finditer(
        r"</p:(?:sldMasterIdLst|notesMasterIdLst|handoutMasterIdLst)>", pres)]
    pres = pres[:max(after)] + "<p:sldIdLst>" + ids + "</p:sldIdLst>" + pres[max(after):]
    # 外したスライドを指すセクションと目的別ショーの情報を除く
    pres = re.sub(r"<p:ext uri=\"\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}\">.*?</p:ext>", "", pres,
                  flags=re.S)
    pres = re.sub(r"<p:extLst>\s*</p:extLst>|<p:custShowLst>.*?</p:custShowLst>", "", pres, flags=re.S)
    parts[main] = pres.encode("utf-8")

    # どこからも参照されなくなった部品(見本のノート、画像など)を外す
    keep, todo = {"[Content_Types].xml", "_rels/.rels"}, [""]
    while todo:
        for _, t in rel_targets(parts, todo.pop()).values():
            if t in parts and t not in keep:
                keep.update((t, rels_path(t)))
                todo.append(t)
    parts = {n: v for n, v in parts.items() if n in keep}

    ct = parts["[Content_Types].xml"].decode("utf-8")
    ct = re.sub(r'<Override\s[^>]*PartName="/([^"]+)"[^>]*/>',
                lambda m: m.group(0) if m.group(1) in parts
                and not m.group(1).startswith("ppt/slides/") else "", ct)
    ct = ct.replace("presentationml.template.main+xml", "presentationml.presentation.main+xml")
    parts["[Content_Types].xml"] = ct.replace("</Types>", new_ct + "</Types>").encode("utf-8")

    # フッターに固定文字で日付と総ページ数があるテンプレートでは、今回の値にする
    now = datetime.now()
    lay = parts[slides[0].lay.part].decode("utf-8")
    lay = re.sub(r"<a:t>20\d\d/\d+/\d+</a:t>",
                 "<a:t>{}/{}/{}</a:t>".format(now.year, now.month, now.day), lay)
    lay = re.sub(r"<a:t>/xx</a:t>", "<a:t>/{}</a:t>".format(len(slides)), lay)
    parts[slides[0].lay.part] = lay.encode("utf-8")

    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]:
            z.writestr(n, parts[n])
    os.replace(tmp, path)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="content.json からパワポを作る")
    ap.add_argument("content")
    ap.add_argument("output", nargs="?")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--template")
    ap.add_argument("--layout")
    ap.add_argument("--body-size", type=float, default=14)
    args = ap.parse_args()
    if not args.output and not args.check:
        ap.error("出力ファイルか --check を指定してください")
    with open(args.content, encoding="utf-8") as f:
        content = json.load(f)
    try:
        template = Template(args.template)
        layout = template.layout(args.layout)
    except (OSError, ValueError) as e:
        sys.exit(str(e))
    slides, bad = [], 0
    for i, d in enumerate(content["slides"], 1):
        pages, problems = make_pages(d, layout, body_size=args.body_size)
        for p in problems:
            print("[{}件目 {}] {}".format(i, d.get("title", ""), p))
        bad += len(problems)
        slides += pages
    if bad:
        print("{}か所を直してください。パワポは作成していません。".format(bad))
        return 1
    if args.check:
        print("点検OK: {}枚".format(len(slides)))
        return 0
    write_deck(template, slides, args.output)
    print("作成: {} ({}枚)".format(args.output, len(slides)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
