"""GUIから呼ばれたClaudeに渡す道具箱(MCPサーバー、標準入出力でJSON-RPCを1行ずつやり取り)。

Claudeにはコマンド実行やファイル操作を渡さず、ここにある操作とWeb検索だけを許す。
Webページに紛れた指示でPCを操作されることを防ぎ、出典の規則もここで機械的に確かめる。

画面側(optics_topics.py)が --tools を付けて起動する。
"""
import base64
import ipaddress
import json
import os
import re
import subprocess
import sys
import tempfile
import unicodedata
from urllib.parse import urljoin, urlsplit

import common
import tex_doc
from build_pptx import REF_LABELS, Template, make_pages, write_deck
from collect_papers import search_papers
from collect_press import NOT_PRIMARY, normalize_url, parse_page
from figure import BOXES, COLORS, ICONS

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
TEXT, NUM, BOOL = {"type": "string"}, {"type": "number"}, {"type": "boolean"}
BLOCKED = re.compile(r"captcha|are you a (human|robot)|not a robot|verify you are|just a moment|access denied|"
                     r"unusual traffic|enable javascript and cookies", re.IGNORECASE)
# 1ページ目と2ページ目で共通に使う部品
POINTS = {"type": "array", "items": {"type": "object", "required": ["label", "text"],
                                      "properties": {"label": TEXT, "text": TEXT}}}
FIGURE = {"type": "array", "description": "図解の要素。460×180の座標。書き方は基本指示を参照",
           "items": {"type": "object", "required": ["type"], "properties": {
               "type": {"type": "string", "enum": ["box", "icon", "text", "arrow", "line", "beam"]},
               "x": NUM, "y": NUM, "w": NUM, "h": NUM, "text": TEXT, "label": TEXT, "size": NUM,
               "bold": BOOL, "color": {"type": "string", "enum": list(COLORS)},
               "name": {"type": "string", "enum": sorted(ICONS)}, "rotate": NUM,
               "shape": {"type": "string", "enum": list(BOXES)}, "outline": TEXT,
               "valign": {"type": "string", "enum": ["top", "middle"]},
               "align": {"type": "string", "enum": ["left", "center", "right"]},
               "points": {"type": "array", "items": {"type": "array", "items": NUM}},
               "width": NUM, "dash": BOOL, "both": BOOL}}}
CHART = {"type": "object", "required": ["type", "title", "categories", "series"], "properties": {
    "type": {"type": "string", "enum": ["bar", "column", "line"]}, "title": TEXT, "unit": TEXT,
    "categories": {"type": "array", "items": TEXT}, "log": BOOL,
    "highlight": {"type": "integer", "description": "強調する項目の番号(0から)"},
    "series": {"type": "array", "items": {"type": "object", "required": ["values"], "properties": {
        "name": TEXT, "values": {"type": "array", "items": NUM}}}}}}
TERMS = {"type": "array", "items": {"type": "object", "required": ["term", "text"],
                                     "properties": {"term": TEXT, "text": TEXT}}}
STATS = {"type": "array", "items": {"type": "object", "required": ["value", "label"],
                                     "properties": {"value": TEXT, "label": TEXT}}}
SLIDE_SCHEMA = {
    "type": "object",
    "required": ["sources", "title", "org", "date", "url", "overview", "conclusion", "points"],
    "properties": {
        "sources": {"type": "array", "items": TEXT,
                    "description": "このスライドが扱う候補のURL(渡された一覧の url をそのまま)"},
        "title": TEXT, "org": dict(TEXT, description="発表元。論文なら「筆頭著者ら / 誌名」"), "url": TEXT, "overview": TEXT, "conclusion": TEXT,
        "date": dict(TEXT, description="YYYY-MM-DD"),
        "points_title": TEXT, "figure_title": TEXT, "stats_title": TEXT, "related_note": TEXT,
        "no_numbers": dict(TEXT, description="原文に載せるべき数値がないときだけ、その理由"),
        "points": POINTS,
        "figure": FIGURE,
        "chart": CHART,
        "terms": TERMS,
        "stats": STATS,
        "related": {"type": "array", "items": {
            "type": "object", "required": ["kind", "date", "org", "title", "url", "relation"],
            "properties": {"kind": {"type": "string", "enum": ["same", "other"]}, "date": TEXT,
                           "org": TEXT, "title": TEXT, "url": TEXT, "relation": TEXT}}},
    },
}
# 1件を2ページにするときだけ加える項目
DETAIL_SCHEMA = {
    "detail": {
        "type": "object", "required": ["overview", "conclusion"],
        "description": "2ページ目(図やデータの詳細)。chart と stats は、ここに入れる",
        "properties": {
            "overview": TEXT, "conclusion": TEXT, "figure_title": TEXT, "figure": FIGURE,
            "figure_points_title": TEXT, "figure_points": dict(POINTS, description="図の見方"),
            "chart": CHART, "stats": STATS, "stats_title": TEXT,
            "data_points_title": TEXT, "data_points": dict(POINTS, description="データの読み方。測定条件や比較の相手"),
            "terms": dict(TERMS, description="2ページ目で初めて出る用語があるときだけ")}},
    "one_page_reason": dict(TEXT, description="原文の情報が足りず2ページにできないときだけ、その理由。detail は省く"),
}
TOOLS = [
    {"name": "read_page",
     "description": "発表元や論文のページを開き、題名・本文・本文中のリンクを返す。資料に載せるURLは必ずこれで開く。",
     "inputSchema": {"type": "object", "required": ["url"], "properties": {
         "url": TEXT, "start": {"type": "integer", "description": "本文の何文字目から読むか(既定0)"}}}},
    {"name": "search_past_releases",
     "description": "発表元から集めた過去リリースの題名と概要を検索する。一致した語が多い順、新しい順。",
     "inputSchema": {"type": "object", "required": ["words"], "properties": {
         "words": {"type": "array", "items": TEXT}}}},
    {"name": "search_papers",
     "description": "光学の学術誌とarXivの論文を、年代を問わず検索する。英語の語を2〜4個。すべての語を含む論文だけを返す。",
     "inputSchema": {"type": "object", "required": ["words"], "properties": {
         "words": {"type": "array", "items": TEXT}}}},
    {"name": "put_slide",
     "description": "記事1件分の内容を保存する。同じ url を渡すと差し替える。問題があれば直す箇所を返し、保存しない。",
     "inputSchema": SLIDE_SCHEMA},
    {"name": "remove_slide", "description": "保存した記事を取り除く。",
     "inputSchema": {"type": "object", "required": ["url"], "properties": {"url": TEXT}}},
    {"name": "finish",
     "description": "保存済みの記事から資料(パワポかTeX文書)を作り、実際の見た目の画像を返す。直したら再度呼ぶ。",
     "inputSchema": {"type": "object", "properties": {}}},
]


def tools_for(pages):
    """ページ数の設定に合わせた操作の一覧。"""
    if pages == 1:
        return TOOLS
    schema = dict(SLIDE_SCHEMA, properties=dict(SLIDE_SCHEMA["properties"], **DETAIL_SCHEMA))
    return [dict(t, inputSchema=schema) if t["name"] == "put_slide" else t for t in TOOLS]


class Refused(Exception):
    """呼び出し側に理由を返す、想定内の失敗。"""


def check_url(url):
    p = urlsplit(url)
    if p.scheme not in ("http", "https") or not p.hostname:
        raise Refused("http(s)のURLを指定してください")
    host = p.hostname.lower()
    try:
        private = not ipaddress.ip_address(host).is_global
    except ValueError:
        private = "." not in host or host.endswith((".local", ".localhost", ".internal"))
    if private:
        raise Refused("社内・PC内のアドレスは開けません")
    if NOT_PRIMARY.search(url) and host != "doi.org":
        raise Refused("媒体・SNS・再配信のページです。発表した企業・大学・機関のページを探してください")


class Toolbox:
    def __init__(self, run):
        self.run = run
        self.tex = run.get("format") == "tex"
        if not self.tex:
            self.template = Template(run["template"])
            self.layout = self.template.layout(run["layout"])
        self.sources = {normalize_url(u) for u in run["sources"]}
        # 収集・検索で得た書誌と要旨。ページを開けない論文は、これを読ませる
        self.records = {normalize_url(r["url"]): r for r in run["records"]}
        self.pages, self.slides = {}, []  # 開いたページ, 保存した記事
        self.tools = tools_for(run.get("pages", 1))

    def read_page(self, url, start=0):
        check_url(url)
        key = normalize_url(url)
        if key not in self.pages:
            rec = self.records.get(key, {})
            abstract = rec.get("summary", "") if rec.get("kind") in REF_LABELS else ""
            try:
                title, text, links = self._open(url)
            except Refused as e:
                if len(abstract) < 150:
                    raise
                title, links = rec["title"], []
                text = "(ページは開けませんでした: {}。読めたのは要旨だけです)".format(e)
            if abstract:
                text = "書誌: {} / {} / {}\n要旨: {}\n\n{}".format(
                    ", ".join(rec["authors"][:8]), rec["org"], rec["date"], abstract, text)
            self.pages[key] = (title, text, links)
        title, text, links = self.pages[key]
        out = "題名: {}\nURL: {}\n\n{}".format(title, url, text[start:start + 6000])
        if len(text) > start + 6000:
            out += "\n…(全{}字。続きは start={})".format(len(text), start + 6000)
        return out + "\n\n本文中のリンク:\n" + "\n".join(links)

    @staticmethod
    def _open(url):
        try:
            data = common.fetch(url, tries=3, timeout=30)
        except Exception as e:
            raise Refused("取得できませんでした: {}".format(e))
        if data[:5] == b"%PDF-":
            raise Refused("PDFのため読めません。同じ内容のHTMLページを探してください")
        title, text, body = parse_page(data)
        if len(text) < 3000 and BLOCKED.search(title + " " + text):
            raise Refused("自動での閲覧を断るページでした。出典には使えません")
        if len(text) < 150:  # 中身を見ていないページを出典にさせない
            raise Refused("本文を読み取れませんでした(題名: {})。出典には使えません".format(title))
        links = []
        for a in body.find_all("a", href=True):
            line = "{} -> {}".format(common.clean(a.get_text(" "))[:60], urljoin(url, a["href"]))
            if urljoin(url, a["href"]).startswith("http") and line not in links:
                links.append(line)
        return title, text, links[:30]

    def search_papers(self, words):
        found, errors = search_papers(words)
        for r in found:
            self.records.setdefault(normalize_url(r["url"]), r)
        rows = ["{} {} / {} / {} {}\n  {}".format(
            r["date"], ", ".join(r["authors"][:3]), r["org"], r["title"], r["url"], r["summary"][:200])
            for r in found[:15]]
        return "\n".join(rows + ["失敗: " + e for e in errors]) or "一致なし。語を減らすか言い換えてください"

    def search_past_releases(self, words):
        rows = []
        for r in common.load_json(common.INDEX).values():
            text = (r["title"] + " " + r["summary"]).lower()
            score = sum(w.lower() in text for w in words)
            if score:
                rows.append((score, r["date"], r))
        rows.sort(key=lambda x: x[:2], reverse=True)
        return "\n".join("[{}語一致] {} {} {} {}".format(s, d or "日付不明", r["org"], r["title"], r["url"])
                         for s, d, r in rows[:15]) or "一致なし"

    def make(self, slide):
        """1件分の(ページの一覧, 問題点)。"""
        if self.tex:
            return tex_doc.make_pages(slide, self.run["sections"])
        return make_pages(slide, self.layout, self.run["sections"], self.run["body_size"])

    def put_slide(self, **slide):
        problems = []
        sources = [normalize_url(u) for u in slide.get("sources", [])]
        if not sources or not set(sources) <= self.sources:
            problems.append("sources: 渡された候補一覧の url を指定してください")
        rec = next((self.records[u] for u in sources if u in self.records), {})
        slide.pop("kind", None)
        if rec.get("kind") in REF_LABELS:  # 論文の種別・リンク・日付は、書誌の値にそろえる
            slide.update(kind=rec["kind"], url=rec["url"], date=rec["date"])
        if self.run.get("pages", 1) == 1:
            slide.pop("detail", None)
        detail = slide.get("detail") if isinstance(slide.get("detail"), dict) else {}
        if detail:
            slide.pop("one_page_reason", None)
            problems += self.check_detail(slide, detail)
        elif self.run.get("pages", 1) == 2 and not slide.get("one_page_reason"):
            problems.append("detail: 1件2ページの資料です。2ページ目の内容を入れてください"
                            "(原文の情報が足りないときだけ one_page_reason に理由)")
        data = detail or slide
        have = dict(slide, numbers=data.get("chart") or data.get("stats") or slide.get("no_numbers"))
        for name in self.run["sections"]:
            if not have.get(name):
                problems.append({"numbers": "chart か stats(数値がなければ no_numbers に理由)"}.get(name, name)
                                + ": この資料では必須です")
        for page in (slide, detail):  # 用語の説明は、その語が出てくるページに置く
            shown = {k: v for k, v in page.items() if k not in ("terms", "sources", "url", "detail", "one_page_reason")}
            shown = unicodedata.normalize("NFKC", json.dumps(shown, ensure_ascii=False))
            for t in page.get("terms") or []:
                if unicodedata.normalize("NFKC", str(t.get("term"))) not in shown:
                    problems.append("{}terms の「{}」は、そのページのどこにも出てきません。使っている用語を説明してください".format(
                        "2ページ目の " if page is detail else "", t.get("term")))
        if "numbers" in self.run["sections"]:
            problems += self.unknown_numbers(data)
        related = slide.get("related") or [] if "related" in self.run["sections"] else []
        for where, d in [("", slide)] + [("related: ", r) for r in related]:
            if not re.match(r"20\d\d-\d\d-\d\d$|19\d\d-\d\d-\d\d$", d.get("date", "")):
                problems.append("{}dateは YYYY-MM-DD にしてください: {}".format(where, d.get("date")))
            if normalize_url(d.get("url", "")) not in self.pages:
                problems.append("{}read_page で開いていないURLです: {}".format(where, d.get("url")))
        for r in related:
            if r.get("date", "") >= slide.get("date", ""):
                problems.append("related: 今回より前の発表に限ります: {} {}".format(r.get("date"), r.get("title")))
        pages, bad = self.make(slide)
        problems += bad
        if self.tex and not problems:  # 実際に組んで、ページに収まるかを確かめる
            problems = tex_doc.check_fit(pages)
        if problems:
            raise Refused("保存していません。直してください:\n- " + "\n- ".join(problems))
        old = next((i for i, s in enumerate(self.slides) if s["url"] == slide["url"]), None)
        if old is not None:
            self.slides[old] = slide
        elif len(self.slides) >= self.run["max_slides"]:
            raise Refused("上限の{}件に達しています".format(self.run["max_slides"]))
        else:
            self.slides.append(slide)
        self._save()
        return "保存しました(計{}件)".format(len(self.slides))

    def check_detail(self, slide, detail):
        """2ページ目に必要な項目がそろっているかを確かめる。"""
        out = []
        if "figure" in self.run["sections"]:
            if not detail.get("figure") or not detail.get("figure_points"):
                out.append("detail: figure(詳しい図)と figure_points(図の見方)が必須です")
            elif detail["figure"] == slide.get("figure"):
                out.append("detail.figure: 1ページ目と同じ図です。構造・手順・測定方法など、一段詳しい内容にしてください")
        if "numbers" in self.run["sections"] and (detail.get("chart") or detail.get("stats")) \
                and not detail.get("data_points"):
            out.append("detail: data_points(データの読み方)が必須です")
        return out

    def unknown_numbers(self, slide):
        """グラフと数値カードの数字が、開いた原文のどれかにあるかを確かめる。"""
        def numbers(text):
            text = unicodedata.normalize("NFKC", str(text)).replace(",", "")
            return {float(n) for n in re.findall(r"\d+(?:\.\d+)?", text)}

        known = set()
        for _, text, _ in self.pages.values():
            known |= numbers(text)
        used = [str(v) for s in (slide.get("chart") or {}).get("series", []) for v in s.get("values", [])]
        used += [s.get("value", "") for s in slide.get("stats") or []]
        out = ["数値「{}」が、開いた原文に見つかりません。原文どおりの値にしてください".format(v)
               for v in used if not numbers(v) <= known]
        return out + ["stats の value「{}」に数字がありません。言葉はポイントか図に書いてください".format(s.get("value"))
                      for s in slide.get("stats") or [] if not numbers(s.get("value", ""))]

    def remove_slide(self, url):
        self.slides = [s for s in self.slides if s["url"] != url]
        self._save()
        return "残り{}件".format(len(self.slides))

    def _save(self):
        common.save_json(self.run["content"], {"slides": self.slides})

    def finish(self):
        if not self.slides:
            raise Refused("保存済みの記事がありません")
        made = [p for s in self.slides for p in self.make(s)[0]]
        done = "作成しました({}件、{}ページ)。".format(len(self.slides), len(made))
        if self.tex:
            try:
                pdf, problems = tex_doc.write_document(made, self.run["output"])
                out = [{"type": "text", "text": "\n".join(["TeX文書とPDFを" + done] + problems)}]
            except tex_doc.TexError as e:
                return ".tex は{}ただしPDFは作れず、見た目を確認できませんでした: {}".format(done, e)
        else:
            write_deck(self.template, made, self.run["output"])
            out = [{"type": "text", "text": "パワポを" + done}]
        with tempfile.TemporaryDirectory() as tmp:
            try:
                log, images = ("", tex_doc.pdf_images(pdf, tmp)) if self.tex else render(self.run["output"], tmp, 1000)
            except Exception as e:
                out[0]["text"] += "画像での確認はできませんでした: {}".format(e)
                return out
            out[0]["text"] += "\n" + log
            for p in images:
                with open(p, "rb") as f:
                    out.append({"type": "image", "mimeType": "image/png",
                                "data": base64.b64encode(f.read()).decode()})
        return out


def render(pptx, folder, width):
    """PowerPointでPNGに書き出す。(記録, 画像の一覧)を返す。"""
    p = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
         os.path.join(common.SOURCE, "render.ps1"), pptx, folder, "-Width", str(width)],
        stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        timeout=180, creationflags=NO_WINDOW)
    log = p.stdout.decode("cp932", "replace").strip()
    if p.returncode != 0:
        raise RuntimeError(log[-400:])
    return log, [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.endswith(".png")]


def handle(box, method, params):
    if method == "initialize":
        return {"protocolVersion": params.get("protocolVersion", "2024-11-05"),
                "capabilities": {"tools": {}}, "serverInfo": {"name": "optics", "version": "1.0"}}
    if method == "ping":
        return {}
    if method == "tools/list":
        return {"tools": box.tools}
    if method == "tools/call":
        if params.get("name") not in [t["name"] for t in TOOLS]:
            raise KeyError(params.get("name"))
        try:
            res = getattr(box, params["name"])(**(params.get("arguments") or {}))
        except Exception as e:  # 1回の失敗でサーバーを止めず、Claudeに直させる
            text = str(e) if isinstance(e, Refused) else "{}: {}".format(type(e).__name__, e)
            return {"content": [{"type": "text", "text": text}], "isError": True}
        return {"content": res if isinstance(res, list) else [{"type": "text", "text": res}]}
    raise KeyError(method)


def main():
    with open(sys.argv[1], encoding="utf-8") as f:
        box = Toolbox(json.load(f))
    for line in sys.stdin.buffer:
        if not line.strip():
            continue
        msg = json.loads(line.decode("utf-8"))
        if "id" not in msg or "method" not in msg:
            continue
        reply = {"jsonrpc": "2.0", "id": msg["id"]}
        try:
            reply["result"] = handle(box, msg["method"], msg.get("params") or {})
        except KeyError as e:
            reply["error"] = {"code": -32601, "message": "未対応: {}".format(e)}
        sys.stdout.buffer.write(json.dumps(reply).encode("ascii") + b"\n")
        sys.stdout.buffer.flush()


if __name__ == "__main__":
    main()
