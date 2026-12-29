"""光学関連のプレスリリース(発表元の一次情報)と論文を集め、記事の一覧と過去索引を作る。

使い方:
    python collect_press.py collect [--days 8]     新着を data/library.json に追加
    python collect_press.py papers 語 [語 ...]      論文を年代を問わず検索し、同じ一覧に追加(英語)
    python collect_press.py related 語 [語 ...]     過去索引から関連リリースを検索
    python collect_press.py read URL                発表元ページの本文を表示(PDFは保存先を表示)

情報源の考え方:
    SOURCES  発表元の一覧ページ/RSS。ここから直接集める。
    RADAR    OPTRONICS ONLINE のRSS。記事が指す発表元URLの発見にだけ使い、
             記事の本文は保存も引用もしない。
    論文     collect_papers.py が、対象誌(Crossref)とarXivから集める。
"""
import argparse
import hashlib
import os
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit, urlunsplit

import common as base  # SSLの準備を含むため、通信を使う部品より先に読み込む
from bs4 import BeautifulSoup
from collect_papers import JOURNALS, collect_arxiv, collect_crossref, collect_phys, fill_abstracts, recheck_abstracts, \
    search_papers
from common import DATA, INDEX, LIBRARY

# (発表元, 一覧ページまたはRSS, 個別リリースのURLに一致する正規表現)
# 行を足せば監視先を増やせる。RSSのときは正規表現を "" にする。
SOURCES = [
    ("NTT", "https://group.ntt/jp/newsrelease/", r"/newsrelease/20\d\d/\d+/\d+/"),
    ("ニコン", "https://www.jp.nikon.com/company/news/", r"/company/news/20\d\d/"),
    ("キヤノン", "https://global.canon/ja/news/", r"/ja/news/20\d\d/\d"),
    ("ソニーセミコンダクタソリューションズ",
     "https://www.sony-semicon.com/ja/news/%d/index.html" % datetime.now(base.JST).year, r"/ja/news/20\d\d/\d"),
    ("浜松ホトニクス", "https://www.hamamatsu.com/jp/ja/news.html",
     r"/news/.*20\d\d|20\d\d_\d\d.*\.pdf"),
    ("タムロン", "https://www.tamron.com/jp/biz/news/", r"/detail/20\d{12}"),
    ("オハラ", "https://www.ohara-inc.co.jp/news/", r"/news/20\d\d/\d{4}/"),
    ("トプコン", "https://www.topcon.co.jp/news/", r"/news/.*\d{4,}"),
    ("日亜化学工業", "https://www.nichia.co.jp/jp/newsroom/", r"/newsroom/20\d\d/"),
    ("古河電工", "https://www.furukawaelectric.com/release/", r"/release/20\d\d/"),
    ("レーザーテック", "https://www.lasertec.co.jp/news/", r"/news/20\d\d/\d{8}"),
    ("ウシオ電機", "https://www.ushio.co.jp/jp/news/", r"/news/\d+/20\d\d-20\d\d/\d+"),
    ("島津製作所", "https://www.shimadzu.co.jp/news/", r"/news/20\d\d/"),
    ("産業技術総合研究所",
     "https://www.aist.go.jp/ctl/module/mid/27/tid/75/rss.php", ""),
    ("理化学研究所", "https://www.riken.jp/feed/press_feed/", ""),
    ("科学技術振興機構", "https://www.jst.go.jp/rss/press.xml", ""),
    ("情報通信研究機構", "https://www.nict.go.jp/press/", r"/press/20\d\d/\d\d/\d\d"),
    ("量子科学技術研究開発機構", "https://www.qst.go.jp/site/press/",
     r"/site/press/20\d{6}"),
    ("東京大学 工学系研究科", "https://www.t.u-tokyo.ac.jp/press/rss.xml", ""),
    ("東京大学 物性研究所", "https://www.issp.u-tokyo.ac.jp/maincontents/news2.html", r"pid=\d+"),
    ("早稲田大学", "https://www.waseda.jp/top/news/feed", ""),
    ("京都大学", "https://www.kyoto-u.ac.jp/ja/research-news", r"/research-news/20\d\d-"),
    ("名古屋大学", "https://www.nagoya-u.ac.jp/researchinfo/result/", r"/result/20\d\d/"),
    ("広島大学", "https://www.hiroshima-u.ac.jp/research/news", r"/research/news/\d+"),
    ("慶應義塾大学", "https://www.keio.ac.jp/ja/press-release/", r"/press-release/20\d{6}"),
    ("東京農工大学", "https://www.tuat.ac.jp/outline/disclosure/pressrelease/",
     r"/pressrelease/20\d\d/20\d{6}"),
    ("電気通信大学", "https://www.uec.ac.jp/news/newsrelease/",
     r"/newsrelease/20\d\d/20\d{6}"),
    ("MIT News", "https://news.mit.edu/rss/topic/photonics", ""),
]

RADAR = "https://optronics-media.com/category/news/feed/?paged={}"
RADAR_PAGES = 3
# 発表元ではないためレーダー経由でも採用しないドメイン(媒体・展示会・市場調査の再配信)
NOT_PRIMARY = re.compile(
    r"optronics|photonics-innv\.com|opie\.jp|fujisan\.co\.jp|newscast\.jp|yano\.co\.jp|"
    r"phosc\.jp|phys\.org|techxplore\.com|youtube\.com|(^|\.)x\.com|facebook\.com|doi\.org|hubspot|/Ctc/")
# 発表者が書いた原文をそのまま載せる配信サービス。採用するが配信経由と明示する。
WIRE = re.compile(r"prtimes\.|atpress\.ne\.jp|dreamnews\.jp|kyodonewsprwire\.jp|"
                  r"prnewswire\.com|businesswire\.com|eir-parts\.net|xj-storage\.jp")
TRACKING = re.compile(r"^(utm_|mkt_tok|shem$|fbclid|gclid)")


def normalize_url(url):
    """計測用パラメーターを除き、同じページを同じURLにそろえる。"""
    p = urlsplit(url.strip())
    q = [(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True)
         if not TRACKING.match(k)]
    return urlunsplit((p.scheme, p.netloc, p.path, urlencode(q), ""))


def find_date(url, text):
    """日付を YYYY-MM-DD で返す。本文側の表記を優先し、なければURLから読む。"""
    pats = [(text, r"(20\d\d)\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})"),
            (url, r"(20\d\d)[-/_](\d\d)[-/_](\d\d)(?!\d)"),
            (url, r"(20\d\d)(\d\d)(\d\d)"),
            (url, r"/(20\d\d)/(\d\d)(\d\d)")]
    for target, pat in pats:
        for m in re.finditer(pat, target):
            try:
                return datetime(*map(int, m.groups())).strftime("%Y-%m-%d")
            except ValueError:
                continue
    return ""


def collect_source(name, url, pattern):
    out = {}
    data = base.fetch(url, tries=4, timeout=25)
    if not pattern:
        for node in base.parse_xml(data).iter():
            if node.tag.split("}")[-1] not in ("item", "entry"):
                continue
            f = {}
            for ch in node:
                f.setdefault(ch.tag.split("}")[-1], ch.text or ch.get("href") or "")
            link, title = f.get("link", "").strip(), base.clean(f.get("title"))
            if not title or not link.startswith("http"):
                continue
            d = base.parse_date(f.get("pubDate") or f.get("date") or f.get("published"))
            link = normalize_url(link)
            out[link] = {"title": title, "url": link, "org": name,
                         "date": d.astimezone(base.JST).strftime("%Y-%m-%d") if d
                         else find_date(link, title),
                         "summary": base.clean(f.get("description"))[:400]}
    else:
        for a in BeautifulSoup(data, "lxml").find_all("a", href=True):
            link = urljoin(url, a["href"].strip())
            title = base.clean(a.get_text(" "))
            if not link.startswith("http") or not re.search(pattern, link) or len(title) < 10:
                continue
            around = title
            for box in list(a.parents)[:3]:  # 日付がリンクの外にある一覧に対応
                t = base.clean(box.get_text(" "))
                if len(t) > len(title) + 200:
                    break
                around = t
            link = normalize_url(link)
            rec = {"title": title, "url": link, "org": name,
                   "date": find_date(link, around), "summary": ""}
            if len(title) > len(out.get(link, {}).get("title", "")):
                out[link] = rec
    if not out:  # ページ構成の変更を「新着なし」と取り違えない
        raise ValueError("リリースを1件も読み取れませんでした(ページ構成の変更の可能性)")
    return list(out.values())


def collect_radar():
    """OPTRONICS ONLINEが取り上げた話題について、発表元へのリンクだけを取り出す。"""
    out = []

    def page(n):
        return list(base.parse_xml(base.fetch(RADAR.format(n), tries=2)).iter("item"))

    with ThreadPoolExecutor(RADAR_PAGES) as pool:
        items = [it for its in pool.map(page, range(1, RADAR_PAGES + 1)) for it in its]
    if not items:
        raise ValueError("RSSに記事がありません")
    for it in items:
        body = it.findtext("{http://purl.org/rss/1.0/modules/content/}encoded") or ""
        d = base.parse_date(it.findtext("pubDate"))
        date = d.astimezone(base.JST).strftime("%Y-%m-%d") if d else ""
        links = [normalize_url(a["href"])
                 for a in BeautifulSoup(body, "lxml").find_all("a", href=True)
                 if a["href"].startswith("http") and not NOT_PRIMARY.search(a["href"])]
        topic = base.clean(it.findtext("title"))
        if links:
            # topicは発見の手がかり。スライドの題名には発表元ページの題名を使うこと
            out.append({"title": "", "topic_hint": topic, "url": links[0], "org": "",
                        "date": "", "found": date, "summary": ""})
    return out


def cmd_collect(args):
    os.makedirs(DATA, exist_ok=True)
    now = datetime.now(base.JST)
    since = (now - timedelta(days=args.days)).strftime("%Y-%m-%d")
    today = now.strftime("%Y-%m-%d")
    index = base.load_json(INDEX)
    errors, cands, papers = [], {}, {}
    start = (now - timedelta(days=args.days)).replace(hour=0, minute=0, second=0, microsecond=0)

    with ThreadPoolExecutor(16) as pool:
        radar = pool.submit(collect_radar)
        futures = [(s[0], pool.submit(collect_source, *s)) for s in SOURCES]
        others = [("論文({}誌)".format(len(JOURNALS)), pool.submit(collect_crossref, start)),
                  ("プレプリント(arXiv)", pool.submit(collect_arxiv, start)),
                  ("ニュース(Phys.org)", pool.submit(collect_phys, start))]
        for name, fut in futures:
            try:
                recs = fut.result()
            except Exception as e:
                errors.append({"source": name, "error": "{}: {}".format(type(e).__name__, e)[:200]})
                print("[失敗] {}: {}".format(name, str(e)[:120]))
                continue
            hits = 0
            for r in recs:
                old = index.get(r["url"], {})
                index[r["url"]] = dict(r, date=r["date"] or old.get("date", ""))
                # 今日より先の日付はイベント案内なので除く
                if since <= r["date"] <= today and base.is_optics(r["title"] + r["summary"]):
                    cands[r["url"]] = dict(r, via="発表元を直接監視")
                    hits += 1
            print("[OK] {}: 一覧{}件 / 光学の新着{}件".format(name, len(recs), hits))
        try:
            found = radar.result()
            hits = 0
            for r in found:
                if r["found"] < since:
                    continue
                if r["url"] in cands:
                    cands[r["url"]]["topic_hint"] = r["topic_hint"]
                    continue
                r["via"] = ("レーダー(配信サービス上の発表者原文)" if WIRE.search(r["url"])
                            else "レーダー(発表元ページ)")
                if r["url"] in index:
                    r.update({k: index[r["url"]][k] for k in ("title", "org", "date")})
                cands[r["url"]] = r
                hits += 1
            print("[OK] レーダー: 発表元リンク{}件 / 追加{}件".format(len(found), hits))
        except Exception as e:
            errors.append({"source": "レーダー", "error": str(e)[:200]})
            print("[失敗] レーダー: {}".format(e))
        for name, fut in others:
            try:
                recs = fut.result()
                papers.update((r["url"], r) for r in recs)
                print("[OK] {}: {}件".format(name, len(recs)))
            except Exception as e:
                errors.append({"source": name, "error": str(e)[:200]})
                print("[失敗] {}: {}".format(name, str(e)[:120]))

    for r in cands.values():
        r["kind"] = "press"
    base.save_json(INDEX, index)
    new = add_to_library(dict(papers, **cands))
    library = base.load_json(LIBRARY)
    # 掲載直後は要旨がないことがあるため、前に集めた論文も毎回確かめる
    for name, fill in (("Crossref", lambda r: recheck_abstracts(r, since)), ("OpenAlex", fill_abstracts)):
        try:
            print("[OK] 要旨の補完({}): {}件".format(name, fill(library.values())))
        except Exception as e:
            errors.append({"source": "要旨の補完", "error": str(e)[:200]})
            print("[失敗] 要旨の補完({}): {}".format(name, str(e)[:120]))
    base.save_json(LIBRARY, library)
    print("収集しました: プレスリリース{}件 / 論文・ニュース{}件（うち新しい記事{}件） / 失敗{}件".format(
        len(cands), len(papers), new, len(errors)))
    # 一部の失敗では一覧が使えるので0、全滅のときだけ1
    return 1 if not cands and not papers else 0


def add_to_library(records):
    """記事の一覧に加え、新しく増えた件数を返す。既にある記事は、空でない項目だけ更新する。"""
    library = base.load_json(LIBRARY)
    before = len(library)
    for url, r in records.items():
        library[url] = dict(library.get(url, {}), **{k: v for k, v in r.items() if v or url not in library})
    base.save_json(LIBRARY, library)
    return len(library) - before


def cmd_papers(args):
    found, errors = search_papers(args.words)
    for e in errors:
        print("[失敗] " + e)
    new = add_to_library({r["url"]: r for r in found})
    print("論文検索「{}」: {}件見つかり、新しい{}件を一覧に追加".format(" ".join(args.words), len(found), new))
    return 1 if errors and not found else 0


def cmd_related(args):
    rows = []
    for r in base.load_json(INDEX).values():
        text = (r["title"] + " " + r["summary"]).lower()
        score = sum(w.lower() in text for w in args.words)
        if score:
            rows.append((score, r["date"], r))
    rows.sort(key=lambda x: (x[0], x[1]), reverse=True)
    for score, date, r in rows[:args.limit]:
        print("[{}語一致] {} {} {}\n    {}".format(score, date or "日付不明", r["org"],
                                              r["title"], r["url"]))
    print("{}件一致".format(len(rows)))
    return 0


def parse_page(data):
    """HTMLから (題名, 本文, 本文の要素) を取り出す。"""
    soup = BeautifulSoup(data, "lxml")
    title = base.clean(soup.title.get_text()) if soup.title else ""
    for t in soup(["script", "style", "nav", "header", "footer", "noscript", "svg"]):
        t.decompose()
    for t in soup("form"):  # 検索欄などは除くが、ページ全体を包むフォームは残す(産総研など)
        if len(t.get_text()) < 500:
            t.decompose()
    body = soup.find("main") or soup.find("article") or soup.body or soup
    lines = [base.clean(x) for x in body.get_text("\n").splitlines()]
    return title, "\n".join(x for x in lines if x), body


def cmd_read(args):
    data = base.fetch(args.url, tries=2, timeout=40)
    if data[:5] == b"%PDF-":
        os.makedirs(os.path.join(DATA, "pdf"), exist_ok=True)
        path = os.path.join(DATA, "pdf", hashlib.sha1(args.url.encode()).hexdigest()[:12] + ".pdf")
        with open(path, "wb") as f:
            f.write(data)
        print("PDF: " + path)
        return 0
    title, text, _ = parse_page(data)
    print("TITLE: {}\nURL: {}\n\n{}".format(title, args.url, text[:args.chars]))
    if len(text) > args.chars:
        print("…(全{}字中{}字まで表示。--chars で延長)".format(len(text), args.chars))
    return 0


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="光学関連プレスリリースを発表元から集める")
    sub = ap.add_subparsers(dest="cmd")
    p = sub.add_parser("collect")
    p.add_argument("--days", type=int, default=8)
    p.set_defaults(func=cmd_collect)
    p = sub.add_parser("papers")
    p.add_argument("words", nargs="+")
    p.set_defaults(func=cmd_papers)
    p = sub.add_parser("related")
    p.add_argument("words", nargs="+")
    p.add_argument("--limit", type=int, default=15)
    p.set_defaults(func=cmd_related)
    p = sub.add_parser("read")
    p.add_argument("url")
    p.add_argument("--chars", type=int, default=6000)
    p.set_defaults(func=cmd_read)
    args = ap.parse_args()
    if not getattr(args, "func", None):
        ap.error("collect / papers / related / read のいずれかを指定してください")
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
