"""光学の論文(学術誌とarXiv)とニュースを集める。collect_press.py から呼ばれる。

論文はCrossref、arXiv、OpenAlexの公開APIから、書誌と要旨だけを取得する。追加パッケージとAPIキーは不要。
"""
import json
import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone

import common as base

# Crossrefから取得する雑誌(ISSN: 誌名)。行を足せば対象を増やせる。
JOURNALS = {
    "2334-2536": "Optica",
    "1094-4087": "Optics Express",
    "2156-7085": "Biomedical Optics Express",
    "2159-3930": "Optical Materials Express",
    "2770-0208": "Optics Continuum",
    "2047-7538": "Light: Science & Applications",
    "2662-1991": "PhotoniX",
    "2662-8643": "eLight",
    "2577-5421": "Advanced Photonics",
    "2791-1519": "Advanced Photonics Nexus",
    "2192-8614": "Nanophotonics",
    "2699-9293": "Advanced Photonics Research",
    "2378-0967": "APL Photonics",
    "2515-7647": "JPhys Photonics",
    "1943-0655": "IEEE Photonics Journal",
    "2096-4579": "Opto-Electronic Advances",
    "2666-9501": "Results in Optics",
    "2304-6732": "Photonics (MDPI)",
    "1990-2573": "JEOS-RP",
    "1560-2303": "Optical Engineering",
    "1560-2281": "Journal of Biomedical Optics",
    "2040-8986": "Journal of Optics",
    "2052-3289": "High Power Laser Science and Engineering",
    "2155-3165": "Applied Optics",
    "1539-4794": "Optics Letters",
}
ARXIV = "arXiv physics.optics"
PHYS = "https://phys.org/rss-feed/physics-news/optics-photonics/"


def record(url, title, org, date, kind, authors=(), summary="", license_=""):
    return {"url": url, "title": base.clean(title), "org": org, "kind": kind,
            "date": date.astimezone(base.JST).strftime("%Y-%m-%d") if date else "",
            "authors": list(authors), "summary": base.clean(summary), "license": license_}


def arxiv_page(query, start, size, sort):
    """(記事, 該当総数)を返す。"""
    ns = {"a": "http://www.w3.org/2005/Atom", "o": "http://a9.com/-/spec/opensearch/1.1/"}
    root = base.parse_xml(base.fetch("https://export.arxiv.org/api/query?" + urllib.parse.urlencode({
        "search_query": query, "sortBy": sort, "sortOrder": "descending",
        "start": start, "max_results": size})))
    out = []
    for e in root.findall("a:entry", ns):
        url = re.sub(r"v\d+$", "", e.findtext("a:id", "", ns)).replace("http://", "https://")
        out.append(record(url, e.findtext("a:title", "", ns), ARXIV,
                          base.parse_date(e.findtext("a:published", "", ns)), "preprint",
                          [base.clean(n.text) for n in e.findall("a:author/a:name", ns)],
                          e.findtext("a:summary", "", ns)))
    return out, int(root.findtext("o:totalResults", "0", ns))


def collect_arxiv(since):
    query = "cat:physics.optics AND submittedDate:[{:%Y%m%d%H%M} TO {:%Y%m%d%H%M}]".format(
        since.astimezone(timezone.utc), datetime.now(timezone.utc))
    items, start, size = [], 0, 200
    while True:
        got, total = arxiv_page(query, start, size, "submittedDate")
        items += got
        start += size
        if start >= total:
            return items
        if not got:
            raise ValueError("arXivの応答が途中で途切れました({}/{}件)".format(len(items), total))
        time.sleep(3)  # arXivの利用規約が求める間隔


def crossref_page(filters, **params):
    params.update({"filter": ",".join(["issn:" + i for i in JOURNALS] + ["type:journal-article"] + filters),
                   "select": "DOI,title,author,created,ISSN,container-title,abstract,license"})
    msg = json.loads(base.fetch("https://api.crossref.org/works?" + urllib.parse.urlencode(params),
                                timeout=60).decode("utf-8"))["message"]
    out = []
    for w in msg["items"]:
        if not w.get("title"):
            continue
        journal = next((JOURNALS[i] for i in w.get("ISSN", []) if i in JOURNALS),
                       base.clean((w.get("container-title") or [""])[0]))
        cc = next((m.group(1).upper() for m in (
            re.search(r"creativecommons\.org/licenses/([a-z-]+)", l.get("URL", ""))
            for l in w.get("license", [])) if m), "")
        authors = [" ".join(filter(None, [a.get("given"), a.get("family")])) or a.get("name", "")
                   for a in w.get("author", [])]
        out.append(record("https://doi.org/" + urllib.parse.quote(w["DOI"].lower(), safe="/:;.-_"),
                          w["title"][0], journal, base.parse_date(w["created"]["date-time"]), "paper",
                          authors, w.get("abstract", ""), "CC " + cc if cc else ""))
    return out, msg


def collect_crossref(since):
    items, cursor, size = [], "*", 200
    while True:
        got, msg = crossref_page(["from-created-date:{:%Y-%m-%d}".format(since.astimezone(timezone.utc))],
                                 rows=size, cursor=cursor)
        items += got
        if len(msg["items"]) < size:
            return items
        cursor = msg["next-cursor"]
        time.sleep(1)


def without_abstract(records):
    """要旨のない論文を {DOIのURL: 記事} で返す。"""
    todo = {urllib.parse.unquote(r["url"]).lower(): r for r in records
            if r["kind"] == "paper" and not r["summary"]}
    return {u: r for u, r in todo.items() if not re.search(r"[|,]", u)}


def recheck_abstracts(records, before, days=180):
    """出版社が掲載より遅れてCrossrefに登録した要旨を取り込む。補った件数を返す。

    before(YYYY-MM-DD)以降の論文は、今回の収集でCrossrefを見たばかりなので除く。
    """
    prefix, filled = "https://doi.org/", 0
    oldest = (datetime.now(base.JST) - timedelta(days=days)).strftime("%Y-%m-%d")
    todo = {u: r for u, r in without_abstract(records).items() if oldest <= r["date"] < before}
    dois = list(todo)
    for i in range(0, len(dois), 40):
        if i:
            time.sleep(1)
        data = json.loads(base.fetch("https://api.crossref.org/works?" + urllib.parse.urlencode({
            "filter": ",".join("doi:" + d[len(prefix):] for d in dois[i:i + 40]), "rows": 40,
            "select": "DOI,abstract"}), tries=3, timeout=60).decode("utf-8"))
        for w in data["message"]["items"]:
            rec, text = todo.get(prefix + w["DOI"].lower()), base.clean(w.get("abstract", ""))
            if rec and text:
                rec["summary"] = text
                filled += 1
    return filled


def fill_abstracts(records):
    """Crossrefに要旨がない論文へ、公開の書誌データベースOpenAlexにある要旨を補う。補った件数を返す。"""
    prefix, filled = "https://doi.org/", 0
    todo = without_abstract(records)
    dois = list(todo)
    for i in range(0, len(dois), 40):
        data = json.loads(base.fetch("https://api.openalex.org/works?" + urllib.parse.urlencode({
            "filter": "doi:" + "|".join(d[len(prefix):] for d in dois[i:i + 40]), "per-page": 100,
            "select": "doi,abstract_inverted_index"}), tries=3).decode("utf-8"))
        for w in data["results"]:
            words = sorted((p, t) for t, ps in (w.get("abstract_inverted_index") or {}).items() for p in ps)
            rec = todo.get((w.get("doi") or "").lower())
            if rec and words:
                rec["summary"] = base.clean(" ".join(t for _, t in words))
                filled += 1
    return filled


def collect_phys(since):
    """Phys.orgの見出し。発表元ではないため、スライドでは話題を知る手がかりにだけ使う。"""
    items = []
    for it in base.parse_xml(base.fetch(PHYS)).iter("item"):
        link, date = (it.findtext("link") or "").strip(), base.parse_date(it.findtext("pubDate"))
        if link.startswith("http"):
            items.append(record(link, it.findtext("title"), "Phys.org", date, "news",
                                summary=it.findtext("description")))
    if not items:
        raise ValueError("フィードから記事を読み取れませんでした")
    since = since.strftime("%Y-%m-%d")
    return [r for r in items if not r["date"] or r["date"] >= since]


def search_papers(words, limit=40):
    """対象誌とarXivを、年代を問わず語で探す。(すべての語を含む論文, 失敗の一覧)を返す。"""
    words = [w for w in (re.sub(r"[^\w-]", "", w) for w in words) if w]
    if not words:
        return [], ["検索語がありません"]
    query = " AND ".join(["cat:physics.optics"] + ['all:"{}"'.format(w) for w in words])
    out, errors = {}, []
    with ThreadPoolExecutor(2) as pool:
        jobs = [("arXiv", pool.submit(arxiv_page, query, 0, limit, "relevance")),
                ("Crossref", pool.submit(crossref_page, [], rows=limit,
                                         **{"query.bibliographic": " ".join(words)}))]
        for name, job in jobs:
            try:
                for r in job.result()[0]:
                    text = (r["title"] + " " + r["summary"] + " " + " ".join(r["authors"])).lower()
                    if all(w.lower() in text for w in words):
                        out[r["url"]] = r
            except Exception as e:  # 片方の失敗で全体を止めない
                errors.append("{}: {}".format(name, e))
    return sorted(out.values(), key=lambda r: r["date"], reverse=True), errors
