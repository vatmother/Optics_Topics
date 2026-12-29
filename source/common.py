"""収集とスライド作成で共通に使う処理(取得、日付、光学キーワード、JSONの読み書き)。"""
import html
import json
import os
import re
import sys
import time
import unicodedata

# Anacondaを有効化せずに起動するとSSL用のDLLが見つからずhttpsが使えないため、
# urllibを読み込む前に探索先へ加える。
_dll_dir = os.path.join(sys.prefix, "Library", "bin")
if os.name == "nt" and os.path.isdir(_dll_dir):
    os.environ["PATH"] = _dll_dir + os.pathsep + os.environ.get("PATH", "")

import urllib.request  # noqa: E402
import xml.etree.ElementTree as ET  # noqa: E402
from datetime import datetime, timedelta, timezone  # noqa: E402
from email.utils import parsedate_to_datetime  # noqa: E402

APP = "Optics_Topics"
FROZEN = getattr(sys, "frozen", False)  # exeとして動いているか
# SOURCE: 付属の部品(基本指示、テンプレートなど)の場所  HERE: data と output を置く場所
SOURCE = sys._MEIPASS if FROZEN else os.path.dirname(os.path.abspath(__file__))
HERE = os.path.dirname(sys.executable if FROZEN else SOURCE)
DATA = os.path.join(HERE, "data")
OUTPUT = os.path.join(HERE, "output")
LIBRARY = os.path.join(DATA, "library.json")            # 画面に出す記事 {URL: 記事}。収集のたびに増える
TRANSLATIONS = os.path.join(DATA, "translations.json")  # 訳文 {URL: {title, abstract}}
INDEX = os.path.join(DATA, "index.json")

JST = timezone(timedelta(hours=9))
USER_AGENT = "Mozilla/5.0 (compatible; optics-feed-collector/1.0)"

# 「光」1文字は「観光」「光合成」などにも一致するため使わない。
OPTICS_JA = [
    "光学", "フォトニク", "フォトニッ", "レーザ", "光子", "光通信", "光ファイバ",
    "光回路", "光集積", "光導波", "光電融合", "光変調", "光検出", "光センサ",
    "光共振", "光格子", "光周波数", "光コム", "光渦", "光パルス", "光スイッチ",
    "量子光", "非線形光", "放射光", "発光", "蛍光", "顕微鏡", "偏光", "分光",
    "テラヘルツ", "赤外", "紫外", "メタサーフェス", "メタマテリアル", "メタレンズ",
    "プラズモン", "ホログラ", "レンズ", "X線", "イメージング", "太陽電池",
    "ディスプレイ", "光電", "光無線", "光量子", "光インター", "LiDAR", "ライダー",
    "イメージセンサ", "画像センサ", "カメラ", "露光", "リソグラフィ", "ミラー",
    "反射膜", "回折", "干渉", "光ネットワーク", "光伝送", "光源", "LED", "量子ドット",
    "円偏光", "構造色", "眼底", "OCT", "光ピンセット", "スペクトル",
]
OPTICS_EN = re.compile(
    r"\b(optic\w*|photon\w*|laser\w*|metasurface\w*|terahertz|infrared|LEDs?)\b",
    re.IGNORECASE)


def fetch(url, tries=5, timeout=30):
    """URLを取得する。一時的な失敗は間隔を空けて再試行する。"""
    for attempt in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=timeout) as res:
                return res.read()
        except Exception as e:
            code = getattr(e, "code", None)
            permanent = code is not None and code < 500 and code != 429
            if permanent or attempt == tries - 1:
                raise
            time.sleep(3 * (attempt + 1))


def parse_xml(data):
    # 外部から来るXMLなので、実体宣言(展開による負荷攻撃)は受け付けない
    if b"<!ENTITY" in data:
        raise ValueError("実体宣言を含むXMLのため処理を中止")
    return ET.fromstring(data.strip())


def clean(text):
    """タグ・文字参照・余分な空白を除く。"""
    text = html.unescape(text or "")
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def parse_date(text):
    """RSS/Atomの日付を時差付きdatetimeにする。読めなければNone。"""
    text = (text or "").strip()
    if not text:
        return None
    try:
        d = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        try:
            d = parsedate_to_datetime(text)
        except (TypeError, ValueError, IndexError):
            return None
    return d if d.tzinfo else d.replace(tzinfo=JST)


def is_optics(text):
    text = unicodedata.normalize("NFKC", text)  # 全角の「Ｘ線」「ＬＥＤ」なども拾う
    return any(k in text for k in OPTICS_JA) or bool(OPTICS_EN.search(text))


def load_json(path):
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=0)
    os.replace(tmp, path)  # 書き込み途中で止まっても元のファイルを壊さない
