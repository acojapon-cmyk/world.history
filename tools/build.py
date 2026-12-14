#!/usr/bin/env python3
"""エクセル（data/ancient_reference.xlsx）からサイトを組み立てるスクリプト。

- index.html（メインページ）は毎回つくり直します。
- civ/<id>.html（文明ページ）は「まだ無いときだけ」ひな形をつくります。
  すでにあるページは手で肉付けしている前提なので上書きしません。

使い方:  pip install openpyxl && python3 tools/build.py
"""
import html
import json
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data" / "ancient_reference.xlsx"

# 王国・文明名 → (ページID, 地図の中心にする都市名, 緯度, 経度)
CIV_META = {
    "シュメール": ("sumer", "ウル", 30.962, 46.103),
    "バビロニア": ("babylonia", "バビロン", 32.542, 44.421),
    "アッシリア": ("assyria", "ニネヴェ", 36.359, 43.153),
    "ヒッタイト": ("hittite", "ハットゥシャ", 40.020, 34.615),
    "フェニキア": ("phoenicia", "ティルス", 33.271, 35.196),
    "イスラエル・ユダ王国": ("israel-judah", "エルサレム", 31.778, 35.235),
    "ペルシア（アケメネス朝）": ("achaemenid", "ペルセポリス", 29.935, 52.891),
    "パルティア": ("parthia", "クテシフォン", 33.094, 44.581),
    "ペルシア（ササン朝）": ("sasanian", "クテシフォン", 33.094, 44.581),
    "エジプト": ("egypt", "メンフィス（ギザ）", 29.979, 31.134),
    "クシュ": ("kush", "メロエ", 16.938, 33.749),
    "カルタゴ": ("carthage", "カルタゴ", 36.853, 10.323),
    "アクスム": ("aksum", "アクスム", 14.131, 38.719),
    "ギリシア": ("greece", "アテネ", 37.972, 23.726),
    "ローマ": ("rome", "ローマ", 41.893, 12.483),
    "ケルト": ("celts", "ハルシュタット", 47.562, 13.649),
    "ブリテン（鉄器時代・ローマ期）": ("britain", "ロンディニウム（ロンドン）", 51.513, -0.089),
    "インダス文明": ("indus", "モヘンジョ・ダロ", 27.329, 68.139),
    "マウリヤ朝": ("maurya", "パータリプトラ", 25.612, 85.144),
    "グプタ朝": ("gupta", "パータリプトラ", 25.612, 85.144),
    "殷": ("shang", "殷墟（安陽）", 36.124, 114.312),
    "周": ("zhou", "鎬京（西安付近）", 34.230, 108.770),
    "秦": ("qin", "咸陽", 34.330, 108.710),
    "漢": ("han", "長安", 34.270, 108.900),
    "朝鮮（古朝鮮〜三国時代）": ("korea", "平壌", 39.019, 125.738),
    "日本（弥生〜飛鳥）": ("japan", "飛鳥", 34.470, 135.820),
    "スキタイ": ("scythia", "黒海北岸の草原", 47.000, 34.000),
    "匈奴": ("xiongnu", "モンゴル高原（オルホン川流域）", 47.500, 102.500),
    "セルジューク朝": ("seljuk", "イスファハーン", 32.654, 51.668),
    "オスマン帝国": ("ottoman", "イスタンブル", 41.008, 28.978),
    "大モラヴィア王国": ("great-moravia", "ミクルチツェ", 48.799, 17.050),
    "キエフ・ルーシ": ("kievan-rus", "キエフ（キーウ）", 50.450, 30.523),
    "モスクワ大公国": ("muscovy", "モスクワ", 55.752, 37.617),
    "ポルトガル海上帝国": ("portuguese-empire", "リスボン", 38.722, -9.139),
    "スペイン帝国": ("spanish-empire", "マドリード", 40.417, -3.704),
    "突厥": ("gokturk", "オルホン川流域（ホショー・ツァイダム）", 47.560, 102.830),
    "オルメカ": ("olmec", "ラ・ベンタ", 18.103, -94.041),
    "マヤ": ("maya", "ティカル", 17.222, -89.623),
    "チャビン": ("chavin", "チャビン・デ・ワンタル", -9.593, -77.177),
    "ナスカ": ("nazca", "ナスカ", -14.739, -75.130),
}

AREA_META = {
    "西アジア": ("west-asia", "🏺"),
    "アフリカ": ("africa", "🐪"),
    "ヨーロッパ・地中海": ("europe", "🏛️"),
    "南アジア": ("south-asia", "🪷"),
    "東アジア": ("east-asia", "🐉"),
    "中央ユーラシア": ("central-eurasia", "🐎"),
    "南北アメリカ": ("americas", "🌽"),
}

e = html.escape


def load_rows():
    ws = openpyxl.load_workbook(XLSX, data_only=True).worksheets[0]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        area, name, era, place, people, legacy, links, start = r[:8]
        cid, city, lat, lon = CIV_META[name]
        rows.append(dict(area=area, name=name, era=era, place=place, people=people,
                         legacy=legacy, links=links, start=int(start), id=cid,
                         city=city, lat=lat, lon=lon))
    return rows


def year_label(y):
    return f"前{-y}年" if y < 0 else f"{y}年"


def page_head(title, prefix, desc):
    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(title)}</title>
<meta name="description" content="{e(desc)}">
<meta name="theme-color" content="#5b3a1e">
<link rel="stylesheet" href="{prefix}assets/style.css">
</head>
"""


def build_index(rows):
    areas = []
    for r in rows:
        if r["area"] not in areas:
            areas.append(r["area"])

    nav = "\n".join(
        f'      <a href="#{AREA_META[a][0]}">{AREA_META[a][1]} {e(a)}</a>' for a in areas)

    sections = []
    for a in areas:
        aid, icon = AREA_META[a]
        cards = []
        for r in [x for x in rows if x["area"] == a]:
            cards.append(f"""        <li class="card" data-start="{r['start']}" data-area="{aid}">
          <a href="civ/{r['id']}.html">
            <span class="card-area">{icon} {e(a)}</span>
            <span class="card-name">{e(r['name'])}</span>
            <span class="card-era">{e(r['era'])}</span>
            <span class="card-place">📍 {e(r['place'])}</span>
            <span class="card-people">👑 {e(r['people'])}</span>
            <span class="card-legacy">{e(r['legacy'])}</span>
          </a>
        </li>""")
        sections.append(f"""    <section class="area area-{aid}" id="{aid}">
      <h2>{icon} {e(a)} <small>{len(cards)}</small></h2>
      <ul class="cards">
{chr(10).join(cards)}
      </ul>
    </section>""")

    return page_head("世界史を知ろう｜文明・王国の歴史", "",
                     "古代から近世までの文明と王国をエリア別・年代順に参照できるサイト") + f"""<body class="home">
  <header class="site-header">
    <h1>世界史を知ろう</h1>
    <p class="lead">古代から近世までの文明・王国を、エリア別と年代順でたどる参照サイト</p>
  </header>

  <div class="toolbar">
    <input id="search" type="search" placeholder="文明・人物・キーワードで検索" aria-label="検索">
    <div class="view-switch" role="tablist">
      <button id="view-area" class="active" type="button">エリア別</button>
      <button id="view-time" type="button">年代順</button>
    </div>
  </div>

  <nav class="area-nav" aria-label="エリア">
{nav}
  </nav>

  <main id="by-area">
{chr(10).join(sections)}
  </main>

  <main id="by-time" hidden>
    <ol class="timeline"></ol>
  </main>

  <p id="no-hit" hidden>見つかりませんでした。</p>

  <footer class="site-footer">
    <p>各ページの見かた：いつ／どこ／誰／何を残したか／宗教／どことつながったか</p>
    <p>年代はおおよその目安です（諸説あり）。</p>
  </footer>
  <script src="assets/main.js"></script>
</body>
</html>
"""


def build_civ(r):
    d = 6
    bbox = f"{r['lon']-d},{r['lat']-d*0.7},{r['lon']+d},{r['lat']+d*0.7}"
    osm = (f"https://www.openstreetmap.org/export/embed.html?bbox={bbox}"
           f"&layer=mapnik&marker={r['lat']},{r['lon']}")
    big = f"https://www.openstreetmap.org/?mlat={r['lat']}&mlon={r['lon']}#map=6/{r['lat']}/{r['lon']}"
    aid, icon = AREA_META[r["area"]]
    people = "".join(f"<li>{e(p.strip())}</li>" for p in r["people"].split("、"))
    legacy = "".join(f"<li>{e(p.strip())}</li>" for p in r["legacy"].split("、"))
    return page_head(f"{r['name']}｜世界史を知ろう", "../",
                     f"{r['name']}（{r['era']}）の概要") + f"""<body class="civ area-{aid}">
  <header class="civ-header">
    <a class="back" href="../index.html#{aid}">← 一覧へ</a>
    <p class="civ-area">{icon} {e(r['area'])}</p>
    <h1>{e(r['name'])}</h1>
    <p class="civ-era">{e(r['era'])}</p>
  </header>

  <main class="civ-body">
    <!-- このページは下書きです。各セクションを自由に書き足してください。 -->
    <section class="facet">
      <h2>🕰️ いつ</h2>
      <p><strong>{e(r['era'])}</strong></p>
      <p class="todo">始まりと終わりのきっかけを追記予定</p>
    </section>

    <section class="facet">
      <h2>🗺️ どこ</h2>
      <p>中心地：<strong>{e(r['place'])}</strong>（地図の印：{e(r['city'])}）</p>
      <div class="map">
        <iframe src="{osm}" loading="lazy" title="{e(r['name'])}の中心地の地図"></iframe>
      </div>
      <p class="map-link"><a href="{big}" target="_blank" rel="noopener">大きな地図で見る</a></p>
    </section>

    <section class="facet">
      <h2>👑 誰</h2>
      <ul>{people}</ul>
      <p class="todo">人物ごとの説明を追記予定</p>
    </section>

    <section class="facet">
      <h2>📜 何を残したか</h2>
      <ul>{legacy}</ul>
      <p class="todo">文字・法・建築・技術などの詳細を追記予定</p>
    </section>

    <section class="facet">
      <h2>🛐 宗教</h2>
      <p class="todo">信仰していた神々・教え、祭りや神殿、王と宗教の関係を追記予定</p>
    </section>

    <section class="facet">
      <h2>🔗 どことつながったか</h2>
      <p>{e(r['links'])}</p>
      <p class="todo">交易・戦争・影響の詳細を追記予定</p>
    </section>
  </main>

  <footer class="site-footer">
    <p><a href="../index.html">世界史を知ろう トップへ</a></p>
  </footer>
</body>
</html>
"""


def main():
    rows = load_rows()
    (ROOT / "index.html").write_text(build_index(rows), encoding="utf-8")
    (ROOT / "data" / "civilizations.json").write_text(
        json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    made = 0
    for r in rows:
        p = ROOT / "civ" / f"{r['id']}.html"
        if not p.exists():
            p.write_text(build_civ(r), encoding="utf-8")
            made += 1
    print(f"index.html を更新、文明ページを {made} 件新規作成（全 {len(rows)} 件）")


if __name__ == "__main__":
    main()
