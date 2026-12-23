#!/usr/bin/env python3
"""エクセル（data/ancient_reference.xlsx）からサイトを組み立てるスクリプト。

シート1「古代史一覧」     → ancient.html（古代〜近世・文明/王国別）と civ/<id>.html
シート2「近現代（国別）」 → modern.html（近現代・国別）と country/<id>.html
両方＋各ページの年表        → chronology.html（世界史年表）

- index.html（トップ）、ancient.html、modern.html は毎回つくり直します。
- civ/ と country/ の個別ページは「まだ無いときだけ」ひな形をつくります。
  すでにあるページは手で肉付けしている前提なので上書きしません。
  ただし、古代の文明ページ末尾の「その後の国」リンク欄だけは毎回更新します。

使い方:  pip install openpyxl && python3 tools/build.py
"""
import html
import json
import re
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
    "アレクサンドロス大王とヘレニズム世界": ("hellenistic", "ペラ（マケドニアの都）", 40.756, 22.524),
    "ローマ": ("rome", "ローマ", 41.893, 12.483),
    "ビザンツ帝国（東ローマ帝国）": ("byzantium", "コンスタンティノープル（イスタンブル）", 41.008, 28.978),
    "ケルト": ("celts", "ハルシュタット", 47.562, 13.649),
    "ブリテン（鉄器時代・ローマ期）": ("britain", "ロンディニウム（ロンドン）", 51.513, -0.089),
    "アングロ・サクソン王国": ("anglo-saxons", "ウィンチェスター（ウェセックスの都）", 51.063, -1.308),
    "イングランド王国（ノルマン朝〜薔薇戦争）": ("england-medieval", "ロンドン（ロンドン塔）", 51.508, -0.076),
    "イングランド王国（テューダー朝・ステュアート朝）": ("tudor-stuart", "ロンドン（ホワイトホール）", 51.504, -0.126),
    "スコットランド王国": ("scotland", "エディンバラ", 55.949, -3.191),
    "インダス文明": ("indus", "モヘンジョ・ダロ", 27.329, 68.139),
    "マウリヤ朝": ("maurya", "パータリプトラ", 25.612, 85.144),
    "グプタ朝": ("gupta", "パータリプトラ", 25.612, 85.144),
    "ヴァルダナ朝": ("vardhana", "カナウジ", 27.055, 79.918),
    "ラージプート諸王国": ("rajput", "アジメール", 26.449, 74.639),
    "チョーラ朝": ("chola", "タンジャーヴール", 10.787, 79.138),
    "デリー・スルタン朝": ("delhi-sultanate", "デリー（クトゥブ・ミナール）", 28.524, 77.185),
    "ヴィジャヤナガル王国": ("vijayanagara", "ハンピ", 15.335, 76.460),
    "ムガル帝国": ("mughal", "アーグラ", 27.175, 78.042),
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
    "ヴァイキング（ノルマン人）": ("vikings", "ビルカ（スウェーデン）", 59.335, 17.543),
    "大モラヴィア王国": ("great-moravia", "ミクルチツェ", 48.799, 17.050),
    "キエフ・ルーシ": ("kievan-rus", "キエフ（キーウ）", 50.450, 30.523),
    "モスクワ大公国": ("muscovy", "モスクワ", 55.752, 37.617),
    "ポルトガル海上帝国": ("portuguese-empire", "リスボン", 38.722, -9.139),
    "スペイン帝国": ("spanish-empire", "マドリード", 40.417, -3.704),
    "突厥": ("gokturk", "オルホン川流域（ホショー・ツァイダム）", 47.560, 102.830),
    "アステカ": ("aztec", "テノチティトラン（メキシコシティ）", 19.435, -99.131),
    "インカ": ("inca", "クスコ", -13.532, -71.968),
    "モンゴル帝国": ("mongol-empire", "カラコルム", 47.197, 102.823),
    "オルメカ": ("olmec", "ラ・ベンタ", 18.103, -94.041),
    "マヤ": ("maya", "ティカル", 17.222, -89.623),
    "チャビン": ("chavin", "チャビン・デ・ワンタル", -9.593, -77.177),
    "ナスカ": ("nazca", "ナスカ", -14.739, -75.130),
    "扶南・アンコール朝（クメール王国）": ("khmer", "アンコール", 13.412, 103.867),
    "シュリーヴィジャヤ": ("srivijaya", "パレンバン", -2.976, 104.775),
    "マジャパヒト王国": ("majapahit", "トロウラン", -7.542, 112.388),
    "パガン朝": ("pagan", "パガン（バガン）", 21.172, 94.860),
    "大越（李朝・陳朝・黎朝）": ("dai-viet", "タンロン（ハノイ）", 21.034, 105.840),
    "アユタヤ朝": ("ayutthaya", "アユタヤ", 14.355, 100.568),
}

# 古代〜近世の一覧（ancient.html）で併記する英語名
CIV_EN = {
    "シュメール": "Sumer", "バビロニア": "Babylonia", "アッシリア": "Assyria", "ヒッタイト": "Hittites",
    "フェニキア": "Phoenicia", "イスラエル・ユダ王国": "Kingdoms of Israel and Judah",
    "ペルシア（アケメネス朝）": "Achaemenid Persian Empire", "パルティア": "Parthian Empire",
    "ペルシア（ササン朝）": "Sasanian Persian Empire", "エジプト": "Ancient Egypt", "クシュ": "Kingdom of Kush",
    "カルタゴ": "Carthage", "アクスム": "Kingdom of Aksum", "ギリシア": "Ancient Greece",
    "アレクサンドロス大王とヘレニズム世界": "Alexander the Great and the Hellenistic World", "ローマ": "Ancient Rome", "ビザンツ帝国（東ローマ帝国）": "Byzantine Empire (Eastern Roman Empire)",
    "ケルト": "The Celts", "ブリテン（鉄器時代・ローマ期）": "Britain (Iron Age and Roman Britain)",
    "アングロ・サクソン王国": "Anglo-Saxon Kingdoms",
    "イングランド王国（ノルマン朝〜薔薇戦争）": "Kingdom of England (Normans to the Wars of the Roses)",
    "イングランド王国（テューダー朝・ステュアート朝）": "Kingdom of England (Tudors and Stuarts)",
    "スコットランド王国": "Kingdom of Scotland", "インダス文明": "Indus Valley Civilization",
    "マウリヤ朝": "Maurya Empire", "グプタ朝": "Gupta Empire", "ヴァルダナ朝": "Vardhana Dynasty (Harsha)",
    "ラージプート諸王国": "Rajput Kingdoms", "チョーラ朝": "Chola Dynasty", "デリー・スルタン朝": "Delhi Sultanate",
    "ヴィジャヤナガル王国": "Vijayanagara Empire", "ムガル帝国": "Mughal Empire",
    "殷": "Shang Dynasty", "周": "Zhou Dynasty", "秦": "Qin Dynasty", "漢": "Han Dynasty",
    "朝鮮（古朝鮮〜三国時代）": "Korea (Gojoseon to the Three Kingdoms)", "日本（弥生〜飛鳥）": "Japan (Yayoi to Asuka)",
    "スキタイ": "Scythians", "匈奴": "Xiongnu", "セルジューク朝": "Seljuk Empire", "オスマン帝国": "Ottoman Empire",
    "ヴァイキング（ノルマン人）": "Vikings (Norsemen)", "大モラヴィア王国": "Great Moravia", "キエフ・ルーシ": "Kievan Rus'",
    "モスクワ大公国": "Grand Duchy of Moscow", "ポルトガル海上帝国": "Portuguese Empire", "スペイン帝国": "Spanish Empire",
    "突厥": "Göktürks (Turkic Khaganate)", "アステカ": "Aztec Empire", "インカ": "Inca Empire",
    "モンゴル帝国": "Mongol Empire", "オルメカ": "Olmec Civilization", "マヤ": "Maya Civilization",
    "チャビン": "Chavín Culture", "ナスカ": "Nazca Culture",
    "扶南・アンコール朝（クメール王国）": "Funan and the Khmer Empire (Angkor)", "シュリーヴィジャヤ": "Srivijaya",
    "マジャパヒト王国": "Majapahit Empire", "パガン朝": "Pagan Kingdom", "大越（李朝・陳朝・黎朝）": "Đại Việt (Lý, Trần and Lê Dynasties)",
    "アユタヤ朝": "Ayutthaya Kingdom",
}
AREA_EN = {
    "西アジア": "West Asia", "アフリカ": "Africa", "ヨーロッパ・地中海": "Europe and the Mediterranean",
    "ヨーロッパ": "Europe", "西ヨーロッパ": "Western Europe", "東ヨーロッパ": "Eastern Europe",
    "南アジア": "South Asia", "東アジア": "East Asia", "東南アジア": "Southeast Asia",
    "中央ユーラシア": "Central Eurasia", "南北アメリカ": "The Americas", "オセアニア": "Oceania",
}

COUNTRY_EN = {
    "トルコ共和国": "Republic of Türkiye", "イラン": "Iran", "イラク": "Iraq", "シリア": "Syria", "サウジアラビア": "Saudi Arabia",
    "イスラエル": "Israel", "エチオピア": "Ethiopia", "エジプト": "Egypt", "モロッコ": "Morocco", "アルジェリア": "Algeria",
    "南アフリカ": "South Africa", "イギリス": "United Kingdom", "フランス": "France", "スペイン": "Spain",
    "ポルトガル": "Portugal", "イタリア": "Italy", "マルタ": "Malta", "ギリシャ": "Greece", "ドイツ": "Germany",
    "スイス": "Switzerland", "オーストリア": "Austria", "ベルギー": "Belgium", "ルクセンブルク": "Luxembourg",
    "リヒテンシュタイン": "Liechtenstein", "モナコ": "Monaco", "スウェーデン": "Sweden", "ノルウェー": "Norway", "デンマーク": "Denmark",
    "フィンランド": "Finland", "アイスランド": "Iceland", "ポーランド": "Poland", "チェコ": "Czechia", "ロシア": "Russia",
    "ウクライナ": "Ukraine", "ハンガリー": "Hungary", "スロバキア": "Slovakia", "ルーマニア": "Romania",
    "ブルガリア": "Bulgaria", "セルビア": "Serbia", "アルバニア": "Albania", "スロベニア": "Slovenia",
    "クロアチア": "Croatia", "ジョージア": "Georgia", "ボスニア・ヘルツェゴビナ": "Bosnia and Herzegovina",
    "モンテネグロ": "Montenegro", "北マケドニア": "North Macedonia", "モルドバ": "Moldova", "ベラルーシ": "Belarus",
    "エストニア": "Estonia", "ラトビア": "Latvia", "リトアニア": "Lithuania", "アルメニア": "Armenia",
    "アゼルバイジャン": "Azerbaijan", "インド": "India", "パキスタン": "Pakistan", "バングラデシュ": "Bangladesh",
    "アフガニスタン": "Afghanistan", "ネパール": "Nepal", "ブータン": "Bhutan", "スリランカ": "Sri Lanka",
    "モルディブ": "Maldives", "中国": "China", "日本": "Japan", "韓国": "South Korea", "北朝鮮": "North Korea",
    "台湾": "Taiwan", "ベトナム": "Vietnam", "タイ": "Thailand", "カンボジア": "Cambodia", "ラオス": "Laos",
    "ミャンマー": "Myanmar", "マレーシア": "Malaysia", "シンガポール": "Singapore", "インドネシア": "Indonesia",
    "フィリピン": "Philippines", "ブルネイ": "Brunei", "東ティモール": "Timor-Leste", "香港": "Hong Kong", "マカオ": "Macau", "モンゴル": "Mongolia",
    "カザフスタン": "Kazakhstan", "ウズベキスタン": "Uzbekistan", "キルギス": "Kyrgyzstan", "タジキスタン": "Tajikistan",
    "トルクメニスタン": "Turkmenistan", "アメリカ合衆国": "United States", "カナダ": "Canada", "メキシコ": "Mexico",
    "ペルー": "Peru", "ブラジル": "Brazil", "コロンビア": "Colombia", "ベネズエラ": "Venezuela", "パラグアイ": "Paraguay",
    "アルゼンチン": "Argentina", "チリ": "Chile", "エクアドル": "Ecuador", "ボリビア": "Bolivia", "ウルグアイ": "Uruguay",
}
THEME_EN = {
    "age-of-discovery": "Age of Discovery", "diaspora": "Diasporas", "soviet-union": "The Soviet Union",
    "ww1": "World War I", "ww2": "World War II", "pacific-war": "Second Sino-Japanese War and the Pacific War",
    "native-americans": "Native Americans", "balkans": "The Balkans", "caribbean": "The Caribbean",
    "korean-war": "Korean War", "vietnam-war": "Vietnam War", "afghan-war": "Wars in Afghanistan",
    "reformation": "Reformation and Wars of Religion", "cossacks": "The Cossacks",
    "industrial-revolution": "Industrial Revolution", "cuban-missile-crisis": "Cuban Revolution and Cuban Missile Crisis",
    "american-revolution": "American Revolutionary War", "french-revolution": "French Revolution",
    "northern-ireland": "The Troubles (Northern Ireland)", "basque": "Basque Independence Movement",
    "katyn": "Katyn Massacre", "gibraltar": "History of Gibraltar",
    "algerian-war": "Algerian War of Independence",
    "intifada": "Intifada (Palestinian Uprisings)",
    "spanish-civil-war": "Spanish Civil War",
    "opium-war": "Opium Wars",
    "slave-trade": "Atlantic Slave Trade",
    "cultural-revolution": "Cultural Revolution", "tiananmen": "Tiananmen Square Protests and Massacre",
    "umbrella-movement": "Umbrella Movement", "arab-spring": "Arab Spring", "orange-revolution": "Orange Revolution",
    "spanish-morocco": "Spanish Protectorate in Morocco",
    "kosovo-war": "Kosovo War",
    "kurds": "The Kurds",
    "roma": "The Roma (Gypsies)",
    "taliban": "The Taliban", "islamic-state": "Islamic State (ISIS)", "iranian-revolution": "Iranian Revolution",
    "iran-iraq-war": "Iran–Iraq War", "fall-of-assad": "Fall of the Assad Regime",
    "germanic-migrations": "Migration Period (Germanic Migrations)", "baltic-states": "The Baltic States", "silk-road": "The Silk Road", "camino-de-santiago": "Camino de Santiago (Way of St. James)",
}

# 近現代の国名 → (ページID, 緯度, 経度)  ※地図の印は首都
COUNTRY_META = {
    "トルコ共和国": ("turkey", 39.933, 32.860),
    "イラン": ("iran", 35.689, 51.389),
    "イラク": ("iraq", 33.315, 44.366),
    "シリア": ("syria", 33.513, 36.292),
    "サウジアラビア": ("saudi-arabia", 24.713, 46.675),
    "イスラエル": ("israel", 31.778, 35.235),
    "エチオピア": ("ethiopia", 9.030, 38.740),
    "エジプト": ("egypt", 30.044, 31.236),
    "モロッコ": ("morocco", 34.020, -6.841),
    "アルジェリア": ("algeria", 36.754, 3.059),
    "南アフリカ": ("south-africa", -25.747, 28.188),
    "イギリス": ("uk", 51.507, -0.128),
    "フランス": ("france", 48.857, 2.352),
    "スペイン": ("spain", 40.417, -3.704),
    "ポルトガル": ("portugal", 38.722, -9.139),
    "イタリア": ("italy", 41.893, 12.483),
    "ギリシャ": ("greece", 37.984, 23.728),
    "ドイツ": ("germany", 52.520, 13.405),
    "ポーランド": ("poland", 52.230, 21.012),
    "チェコ": ("czechia", 50.075, 14.438),
    "ロシア": ("russia", 55.756, 37.617),
    "ウクライナ": ("ukraine", 50.450, 30.523),
    "ハンガリー": ("hungary", 47.498, 19.040),
    "スロバキア": ("slovakia", 48.149, 17.107),
    "ルーマニア": ("romania", 44.426, 26.102),
    "ブルガリア": ("bulgaria", 42.698, 23.322),
    "セルビア": ("serbia", 44.787, 20.457),
    "アルバニア": ("albania", 41.328, 19.819),
    "スロベニア": ("slovenia", 46.056, 14.506),
    "クロアチア": ("croatia", 45.815, 15.982),
    "ジョージア": ("georgia", 41.716, 44.783),
    "ボスニア・ヘルツェゴビナ": ("bosnia", 43.856, 18.413),
    "モンテネグロ": ("montenegro", 42.441, 19.263),
    "北マケドニア": ("north-macedonia", 41.998, 21.425),
    "モルドバ": ("moldova", 47.011, 28.864),
    "ベラルーシ": ("belarus", 53.902, 27.562),
    "エストニア": ("estonia", 59.437, 24.754),
    "ラトビア": ("latvia", 56.950, 24.105),
    "リトアニア": ("lithuania", 54.687, 25.280),
    "アルメニア": ("armenia", 40.179, 44.499),
    "アゼルバイジャン": ("azerbaijan", 40.409, 49.867),
    "インド": ("india", 28.614, 77.209),
    "パキスタン": ("pakistan", 33.684, 73.048),
    "バングラデシュ": ("bangladesh", 23.810, 90.413),
    "アフガニスタン": ("afghanistan", 34.555, 69.207),
    "ネパール": ("nepal", 27.717, 85.324),
    "ブータン": ("bhutan", 27.472, 89.639),
    "スリランカ": ("sri-lanka", 6.927, 79.861),
    "モルディブ": ("maldives", 4.175, 73.509),
    "中国": ("china", 39.904, 116.407),
    "日本": ("japan", 35.681, 139.767),
    "韓国": ("south-korea", 37.567, 126.978),
    "北朝鮮": ("north-korea", 39.019, 125.738),
    "台湾": ("taiwan", 25.033, 121.565),
    "モンゴル": ("mongolia", 47.886, 106.906),
    "カザフスタン": ("kazakhstan", 51.169, 71.449),
    "ウズベキスタン": ("uzbekistan", 41.311, 69.240),
    "キルギス": ("kyrgyzstan", 42.875, 74.612),
    "タジキスタン": ("tajikistan", 38.560, 68.774),
    "トルクメニスタン": ("turkmenistan", 37.960, 58.326),
    "アメリカ合衆国": ("usa", 38.907, -77.037),
    "カナダ": ("canada", 45.421, -75.697),
    "マルタ": ("malta", 35.899, 14.514),
    "スイス": ("switzerland", 46.948, 7.447),
    "オーストリア": ("austria", 48.208, 16.373),
    "ベルギー": ("belgium", 50.850, 4.352),
    "ルクセンブルク": ("luxembourg", 49.611, 6.130),
    "リヒテンシュタイン": ("liechtenstein", 47.141, 9.521),
    "モナコ": ("monaco", 43.738, 7.425),
    "スウェーデン": ("sweden", 59.329, 18.069),
    "ノルウェー": ("norway", 59.913, 10.752),
    "デンマーク": ("denmark", 55.676, 12.568),
    "フィンランド": ("finland", 60.170, 24.938),
    "アイスランド": ("iceland", 64.147, -21.942),
    "メキシコ": ("mexico", 19.433, -99.133),
    "ペルー": ("peru", -12.046, -77.043),
    "ブラジル": ("brazil", -15.794, -47.882),
    "コロンビア": ("colombia", 4.711, -74.072),
    "ベネズエラ": ("venezuela", 10.481, -66.904),
    "パラグアイ": ("paraguay", -25.264, -57.576),
    "アルゼンチン": ("argentina", -34.604, -58.382),
    "チリ": ("chile", -33.449, -70.669),
    "エクアドル": ("ecuador", -0.180, -78.468),
    "ボリビア": ("bolivia", -16.500, -68.150),
    "ウルグアイ": ("uruguay", -34.901, -56.164),
    "ベトナム": ("vietnam", 21.028, 105.854),
    "タイ": ("thailand", 13.756, 100.502),
    "カンボジア": ("cambodia", 11.556, 104.928),
    "ラオス": ("laos", 17.975, 102.633),
    "ミャンマー": ("myanmar", 16.840, 96.173),
    "マレーシア": ("malaysia", 3.139, 101.687),
    "シンガポール": ("singapore", 1.290, 103.852),
    "インドネシア": ("indonesia", -6.175, 106.827),
    "フィリピン": ("philippines", 14.599, 120.984),
    "ブルネイ": ("brunei", 4.903, 114.940),
    "東ティモール": ("timor-leste", -8.556, 125.560),
    "香港": ("hong-kong", 22.282, 114.159),
    "マカオ": ("macau", 22.199, 113.544),
}

# テーマページ（theme/<id>.html は手書き）。related に書いた文明・国のページに「関連テーマ」リンクが付く
THEMES = [
    dict(id="age-of-discovery", icon="⛵", title="大航海時代", era="15〜17世紀",
         desc="コロンブス、ヴァスコ・ダ・ガマ、マゼラン。海の道で世界がひとつにつながった時代",
         related=["civ/portuguese-empire", "civ/spanish-empire", "civ/aztec", "civ/inca",
                  "civ/ottoman", "country/portugal", "country/spain", "country/mexico",
                  "country/peru", "country/brazil", "country/japan", "country/usa",
                  "country/south-africa", "country/philippines", "country/indonesia", "country/malaysia", "country/timor-leste"]),
    dict(id="diaspora", icon="🕊️", title="ディアスポラ", era="紀元前8世紀〜現在",
         desc="故郷を離れ、世界に散らばった人びと。ユダヤ人、アフリカ系、華僑、日系人など",
         related=["civ/israel-judah", "civ/assyria", "civ/babylonia", "civ/achaemenid", "civ/rome",
                  "civ/ottoman", "civ/spanish-empire", "country/israel", "country/usa",
                  "country/brazil", "country/peru", "country/china", "country/india",
                  "country/japan", "country/uk", "country/south-africa", "country/malaysia", "country/singapore", "country/indonesia", "country/canada"]),
    dict(id="soviet-union", icon="🚩", title="ソビエト連邦", era="1917〜1991",
         desc="ロシア革命から解体まで。世界初の社会主義国家と冷戦の時代",
         related=["civ/muscovy", "civ/kievan-rus", "country/russia", "country/ukraine",
                  "country/georgia", "country/armenia", "country/azerbaijan", "country/moldova", "country/belarus", "country/estonia", "country/latvia", "country/lithuania", "country/kazakhstan", "country/uzbekistan", "country/kyrgyzstan", "country/tajikistan", "country/turkmenistan", "country/poland", "country/czechia", "country/germany",
                  "country/usa", "country/china", "country/mongolia", "country/north-korea",
                  "country/japan", "country/finland"]),
    dict(id="ww1", icon="⚔️", title="第一次世界大戦", era="1914〜1918",
         desc="サラエボの銃声から始まった初めての世界戦争。4つの帝国が消え、今の中東・東欧の国境が生まれた",
         related=["civ/ottoman", "country/germany", "country/france", "country/uk", "country/russia",
                  "country/turkey", "country/italy", "country/poland", "country/czechia",
                  "country/usa", "country/japan", "country/iraq", "country/israel", "country/canada", "country/malta", "country/belgium", "country/austria", "country/luxembourg"]),
    dict(id="ww2", icon="🌍", title="第二次世界大戦", era="1939〜1945",
         desc="ナチス・ドイツの侵略から原爆と終戦まで。ホロコースト、国際連合、冷戦の始まり",
         related=["country/germany", "country/italy", "country/france", "country/uk", "country/russia",
                  "country/ukraine", "country/poland", "country/czechia", "country/usa",
                  "country/japan", "country/china", "country/israel", "country/india", "country/philippines", "country/indonesia", "country/myanmar", "country/canada", "country/malta", "country/belgium", "country/norway", "country/denmark", "country/finland", "country/switzerland", "country/austria", "country/luxembourg", "country/monaco"]),
    dict(id="pacific-war", icon="🌊", title="日中戦争・太平洋戦争", era="1937〜1945",
         desc="盧溝橋事件と中国大陸での戦いから、真珠湾、沖縄戦、広島・長崎、終戦まで",
         related=["country/japan", "country/usa", "country/china", "country/south-korea",
                  "country/north-korea", "country/taiwan", "country/uk", "country/india", "country/russia", "country/philippines", "country/indonesia", "country/malaysia", "country/singapore", "country/myanmar", "country/thailand", "country/vietnam", "country/timor-leste"]),    dict(id="native-americans", icon="🪶", title="ネイティブ・アメリカン（アメリカ先住民）", era="先史時代〜現在",
         desc="「アメリカインディアン」と呼ばれてきた北米先住民。多様な文化、強制移住と抵抗、そして今",
         related=["country/usa", "country/mexico", "civ/aztec", "civ/maya", "civ/spanish-empire",
                  "country/uk", "country/france", "country/canada"]),    dict(id="balkans", icon="🏔️", title="バルカン半島", era="古代〜現在",
         desc="「ヨーロッパの火薬庫」。ビザンツとオスマン、民族の独立、ユーゴスラビアの成立と解体",
         related=["civ/greece", "civ/hellenistic", "civ/rome", "civ/ottoman", "civ/great-moravia", "civ/kievan-rus",
                  "country/greece", "country/turkey", "country/russia", "country/italy",
                  "country/serbia", "country/croatia", "country/slovenia", "country/albania",
                  "country/bulgaria", "country/romania", "country/hungary",
                  "country/bosnia", "country/montenegro", "country/north-macedonia", "country/austria"]),    dict(id="caribbean", icon="🏝️", title="カリブ海地域", era="先住民の時代〜現在",
         desc="コロンブスの到着、砂糖と奴隷制、海賊、ハイチ革命、キューバ革命。世界史が詰まった島々",
         related=["civ/spanish-empire", "civ/aztec", "civ/maya", "country/spain", "country/uk",
                  "country/france", "country/usa", "country/mexico", "country/india",
                  "country/ethiopia"]),    dict(id="korean-war", icon="🪖", title="朝鮮戦争", era="1950〜1953",
         desc="38度線を越えた北の攻撃から休戦まで。今も続く南北分断の始まり",
         related=["country/south-korea", "country/north-korea", "country/china", "country/usa",
                  "country/japan", "country/russia"]),
    dict(id="vietnam-war", icon="🚁", title="ベトナム戦争", era="1955〜1975",
         desc="独立戦争からアメリカの介入、反戦運動、サイゴン陥落と統一まで",
         related=["country/usa", "country/france", "country/china", "country/south-korea",
                  "country/japan", "country/russia", "country/vietnam", "country/cambodia", "country/laos", "country/thailand", "country/philippines"]),
    dict(id="afghan-war", icon="⛰️", title="アフガン戦争", era="1979〜2021",
         desc="ソ連の侵攻、タリバンの台頭、9・11とアメリカの20年戦争。中村哲の用水路",
         related=["country/afghanistan", "country/pakistan", "country/iran", "country/russia", "country/usa",
                  "country/uk", "country/saudi-arabia", "country/japan", "civ/mughal"]),    dict(id="reformation", icon="✝️", title="宗教改革と宗教戦争", era="1517〜1648",
         desc="ルターの95か条からユグノー戦争、三十年戦争まで。カトリックとプロテスタントの分裂",
         related=["country/germany", "country/france", "country/uk", "country/spain", "country/czechia",
                  "country/italy", "country/usa", "civ/tudor-stuart", "civ/scotland",
                  "civ/spanish-empire", "civ/england-medieval", "country/switzerland", "country/sweden", "country/denmark", "country/norway", "country/belgium", "country/austria"]),    dict(id="cossacks", icon="🐎", title="コサック", era="15世紀〜現在",
         desc="草原の自由な騎馬の戦士。ウクライナのヘトマン国家、シベリア征服、帝国の兵士、革命と弾圧",
         related=["country/ukraine", "country/russia", "country/poland", "country/kazakhstan",
                  "civ/muscovy", "civ/kievan-rus", "civ/ottoman"]),    dict(id="industrial-revolution", icon="🏭", title="産業革命", era="18世紀後半〜20世紀初め",
         desc="綿と蒸気機関から鉄道、電気、自動車へ。工業の時代の始まりと労働問題",
         related=["country/uk", "country/france", "country/germany", "country/usa", "country/japan",
                  "country/india", "civ/tudor-stuart", "civ/scotland", "country/belgium"]),
    dict(id="cuban-missile-crisis", icon="🇨🇺", title="キューバ革命とキューバ危機", era="1953〜1962",
         desc="カストロとゲバラの革命から、米ソが核戦争の寸前まで向き合った13日間、そして今のキューバまで",
         related=["country/usa", "country/russia", "country/turkey", "country/italy", "country/japan",
                  "country/argentina", "country/bolivia", "country/venezuela"]),
    dict(id="american-revolution", icon="🦅", title="アメリカ独立戦争", era="1775〜1783",
         desc="「代表なくして課税なし」から独立宣言、ヨークタウンの勝利、合衆国憲法まで",
         related=["country/usa", "country/uk", "country/france", "country/canada", "country/spain", "country/germany"]),
    dict(id="french-revolution", icon="🇫🇷", title="フランス革命", era="1789〜1799",
         desc="バスティーユ襲撃と人権宣言から、王の処刑、恐怖政治、ナポレオンの登場まで",
         related=["country/france", "country/austria", "country/uk", "country/belgium", "country/italy",
                  "country/switzerland", "country/spain", "country/germany", "country/japan"]),
    dict(id="northern-ireland", icon="☘️", title="北アイルランド紛争", era="1968〜1998",
         desc="カトリックとプロテスタント、アイルランドとイギリス。約3500人が亡くなった紛争と和平",
         related=["country/uk", "civ/celts", "country/usa"]),
    dict(id="basque", icon="🏔️", title="バスク独立運動", era="1959〜2018",
         desc="ヨーロッパ最古の言葉を守る人びと。ゲルニカ爆撃、ETAのテロ、そして武装闘争の終わり",
         related=["country/spain", "country/france", "civ/spanish-empire"]),
    dict(id="katyn", icon="🌲", title="カチンの森虐殺事件", era="1940",
         desc="ソ連が約2万2000人のポーランド人将校や知識人を銃殺した事件と、50年続いたうそ",
         related=["country/poland", "country/russia", "country/ukraine", "country/belarus", "country/germany"]),
    dict(id="gibraltar", icon="🪨", title="ジブラルタルの歴史", era="711〜現在",
         desc="地中海の出入り口にそびえる岩山。ターリクの上陸からイギリスの要塞、スペインとの300年の領土問題まで",
         related=["country/uk", "country/spain", "country/morocco", "country/malta", "civ/spanish-empire"]),
    dict(id="algerian-war", icon="🇩🇿", title="アルジェリア戦争", era="1954〜1962",
         desc="フランスからの独立をめぐる8年間の戦争。アルジェの戦い、拷問、ド・ゴール、そして今も続く記憶の争い",
         related=["country/algeria", "country/france", "country/morocco", "country/egypt"]),
    dict(id="intifada", icon="✊", title="インティファーダ", era="1987〜1993／2000〜2005",
         desc="イスラエルの占領に対するパレスチナ人の二度の民衆蜂起。石の蜂起から自爆テロ、オスロ合意と分離壁まで",
         related=["country/israel", "country/egypt", "country/usa", "country/iran"]),
    dict(id="spanish-civil-war", icon="🇪🇸", title="スペイン内戦", era="1936〜1939",
         desc="共和国とフランコの反乱軍が戦った3年間。ゲルニカ、国際旅団、そして第二次世界大戦の前哨戦",
         related=["country/spain", "country/germany", "country/italy", "country/russia", "country/mexico", "country/france"]),
    dict(id="opium-war", icon="🚬", title="アヘン戦争", era="1840〜1842／1856〜1860",
         desc="茶とアヘンをめぐる英中の戦争。南京条約と香港割譲、そして中国の「屈辱の100年」の始まり",
         related=["country/china", "country/hong-kong", "country/macau", "country/uk", "country/india", "country/japan"]),
    dict(id="slave-trade", icon="⛓️", title="奴隷貿易", era="15世紀〜19世紀",
         desc="約1250万人のアフリカの人びとが大西洋を越えて運ばれた歴史。三角貿易、中間航路、廃止運動、そして今に残るもの",
         related=["country/portugal", "country/uk", "country/france", "country/spain", "country/brazil", "country/usa",
                  "country/colombia", "country/south-africa", "civ/portuguese-empire", "civ/spanish-empire"]),
    dict(id="cultural-revolution", icon="📕", title="文化大革命", era="1966〜1976",
         desc="毛沢東が若者たちを動員して始めた10年の政治運動。紅衛兵、四人組、そして失われた世代",
         related=["country/china", "country/cambodia"]),
    dict(id="tiananmen", icon="🏛️", title="天安門事件", era="1989",
         desc="北京の天安門広場で民主化を求めた学生と市民を、軍が武力で鎮圧した事件",
         related=["country/china", "country/hong-kong", "country/taiwan"]),
    dict(id="umbrella-movement", icon="☂️", title="雨傘運動", era="2014",
         desc="本当の普通選挙を求めて、香港の若者たちが79日間道路を占拠した運動",
         related=["country/hong-kong", "country/china", "country/taiwan"]),
    dict(id="arab-spring", icon="🌹", title="アラブの春", era="2010〜2012",
         desc="チュニジアから広がった民主化を求める民衆の抗議。独裁の崩壊と、その後の内戦や揺り戻し",
         related=["country/egypt", "country/morocco", "country/algeria", "country/saudi-arabia", "country/iran", "country/turkey"]),
    dict(id="orange-revolution", icon="🍊", title="オレンジ革命", era="2004〜2005",
         desc="不正選挙に抗議してキーウの独立広場を埋めたオレンジの人波。ウクライナの民主化と、ロシアとの対立の始まり",
         related=["country/ukraine", "country/russia", "country/georgia", "country/kyrgyzstan"]),
    dict(id="spanish-morocco", icon="🇪🇸", title="スペイン保護領モロッコ", era="1912〜1956",
         desc="スペインが北モロッコを治めた44年間。リフ戦争とアヌアルの惨事、そしてスペイン内戦はここから始まった",
         related=["country/morocco", "country/spain", "theme/spanish-civil-war", "theme/gibraltar", "country/france", "theme/algerian-war"]),
    dict(id="kosovo-war", icon="⚔️", title="コソボ紛争", era="1998〜1999",
         desc="セルビアとアルバニア系住民が争ったコソボの戦争。NATOの78日間の空爆、難民、そして2008年の独立宣言",
         related=["theme/balkans", "country/serbia", "country/albania", "country/north-macedonia", "country/montenegro", "country/russia"]),
    dict(id="kurds", icon="☀️", title="クルド人", era="古代〜現在",
         desc="国を持たない世界最大の民族。トルコ・イラク・イラン・シリアに分けられたクルド人の歴史と、自治・独立をめぐる戦い",
         related=["country/turkey", "country/iraq", "country/iran", "theme/arab-spring", "theme/ww1", "theme/diaspora"]),
    dict(id="roma", icon="🎻", title="ロマ（ジプシー）", era="10世紀ごろ〜現在",
         desc="インドから旅立ち、ヨーロッパ最大の少数民族となったロマ。「ジプシー」という呼び名、奴隷制、ナチスによる虐殺、今も続く差別",
         related=["country/india", "country/romania", "country/hungary", "country/spain", "theme/ww2", "theme/diaspora"]),
    dict(id="taliban", icon="🏳️", title="タリバン", era="1994〜現在",
         desc="アフガニスタンの内戦から生まれたイスラーム主義の勢力。2度の政権、アメリカとの20年の戦争、女子教育の禁止",
         related=["country/afghanistan", "country/pakistan", "theme/afghan-war", "theme/islamic-state", "country/usa"]),
    dict(id="islamic-state", icon="🏴", title="イスラム国（IS）", era="2014〜2019（「カリフ国」）",
         desc="イラクとシリアにまたがって「カリフ国」を名乗った過激派組織。虐殺とテロ、領土を失った後も続く活動",
         related=["country/iraq", "country/syria", "theme/fall-of-assad", "theme/kurds", "theme/taliban", "theme/arab-spring"]),
    dict(id="iranian-revolution", icon="🕌", title="イラン革命", era="1978〜1979",
         desc="王政を倒し、シーア派の法学者が治めるイスラム共和国をつくった革命。アメリカ大使館人質事件から2026年の戦争まで",
         related=["country/iran", "theme/iran-iraq-war", "country/usa", "country/israel", "theme/kurds"]),
    dict(id="iran-iraq-war", icon="💥", title="イラン・イラク戦争", era="1980〜1988",
         desc="革命直後のイランにイラクが攻め込んだ8年の戦争。化学兵器、タンカー戦争、そして何も変わらなかった国境",
         related=["country/iran", "country/iraq", "theme/iranian-revolution", "theme/kurds", "country/saudi-arabia"]),
    dict(id="fall-of-assad", icon="🌅", title="アサド政権の崩壊", era="2024",
         desc="54年続いたアサド家の独裁が11日間で崩れた。シリア内戦の終わりと、新しいシリアの希望と不安",
         related=["country/syria", "theme/arab-spring", "theme/islamic-state", "theme/kurds", "country/russia", "country/turkey"]),
    dict(id="germanic-migrations", icon="🏹", title="ゲルマン民族大移動", era="375〜6世紀",
         desc="フン人に押されたゲルマン系の人びとがローマ帝国に入り、西ローマ帝国が滅びた。今のヨーロッパの国々が生まれるまで",
         related=["civ/rome", "civ/byzantium", "civ/anglo-saxons", "civ/vikings", "country/france", "country/germany"]),
    dict(id="baltic-states", icon="🤝", title="バルト三国", era="13世紀〜現在",
         desc="大国にはさまれたエストニア・ラトビア・リトアニア。十字軍、ロシア帝国、ソ連による併合、歌と人間の鎖による独立回復",
         related=["country/estonia", "country/latvia", "country/lithuania", "country/russia", "country/poland", "theme/soviet-union", "theme/ww2"]),
    dict(id="silk-road", icon="🐫", title="シルクロード", era="前2世紀〜15世紀",
         desc="中国と地中海を結び、絹や紙、仏教やイスラームが行き来した東西交流の道。オアシスの町、遊牧の帝国、正倉院まで",
         related=["civ/han", "civ/parthia", "civ/sasanian", "civ/gokturk", "civ/mongol-empire", "country/china", "country/uzbekistan", "country/kazakhstan", "country/kyrgyzstan", "country/tajikistan", "country/turkmenistan", "country/japan"]),
    dict(id="camino-de-santiago", icon="🐚", title="サンティアゴの巡礼", era="9世紀〜現在",
         desc="聖ヤコブの墓をめざし、ヨーロッパ中から人びとが歩いた道。中世の黄金時代、衰えと復活、熊野古道との姉妹道",
         related=["country/spain", "country/france", "country/portugal", "country/japan", "civ/spanish-empire", "theme/reformation"]),
]

AREA_META = {
    "西アジア": ("west-asia", "🏺"),
    "アフリカ": ("africa", "🐪"),
    "ヨーロッパ・地中海": ("europe", "🏛️"),
    "ヨーロッパ": ("europe", "🏰"),
    "西ヨーロッパ": ("west-europe", "🏰"),
    "東ヨーロッパ": ("east-europe", "⛪"),
    "南アジア": ("south-asia", "🪷"),
    "東アジア": ("east-asia", "🐉"),
    "東南アジア": ("southeast-asia", "🌴"),
    "中央ユーラシア": ("central-eurasia", "🐎"),
    "南北アメリカ": ("americas", "🌽"),
}

e = html.escape


# ---------------------------------------------------------------- data

def load_civs(wb):
    rows = []
    for r in wb.worksheets[0].iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        area, name, era, place, people, legacy, links, start = r[:8]
        cid, city, lat, lon = CIV_META[name]
        rows.append(dict(area=area, name=name, era=era, place=place, people=people,
                         legacy=legacy, links=links, start=int(start), id=cid,
                         city=city, lat=lat, lon=lon))
    return rows


def load_countries(wb):
    rows = []
    for r in wb["近現代（国別）"].iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        area, name, era, capital, people, events, links, start, prev = r[:9]
        cid, lat, lon = COUNTRY_META[name]
        rows.append(dict(area=area, name=name, era=era, place=capital, people=people,
                         legacy=events, links=links, start=int(start), id=cid,
                         city=capital, lat=lat, lon=lon,
                         prev=[p.strip() for p in (prev or "").split(",") if p.strip()]))
    return rows


# ---------------------------------------------------------------- pieces

def page_head(title, prefix, desc):
    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(title)}</title>
<meta name="description" content="{e(desc)}">
<meta name="theme-color" content="#5b3a1e">
<link rel="stylesheet" href="{prefix}assets/style.css?v=20261218a">
</head>
"""


def section_tabs(current, english=False):
    tabs = [("index.html", "home", "🏠 トップ", "Home"), ("ancient.html", "ancient", "🏛️ 古代〜近世", "Ancient"),
            ("modern.html", "modern", "🌐 近現代", "Modern"), ("chronology.html", "chronology", "📅 年表", "Timeline")]
    return "\n".join(
        f'      <a href="{h}"{" aria-current=\"page\"" if k == current else ""}>{t}'
        + (f' <span class="en">{en}</span>' if english else "") + '</a>'
        for h, k, t, en in tabs)


def map_block(r):
    d = 6
    bbox = f"{r['lon']-d},{r['lat']-d*0.7},{r['lon']+d},{r['lat']+d*0.7}"
    osm = (f"https://www.openstreetmap.org/export/embed.html?bbox={bbox}"
           f"&layer=mapnik&marker={r['lat']},{r['lon']}")
    big = f"https://www.openstreetmap.org/?mlat={r['lat']}&mlon={r['lon']}#map=6/{r['lat']}/{r['lon']}"
    return f"""      <div class="map">
        <iframe src="{osm}" loading="lazy" title="{e(r['name'])}の中心地の地図"></iframe>
      </div>
      <p class="map-link"><a href="{big}" target="_blank" rel="noopener">大きな地図で見る</a></p>"""


def li_list(text):
    return "".join(f"<li>{e(p.strip())}</li>" for p in text.split("、"))


# ---------------------------------------------------------------- list pages

def build_home(civs, countries):
    return page_head("世界史を知ろう", "", "文明・王国と国の歴史をエリア別・年代順に参照できるサイト") + f"""<body class="home">
  <header class="site-header">
    <h1>世界史を知ろう</h1>
    <p class="lead">文明・王国と国の歴史を、エリア別と年代順でたどる参照サイト</p>
  </header>

  <main class="gates">
    <a class="gate gate-ancient" href="ancient.html">
      <span class="gate-icon">🏛️</span>
      <span class="gate-title">古代〜近世 <span class="en">Ancient to Early Modern</span></span>
      <span class="gate-sub">文明・王国別</span>
      <span class="gate-desc">シュメールやエジプトから、オスマン帝国やスペイン帝国まで。{len(civs)}の文明・王国</span>
    </a>
    <a class="gate gate-modern" href="modern.html">
      <span class="gate-icon">🌐</span>
      <span class="gate-title">近現代 <span class="en">Modern History</span></span>
      <span class="gate-sub">国別</span>
      <span class="gate-desc">いまの国ができてから現在まで。{len(countries)}か国</span>
    </a>
    <a class="gate gate-chrono" href="chronology.html">
      <span class="gate-icon">📅</span>
      <span class="gate-title">世界史年表 <span class="en">World History Timeline</span></span>
      <span class="gate-sub">全エリアを年代順に</span>
      <span class="gate-desc">文明・国の始まりと主な出来事を、一本の年表でたどる</span>
    </a>
  </main>

  <section class="themes">
    <h2>🧭 テーマで見る <span class="en">Themes</span></h2>
    <div class="theme-search">
      <input id="theme-search" type="search" placeholder="テーマを語句で検索（例：難民、日本、1989）/ Search themes" aria-label="テーマを語句で検索">
      <p id="theme-count" class="theme-count" hidden></p>
    </div>
    <ul class="cards" id="theme-cards">
{theme_cards()}
    </ul>
    <p id="theme-no-hit" class="theme-count" hidden>見つかりませんでした。<span class="en">No results.</span></p>
  </section>

  <footer class="site-footer">
    <p>年代はおおよその目安です（諸説あり）。</p>
  </footer>
  <script src="assets/theme-search.js?v=20261218b"></script>
</body>
</html>
"""


def theme_cards(prefix=""):
    return "\n".join(f"""      <li class="card area-theme" data-id="{t['id']}">
        <a href="{prefix}theme/{t['id']}.html">
          <span class="card-name">{t['icon']} {e(t['title'])} <span class="en">{e(THEME_EN.get(t['id'], ""))}</span></span>
          <span class="card-era">{e(t['era'])}</span>
          <span class="card-legacy">{e(t['desc'])}</span>
        </a>
      </li>""" for t in THEMES)


def build_list(rows, mode):
    ancient = mode == "ancient"
    sub = "civ" if ancient else "country"
    title = "古代〜近世（文明・王国別）" if ancient else "近現代（国別）"
    en = lambda s: f' <span class="en">{e(s)}</span>' if s else ""
    name_en = CIV_EN if ancient else COUNTRY_EN
    placeholder = "文明・人物・キーワードで検索 / Search" if ancient else "国・人物・出来事で検索 / Search"
    pin, legacy_icon = ("📍", "") if ancient else ("🏙️ 首都：", "📌 ")

    areas = []
    for r in rows:
        if r["area"] not in areas:
            areas.append(r["area"])
    nav = "\n".join(
        f'      <a href="#{AREA_META[a][0]}">{AREA_META[a][1]} {e(a)}{en(AREA_EN.get(a, ""))}</a>' for a in areas)

    sections = []
    for a in areas:
        aid, icon = AREA_META[a]
        cards = []
        for r in [x for x in rows if x["area"] == a]:
            cards.append(f"""        <li class="card" data-start="{r['start']}" data-area="{aid}">
          <a href="{sub}/{r['id']}.html">
            <span class="card-area">{icon} {e(a)}{en(AREA_EN.get(a, ""))}</span>
            <span class="card-name">{e(r['name'])}{en(name_en.get(r['name'], ""))}</span>
            <span class="card-era">{e(r['era'])}</span>
            <span class="card-place">{pin} {e(r['place'])}</span>
            <span class="card-people">👑 {e(r['people'])}</span>
            <span class="card-legacy">{legacy_icon}{e(r['legacy'])}</span>
          </a>
        </li>""")
        sections.append(f"""    <section class="area area-{aid}" id="{aid}">
      <h2>{icon} {e(a)}{en(AREA_EN.get(a, ""))} <small>{len(cards)}</small></h2>
      <ul class="cards">
{chr(10).join(cards)}
      </ul>
    </section>""")

    howto = ("いつ When／どこ Where／誰 Who／何を残したか Legacy／宗教 Religion／どことつながったか Connections" if ancient
             else "いつ When／どこ Where／誰 Who／主な出来事 Key Events／宗教 Religion／どことつながったか Connections／前の時代 Earlier Eras")
    return page_head(f"{title}｜世界史を知ろう" + (" / Ancient to Early Modern" if ancient else " / Modern History"), "", f"世界史を知ろう：{title}の一覧") + f"""<body class="home list-{mode}" data-mode="{mode}">
  <header class="site-header small">
    <p class="home-link"><a href="index.html">🏠 世界史を知ろう トップへ</a></p>
    <h1>{title}{en("Ancient to Early Modern: Civilizations and Kingdoms" if ancient else "Modern History: Countries")}</h1>
  </header>

  <nav class="section-tabs" aria-label="時代">
{section_tabs(mode, True)}
  </nav>

  <div class="toolbar">
    <input id="search" type="search" placeholder="{placeholder}" aria-label="検索">
    <div class="view-switch" role="tablist">
      <button id="view-area" class="active" type="button">エリア別{en("By Region")}</button>
      <button id="view-time" type="button">年代順{en("By Date")}</button>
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

  <p id="no-hit" hidden>見つかりませんでした。{en("No results.")}</p>

  <footer class="site-footer">
    <p>各ページの見かた：{howto}</p>
    <p>年代はおおよその目安です（諸説あり）。{en("Dates are approximate.")}</p>
  </footer>
  <script src="assets/main.js?v=20261216c"></script>
</body>
</html>
"""


# ---------------------------------------------------------------- chronology

PERIODS = [(-10**6, -3001, "紀元前3001年より前", "Before 3000 BC"), (-3000, -2001, "紀元前3000〜前2001年", "3000–2001 BC"),
           (-2000, -1001, "紀元前2000〜前1001年", "2000–1001 BC"), (-1000, -1, "紀元前1000〜前1年", "1000–1 BC"),
           (1, 500, "1〜500年", "AD 1–500"), (501, 1000, "501〜1000年", "501–1000"), (1001, 1500, "1001〜1500年", "1001–1500"),
           (1501, 1800, "1501〜1800年", "1501–1800"), (1801, 1900, "1801〜1900年", "1801–1900"),
           (1901, 1945, "1901〜1945年", "1901–1945"), (1946, 10**6, "1946年〜現在", "1946–present")]

STEP_RE = re.compile(r"<li><span>(.*?)</span>(.*?)</li>")
YEAR_RE = re.compile(r"(前)?\s*(\d+)")


def parse_year(label):
    m = YEAR_RE.search(label)
    if not m:
        return None
    y = int(m.group(2))
    return -y if m.group(1) else y


def year_text(y):
    return f"前{-y}年" if y < 0 else f"{y}年"


def chrono_entries(civs, countries):
    """一覧の「始まり」と、肉付けしたページの年表（.steps）から出来事を集める。"""
    out = []
    for kind, rows, sub in (("civ", civs, "civ"), ("country", countries, "country")):
        en = (CIV_EN if kind == "civ" else COUNTRY_EN).get
        for r in rows:
            aid, icon = AREA_META[r["area"]]
            href = f"{sub}/{r['id']}.html"
            page = (ROOT / sub / f"{r['id']}.html")
            steps = STEP_RE.findall(page.read_text(encoding="utf-8")) if page.exists() else []
            if steps:
                for lab, text in steps:
                    y = parse_year(lab)
                    if y is not None:
                        out.append(dict(y=y, label=lab, area=r["area"], aid=aid, icon=icon,
                                        name=r["name"], en=en(r["name"], ""), href=href,
                                        text=re.sub("<.*?>", "", text), major=False))
            else:
                lab = r["era"].split("〜")[0].split("／")[0] if kind == "civ" else r["era"].split("／")[0]
                text = (f"{r['name']}がおこる" if kind == "civ" else f"{r['name']}：{r['era'].split('／')[0]}")
                out.append(dict(y=r["start"], label=lab if kind == "civ" else year_text(r["start"]),
                                area=r["area"], aid=aid, icon=icon, name=r["name"], en=en(r["name"], ""), href=href,
                                text=text, major=True))
    for t in THEMES:
        page = ROOT / "theme" / f"{t['id']}.html"
        if not page.exists():
            continue
        for lab, text in STEP_RE.findall(page.read_text(encoding="utf-8")):
            y = parse_year(lab)
            if y is not None:
                out.append(dict(y=y, label=lab, area="テーマ", aid="theme", icon=t["icon"],
                                name=t["title"], en=THEME_EN.get(t["id"], ""), href=f"theme/{t['id']}.html",
                                text=re.sub("<.*?>", "", text), major=False))
    out.sort(key=lambda x: (x["y"], x["name"]))
    return out


def build_chronology(civs, countries):
    entries = chrono_entries(civs, countries)
    areas = []
    for a in list(dict.fromkeys([r["area"] for r in civs] + [r["area"] for r in countries])):
        aid = AREA_META[a][0]
        if aid not in [x[0] for x in areas]:
            areas.append((aid, AREA_META[a][1], "ヨーロッパ（古代〜近世）" if aid == "europe" else a,
                          "Europe (Ancient to Early Modern)" if aid == "europe" else AREA_EN.get(a, "")))
    # 西・東ヨーロッパ（近現代）は「ヨーロッパ（古代〜近世）」のすぐ後ろに並べる
    order = [x[0] for x in areas]
    if "europe" in order:
        eu = [x for x in areas if x[0] in ("west-europe", "east-europe")]
        rest = [x for x in areas if x[0] not in ("west-europe", "east-europe")]
        i = [x[0] for x in rest].index("europe") + 1
        areas = rest[:i] + eu + rest[i:]
    if THEMES:
        areas.append(("theme", "🧭", "テーマ", "Themes"))
    chips = "\n".join(f'      <button type="button" data-area="{aid}">{icon} {e(n)} <span class="en">{e(n_en)}</span></button>'
                      for aid, icon, n, n_en in areas)
    blocks = []
    for lo, hi, title, title_en in PERIODS:
        items = [x for x in entries if lo <= x["y"] <= hi]
        if not items:
            continue
        lis = "\n".join(f"""        <li class="ev area-{x['aid']}{' major' if x['major'] else ''}" data-area="{x['aid']}">
          <span class="ev-year">{e(x['label'])}</span>
          <a class="ev-name" href="{x['href']}">{x['icon']} {e(x['name'])}{' <span class="en">' + e(x['en']) + '</span>' if x['en'] else ''}</a>
          <span class="ev-text">{e(x['text'])}</span>
        </li>""" for x in items)
        blocks.append(f"""    <section class="period">
      <h2>{title} <span class="en">{title_en}</span></h2>
      <ol class="chrono">
{lis}
      </ol>
    </section>""")
    return page_head("世界史年表｜世界史を知ろう / World History Timeline", "", "世界の文明・国の始まりと主な出来事の年表") + f"""<body class="home list-chronology">
  <header class="site-header small">
    <p class="home-link"><a href="index.html">🏠 世界史を知ろう トップへ</a></p>
    <h1>世界史年表 <span class="en">World History Timeline</span></h1>
  </header>

  <nav class="section-tabs" aria-label="時代">
{section_tabs("chronology", True)}
  </nav>

  <nav class="area-filter" aria-label="エリアで絞り込み">
      <button type="button" data-area="" class="active">すべて <span class="en">All</span></button>
{chips}
  </nav>

  <main class="chrono-body">
{chr(10).join(blocks)}
  </main>

  <footer class="site-footer">
    <p>各文明・国の「始まり」と、くわしく書いたページの年表から自動でまとめています。 <span class="en">Compiled from the timelines on each page.</span></p>
    <p>年代はおおよその目安です（諸説あり）。</p>
  </footer>
  <script>
  document.querySelectorAll('.area-filter button').forEach(function (b) {{
    b.addEventListener('click', function () {{
      document.querySelectorAll('.area-filter button').forEach(function (x) {{ x.classList.toggle('active', x === b); }});
      var a = b.dataset.area;
      document.querySelectorAll('.ev').forEach(function (li) {{
        var off = !!a && li.dataset.area !== a;
        li.hidden = off; li.style.display = off ? 'none' : '';
      }});
      document.querySelectorAll('.period').forEach(function (s) {{
        var off = !s.querySelector('.ev:not([hidden])');
        s.hidden = off; s.style.display = off ? 'none' : '';
      }});
    }});
  }});
  </script>
</body>
</html>
"""


# ---------------------------------------------------------------- detail pages

def build_civ(r):
    aid, icon = AREA_META[r["area"]]
    return page_head(f"{r['name']}｜世界史を知ろう", "../",
                     f"{r['name']}（{r['era']}）の概要") + f"""<body class="civ area-{aid}">
  <header class="civ-header">
    <nav class="crumbs"><a class="back" href="../index.html">🏠 トップ</a><a class="back" href="../ancient.html#{aid}">← 一覧へ</a></nav>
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
{map_block(r)}
    </section>

    <section class="facet">
      <h2>👑 誰</h2>
      <ul>{li_list(r['people'])}</ul>
      <p class="todo">人物ごとの説明を追記予定</p>
    </section>

    <section class="facet">
      <h2>📜 何を残したか</h2>
      <ul>{li_list(r['legacy'])}</ul>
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


def build_country(r, civ_by_id):
    aid, icon = AREA_META[r["area"]]
    prev = "".join(
        f'<a href="../civ/{p}.html">{e(civ_by_id[p]["name"])}</a>' for p in r["prev"] if p in civ_by_id)
    prev_block = (f"""    <nav class="series">
      <p>⏪ 前の時代（古代〜近世）</p>
      <div>{prev}</div>
    </nav>
""" if prev else "")
    return page_head(f"{r['name']}｜近現代｜世界史を知ろう", "../",
                     f"{r['name']}の近現代史（{r['era']}〜）") + f"""<body class="civ country area-{aid}">
  <header class="civ-header">
    <nav class="crumbs"><a class="back" href="../index.html">🏠 トップ</a><a class="back" href="../modern.html#{aid}">← 近現代の一覧へ</a></nav>
    <p class="civ-area">{icon} {e(r['area'])}・近現代</p>
    <h1>{e(r['name'])}</h1>
    <p class="civ-era">{e(r['era'])}〜現在</p>
  </header>

  <main class="civ-body">
    <!-- このページは下書きです。各セクションを自由に書き足してください。 -->
    <section class="facet">
      <h2>🕰️ いつ</h2>
      <p>始まり：<strong>{e(r['era'])}</strong></p>
      <p class="todo">成立から現在までの流れ（年表）を追記予定</p>
    </section>

    <section class="facet">
      <h2>🗺️ どこ</h2>
      <p>首都：<strong>{e(r['place'])}</strong></p>
{map_block(r)}
    </section>

    <section class="facet">
      <h2>👑 誰</h2>
      <ul>{li_list(r['people'])}</ul>
      <p class="todo">人物ごとの説明を追記予定</p>
    </section>

    <section class="facet">
      <h2>📰 主な出来事</h2>
      <ul>{li_list(r['legacy'])}</ul>
      <p class="todo">革命・戦争・独立・改革などの詳細を追記予定</p>
    </section>

    <section class="facet">
      <h2>🛐 宗教</h2>
      <p class="todo">主な宗教と、国家や社会との関係を追記予定</p>
    </section>

    <section class="facet">
      <h2>🔗 どことつながったか</h2>
      <p>{e(r['links'])}</p>
      <p class="todo">同盟・戦争・経済・移民などのつながりを追記予定</p>
    </section>

{prev_block}  </main>

  <footer class="site-footer">
    <p><a href="../index.html">世界史を知ろう トップへ</a></p>
  </footer>
</body>
</html>
"""


def update_block(path, key, label, links):
    """個別ページ末尾の自動リンク欄（<!-- key:start --> 〜 <!-- key:end -->）を入れる／更新する。"""
    s = path.read_text(encoding="utf-8")
    s = re.sub(rf"\n?    <!-- {key}:start -->.*?<!-- {key}:end -->\n", "\n", s, flags=re.S)
    if links:
        block = f"""    <!-- {key}:start -->
    <nav class="series {key}">
      <p>{label}</p>
      <div>{links}</div>
    </nav>
    <!-- {key}:end -->
"""
        s = s.replace("  </main>", block + "  </main>", 1)
    path.write_text(s, encoding="utf-8")


def theme_links(ref):
    return "".join(f'<a href="../theme/{t["id"]}.html">{t["icon"]} {e(t["title"])}</a>'
                   for t in THEMES if ref in t["related"])


# ---------------------------------------------------------------- main

def theme_search_index():
    """テーマページの本文を、見出しごとに分けたテキストにして返す（トップの語句検索用）"""
    out = []
    for t in THEMES:
        p = ROOT / "theme" / f"{t['id']}.html"
        if not p.exists():
            continue
        src = p.read_text(encoding="utf-8")
        m = re.search(r'<main class="civ-body">(.*?)</main>', src, re.S)
        body = m.group(1) if m else src
        body = re.sub(r'<nav class="series.*?</nav>', "", body, flags=re.S)
        body = re.sub(r'<div class="map">.*?</div>', "", body, flags=re.S)
        secs = []
        parts = re.split(r'(<section class="facet"[^>]*>)', body)
        def clean(x):
            x = re.sub(r"<[^>]+>", " ", x)
            return re.sub(r"\s+", " ", html.unescape(x)).strip()
        secs.append({"h": "", "a": "", "t": clean(parts[0])})
        for i in range(1, len(parts), 2):
            head, rest = parts[i], parts[i + 1]
            a = re.search(r'id="([^"]+)"', head)
            h = re.search(r"<h2>(.*?)</h2>", rest, re.S)
            secs.append({"h": clean(h.group(1)) if h else "", "a": a.group(1) if a else "",
                         "t": clean(re.sub(r"<h2>.*?</h2>", "", rest, count=1, flags=re.S))})
        out.append({"id": t["id"], "s": [x for x in secs if x["t"]]})
    return out


def main():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    civs = load_civs(wb)
    countries = load_countries(wb)
    civ_by_id = {c["id"]: c for c in civs}

    (ROOT / "index.html").write_text(build_home(civs, countries), encoding="utf-8")
    (ROOT / "ancient.html").write_text(build_list(civs, "ancient"), encoding="utf-8")
    (ROOT / "modern.html").write_text(build_list(countries, "modern"), encoding="utf-8")
    (ROOT / "data" / "civilizations.json").write_text(
        json.dumps(civs, ensure_ascii=False, indent=1), encoding="utf-8")
    (ROOT / "data" / "countries.json").write_text(
        json.dumps(countries, ensure_ascii=False, indent=1), encoding="utf-8")
    (ROOT / "data" / "theme-search.json").write_text(
        json.dumps(theme_search_index(), ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    made = 0
    for r in civs:
        p = ROOT / "civ" / f"{r['id']}.html"
        if not p.exists():
            p.write_text(build_civ(r), encoding="utf-8")
            made += 1
        later = "".join(f'<a href="../country/{c["id"]}.html">{e(c["name"])}</a>'
                        for c in countries if r["id"] in c["prev"])
        update_block(p, "later", "⏩ その後の国（近現代）", later)
        update_block(p, "theme", "🧭 関連テーマ", theme_links(f"civ/{r['id']}"))

    (ROOT / "country").mkdir(exist_ok=True)
    made_c = 0
    for r in countries:
        for p in r["prev"]:
            if p not in civ_by_id:
                print(f"注意：{r['name']} の前の時代 {p} というページIDがありません")
        p = ROOT / "country" / f"{r['id']}.html"
        if not p.exists():
            p.write_text(build_country(r, civ_by_id), encoding="utf-8")
            made_c += 1
        update_block(p, "theme", "🧭 関連テーマ", theme_links(f"country/{r['id']}"))

    (ROOT / "chronology.html").write_text(build_chronology(civs, countries), encoding="utf-8")
    print(f"トップ・一覧・年表ページを更新。文明ページ {made} 件、国ページ {made_c} 件を新規作成"
          f"（文明 {len(civs)} 件／国 {len(countries)} 件）")


if __name__ == "__main__":
    main()
