# ✅ 트위터 수집·분석 (복수 카테고리/제품 지원, 본문 표기 그대로, 쿠션/세럼 규칙, 이벤트/세트 처리)

import requests
import time
import pandas as pd
import os
import re
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openai import OpenAI
from pytz import timezone
from math import ceil
import smtplib
from email.message import EmailMessage
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment
from concurrent.futures import ThreadPoolExecutor, as_completed

# ========================= 기본 설정 =========================
start_time = time.time()
load_dotenv()
APIFY_TOKEN = os.getenv("APIFY_TOKEN")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
client = OpenAI(api_key=OPENAI_API_KEY)

kst = timezone("Asia/Seoul")
now_kst = datetime.now(kst)
base = now_kst.replace(hour=0, minute=0, second=0, microsecond=0)
# base = datetime(2025, , 30, tzinfo=kst)  # 수동 기준일

# ▶ 날짜 범위(테스트 편의): 어제 하루 or 2일
DAY_WINDOW = 1 # 1~7로 조절2
start_date_kst = base - timedelta(days=DAY_WINDOW)
end_date_kst = base

# ========================= 키워드/브랜드 ======================
# 브랜드 수정
keywords = [
    ("ラカ", 10),
    ("laka", 10),
    ("デイジーク", 10),
    ("daisque", 10),
    ("ロムアンド", 10),
    ("romand", 10),
    ("ヒンス", 10),
    ("hince", 10),
    ("ミルクタッチ", 10),
    ("milktouch", 10),
    ("ティルティル", 10),
    ("tirtir", 10),
    ("ミルフィー", 10),
    ("MilleFée", 10),
    ("ミニュム", 10),
    ("minum", 10),
    ("バニラコ", 10),
    ("BANILA CO", 10),
    ("ダルバ", 10),
    ("d'Alba", 10),
    ("ティーフィット", 10),
    ("tfit", 10),
]

brand_map = {
    "ラカ": "laka",
    "laka": "laka",
    "デイジーク": "daisque",
    "daisque": "daisque",
    "ロムアンド": "romand",
    "romand": "romand",
    "ヒンス": "hince",
    "hince": "hince",
    "ミルクタッチ": "milktouch",
    "milktouch": "milktouch",
    "ミルクタッチ クッション/ティント": "milktouch",
    "ティルティル": "tirtir",
    "tirtir": "tirtir",
    "ミルフィー": "MilleFée",
    "MilleFee": "MilleFée",
    "millefee": "MilleFée",
    "MilleFée":"MilleFée",
    "ミニュム": "minum",
    "minum": "minum",
    "バニラコ": "BANILA CO",
    "banilaco": "BANILA CO",
    "banila co": "BANILA CO",
    "BANILA CO": "BANILA CO",
    "ダルバ": "d'Alba",
    "dalba": "d'Alba",
    "d'Alba": "d'Alba",
    "ティーフィット": "tfit",
    "tfit": "tfit"
}

# ========================= 필터 키워드 ========================
# 'スキン'은 카테고리 판단에서 제외
cosmetic_keywords = [
    "トナー","化粧液","トナーパッド","토너","토너패드","toner","Toner","TONER",
    "エッセンス","美容液","アンプル","에센스","앰플","세럼","essence","ampoule","Essence","Ampoule","ESSENCE","AMPOULE",
    "クレンジングバーム","クレンジングフォーム","クレンジングオイル","洗顔","メイク落とし",
    "클렌징폼","클렌징오일","세안","cleansingfoam","makeup remover","Cleansingfoam","Makeup Remover","CLEANSINGFOAM","MAKEUP REMOVER",
    "リップティント","ティント","グロス","リップバーム","リップスティック",
    "틴트","립틴트","립글로스","립밤","립스틱","lip tint","gloss","Lip Tint","Gloss","LIP TINT","GLOSS",
    "クッション","クッションファンデーション","ファンデ","ファンデーション","foundation",
    "쿠션","쿠션팩트","リキッドファンデーション","クリームファンデーション",
    "スティックファンデ","パウダーファンデーション",
    "マスク","シートマスク","パック","팩","マスクパック","sheet mask","Sheet Mask","SHEET MASK",
    "ハイライト","하이라이터","Highlighter","highlighter","HIGHLIGHTER",
    "シャドウ","シャドー","섀도우","아이섀도우",
    "アイシャドウ","아이섀도","Eyeshadow","eyeshadow","EYESHADOW",
    "パレット","アイシャドウパレット","シャドウパレット","섀도우팔레트","チークパレット",
    "ハイライトパレット","하이라이터팔레트","フェイスパレット","페이스팔레트",
    "リップパレット","립팔레트","Palette","palette","PALLETTE",
    "UV","UVカット","サンクリーム","sunblock","uvケア","Sunblock","SUNBLOCK","SPF","PA",
    "マスカラ","まつげ美容液","マスカラ下地","まつげカールアップ","まつげアップ",
    "마스카라","속눈썹","mascara","Mascara","MASCARA",
    "アイライナー","ライナー","아이라이너","eyeliner","Eyeliner","EYELINER",
    "チーク","チークカラー","頬紅","ほお紅","ほおべに","blush","blusher","Blush","BLUSH","Blusher","BLUSHER",
    "치크","블러셔","볼터치","크림블러셔","쿠션블러셔",
    "アイブロウ","眉","眉毛","眉メイク","アイブロウペンシル","眉ペン","眉マスカラ",
    "ブロウマスカラ","brow","eyebrow","Brow","BROW","Eyebrow","EYEBROW",
    "아이브로우","브로우","눈썹","눈썹펜슬","브로우카라",
    "シェーディング","シェード","陰影","ブロンザー","ブロンズ",
    "コントゥア","コントアー","contour","bronzer","Contour","CONTOUR","Bronzer","BRONZER",
    "쉐딩","셰이딩","브론저","컨투어","컨투어링",
    "ミスト","メイクアップフィクサー","フィクサー","セッティングミスト","セッティングスプレー",
    "フェイスミスト","スキンミスト","픽서","미스트",
    "下地","化粧下地","メイク下地","メイクアップベース","ベースメイク","ベース","トーンアップ下地",
    "皮脂テカリ防止下地","崩れ防止下地","毛穴埋め下地","UV下地","日焼け止め下地",
    "プライマー","コントロールカラー","カラーコントロール","CCベース","CCクリーム","UVベース",
    "프라이머","메이크업베이스","ベース","톤업베이스","톤업크림","모공프라이머",
    "지속력베이스","primer","makeup base",
    "ルースパウダー","プレストパウダー","フェイスパウダー","파우더","powder","Powder","POWDER","フィニッシングパウダー"
]

# ========================= 공통 프롬프트 ======================
common_prompt = """
あなたは日本のTwitter上のコスメ言及ツイートを分析するAIです。
各ツイートについて、以下の2フィールドのみを厳密に出力します（1行=1ツイート）:
- カテゴリ: <カテゴリ名1>、<カテゴリ名2>、...  （複数可・区切りは全角の「、」）
- 製品名: <本文に実際にある表記1>、<本文に実際にある表記2>、...  （複数可・区切りは「、」）

【強制ルール】
- 製品名は「ツイート本文に実際に現れた連続した文字列」だけを使う。推測・翻訳・正規名称への置換・補完は一切禁止。
- ブランド名に続く数字は、必ず製品名として扱う。
- カテゴリ語の直後に続く連続した文字列は製品名として扱う。
- カテゴリは以下のホワイトリストから選ぶ（複数可・「、」で列挙）：
 【化粧水/セラム/マスクパック/クレンジング/ファンデーション/リップ/アイシャドウ/ハイライター/チーク/日焼け止め/その他/なし/マスカラ/アイライナーアイブロウ/シェーディング/パレット/ミスト/下地/パウダー/ハンドクリーム】
- 本文にカテゴリ語が全く無い場合のみ「なし」を含めてよい。
- セラム統一: 「エッセンス／美容液／アンプル／세럼」はカテゴリとしては「セラム」に統一（本文の製品名はそのまま）。
- クッション規則: 本文にクッション/ファンデ系の語があれば、カテゴリに「ファンデーション」を必ず含める。製品名にも本文の該当表記をそのまま含める。
- セット/キット/コフレ/福袋等で個別製品名が無い場合: カテゴリに「その他」を含め、製品名は「없음」。
- イベント（例: メガ割）ツイートでも、本文に具体的な製品/カテゴリ語があれば全て抽出する。
- 余計な文は出力しない。

【その他 使用ルール】
- 「その他」は、ホワイトリスト内のいずれのカテゴリにも
  明確に分類できない場合にのみ使用する最終手段とする。
- 製品名が抽出されている場合は、
  その製品名に対応する上位カテゴリへの分類を必ず優先する。
- 製品名が「リップ系」「ファンデ系」「系」など、
  種類が判別できる限り、「その他」は使用しない。

【出力形式（厳守）】
トゥイート1: カテゴリ: <カテゴリ名…>、..., 製品名: <製品名…>、...
トゥイート2: カテゴリ: <カテゴリ名…>、..., 製品名: <製品名…>、...

"""
# ========================= 공통 프롬프트(해석 버전) ======================

# ========================= 브랜드별 프롬프트 ==================

prompts = {
    "laka": f"""{common_prompt}
【LAKA 抽出ルール】 
 - ツイート内に「LAKA」「Laka」「ラカ」が含まれる場合、
   固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
 - 抽出する製品名は、ツイート本文に出現する 「ブランド名・製品名・記号・番号・カタカナ・英字・漢字・記号」を すべて含む連続した文字列とする。 
 - 製品名の前後にランキング表記、 絵文字、記号、点線、URL、その他の非製品テキストがあっても、 製品名の抽出を妨げてはならない。 
 - 製品名の一部を省略、翻訳、補完、変換してはならず、 ツイート本文に現れた表記をそのまま使用する。
 - LAKA に関する製品名が複数ある場合は、すべて列挙する。
""",
    "dasique": f"""{common_prompt}

【DASIQUE 抽出ルール】
- ツイート内に「Dasique」「dasique」「デイジーク」が含まれる場合、
  固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」などの
  固有の商品名のみ。色説明や形容表現は含めない。
- 番号がある場合は製品名と番号をまとめて1つとして扱う。
- 製品名・番号・表記ゆれは原文のまま記録し、翻訳・変換は禁止。
- 曖昧な表現 は除外。
- 他ブランドの情報は紐づけない。
""",
    "romand": f"""{common_prompt}

【ROMAND 抽出ルール】
- ツイート内に「rom&nd」「romand」「ロムアンド」「롬앤」が含まれる場合、
  固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」などの 固有の商品名のみとする。
- 「ブランド名＋一般名詞」（リップ、グロス、ティント、アイシャドウなど）は 製品名として扱わない。
- 色名（シェード名）が単独で登場していても、それがROMAND製品の固有名称である場合は 抽出対象とする。
- 番号が含まれる表現は、製品名と番号をまとめて1つの製品名として扱う。
- URL内のブランド名や商品名は抽出しない。
- 製品名・番号・表記ゆれは原文のまま記録し、翻訳・変換・補完は禁止。
- 他ブランドの情報は紐づけない。
""",
    "hince": f"""{common_prompt}

【HINCE 抽出ルール】
- ツイート内に「hince」「Hince」「ヒンス」「힌스」が含まれる場合、
 固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」など、 固有の商品名に該当する文字列のみとする。
- 製品名に含まれる「番号＋カラー名」の組み合わせは、一続きの製品名として扱う。
- シリーズ名・カラー名が単独で登場していても、HINCE製品の固有名称である場合は抽出対象に含める。
- 「ブランド名＋一般名詞」（ティント、リップ、クッション、ベースメイク等）は 製品名として扱わない。
- URL内の名称や、広告リンク内の文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文のまま記録し、翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新色、かわいい色、限定カラー等）や 一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",

    "milktouch": f"""{common_prompt}
【MILKTOUCH 抽出ルール】
- ツイート内に「Milktouch」「milktouch」「MilkTouch」「ミルクタッチ」「밀크터치」が含まれる場合、
  固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」など、 Milktouch固有の商品名称に該当する文字列のみとする。
- 製品名が複合語（例：ジェリーフィットティンティッドグロウティント、ビタコラーゲン アンプルクッション）で表記されている場合は、
  一続きの文字列をそのまま製品名として扱う。
- 「番号＋カラー名」「シリーズ名＋製品名」も本文に登場した通りの一連の文字列として抽出する。
- カラー名・シリーズ名が単独で登場していても、Milktouch固有の名称である場合は抽出対象に含める。
- 「ブランド名＋一般名詞」（ティント、リップ、クッション、マスカラ等）は
  固有名称ではないため製品名として扱わない。
- URL内の名称や、広告リンク内部の文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文のまま記録し、
  翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新色、限定色、かわいい色、ラメ感等）や
  一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",
    "tirtir": f"""{common_prompt}

【TIRTIR 抽出ルール】
- ツイート内に「TIRTIR」「tirtir」「ティルティル」が含まれる場合、
固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」など、 固有の商品名に該当する文字列のみとする。
- 製品名に含まれる「番号＋カラー名」の組み合わせは、一続きの製品名として扱う。
- シリーズ名・カラー名が単独で登場していても、TIRTIR製品の固有名称である場合は抽出対象に含める。
- 「ブランド名＋一般名詞」（クッション、ファンデーション、下地 等）は 製品名として扱わない。
- URL内の名称や、広告リンク内の文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文のまま記録し、翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新色、かわいい色、限定カラー等）や 一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",
    "millefee": f"""{common_prompt}

【MilleFée 抽出ルール】
- ツイート内に「MilleFée」「millefee」「ミルフィー」「ミルフィ」が含まれる場合、
固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として抽出しない。
- 抽出対象は「製品名・カラー名・シリーズ名・コレクション名」など、
MilleFéeの固有の商品名称に該当する文字列のみとする。
- MilleFéeの製品名は、パレット、チーク、ティント、グリッターなどの名称が
単独または複合した形で原文に記載されることがあるため、
文章中に登場した連続した文字列をそのまま製品名として扱う。
- シリーズ名やカラー名が単独で登場していても、
MilleFée製品の固有名称である場合は抽出対象に含める。
- 「ブランド名＋一般名詞」（パレット、チーク、ティント、リップ 等）は
固有名称ではないため製品名として扱わない。
- URL内の名称や広告リンク内の文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文そのままを記録し、
翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新色、かわいい色、限定カラー 等）や
一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",
    "minum": f"""{common_prompt}

【minum 抽出ルール】
- ツイート内に「minum」「Minum」「ミニュム」が含まれる場合、
固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として扱わない。
- 抽出対象は、minumの固有の商品名称に該当する文字列のみとする。
  一般名詞（ライナー、リップ、パレット 等）や指示語（これ、それ など）は製品名として扱わない。
- minumの製品名は、文章中に連続した文字列として記載されることがあるため、
  「製品名＋番号」の形式で登場した場合は、その一続きの文字列をそのまま製品名として扱う。
  例：クリームライナー04番
- カラー名単独は、固有の商品名称ではないため抽出対象外とする。
- URL内の名称や広告リンクに含まれる文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文そのままを記録し、
  翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新色、かわいい色、限定カラー 等）や一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",
    "banilaco": f"""{common_prompt}

【BANILA CO 抽出ルール】
- ツイート内に「BANILA CO」「Banila Co」「バニラコ」「banilaco」が含まれる場合、
固有の商品名・カラー名・番号・シリーズ名が含まれる表記のみを抽出する。 ブランド名単体は製品名として扱わない。
- 抽出対象は、BANILA COの固有の商品名称に該当する文字列のみとする。
  クッションファンデーション、リッププランパー、ファンデーション、アイパレット等の一般名詞のみの表記は製品名として扱わない。
- BANILA COの製品名は、ホリデーエディションや特定の番号やカラー名が付与された名称など、
文章中に連続した文字列として記載されることがあるため、
原文に記載された文字列をそのまま製品名として扱う。
- 「番号＋名称」（例：バニラコ08、21ロゼ）は固有名称として判断できる場合のみ、
その一続きの文字列を製品名として抽出する。
- URL内の名称や広告リンク内の文字列は抽出対象外とする。
- 製品名・カラー名・番号・表記ゆれはすべて原文そのままを記録し、
翻訳・変換・補完・推測は禁止する。
- 曖昧な表現（新作、ホリデー限定、かわいい色 等）や一般的な形容表現は抽出対象に含めない。
- 他ブランドの名称や情報とは紐づけない。
""",
"dAlba": f"""{common_prompt}

【d'Alba / ダルバ 抽出ルール】

- ツイート内に「d'Alba」「D'Alba」「dAlba」「ダルバ」など
d'Alba を示す語が含まれる場合のみ抽出を行う。
- 抽出対象は、原文に記載された d'Alba の固有商品名・カラー名・番号・シリーズ名に限る。
ブランド名単体の記述は抽出しない。
- 「下地」「トーンアップ」「クリーム」「サンクリーム」など
一般カテゴリ語のみで構成される表記は製品名として扱わない。
ただし原文が正式名称として記載している場合のみ抽出する。
- 製品名は原文に記載された連続した文字列をそのまま抽出し、
翻訳・変換・補完・推測は行わない。
- 番号・カラー名が記載されている場合も、
原文において d'Alba の固有製品を指すと判断できる場合のみ抽出する。
- URL、広告リンク、自動生成テキストは抽出対象外とする。
- 他ブランド名と混同せず、d'Alba 製品として識別可能な場合のみ抽出する。

""",
    "tfit": f"""{common_prompt}

【TFIT / ティーフィット 抽出ルール】
- ツイート内に「TFIT」「Tfit」「ティーフィット」など、
  TFIT を示す語が含まれる場合のみ抽出を行う。
- 抽出対象は、原文に記載された TFIT の固有商品名・カラー名・番号・シリーズ名に限る。
  ブランド名単体の記述は抽出しない。
- 「下地」「パウダー」「プライマー」など、
  一般カテゴリ語のみで構成される表記は製品名として扱わない。
  ただし原文が正式名称として記載している場合のみ例外的に抽出する。
- 製品名は原文に記載された連続した文字列をそのまま抽出し、
  翻訳・変換・補完・推測は行わない。
- **番号・カラー名を含む表記（例：数字＋色名）は、  
  原文において TFIT の固有製品を指すと判断できる場合にのみ、  
  その連続した文字列を抽出する。**
  （具体的な番号や色名を推測・生成することは禁止する。）
- URL、広告リンク、自動生成テキストは抽出対象外とする。
- 他ブランド名とは混同せず、
  原文で TFIT 製品として明確に識別できる場合のみ抽出する。""",
"メガ割": f"""{common_prompt}
※ メガ割補足:
- イベントでも本文にある全てのカテゴリ語/製品表記を抽出し列挙する。"""
}

# ===================== 브랜드별 프롬프트 (해석) ========================
"""
prompts = {
    "laka":
【LAKA 추출 규칙】 
- 트윗 안에 「LAKA」「Laka」「ラカ」가 포함되어 있는 경우, 
  해당 줄(트윗)에 존재하는 제품명을 반드시 추출한다. 
- 추출하는 제품명은 트윗 본문에 등장하는
  「브랜드명·제품명·기호·번호·가타카나·영문·한자·기호」
  가 모두 포함된 ‘연속된 문자열’이어야 한다.
- 제품명 앞뒤에 랭킹 표기, 이모지, 기호, 점선, URL 등
  제품이 아닌 텍스트가 있어도
  제품명 추출을 방해해서는 안 된다.
- 제품명의 일부를 생략·번역·보완·변환해서는 안 되며,
  본문에 나온 표기를 그대로 사용해야 한다.
- LAKA 관련 제품명이 여러 개 등장하는 경우, 모두 나열한다.

    "dasique":
【DASIQUE 추출 규칙
- 트윗 안에 「Dasique」「dasique」「デイジーク」가 포함되어 있으면,
  본문에 등장한 표기를 그대로 추출한다 
  (접두어 등을 붙이지 않는다).
- 추출 대상은 「제품명·컬러명·시리즈명·컬렉션명」 등
  고유한 상품명만 포함한다.
  색 설명이나 형용 표현은 포함하지 않는다.
- 번호가 있는 경우, 제품명과 번호를 하나로 묶어
  하나의 제품명으로 취급한다.
- 제품명·번호·표기 흔들림은
  원문 그대로 기록하며, 번역·변환은 금지한다.
- 모호한 표현은 제외한다.
- 다른 브랜드 정보는 연결하지 않는다.

"""

# ========================= 헬퍼들 ============================
def url_strip(text: str) -> str:
    return re.sub(r"http\S+|www\.\S+", "", text).strip()

def contains_japanese(text: str) -> bool:
    return re.search(r"[ぁ-んァ-ン一-龥]", text) is not None

def format_date(d):
    if not d:
        return None
    if isinstance(d, datetime):
        return d
    d = str(d)
    if d.endswith("Z"):
        iso_input = d.replace("Z", "+00:00")
    else:
        iso_input = d
    try:
        return datetime.fromisoformat(iso_input)
    except Exception:
        pass
    try:
        return datetime.strptime(d, "%a %b %d %H:%M:%S %z %Y")
    except Exception:
        return None

def format_number(n):
    try:
        if isinstance(n, str):
            n = n.strip().replace(",", "")
            if "万" in n or "만" in n:
                return int(float(re.sub(r"[^\d.]", "", n)) * 10000)
            elif "K" in n.upper():
                return int(float(re.sub(r"[^\d.]", "", n)) * 1000)
            return int(float(n))
        return int(n)
    except:
        return None

# 카테고리 화이트리스트/별칭/키워드
CANON = ["化粧水","セラム","マスクパック","クレンジング","ファンデーション","リップ","アイシャドウ","ハイライター","チーク","日焼け止め","その他","なし","マスカラ","アイライナー","アイブロウ","シェーディング","パレット","ミスト","下地","パウダー"]
CANON_SET = set(CANON)

# 제품명 속 단어 -> 카테고리로 매핑되는 변환 테이블
ALIAS = {
    # 化粧水 (토너)
    "トナー":"化粧水","化粧液":"化粧水","トナーパッド":"化粧水","토너":"化粧水","토너패드":"化粧水","toner":"化粧水","Toner":"化粧水","TONER":"化粧水",

    # セラム (세럼)
    "エッセンス":"セラム","美容液":"セラム","アンプル":"セラム",
    "エッセンス":"セラム","에센스":"セラム","앰플":"セラム","세럼":"セラム","essence":"セラム","ampoule":"セラム","Essence":"セラム","Ampoule":"セラム","ESSENCE":"セラム","AMPOULE":"セラム",

    # クレンジング
    "クレンジングバーム":"クレンジング","クレンジングフォーム":"クレンジング","クレンジングオイル":"クレンジング",
    "洗顔":"クレンジング","メイク落とし":"クレンジング",
    "클렌징폼":"クレンジング","클렌징오일":"クレンジング","세안":"クレンジング","cleansingfoam":"クレンジング","makeup remover":"クレンジング","Cleansingfoam":"クレンジング","Makeup Remover":"クレンジング","CLEANSINGFOAM":"クレンジング","MAKEUP REMOVER":"クレンジング",


    # リップ
    "リップティント":"リップ","ティント":"リップ","グロス":"リップ",
    "リップバーム":"リップ","リップスティック":"リップ",
    "틴트":"リップ","립틴트":"リップ","립글로스":"リップ","립밤":"リップ","립스틱":"リップ",
    "lip tint":"リップ","gloss":"リップ","lip":"リップ","Lip Tint":"リップ","Gloss":"リップ","Lip":"リップ","LIP TINT":"リップ","GLOSS":"リップ","LIP":"リップ",

    # ファンデーション
    "クッション":"ファンデーション","クッションファンデーション":"ファンデーション",
    "ファンデ":"ファンデーション","ファンデーション":"ファンデーション",
    "foundation":"ファンデーション",
    "쿠션":"ファンデーション","쿠션팩트":"ファンデーション",
    "リキッドファンデーション":"ファンデーション","クリームファンデーション":"ファンデーション",
    "スティックファンデ":"ファンデーション","パウダーファンデーション":"ファンデーション",
    "ファンデーション と紛らわしい":"ファンデーション","コンシーラー":"ファンデーション",
    "Foundation":"ファンデーション","FOUNDATION":"ファンデーション",

    # マスクパック
    "マスク":"マスクパック","シートマスク":"マスクパック","パック":"マスクパック",
    "팩":"マスクパック","마스크팩":"マスクパック","mask":"マスクパック","sheet mask":"マスクパック","Mask":"マスクパック","Sheet Mask":"マスクパック","MASK":"マスクパック","SHEET MASK":"マスクパック",

    # ハイライター 
    "ハイライト":"ハイライター","하이라이터":"ハイライター","highlight":"ハイライター","Highlight":"ハイライター","HIGHLIGHT":"ハイライター",

    # アイシャドウ
    "シャドウ":"アイシャドウ","シャドー":"アイシャドウ",
    "섀도우":"アイシャドウ","아이섀도우":"アイシャドウ","Highlighter":"ハイライター","highlighter":"ハイライター","HIGHLIGHTER":"ハイライター",
    "アイシャドウ":"アイシャドウ","아이섀도":"アイシャドウ","Eyeshadow":"アイシャドウ","eyeshadow":"アイシャドウ","EYESHADOW":"アイシャドウ",

    # パレット
    "パレット":"パレット","アイシャドウパレット":"パレット","シャドウパレット":"パレット",
    "섀도우팔레트":"パレット","チークパレット":"パレット",
    "ハイライトパレット":"パレット","하이라이터팔레트":"パレット",
    "フェイスパレット":"パレット","페이스팔레트":"パレット",
    "リップパレット":"パレット","립팔레트":"パレット","Palette":"パレット","palette":"パレット","PALLETTE":"パレット",

    # 日焼け止め
    "UV":"日焼け止め","UVカット":"日焼け止め","サンクリーム":"日焼け止め",
    "sunblock":"日焼け止め","uvケア":"日焼け止め","Sunblock":"日焼け止め","SUNBLOCK":"日焼け止め",
    "SPF":"日焼け止め","PA":"日焼け止め",

    # マスカラ
    "マスカラ":"マスカラ","まつげ美容液":"マスカラ","マスカラ下地":"マスカラ",
    "まつげカールアップ":"マスカラ","まつげアップ":"マスカラ",
    "마스카라":"マスカラ","속눈썹":"マスカラ","mascara":"マスカラ","Mascara":"マスカラ","MASCARA":"マスカラ",

    # アイライナー
    "アイライナー":"アイライナー","ライナー":"アイライナー",
    "아이라이너":"アイライナー","eyeliner":"アイライナー","Eyeliner":"アイライナー","EYELINER":"アイライナー",

    # チーク
    "チーク":"チーク","チークカラー":"チーク",
    "頬紅":"チーク","ほお紅":"チーク","ほおべに":"チーク",
    "blush":"チーク","blusher":"チーク","Blush":"チーク","BLUSH":"チーク","Blusher":"チーク","BLUSHER":"チーク",
    "치크":"チーク","블러셔":"チーク","볼터치":"チーク",
    "크림블러셔":"チーク","쿠션블러셔":"チーク",

    # アイブロウ
    "アイブロウ":"アイブロウ","眉":"アイブロウ","眉毛":"アイブロウ","眉メイク":"アイブロウ",
    "アイブロウペンシル":"アイブロウ","眉ペン":"アイブロウ","眉マスカラ":"アイブロウ",
    "ブロウマスカラ":"アイブロウ","brow":"アイブロウ","eyebrow":"アイブロウ","Brow":"アイブロウ","BROW":"アイブロウ","Eyebrow":"アイブロウ","EYEBROW":"アイブロウ",
    "아이브로우":"アイブロウ","브로우":"アイブロウ","눈썹":"アイブロウ",
    "눈썹펜슬":"アイブロウ","브로우카라":"アイブロウ",

    # シェーディング
    "シェーディング":"シェーディング","シェード":"シェーディング","陰影":"シェーディング",
    "ブロンザー":"シェーディング","ブロンズ":"シェーディング",
    "コントゥア":"シェーディング","コントアー":"シェーディング",
    "contour":"シェーディング","bronzer":"シェーディング","Contour":"シェーディング","CONTOUR":"シェーディング","Bronzer":"シェーディング","BRONZER":"シェーディング",
    "쉐딩":"シェーディング","셰이딩":"シェーディング","브론저":"シェーディング",
    "컨투어":"シェーディング","컨투어링":"シェーディング",

    # ミスト
    "ミスト":"ミスト","メイクアップフィクサー":"ミスト","フィクサー":"ミスト",
    "セッティングミスト":"ミスト","セッティングスプレー":"ミスト",
    "フェイスミスト":"ミスト","スキンミスト":"ミスト",
    "픽서":"ミスト","미스트":"ミスト",

    # 下地
    "下地": "下地","化粧下地": "下地", "メイク下地": "下地","メイクアップベース": "下地","ベースメイク": "下地","ベース": "下地","トーンアップ下地": "下地","皮脂テカリ防止下地": "下地",  "崩れ防止下地": "下地","毛穴埋め下地": "下地","UV下地": "下地","日焼け止め下地": "下地",
    "プライマー": "下地", "コントロールカラー": "下地","カラーコントロール": "下地","CCベース": "下地","CCクリーム": "下地","UVベース": "下地",
    "프라이머": "下地","메이크업베이스": "下地","베이스": "下地","톤업베이스": "下地","톤업크림": "下地", "모공프라이머": "下地","지속력베이스": "下地","primer": "下地","makeup base": "下地",

    #パウダー (파우더)
    "ルースパウダー":"パウダー","プレストパウダー":"パウダー","フェイスパウダー":"パウダー","파우더":"パウダー","powder":"パウダー","Powder":"パウダー","POWDER":"パウダー",
    "フィニッシングパウダー":"パウダー",
}


CATEGORY_HINTS = {
    "セラム": ["セラム","エッセンス","美容液","アンプル","에센스","앰플","세럼"],
    "マスクパック": ["マスク","シートマスク","パック","팩","마스크팩"],
    "ファンデーション": ["クッション","ファンデ","ファンデーション","foundation","쿠션","팩트"],
    "リップ": ["ティント","リップ","グロス","バーム","립","틴트","글로스","립밤","립스ティック","lip"],
    "クレンジング": ["クレンジング","洗顔","メイク落とし","클렌징","세안"],
    "日焼け止め": ["日焼け止め","UV","UVカット","サンクリーム","sunblock","uvケア","SPF","PA"],
    "アイシャドウ": ["アイシャドウ","シャドウ","シャドー","섀도우","아이섀도우"],
    "ハイライター": ["ハイライター","ハイライト","하이라이터"],
    "化粧水": ["化粧水","トナー","化粧液","トナーパッド","토너","토너패드"],
    "チーク": ["チーク","チークカラー","頬紅","ほお紅","ほおべに",
               "blush","블러셔","치크","볼터치","크림블러셔","쿠션블러셔"],
    "アイライナー": ["アイライナー","アイライン","ライナー","아이라이너","라이너"],
    "マスカラ": ["マスカラ","まつげ","ラッシュ","lash","まつげ美容液",
                  "マスカラ下地","속눈썹","속눈썹세럼","속눈썹베이스"],
    "アイブロウ": ["アイブロウ","眉","眉毛","眉メイク","眉ペン","眉マスカラ",
                   "brow","eyebrow","아이브로우","브로우","눈썹","눈썹펜슬","브로우카라"],
    "シェーディング": ["シェーディング","シェード","陰影","ブロンザー","ブロンズ",
                       "コントゥア","contour","bronzer","쉐딩","컨투어","컨투어링"],
    "パレット": ["パレット","アイシャドウパレット","シャドウパレット","섀도우팔레트",
                "チークパレット","ハイライトパレット","フェイスパレット","립팔레트","リップパレット"],
    "ミスト": ["ミスト","メイクアップフィクサー","フィクサー",
               "セッティングミスト","セッティングスプレー",
               "フェイスミスト","픽서","미스트"],
    "下地": ["下地", "化粧下地", "メイク下地", "メイクアップベース",
        "ベース", "ベースメイク", "プライマー", "トーンアップ", "皮脂テカリ防止","崩れ防止","毛穴","UV下地","CC","コントロールカラー", "カラーコントロール","프라이머","베이스","톤업","톤업베이스","톤업크림", "모공프라이머"],
    "パウダー": ["ルースパウダー","プレストパウダー","フェイスパウダー","フィニッシングパウダー","パウダー","파우더","powder"],
}

SET_HINTS = ["セット","キット","同梱","ミニチュア","ミニサイズ","トライアル","コフレ","福袋","BOX","バンドル","bundle","セット内容","ミニ"]

def split_list_field(s: str):
    """모델이 출력한 '、' 구분 목록을 안전하게 분리"""
    if s is None:
        return []
    s = s.strip()
    if not s:
        return []
    parts = re.split(r"[、,]", s)  # 혹시 콤마가 섞이면 같이 분리
    return [p.strip() for p in parts if p.strip()]

def uniq_keep_order(seq):
    seen = set()
    out = []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out

def map_to_canon_categories(tokens):
    """토큰들 → CANON 정규화(복수 허용), 매핑 실패 여부 동반 리턴"""
    found = []
    unmatched = False
    for t in tokens:
        matched = False
        if t in CANON_SET:
            found.append(t)
            matched = True
        elif t in ALIAS:
            found.append(ALIAS[t])
            matched = True
        else:
            # 부분 포함 힌트
            for canon, hints in CATEGORY_HINTS.items():
                if any(h in t for h in hints):
                    found.append(canon)
                    matched = True
                    break
        if not matched and t.strip():
            unmatched = True
    if not found:
        return [], unmatched
    # 세럼 통일은 이미 ALIAS/HINTS로 커버됨
    return uniq_keep_order([c for c in found if c in CANON_SET]), unmatched

def cushion_terms_from_text(text):
    """본문에서 쿠션/파데 관련 표면형을 추출(그대로 제품명에 넣기용)"""
    t = url_strip(text)
    candidates = []
    # 대표 패턴들 (등장 순서대로)
    patterns = [
        r"(ガラスクッション|クッションガラス)",
        r"(クッションファンデーション|クッションファンデ|クッション|ファンデーション|ファンデ|foundation)",
        r"(쿠션팩트|쿠션)",
    ]

    for pat in patterns:
        for m in re.finditer(pat, t, flags=re.I):
            candidates.append(m.group(0))
    return uniq_keep_order(candidates)

def has_set_hint(text):
    t = url_strip(text)
    return any(h in t for h in SET_HINTS)

# ========================= GPT 호출/파서 ======================
def analyze_batch_gpt_multi(texts, prompt):
    """
    복수 카테고리/제품을 '、'로 나열하는 포맷:
    トゥイートN: カテゴリ: A、B、C, 製品名: x、y、z
    """
    user_prompt = ""
    clean_store = []
    for i, text in enumerate(texts, start=1):
        cleaned = url_strip(text)
        clean_store.append(cleaned)
        user_prompt += f"トゥイート{i}: {cleaned}\n"

    # 포맷 가드
    format_guard = """
必ず各行は次の形式のみで出力（余計な文禁止）:
トゥイート1: カテゴリ: <カテゴリ名…>、..., 製品名: <製品名…>、...
トゥイート2: カテゴリ: <カテゴリ名…>、..., 製品名: <製品名…>、...
"""

    try:
        response = client.responses.create(
            model="gpt-5",
            instructions=(prompt.strip() + "\n" + format_guard),
            input=user_prompt.strip(),
            reasoning={"effort": "minimal"},
        )
        reply = getattr(response, "output_text", "").strip()
        if not reply and hasattr(response, "choices"):
            reply = response.choices[0].message.content.strip()
    except Exception as e:
        print(f"GPT 실패: {e}")
        return [("なし", "없음")] * len(texts)

    # ---- 파싱 ----
    rows = re.split(r"(?:トゥイート)\s*\d+\s*[:：]", reply)
    out = []
    for idx, chunk in enumerate(rows[1:], start=0):
        line = chunk.strip().replace("\u3000", " ")
        # 라벨 추출
        m_cat = re.search(r"カテゴリ\s*[:：]\s*([^\n,]+)", line)
        m_prod = re.search(r"製品名\s*[:：]\s*([^\n]+)", line)

        cats_raw = split_list_field(m_cat.group(1) if m_cat else "")
        prods_raw = split_list_field(m_prod.group(1) if m_prod else "")

        # ====== Validator ======
        # 1) 카테고리 정규화(복수)
        cats, had_unmatched = map_to_canon_categories(cats_raw)

        # 2) 제품명은 반드시 해당 트윗 본문 substring이어야 함
        text_clean = clean_store[idx]
        prods = []
        for p in prods_raw:
            if p and p != "없음" and p in text_clean:
                prods.append(p)
        prods = uniq_keep_order(prods)

        # 3) 쿠션 보정: 본문에 쿠션/파데 단서가 있으면
        cushion_surfaces = cushion_terms_from_text(text_clean)
        if cushion_surfaces:
            if "ファンデーション" not in cats:
                cats.append("ファンデーション")
            # 제품명에 쿠션 표면형이 하나도 없다면 본문에서 캡처한 표면형 추가
            if not any(any(kw in p for kw in ["クッション","ファンデ","foundation","쿠션","팩트"]) for p in prods):
                prods.extend(cushion_surfaces)

        # 4) 세트 보정: 세트 문맥 + 제품명 비어있으면
        if has_set_hint(text_clean) and not prods:
            prods = ["없음"]

        # 5) 최종 안전장치
        # len(cats)가 제대로 작동되지 않는 것 같아 c.strip() 검사 추가
        cats = [c.strip() for c in cats if c.strip() in CANON_SET]
        cats = uniq_keep_order(cats)
        if had_unmatched and "その他" not in cats:
            cats.append("その他")
        # 매핑된 카테고리가 있는데 "その他"가 섞여 있으면 제거
        if len(cats) > 1 and "その他" in cats and not had_unmatched:
            cats = [c for c in cats if c != "その他"]
        if not cats:
            # GPT가 카테고리를 못 주거나 힌트가 없어도 기본값을 'その他'로 강제
            cats = ["その他"]
        if not prods:
            prods = ["없음"]

        # 상한(문장 길이 폭주 방지)
        cats = cats[:8]
        prods = prods[:12]

        out.append(("、".join(cats), "、".join(prods)))

    # 결과 크기 보정
    if len(out) < len(texts):
        out += [("なし","없음")] * (len(texts) - len(out))
    return out

# ========================= 수집 ==============================
all_data = []
final_meta = {}

def crawl_keyword(keyword,max_items):
    per_meta = {}
    brand = brand_map[keyword]
    print(f"▶️ 키워드 '{keyword}' 수집 시작...")

    all_raw = []
    for day_offset in range(DAY_WINDOW):
        day = base - timedelta(days=day_offset + 1)
        next_day = day + timedelta(days=1)
        since_str = day.strftime("%Y-%m-%d")
        until_str = next_day.strftime("%Y-%m-%d")
        search_query = f"{keyword} since:{since_str} until:{until_str}"

        ACTOR_ID = "fastcrawler~twitter-x-hashtag-scraper-support-sentiment-tone-analyzer-2025"
        start_url = f"https://api.apify.com/v2/acts/{ACTOR_ID}/runs?token={APIFY_TOKEN}"
        payload = {
                    "hashtag": f"{keyword}",
                    "onlyBuleVerifiedUsers": False,
                    "onlyVerifiedUsers": False,
                    "sentimentAnalysis": False,
                    "sortBy": "Latest"
                }
        try:
            # 데이터 요청
            res = requests.post(start_url, json=payload, timeout=30)
            data = res.json()
            run_id = data["data"]["id"]

        except Exception as e:
            print(f"  ⚠️ 실행 시작 실패: {e}")
            continue

        status = "RUNNING"
        stall = 0
        while status in ["RUNNING","READY"]:
            time.sleep(5)
            try:
                check = requests.get(f"https://api.apify.com/v2/actor-runs/{run_id}?token={APIFY_TOKEN}", timeout=30)
                js = check.json()
                status = js["data"]["status"]
                dataset_id = js["data"].get("defaultDatasetId")
            except Exception:
                stall += 1
                print("  ⚠️ 상태 확인 실패(비JSON/네트워크). 재시도…")
                if stall > 8:
                    print("  ❌ 상태 확인 포기")
                    break
                continue
            print(f"  ⏳ {since_str} 상태: {status}")
            if status in ["SUCCEEDED","FAILED","ABORTED","TIMED-OUT"]: 
                break

        if not dataset_id:
            continue
        data_url = f"https://api.apify.com/v2/datasets/{dataset_id}/items?token={APIFY_TOKEN}&format=json&clean=true"
        try:
            raw = requests.get(data_url, timeout=60).json()
        except Exception:
            print("  ⚠️ 데이터 JSON 파싱 실패 → 빈 배열")
            raw = []
        print(f"  📥 {since_str} 수집 {len(raw)}건")
        all_raw.extend(raw)


        # 필터링/중복
        for item in all_raw:
            url = item["url"]
            if not url:
                continue
            dt = item["createdAt"]
            if not dt:
                continue
            if item["isReply"]:
                continue
            text = item["text"] or ""
            if not contains_japanese(text):
                continue
        
            if url in per_meta:
                # 일본어 키워드 우선으로 갱신(브랜드 교정)
                prev_kw = per_meta[url]["키워드"]
                if re.search(r"[ぁ-んァ-ン一-龥]", keyword) and not re.search(r"[ぁ-んァ-ン一-龥]", prev_kw):
                    per_meta[url]["키워드"] = keyword
                    per_meta[url]["브랜드"] = brand
                continue

            per_meta[url] = {
                "본문": text,
                "이름": item["author"]["name"],
                "팔로워 수": item["author"]["followers"],
                "팔로윙 수": item["author"]["following"],
                "조회 수": item["viewCount"],
                "트윗URL": url,
                "작성일": dt,
                "키워드": keyword,
                "브랜드": brand,
            }
    return keyword, per_meta

with ThreadPoolExecutor(max_workers = 10) as pool:
    # 반복문으로 keywords에서 keyword가져옴
    futures = [pool.submit(crawl_keyword,keyword,max_items) for keyword,max_items in keywords]
    for fut in as_completed(futures):
        keyword, meta = fut.result()
        final_meta.update(meta)

# ========================= 분석 ==============================
if final_meta:
    print("\n✅ 최종 수집된 날짜:", set(v["작성일"] for v in final_meta.values()))
    df = pd.DataFrame(final_meta.values())

    for date, day_group in df.groupby("작성일"):
        print(f"\n📅 날짜: {date} - 트윗 {len(day_group)}건 분석 중...")

        TOP_PCT = 0.20  # 상위 20%
        n_top = max(1, ceil(len(day_group) * TOP_PCT))

        # 조회수 기준으로만 상위 20% 선택
        df_top = day_group.sort_values("조회 수", ascending=False).head(n_top)

        # 중복 트윗/본문 정리(선택) - 높은 조회수 정렬 후이므로 상위건이 남음
        df_top = df_top.drop_duplicates(subset="트윗URL")
        df_top = df_top.drop_duplicates(subset="본문")

        # 뷰티 키워드 필터
        df_top = df_top[df_top["본문"].apply(lambda x: any(k in x for k in cosmetic_keywords))]
        if df_top.empty:
            print(f"  ⚠️ [{date}] 뷰티 관련 없음 → 스킵")
            continue

        print(f"[{date}] after dedup: {len(df_top)}")

        # ★ 브랜드별로 프롬프트 분리 호출
        processed = []
        for brand, sub in df_top.groupby("브랜드"):
            texts = sub["본문"].tolist()
            prompt = prompts.get(brand, common_prompt)

            results = []
            for i in range(0, len(texts), 5):
                batch = texts[i:i+5]
                print(f"  🤖 GPT({brand}) 분석… ({i+1}~{i+len(batch)})")
                results.extend(analyze_batch_gpt_multi(batch, prompt))

            # 결과 크기 정합성/보정
            if not results:
                print(f"  ↳ 결과 없음({brand}) → 스킵")
                continue
            if len(results) != len(sub):
                print(f"  ⚠️ 크기 불일치({brand}) → min 사용")
            n = min(len(results), len(sub))
            sub2 = sub.iloc[:n].copy()
            cats, prods = zip(*results[:n])
            sub2["카테고리"] = list(cats)
            sub2["제품명"] = list(prods)
            processed.append(sub2)

        if processed:
            all_data.append(pd.concat(processed, ignore_index=True))

# ========================= 저장/메일 ==========================
# 브랜드 수정
if all_data:
    final_df = pd.concat(all_data, ignore_index=True)
    preferred_order = [
        "デイジーク", "numbuzin", "デイジーク", "daisque ",
        "ロムアンド", "romand ", "ヒンス", "hince ",
        "ミルクタッチ", "milktouch ", "fwee", "メガ割"
    ]
    order_map = {b:i for i,b in enumerate(preferred_order)}
    final_df["정렬순서"] = final_df["브랜드"].map(lambda b: order_map.get(b, len(order_map)))
    final_df = final_df.sort_values(by=["정렬순서","브랜드","작성일"], ascending=[True,True,True]).drop(columns=["정렬순서"])
else:
    print("⚠️ 분석 가능한 행 없음 → 빈 결과 생성")
    final_df = pd.DataFrame(columns=["본문","이름","팔로워 수","팔로윙 수","조회 수","트윗URL","작성일","키워드","브랜드","카테고리","제품명"])

filename = f"(top)_Daily_tw_{end_date_kst.strftime('%y%m%d')}.xlsx"
output_path = os.path.join(os.getcwd(), filename)
final_df.to_excel(output_path, index=False)
print(f"엑셀 파일 저장 완료: {output_path}")

def send_excel_email(subject, body, to_email, df):
    from_email = os.getenv("EMAIL_ADDRESS")
    email_password = os.getenv("EMAIL_PASSWORD")
    buffer = BytesIO(); df.to_excel(buffer, index=False); buffer.seek(0)

    wb = load_workbook(buffer); ws = wb.active
    column_widths = {'C': 13.7, 'E': 13.7, 'G': 9.8, 'J': 8.5, "K": 56}
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=10, max_col=10):
            for cell in row:
                cell.alignment = Alignment(horizontal='center', vertical='center')
    if ws.max_row >= 2:
        for col in ['C','E']:
            color = "63BE7B" if col != 'E' else "FF5555"
            rule = DataBarRule(start_type='num', start_value=0, end_type='max', color=color)
            ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", rule)

    buffer2 = BytesIO(); wb.save(buffer2); buffer2.seek(0)
    msg = EmailMessage()
    msg["Subject"] = subject; msg["From"] = from_email; msg["To"] = to_email
    msg.set_content(body)
    msg.add_attachment(buffer2.read(), maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       filename=f"Daily_tw_{end_date_kst.strftime('%y%m%d')}.xlsx")
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(from_email, email_password); smtp.send_message(msg)
        print("✅ 이메일 전송 완료")
    except Exception as e:
        print(f"⚠️ 이메일 전송 실패: {e}")

send_excel_email(
    subject=f"[{now_kst.strftime('%y%m%d')}] 트위터 키워드 스크래핑 결과",
    body=(f"첨부파일은 {start_date_kst.strftime('%Y.%m.%d %H:%M')} ~ "
          f"{(end_date_kst - timedelta(seconds=1)).strftime('%Y.%m.%d %H:%M')} 기간의 상위 10% 분석 결과입니다."),
    to_email=["diana0305@wemarketing.co.kr"],
    df=final_df
)

elapsed = time.time() - start_time
print(f"✅ 분석 완료: {filename} | 총 {len(final_df)}건 | 소요 시간: {elapsed:.1f}초")
