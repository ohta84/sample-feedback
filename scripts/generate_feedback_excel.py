#!/usr/bin/env python3
"""
Bカート受注CSV(1本) -> メーカー別サンプルフィードバックExcel 生成スクリプト (v3)

受注CSVには 業態・配送先都道府県・商品名・会社名・納品日・受注番号・セット名・
サンプル用途・サンプル評価結果・評価都合／採用数・受注数・小計 が全て含まれているため、
このCSV1本だけで完結する。

使い方:
  python generate_feedback_excel.py --order-csv bcart_order.csv

--maker-name / --maker-code / --output はすべて省略可。
省略時はCSVの商品名からメーカーコードを自動検出し、data/maker_codes.csv から
メーカー名を自動解決して「{コード}{会社名}様サンプルフィードバック.xlsx」を生成する。
"""
import argparse
import os
import re
import unicodedata
import sys
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins

MAKER_CODES_CSV = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "maker_codes.csv")


def load_maker_code_map(path=MAKER_CODES_CSV):
    if not os.path.exists(path):
        return {}
    df = pd.read_csv(path, dtype=str, keep_default_na=False)
    return dict(zip(df.iloc[:, 0].str.strip(), df.iloc[:, 1].str.strip()))


EXCLUDE_COMPANY_KEYWORDS = ["ナゴミヤ", "なごみや"]

HEADER_KEYWORDS = {
    "納品日": ["納品日"],
    "業態": ["業態"],
    "会社名": ["会社名"],
    "都道府県": ["配送先 都道府県", "配送先都道府県", "都道府県"],
    "商品名": ["商品名"],
    "セット名": ["セット名"],
    "受注番号": ["受注番号"],
    "サンプル用途": ["サンプル用途"],
    "評価結果": ["サンプル評価結果"],
    "採用数": ["評価都合／採用数", "評価都合/採用数"],
    "受注数": ["受注数"],
    "小計": ["小計"],
}

FONT_NAME = "Arial"
GREY_FILL = PatternFill("solid", start_color="D9D9D9", end_color="D9D9D9")
GREEN_FILL = PatternFill("solid", start_color="E2EFDA", end_color="E2EFDA")
THIN_GREY = Side(style="thin", color="BFBFBF")
BORDER_ALL = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

COLUMN_WIDTHS = {
    "A": 14.6, "B": 15.1, "C": 28.0, "D": 11.9,
    "E": 37.0, "F": 30.0, "G": 12.0, "H": 12.0,
    "I": 70.0,
}


def read_csv_flexible(path):
    for enc in ("cp932", "utf-8-sig", "utf-8", "shift_jis"):
        try:
            return pd.read_csv(path, encoding=enc, dtype=str, keep_default_na=False)
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise RuntimeError(f"{path} の文字コードを判定できませんでした")


def find_column(df, keywords):
    for kw in keywords:
        for col in df.columns:
            if kw in str(col):
                return col
    return None


def extract_maker_code(product_name):
    m = re.match(r"^\s*\[(\d+)\]", str(product_name))
    return m.group(1) if m else None


def parse_date(value):
    value = str(value).strip()
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    return None


# 社内の対応ログ行（例「8:30 2024/06/28　未回収メール済み　石崎」）の判定
LOG_LINE_RE = re.compile(r"^\s*\d{1,2}:\d{2}\s+\d{4}/\d{1,2}/\d{1,2}")
# 「評価がまだ回収できていない」ことを表す言い回し（短い文だけを「未回収」に置き換える）
UNCOLLECTED_HINTS = ("未回収", "回収できていない", "まだ試", "まだ食べ", "まだ召し上", "試せていない",
                     "食べていない", "試食していない", "未試食", "不出", "未提出", "未返信", "未返答")
EVALUATION_WORDS = ("OK", "NG", "採用", "検討", "見送", "注文", "発注", "導入")
UNCOLLECTED_MAX_LEN = 30


def clean_result_text(text):
    """メーカー向けの評価結果表示に整える。
    - 社内の対応ログ行（時刻 日付 …担当者名）は除く（時間・担当者名はメーカーに不要）
    - 評価の本文が無く、ログ行だけの場合は「未回収」と表示する
    - 短い文で「まだ試せていない」など評価未回収の内容だけのものも「未回収」にする"""
    text = str(text).replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return ""
    lines = text.split("\n")
    if any(LOG_LINE_RE.match(l) for l in lines):
        text = "\n".join(l for l in lines if not LOG_LINE_RE.match(l)).strip()
        if not text:
            return "未回収"
    if (len(text) <= UNCOLLECTED_MAX_LEN
            and any(h in text for h in UNCOLLECTED_HINTS)
            and not any(w in text for w in EVALUATION_WORDS)):
        return "未回収"
    return text


def count_keyword(text, kw):
    return str(text).count(kw)


def to_number(value):
    s = str(value).strip().replace(",", "")
    if s in ("", "nan", "None"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


CORP_PREFIXES = ["株式会社", "有限会社", "合同会社", "（株）", "(株)", "（有）", "(有)"]


def clean_company_name(name):
    s = str(name).strip()
    for p in CORP_PREFIXES:
        s = s.replace(p, "")
    return s.strip()


def strip_maker_code(product_name):
    """商品名冒頭の [141] のようなメーカーコード表記を除去する（提出先はメーカー自身なので不要）"""
    return re.sub(r"^\s*\[\d+\]\s*", "", str(product_name)).strip()


def detect_maker_code(series_of_product_names):
    codes = [extract_maker_code(p) for p in series_of_product_names]
    codes = [c for c in codes if c]
    if not codes:
        return None
    return pd.Series(codes).value_counts().idxmax()


FREE_TEXT_NG_KEYWORDS = ["不採用", "見送り", "見送る", "お断り", "断念", "不要", "非導入"]
FREE_TEXT_OK_KEYWORDS = ["採用", "注文します", "注文したい", "発注", "導入", "欲しい", "希望"]


def classify_evaluation(text, adopt_raw, n_products):
    """
    1つの受注（評価コメント1件）についてOK/NG/検討中の件数を判定する。
    戻り値: (ok_count, ng_count, kento_count)

    優先順位:
    1. 文章内にOK/NG/検討中の明示的な表記がある -> その出現回数をそのまま使う
    2. 「評価都合／採用数」が数字（スラッシュを含まない）-> 採用数=OK、
       残り（同一受注内の商品行数－採用数）=NG
    3. 「7/8」のようにスラッシュを含む値（日付の書き間違い、無視する）-> 4へ
    4. 自由記述のみ -> 採用を示す語があればOK、不採用を示す語があればNG、
       それ以外は検討中（該当した1区分のみ+1、他は0）
    """
    text = text or ""
    if any(kw in text for kw in ("OK", "NG", "検討中")):
        return (count_keyword(text, "OK"), count_keyword(text, "NG"), count_keyword(text, "検討中"))

    if adopt_raw and "/" not in adopt_raw and adopt_raw.strip().isdigit():
        adopted = int(adopt_raw.strip())
        not_adopted = max(n_products - adopted, 0)
        return (adopted, not_adopted, 0)

    # 自由記述のみ（採用数が無い、または日付らしきスラッシュ表記で無視）
    if any(kw in text for kw in FREE_TEXT_NG_KEYWORDS):
        return (0, 1, 0)
    if any(kw in text for kw in FREE_TEXT_OK_KEYWORDS):
        return (1, 0, 0)
    return (0, 0, 1)


# ---------------- 商品ごとの評価マーク（○採用 ×不採用 △検討中） ----------------
MARK_OK, MARK_NG, MARK_REVIEW = "○", "×", "△"
YELLOW_FILL = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")


def normalize_product_name(name):
    name = unicodedata.normalize("NFKC", str(name)).strip()
    name = strip_maker_code(name)
    name = re.sub(r"\(ID[:：]\d+\)", "", name)
    return re.sub(r"\s+", "", name)


STATUS_BLOCK_RE = re.compile(r"【(採用|不採用|検討中)】")
MARK_BY_STATUS = {"採用": "○", "不採用": "×", "検討中": "△"}


def judge_by_status_blocks(body, products):
    """パネルのルール形式「【採用】[コード] 商品名（ID:123）｜…｜感想」から商品ごとに判定する。
    該当ブロックが無い／どの商品とも一致しないときは None"""
    segs = STATUS_BLOCK_RE.split(body.replace("\r\n", "\n"))
    if len(segs) < 3:
        return None
    marks = [None] * len(products)
    matched = False
    for i in range(1, len(segs) - 1, 2):
        head = re.split(r"[｜|\n]", segs[i + 1].strip(), maxsplit=1)[0]
        bname = normalize_product_name(head)
        for k, prod in enumerate(products):
            pn = normalize_product_name(prod)
            if bname and pn and (bname == pn or bname in pn or pn in bname):
                matched = True
                marks[k] = MARK_BY_STATUS[segs[i]]
    if not matched:
        return None
    return [(m or "", m is None) for m in marks]


def mark_from_text(text):
    """文章から ○/×/△ のどれか1つに決まれば返す。決まらない（空・複数混在）ときは None"""
    if not str(text).strip():
        return None
    ok, ng, rev = classify_evaluation(text, "", 1)
    kinds = [m for n, m in ((ok, MARK_OK), (ng, MARK_NG), (rev, MARK_REVIEW)) if n]
    return kinds[0] if len(kinds) == 1 else None


def judge_marks(text, adopt_raw, products):
    """1つの受注について、商品ごとの (マーク, 要確認フラグ) のリストを返す。
    1. 評価に「【商品名】…」の形があれば、その商品ごとにその文章から判定する
    2. 受注内の評価が1種類（OKのみ／NGのみ／検討中のみ）なら、全商品に同じマークを付ける
    3. 混在などで商品を特定できない場合はマークなし・要確認（黄色）
    評価が空、または「未回収」のときはマークなし（要確認にもしない）"""
    n = len(products)
    body = clean_result_text(text)
    adopt_ok = bool(adopt_raw) and "/" not in adopt_raw and adopt_raw.strip().isdigit()
    if (not body and not adopt_ok) or body == "未回収":
        return [("", False)] * n

    by_status = judge_by_status_blocks(body, products)
    if by_status is not None:
        return by_status

    parts = re.split(r"【([^】]+)】", body.replace("\r\n", "\n"))
    if len(parts) >= 3:
        marks = [None] * n
        matched = False
        for i in range(1, len(parts) - 1, 2):
            bname, btext = normalize_product_name(parts[i]), parts[i + 1]
            m = mark_from_text(btext)
            for k, prod in enumerate(products):
                pn = normalize_product_name(prod)
                if bname and pn and (bname == pn or bname in pn or pn in bname):
                    matched = True
                    marks[k] = m
        if matched:
            return [(m or "", m is None) for m in marks]

    ok, ng, rev = classify_evaluation(body, adopt_raw if adopt_ok else "", n)
    kinds = [m for c, m in ((ok, MARK_OK), (ng, MARK_NG), (rev, MARK_REVIEW)) if c]
    if len(kinds) == 1:
        return [(kinds[0], False)] * n
    return [("", True)] * n


# ---------------- パネルの記録形式（【採用】【不採用】【検討中】【未回収】）の読み取り ----------------
STRUCT_LINE_RE = re.compile(r"^\s*(?:\d{1,2}:\d{2}\s+\d{4}/\d{1,2}/\d{1,2}\s+)?【(採用|不採用|検討中|未回収)】(.*)$")
FIELD_RE = re.compile(r"^(良かった点|合わなかった点|発注|再提案|状況|試食時期)[：:]\s*(.*)$")
STATUS_OF_MARK = {"○": "採用", "×": "不採用", "△": "検討中"}
MARK_OF_STATUS = {"採用": "○", "不採用": "×", "検討中": "△", "未回収": ""}


def mask_private(text):
    """メーカーに見せない情報（日程調整の通知・メールアドレス・電話番号）を除く"""
    t = re.sub(r"予約タイトル.*?調整用URL[^\n]*(?:\n\s*https?://\S+)?", "", str(text), flags=re.S)
    t = re.sub(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", "（連絡先省略）", t)
    t = re.sub(r"0\d{1,4}[-ー−]\d{1,4}[-ー−]\d{3,4}", "（連絡先省略）", t)
    return mask_names(t).strip()


# 担当者（なごみや側）の苗字。行の終わりに付いた署名のような名前を消す
STAFF_NAMES = "太田|福岡|小泉|髙木|高木|石崎|中村|渡邊|渡辺|渡部"
STAFF_TAIL_RE = re.compile(r"[ \t　、,]+(?:" + STAFF_NAMES + r")(?:[ \t　]*(?:さん|様))?[ \t　]*$", re.M)
HONORIFIC_RE = re.compile(r"([一-龥々ァ-ヶ]{2,4})(様|さん|氏)")
HONORIFIC_SKIP = ("担当", "客", "皆", "貴", "各", "先", "店長", "社長", "オーナー", "代表", "ご")
# 「焼き芋屋さん」「業者さん」のように、職業・店・部署などにさんが付いたものは名前ではない
HONORIFIC_SKIP_END = ("屋", "店", "社", "者", "員", "長", "園", "場", "人", "家", "業", "舗", "課", "部", "院", "局", "所", "庁")


def mask_names(text):
    """個人名を除く：行末の担当者名（例「…了承済　太田」）と、「○○様／さん／氏」の名前"""
    t = STAFF_TAIL_RE.sub("", text)

    def repl(m):
        return m.group(0) if (any(k in m.group(1) for k in HONORIFIC_SKIP) or m.group(1).endswith(HONORIFIC_SKIP_END)) else "（氏名省略）"
    return HONORIFIC_RE.sub(repl, t)


def parse_structured(text):
    """パネルで作った文章から、商品ごとの行と、注文全体の未回収の行を取り出す"""
    items, order_level = [], None
    for line in str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        m = STRUCT_LINE_RE.match(line)
        if not m:
            continue
        status = m.group(1)
        parts = [x.strip() for x in re.split(r"[｜|]", m.group(2))]
        head, fields, comments = (parts[0] if parts else ""), {}, []
        for x in parts[1:]:
            mm = FIELD_RE.match(x)
            if mm:
                fields[mm.group(1)] = mm.group(2).strip()
            elif x:
                comments.append(x)
        hm = FIELD_RE.match(head)
        if hm:  # 「【未回収】状況：電話に出ない」= 注文全体の未回収
            fields[hm.group(1)] = hm.group(2).strip()
            order_level = {"status": status, "fields": fields, "comment": "｜".join(comments)}
        else:
            items.append({"status": status, "product": head, "fields": fields, "comment": "｜".join(comments)})
    return items, order_level


def build_eval(status, fields, comment, structured=True, unknown=False):
    reasons = ""
    if status == "採用" and fields.get("良かった点"):
        reasons = "良かった点：" + fields["良かった点"].replace(",", "、")
    elif status == "不採用" and fields.get("合わなかった点"):
        reasons = "合わなかった点：" + fields["合わなかった点"].replace(",", "、")
    outlook = []
    if status == "採用" and fields.get("発注"):
        outlook.append("発注：" + fields["発注"])
    if status == "不採用" and fields.get("再提案"):
        outlook.append("再提案：" + fields["再提案"])
    if status in ("検討中", "未回収") and fields.get("状況"):
        outlook.append("状況：" + fields["状況"])
    if fields.get("試食時期"):
        outlook.append("試食時期：" + fields["試食時期"])
    comment = mask_private(comment)
    # 理由・発注見込み・状況・コメントは1つの「コメント」欄にまとめて出す（記録がまだ少ないため）
    combined = "\n".join(x for x in [reasons, "　".join(outlook), comment] if x)
    return {"status": status, "mark": MARK_OF_STATUS.get(status, ""), "unknown": unknown,
            "reasons": reasons, "outlook": "\n".join(outlook),
            "comment": combined, "structured": structured}


def judge_order_rows(text, adopt_raw, products):
    """1つの受注について、商品ごとの評価（状態・理由・発注見込み・コメントなど）のリストを返す。
    パネルの記録形式があれば【状態】の行を商品名で突き合わせて使う。
    なければ従来の文章から ○×△ を推定する（担当者が確認する前提）"""
    n = len(products)
    items, order_level = parse_structured(text)
    if items or order_level:
        rows, matched = [None] * n, False
        for it in items:
            bname = normalize_product_name(it["product"])
            for k, prod in enumerate(products):
                pn = normalize_product_name(prod)
                if bname and pn and (bname == pn or bname in pn or pn in bname):
                    rows[k] = build_eval(it["status"], it["fields"], it["comment"])
                    matched = True
        if matched or order_level:
            out = []
            for r_ in rows:
                if r_ is not None:
                    out.append(r_)
                elif order_level:
                    out.append(build_eval("未回収", order_level["fields"], order_level["comment"]))
                else:
                    out.append(build_eval("", {}, "", unknown=True))
            return out
        # パネル形式の行はあるのにどの商品とも一致しない（商品名の食い違いなど）→ 要確認にして本文を見せる
        raw = mask_private(clean_result_text(text))
        return [build_eval("", {}, raw, structured=False, unknown=True) for _ in products]
    # 従来の書き方
    body = clean_result_text(text)
    marks = judge_marks(text, adopt_raw, products)
    legacy_text = "" if body == "未回収" else mask_private(body)
    out = []
    for m_, u_ in marks:
        if u_:
            out.append(build_eval("", {}, legacy_text, structured=False, unknown=True))
        elif m_:
            out.append(build_eval(STATUS_OF_MARK[m_], {}, legacy_text, structured=False))
        else:
            out.append(build_eval("未回収", {}, "", structured=False))
    return out


BIZ_PIE_COLORS = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#BFBFBF"]
CJK_FONT_HINTS = ("notosanscjk", "notosansjp", "ipag", "ipaex", "meiryo", "msgothic", "yugoth", "hiragino", "takao")


def make_biz_pie_png(biz_list, width=640, height=230):
    """業態別の提供社数を円グラフのPNG画像（バイト列）にする。日本語フォントやmatplotlibが無いときは None"""
    try:
        import io
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib import font_manager as fm
        path = next((f for f in fm.findSystemFonts()
                     if any(h in os.path.basename(f).lower() for h in CJK_FONT_HINTS)), None)
        if not path:
            return None
        fp = fm.FontProperties(fname=path)
        items = [(b, st_["提供"], st_["転換"]) for b, st_ in biz_list]
        if len(items) > 6:  # 多いときは上位6つ＋「上記以外」
            rest = items[6:]
            items = items[:6] + [("上記以外", sum(x[1] for x in rest), sum(x[2] for x in rest))]
        total = sum(x[1] for x in items) or 1
        fig = plt.figure(figsize=(width / 100, height / 100), dpi=100)
        ax = fig.add_axes([0.02, 0.04, 0.36, 0.78])
        wedges, _ = ax.pie([x[1] for x in items], colors=BIZ_PIE_COLORS[:len(items)], startangle=90,
                           counterclock=False, wedgeprops={"edgecolor": "white", "linewidth": 1})
        labels = [f"{b}　{n}社（{n / total * 100:.0f}%）／注文{c}社" for b, n, c in items]
        fig.legend(wedges, labels, loc="center left", bbox_to_anchor=(0.40, 0.45), prop=fp.copy(),
                   frameon=False, fontsize=9, labelspacing=0.7)
        for t in fig.legends[0].get_texts():
            t.set_fontproperties(fp)
            t.set_fontsize(9)
        fig.text(0.02, 0.92, "業態別　提供社数（注文社数）", fontproperties=fp, fontsize=10, fontweight="bold")
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=100, facecolor="white")
        plt.close(fig)
        return buf.getvalue()
    except Exception:
        return None


def est_lines(text, width):
    """セルに折り返して表示したときのおおよその行数（全角は幅2として数える）"""
    n = 0
    for line in str(text or "").split("\n"):
        w = sum(2 if ord(ch) > 255 else 1 for ch in line)
        n += max(1, -(-w // max(int(width) - 1, 1)))
    return n


def rate_text(n_ok, n_ng):
    d = n_ok + n_ng
    if d == 0:
        return "—"
    t = f"{n_ok / d * 100:.0f}%（{n_ok}/{d}）"
    return t + " 参考値" if d < 5 else t


STATUS_STYLE = {
    # 採用＝赤系、不採用＝青系（2026/12/8変更）。注文有無の緑とは別の色
    "採用": ("○ 採用", "FCE4E4", "9C0006"),
    "不採用": ("× 不採用", "DDEBF7", "1F4E79"),
    "検討中": ("△ 検討中", "FFF2CC", "7F6000"),
    "未回収": ("－ 未回収", None, "999999"),
}
EVAL_CHOICES = "○ 採用,× 不採用,△ 検討中,－ 未回収,要確認"
ORANGE_FILL = PatternFill("solid", start_color="FFD9B3", end_color="FFD9B3")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--order-csv", required=True, nargs="+",
                     help="Bカート受注CSV（1本で完結。500件制限などで複数ファイルに分かれる場合はスペース区切りで複数指定可。同じ内容を結合して処理する）")
    ap.add_argument("--maker-name", default=None, help="省略時はCSVから自動検出したメーカーコードとdata/maker_codes.csvから自動解決")
    ap.add_argument("--maker-code", default=None, help="省略時はCSVの商品名から自動検出。カンマ区切りで複数指定可")
    ap.add_argument("--output", default=None, help="省略時は '{コード}{会社名}様サンプルフィードバック.xlsx' を自動生成")
    args = ap.parse_args()

    df_parts = [read_csv_flexible(p) for p in args.order_csv]
    df_order = pd.concat(df_parts, ignore_index=True) if len(df_parts) > 1 else df_parts[0]
    # 複数ファイルにまたがる場合、受注番号+商品名で完全重複する行があれば1件に統一する
    if len(df_parts) > 1:
        df_order = df_order.drop_duplicates(ignore_index=True)

    o_date = find_column(df_order, HEADER_KEYWORDS["納品日"])
    o_type = find_column(df_order, HEADER_KEYWORDS["業態"])
    o_company = find_column(df_order, HEADER_KEYWORDS["会社名"])
    o_pref = find_column(df_order, HEADER_KEYWORDS["都道府県"])
    o_product = find_column(df_order, HEADER_KEYWORDS["商品名"])
    o_set = find_column(df_order, HEADER_KEYWORDS["セット名"])
    o_orderno = find_column(df_order, HEADER_KEYWORDS["受注番号"])
    o_qty = find_column(df_order, HEADER_KEYWORDS["受注数"])
    o_subtotal = find_column(df_order, HEADER_KEYWORDS["小計"])
    o_usage = find_column(df_order, HEADER_KEYWORDS["サンプル用途"])
    o_result = find_column(df_order, HEADER_KEYWORDS["評価結果"])
    o_adopt = find_column(df_order, HEADER_KEYWORDS["採用数"])

    missing = [n for n, c in [
        ("納品日", o_date), ("会社名", o_company), ("配送先都道府県", o_pref),
        ("商品名", o_product), ("セット名", o_set), ("受注番号", o_orderno),
    ] if c is None]
    if missing:
        sys.stderr.write("以下の列が見つかりませんでした: " + ", ".join(missing) + "\n")
        sys.exit(1)

    # メーカーコードの決定（未指定ならCSVの商品名から自動検出）
    if args.maker_code:
        maker_code_for_name = args.maker_code.split(",")[0].strip()
    else:
        detected = detect_maker_code(df_order[o_product])
        if detected:
            args.maker_code = detected
            maker_code_for_name = detected
        else:
            maker_code_for_name = None

    # メーカー名の決定（未指定ならコード表から自動解決、法人格は除去）
    if not args.maker_name:
        if not maker_code_for_name:
            sys.stderr.write("メーカーコードをCSVから自動検出できませんでした。--maker-name か --maker-code を指定してください。\n")
            sys.exit(1)
        code_map = load_maker_code_map()
        resolved = code_map.get(maker_code_for_name)
        if not resolved:
            sys.stderr.write(f"メーカーコード {maker_code_for_name} が data/maker_codes.csv に見つかりません。--maker-name を指定してください。\n")
            sys.exit(1)
        args.maker_name = f"{maker_code_for_name}{clean_company_name(resolved)}"

    if not args.output:
        args.output = f"{args.maker_name}様サンプルフィードバック.xlsx"

    # 自社テスト除外
    df_order = df_order[~df_order[o_company].astype(str).apply(
        lambda v: any(kw in v for kw in EXCLUDE_COMPANY_KEYWORDS)
    )]

    # メーカーコードで絞り込み
    if args.maker_code:
        codes = [c.strip() for c in args.maker_code.split(",") if c.strip()]
        df_order = df_order[df_order[o_product].apply(lambda p: extract_maker_code(p) in codes)]

    if df_order.empty:
        sys.stderr.write("絞り込み後、対象データが0件でした。メーカーコードを確認してください。\n")
        sys.exit(1)

    df_order["_is_sample"] = df_order[o_set].astype(str).str.contains("サンプル", na=False)
    df = df_order[df_order["_is_sample"]].copy()

    if df.empty:
        sys.stderr.write("サンプル注文（セット名に「サンプル」を含む行）が見つかりませんでした。\n")
        sys.exit(1)

    # 通常注文（サンプルでない注文）の「会社×商品名」ごとの納品日一覧（商品名は完全一致で突き合わせる）
    normal_df = df_order[~df_order["_is_sample"]]
    normal_dates = {}
    for c_, p_, d_ in zip(normal_df[o_company].astype(str),
                          normal_df[o_product].astype(str).str.strip(),
                          normal_df[o_date].apply(parse_date)):
        if d_ is not None:
            normal_dates.setdefault((c_, p_), []).append(d_)

    df["_company"] = df[o_company].astype(str)
    df["_date_parsed"] = df[o_date].apply(parse_date)

    df["_product"] = df[o_product].astype(str).str.strip()

    # 商品ごとの評価（受注番号ごとに評価文を読み、商品行ごとに 状態・理由・見込み・コメントを決める）
    df = df.reset_index(drop=True)
    ev = {}
    for _, idx in df.groupby(o_orderno, sort=False).groups.items():
        rows = df.loc[list(idx)]
        first_row = rows.iloc[0]
        text_ = str(first_row[o_result]) if o_result else ""
        adopt_ = str(first_row[o_adopt]).strip() if o_adopt else ""
        for e_, i_ in zip(judge_order_rows(text_, adopt_, list(rows[o_product])), list(idx)):
            ev[i_] = e_
    df["_pair"] = list(zip(df["_company"], df["_product"]))
    provided_companies = sorted(set(df["_company"]))
    n_companies = len(provided_companies)
    sample_pairs = set(df["_pair"])
    n_provided = len(sample_pairs)  # サンプル提供数（会社×商品）

    # 転換 = サンプル納品後に、同じ会社が同じ商品を通常注文（サンプルでない注文）している
    # 判定は「通常注文の納品日 > そのサンプルの（最も早い）納品日」。サンプル納品日が不明なら注文の有無のみで判定
    first_sample_date = {}
    for pr, d_ in zip(df["_pair"], df["_date_parsed"]):
        if d_ is not None and (pr not in first_sample_date or d_ < first_sample_date[pr]):
            first_sample_date[pr] = d_

    def is_converted(pr):
        dates = normal_dates.get(pr)
        if not dates:
            return False
        sd = first_sample_date.get(pr)
        return True if sd is None else any(d_ > sd for d_ in dates)

    converted_pairs = {pr for pr in sample_pairs if is_converted(pr)}
    companies_converted = {pr[0] for pr in converted_pairs}
    n_converted = len(converted_pairs)
    rate = (n_converted / n_provided) if n_provided else 0
    n_converted_co = len(companies_converted)
    rate_co = (n_converted_co / n_companies) if n_companies else 0

    all_dates = [d for d in df["_date_parsed"] if d is not None]
    period_str = f"{min(all_dates):%Y/%m/%d}〜{max(all_dates):%Y/%m/%d}" if all_dates else ""

    df_sorted = df.sort_values(["_company", "_date_parsed"])

    groups = []
    for (company, date_val, _ono), g in df_sorted.groupby(["_company", o_date, o_orderno], sort=False):
        groups.append((company, date_val, g))
    groups.sort(key=lambda x: (parse_date(x[1]) or datetime.max, x[0]))

    company_type = {}
    for _, row in df.iterrows():
        c = row["_company"]
        t = row.get(o_type)
        if c not in company_type and pd.notna(t) and str(t).strip():
            company_type[c] = str(t).strip()

    # ---------------- 商品別サマリー（会社×商品ごとに、一番新しい納品の評価を1件として数える） ----------------
    pair_latest = {}
    for i_, pr, d_ in zip(df.index, df["_pair"], df["_date_parsed"]):
        key_d = d_ or datetime.min
        if pr not in pair_latest or key_d >= pair_latest[pr][0]:
            pair_latest[pr] = (key_d, i_)
    prod_stats = {}
    for pr, (_, i_) in pair_latest.items():
        name = strip_maker_code(pr[1])
        st = prod_stats.setdefault(name, {"提供": 0, "採用": 0, "不採用": 0, "検討中": 0, "未回収": 0, "要確認": 0, "注文": 0})
        e_ = ev[i_]
        st["提供"] += 1
        st["要確認" if e_["unknown"] else (e_["status"] or "未回収")] += 1
        if pr in converted_pairs:
            st["注文"] += 1

    # ---------------- Excel生成 ----------------
    wb = Workbook()
    ws = wb.active
    ws.title = "サンプル結果"
    LAST_COL = 9  # I

    def set_row(row_idx, text, bold=False, size=11, color=None):
        cell = ws.cell(row=row_idx, column=1, value=text)
        cell.font = Font(name=FONT_NAME, size=size, bold=bold, color=color)
        cell.alignment = Alignment(vertical="center", wrap_text=False)
        return cell

    set_row(1, f"{args.maker_name}様サンプルフィードバック", bold=True, size=18)
    set_row(2, f"サンプル提供数：{n_provided}件（商品単位）")
    set_row(3, f"注文転換数：{n_converted}件（サンプル納品後に同じ商品が通常注文された数）")
    set_row(4, f"注文転換率：{rate*100:.1f}%", bold=True, color="FF0000")

    def set_row_e(row_idx, text, bold=False, color=None):
        c = ws.cell(row=row_idx, column=5, value=text)
        c.font = Font(name=FONT_NAME, size=11, bold=bold, color=color)
        c.alignment = Alignment(vertical="center", wrap_text=False)
    set_row_e(2, f"サンプル提供社数：{n_companies}社（会社単位）")
    set_row_e(3, f"注文転換社数：{n_converted_co}社（サンプル納品後に同じ商品を通常注文）")
    set_row_e(4, f"注文転換率（会社単位）：{rate_co*100:.1f}%", bold=True, color="FF0000")

    set_row(6, period_str)
    today = datetime.now()
    updater_cell = ws.cell(row=6, column=LAST_COL, value=f"{today.year}/{today.month}/{today.day}　なごみや")
    updater_cell.font = Font(name=FONT_NAME, size=11)
    updater_cell.alignment = Alignment(vertical="center", wrap_text=False, horizontal="right")

    # 商品別サマリー表（A〜C=商品名 / D=提供数 / E=結果の内訳 / F=採用率 / G=注文社数）
    set_row(8, "商品別サマリー（結果の内訳・採用率・注文社数）", bold=True)
    sr = 9

    def sum_row(row_idx, vals, header=False):
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=3)
        for col in range(1, 8):
            cell = ws.cell(row=row_idx, column=col, value=vals.get(col))
            cell.font = Font(name=FONT_NAME, size=11, bold=header)
            cell.border = BORDER_ALL
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal=("center" if (header or col in (4, 7)) else None))
            if header:
                cell.fill = GREY_FILL

    sum_row(sr, {1: "商品名", 4: "提供数", 5: "結果の内訳", 6: "採用率（採用÷採用+不採用）", 7: "注文社数"}, header=True)
    ws.row_dimensions[sr].height = 32
    sum_header_row = sr
    for col_, lab_ in zip(range(12, 17), ("採用", "不採用", "検討中", "未回収", "要確認")):  # L〜P（非表示の集計用）
        ws.cell(row=sr, column=col_, value=lab_)
    sr += 1
    sum_rows = []  # (行, 商品名)。評価（G列）を書き換えても自動で再計算されるよう、あとで数式にする
    for name, st in sorted(prod_stats.items(), key=lambda kv: (-kv[1]["提供"], kv[0])):
        parts_ = [f"{k}{st[k]}" for k in ("採用", "不採用", "検討中", "未回収", "要確認") if st[k]]
        sum_row(sr, {1: name, 4: st["提供"], 5: "／".join(parts_) or "—",
                     6: rate_text(st["採用"], st["不採用"]), 7: st["注文"]})
        sum_rows.append((sr, name))
        sr += 1
    total_row = sr
    sum_row(total_row, {1: "全体（全商品の合計）", 4: sum(v["提供"] for v in prod_stats.values()), 7: sum(v["注文"] for v in prod_stats.values())})
    for col_ in range(1, 8):
        ws.cell(row=total_row, column=col_).font = Font(name=FONT_NAME, size=11, bold=True)
        ws.cell(row=total_row, column=col_).fill = PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")
    sr += 1
    note = ws.cell(row=sr, column=1, value="※採用率は「採用」と「不採用」だけで計算（検討中・未回収は含めない）。5件未満は参考値。評価（G列）を直すと、この表の数字も自動で変わります。")
    note.font = Font(name=FONT_NAME, size=9, color="666666")
    note.alignment = Alignment(vertical="center", wrap_text=False)

    # 業態別（提供社数・注文社数）: 商品別サマリーの右側（I〜K列）に円グラフで置く。
    # 円グラフを作れない環境（日本語フォントなし等）では、同じ場所に小さな表で置く
    biz_stats = {}
    for c in provided_companies:
        t = company_type.get(c, "(不明)")
        st_ = biz_stats.setdefault(t, {"提供": 0, "転換": 0})
        st_["提供"] += 1
        if c in companies_converted:
            st_["転換"] += 1
    biz_list = sorted(biz_stats.items(), key=lambda kv: kv[1]["提供"], reverse=True)
    biz_first = 9
    PIE_W, PIE_H = 480, 210
    png = make_biz_pie_png(biz_list, PIE_W, PIE_H)
    if png:
        import io
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(io.BytesIO(png))
        img.width, img.height = PIE_W, PIE_H
        ws.add_image(img, f"I{biz_first}")
        # サマリーの行の高さを文章量から決め、グラフが収まる行数までデータ表を下げる
        ws.row_dimensions[biz_first].height = 32
        for rr, name_ in enumerate(sorted(prod_stats, key=lambda k: (-prod_stats[k]["提供"], k)), start=biz_first + 1):
            st_ = prod_stats[name_]
            parts_ = [f"{k}{st_[k]}" for k in ("採用", "不採用", "検討中", "未回収", "要確認") if st_[k]]
            ws.row_dimensions[rr].height = max(18, est_lines("／".join(parts_), COLUMN_WIDTHS["E"]) * 15)
        need_pt, cum, rr = PIE_H * 0.75, 0, biz_first
        while cum < need_pt:
            cum += ws.row_dimensions[rr].height or 15
            rr += 1
        biz_last = max(sr + 1, rr)
    else:
        biz_last = biz_first + len(biz_list) + 1  # 見出し1行＋業態＋合計1行
        biz_overflow = biz_last > sr + 1
        biz_size = 9 if biz_overflow else 11
        t_cell = ws.cell(row=8, column=9, value="業態別（提供社数／注文社数）")
        t_cell.font = Font(name=FONT_NAME, size=11, bold=True)
        t_cell.alignment = Alignment(vertical="center", wrap_text=False)
        lines_ = [(f"{biz}　{st_['提供']}社／注文{st_['転換']}社", False) for biz, st_ in biz_list]
        lines_.append((f"合計　{n_companies}社／注文{n_converted_co}社", True))
        for k, (txt, bold_) in enumerate(lines_):
            cell = ws.cell(row=biz_first + k, column=9, value=txt)
            cell.font = Font(name=FONT_NAME, size=biz_size, bold=bold_)
            cell.border = BORDER_ALL
            cell.alignment = Alignment(vertical="center", wrap_text=False)
        biz_last = biz_first + len(lines_) - 1
        if biz_overflow:
            for rr in range(sr + 1, biz_last + 1):
                ws.row_dimensions[rr].height = 14

    headers = ["納品日", "業態", "会社名", "配送先都道府県", "商品名", "サンプル用途", "評価", "注文有無", "コメント"]
    header_row = max(sr + 2, biz_last + 2)
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=i, value=h)
        c.font = Font(name=FONT_NAME, size=11, bold=True)
        c.fill = GREY_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_ALL

    ws.cell(row=header_row, column=10, value="集計用商品名")  # J・K＝非表示の集計用
    ws.cell(row=header_row, column=11, value="集計対象(1=数える)")
    data_rows = []  # (行, 集計用商品名, 数えるか)
    row_ptr = header_row + 1
    for company, date_val, g in groups:
        products = list(g[o_product])
        n_rows = max(len(products), 1)
        start_row = row_ptr
        end_row = row_ptr + n_rows - 1
        evs = [ev[i_] for i_ in g.index]

        d_parsed = parse_date(date_val)
        date_display = f"{d_parsed:%Y/%m/%d}" if d_parsed else date_val
        first = g.iloc[0]

        merged_values = {
            1: date_display,
            2: first.get(o_type, "") if o_type else "",
            3: company,
            4: first.get(o_pref, ""),
            6: mask_private(str(first[o_usage]).strip()) if o_usage else "",
        }
        # 従来の書き方の評価文は注文全体の文章なので、商品の行をまたいで結合する
        legacy_comment = (not evs[0]["structured"]) and bool(evs[0]["comment"])
        if legacy_comment:
            merged_values[9] = evs[0]["comment"]

        for col_idx, value in merged_values.items():
            cell = ws.cell(row=start_row, column=col_idx, value=value)
            cell.font = Font(name=FONT_NAME, size=11)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if end_row > start_row:
                ws.merge_cells(start_row=start_row, start_column=col_idx,
                               end_row=end_row, end_column=col_idx)
            for r_ in range(start_row, end_row + 1):
                ws.cell(row=r_, column=col_idx).border = BORDER_ALL

        for offset, product in enumerate(products):
            r = start_row + offset
            e_ = evs[offset]
            cell = ws.cell(row=r, column=5, value=strip_maker_code(product) if False else product)
            cell.font = Font(name=FONT_NAME, size=11)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = BORDER_ALL

            # 評価（○採用 ×不採用 △検討中 －未回収）。特定できないときは「要確認」（オレンジ）
            if e_["unknown"]:
                label, fill_hex, font_hex = "要確認", None, "C00000"
            else:
                label, fill_hex, font_hex = STATUS_STYLE[e_["status"] or "未回収"]
            gcell = ws.cell(row=r, column=7, value=label)
            gcell.font = Font(name=FONT_NAME, size=11, bold=True, color=font_hex)
            gcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            gcell.border = BORDER_ALL
            if e_["unknown"]:
                gcell.fill = ORANGE_FILL
            elif fill_hex:
                gcell.fill = PatternFill("solid", start_color=fill_hex, end_color=fill_hex)

            idx_ = g.index[offset]
            pair_ = df.at[idx_, "_pair"]
            data_rows.append((r, strip_maker_code(pair_[1]), 1 if pair_latest[pair_][1] == idx_ else 0))
            # 注文有無は商品ごと（サンプルと同じ商品が同じ会社から注文されたか）
            has_order = (company, str(product).strip()) in converted_pairs
            hcell = ws.cell(row=r, column=8, value="✅ 注文あり" if has_order else "－ なし")
            hcell.font = Font(name=FONT_NAME, size=11, bold=has_order,
                              color=("375623" if has_order else "999999"))
            if has_order:
                hcell.fill = GREEN_FILL
            hcell.alignment = Alignment(vertical="center", wrap_text=True)
            hcell.border = BORDER_ALL

            if not legacy_comment:
                c_ = ws.cell(row=r, column=9, value=e_["comment"] or None)
                c_.font = Font(name=FONT_NAME, size=11)
                c_.alignment = Alignment(vertical="center", wrap_text=True)
                c_.border = BORDER_ALL

        # 行の高さ（結合セルは自動調整されないので、文章の量から決める）
        merged_need = max(est_lines(merged_values[6], COLUMN_WIDTHS["F"]),
                          est_lines(merged_values.get(9, ""), COLUMN_WIDTHS["I"]),
                          est_lines(company, COLUMN_WIDTHS["C"])) * 15
        for offset, product in enumerate(products):
            e_ = evs[offset]
            own = max(est_lines(product, COLUMN_WIDTHS["E"]),
                      0 if legacy_comment else est_lines(e_["comment"], COLUMN_WIDTHS["I"])) * 15
            ws.row_dimensions[start_row + offset].height = max(18, own, merged_need / n_rows)

        row_ptr = end_row + 1

    for col_letter, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    r = row_ptr - 1  # 印刷範囲の最終行（データ表の最後）

    # ---------------- 集計の数式化（評価を手で直すと、商品別サマリー・全体の採用率も自動で変わる） ----------------
    first_d, last_d = header_row + 1, r
    for rr, nm_, flag_ in data_rows:
        ws.cell(row=rr, column=10, value=nm_)
        ws.cell(row=rr, column=11, value=flag_)
    J_, K_, G_ = (f"${c}${first_d}:${c}${last_d}" for c in "JKG")

    def count_f(row_idx, mark):
        if mark is None:  # 要確認（または空欄）
            cond = f'(({G_}="要確認")+({G_}=""))'
        else:
            cond = f'(LEFT({G_},1)="{mark}")'
        return f"=SUMPRODUCT(({J_}=$A{row_idx})*({K_}=1)*{cond})"

    for row_idx, _nm in sum_rows:
        for col_, mark in zip(range(12, 17), ("○", "×", "△", "－", None)):
            ws.cell(row=row_idx, column=col_, value=count_f(row_idx, mark))
    first_s, last_s = sum_rows[0][0], sum_rows[-1][0]
    for col_ in range(12, 17):
        cl = get_column_letter(col_)
        ws.cell(row=total_row, column=col_, value=f"=SUM({cl}{first_s}:{cl}{last_s})")
    ws.cell(row=total_row, column=4, value=f"=SUM(D{first_s}:D{last_s})")
    ws.cell(row=total_row, column=7, value=f"=SUM(G{first_s}:G{last_s})")
    for row_idx in [x[0] for x in sum_rows] + [total_row]:
        ws.cell(row=row_idx, column=5, value=(
            f'=MID(IF(L{row_idx}>0,"／採用"&L{row_idx},"")&IF(M{row_idx}>0,"／不採用"&M{row_idx},"")'
            f'&IF(N{row_idx}>0,"／検討中"&N{row_idx},"")&IF(O{row_idx}>0,"／未回収"&O{row_idx},"")'
            f'&IF(P{row_idx}>0,"／要確認"&P{row_idx},""),2,200)'))
        ws.cell(row=row_idx, column=6, value=(
            f'=IF(L{row_idx}+M{row_idx}=0,"—",TEXT(L{row_idx}/(L{row_idx}+M{row_idx}),"0%")'
            f'&"（"&L{row_idx}&"/"&(L{row_idx}+M{row_idx})&"）"&IF(L{row_idx}+M{row_idx}<5," 参考値",""))'))
    for col_ in range(10, 17):  # J〜P は集計用なので非表示（印刷範囲の外）
        ws.column_dimensions[get_column_letter(col_)].hidden = True

    # 評価（G列）：選択式にし、選んだ値に応じて色が付く（手で直しても色が合う）
    g_range = f"G{first_d}:G{last_d}"
    dv = DataValidation(type="list", formula1=f'"{EVAL_CHOICES}"', allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add(g_range)
    for mark_, (_lab, fill_hex, font_hex) in (("○", STATUS_STYLE["採用"]), ("×", STATUS_STYLE["不採用"]),
                                              ("△", STATUS_STYLE["検討中"]), ("－", STATUS_STYLE["未回収"])):
        ws.conditional_formatting.add(g_range, FormulaRule(
            formula=[f'LEFT(G{first_d},1)="{mark_}"'],
            fill=PatternFill(start_color=fill_hex or "FFFFFF", end_color=fill_hex or "FFFFFF", fill_type="solid"),
            font=Font(color=font_hex, bold=True)))
    ws.conditional_formatting.add(g_range, FormulaRule(
        formula=[f'G{first_d}="要確認"'],
        fill=PatternFill(start_color="FFD9B3", end_color="FFD9B3", fill_type="solid"),
        font=Font(color="C00000", bold=True)))

    # ---------------- 印刷設定: A4横・1ページ幅に収める・印刷範囲はA1〜K最終行 ----------------
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0  # 縦は自動（複数ページ可）
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:I{r}"
    ws.print_title_rows = f"{header_row}:{header_row}"  # 2ページ目以降もヘッダー行を繰り返す
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.6, header=0.3, footer=0.3)
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = "&P / &N"

    wb.save(args.output)
    print(f"OK: {args.output} (提供数={n_provided}件, 転換数={n_converted}件, 転換率={rate*100:.1f}% / 会社単位 {n_converted_co}/{n_companies}社 {rate_co*100:.1f}%)")


if __name__ == "__main__":
    main()
