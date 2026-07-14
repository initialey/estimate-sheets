#!/usr/bin/env python3
"""概算見積(A案・B案)を Google スプレッドシートに直接構築する。

単価マスタ / A案見積 / B案見積 / A・B比較 の4シートを冪等に再構築する。
数式は文字列としてセルに書き込み(USER_ENTERED)、金額はマスタ単価×数量で自動再計算される。

使い方:
    python build_estimate.py                 # config.local.json の spreadsheet_id を使用
    python build_estimate.py --spreadsheet-id <ID>
    python build_estimate.py --verify        # 構築せず、合計の読み戻し検証のみ
    python build_estimate.py --link-test     # 単価変更→連動→復元 の連動テスト
"""
import argparse
import json
import os
import sys

import gspread
from google.oauth2.service_account import Credentials

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# --- シート名(数式内で参照するため厳密一致必須) -------------------------------
SHEET_MASTER = "単価マスタ"
SHEET_A = "A案見積"
SHEET_B = "B案見積"
SHEET_CMP = "A・B比較"
DEFAULT_SHEETS = ("シート1", "Sheet1", "シート 1")

# --- 単価マスタ(単一の情報源) ----------------------------------------------
MASTER = [
    {"no": 1,  "item": "ディレクション・要件定義・進行管理", "unit": "式", "price": 150000, "note": "ヒアリング、要件整理、スケジュール管理、クライアント調整"},
    {"no": 2,  "item": "サイト設計・ワイヤーフレーム",       "unit": "式", "price": 80000,  "note": "構成案をもとに全ページのWF作成"},
    {"no": 3,  "item": "TOPページデザイン",                 "unit": "頁", "price": 150000, "note": "PC・スマホ両対応デザイン"},
    {"no": 4,  "item": "下層ページデザイン",                 "unit": "頁", "price": 60000,  "note": "テンプレート単位。同一レイアウト流用時は数量を圧縮可"},
    {"no": 5,  "item": "TOPページコーディング",             "unit": "頁", "price": 80000,  "note": "レスポンシブ対応込み"},
    {"no": 6,  "item": "下層ページコーディング(長め)",       "unit": "頁", "price": 40000,  "note": "コンテンツ量の多いページ。レスポンシブ対応込み"},
    {"no": 7,  "item": "下層ページコーディング(中くらい)",   "unit": "頁", "price": 30000,  "note": "中規模ページ。レスポンシブ対応込み"},
    {"no": 8,  "item": "下層ページコーディング(簡単)",       "unit": "頁", "price": 20000,  "note": "一覧・詳細など軽量ページ。レスポンシブ対応込み"},
    {"no": 9,  "item": "WordPress導入(基本構築)",           "unit": "式", "price": 50000,  "note": "WP本体インストール、テーマ組み込み、基本設定"},
    {"no": 10, "item": "お知らせCMS",                       "unit": "式", "price": 30000,  "note": "お知らせ一覧・詳細の投稿機能"},
    {"no": 11, "item": "フォーム実装(ファイル添付対応)",   "unit": "本", "price": 50000,  "note": "確認画面・自動返信メール・添付アップロード込み"},
    {"no": 12, "item": "図解・流れ図制作",                   "unit": "点", "price": 20000,  "note": "応募から実施までの流れ図など"},
    {"no": 13, "item": "スマホ固定ナビゲーション実装",       "unit": "式", "price": 30000,  "note": "フッター固定の電話・フォームボタン"},
    {"no": 14, "item": "テスト・検証・公開作業",             "unit": "式", "price": 50000,  "note": "ブラウザ・実機検証、サーバーアップ、リダイレクト設定"},
    {"no": 15, "item": "サーバー・ドメイン初期設定",         "unit": "式", "price": 30000,  "note": "DNS設定、SSL化など(不要なら数量0に)"},
]

PLAN_A = {
    "sheet": SHEET_A,
    "title": "概算見積もり【A案:ターゲット別・実利訴求プラン(成果最大化型)】",
    "pages": 8,
    "forms": 1,
    "qty": [1, 1, 1, 7, 1, 1, 3, 3, 1, 1, 1, 4, 1, 1, 1],
    "notes": [
        "",
        "全8ページ分のWF",
        "個人・企業の入口分けレイアウト",
        "森林所有者/企業・団体/認定企業一覧/応募の流れ・書類DL/お知らせ一覧/お知らせ詳細/フォーム",
        "",
        "企業・団体(3制度を1ページに集約)",
        "森林所有者/認定企業一覧/応募の流れ・書類DL",
        "お知らせ一覧/お知らせ詳細/フォームページ",
        "",
        "お知らせ一覧・詳細",
        "応募・問い合わせフォーム(書類添付可)",
        "森林所有者の流れ図1点+企業向け3制度の流れ図3点",
        "相談電話番号+フォームボタン",
        "",
        "",
    ],
}

PLAN_B = {
    "sheet": SHEET_B,
    "title": "概算見積もり【B案:企業中心のストーリー重視プラン(ブランディング型)】",
    "pages": 10,
    "forms": 2,
    "qty": [1, 1, 1, 9, 1, 0, 6, 3, 1, 1, 2, 4, 1, 1, 1],
    "notes": [
        "",
        "全10ページ分のWF",
        "企業中心(企業3:森林所有者1)レイアウト",
        "3制度ページ×3/森林所有者/認定企業一覧/応募書類DL/お知らせ一覧/お知らせ詳細/フォーム ※3制度ページは同一テンプレ流用で数量圧縮可",
        "",
        "",
        "3制度ページ×3(同一テンプレ)/森林所有者/認定企業一覧/応募書類DL",
        "お知らせ一覧/お知らせ詳細/フォームページ",
        "",
        "お知らせ一覧・詳細",
        "①相談フォーム ②申請書提出フォーム(書類一括添付可)",
        "3制度の図解3点+森林所有者の流れ図1点",
        "左右2分割(森林所有者用/企業用フォームへ)",
        "",
        "",
    ],
}

PREMISES = [
    "<前提条件(要確認事項)>",
    "・原稿(テキスト)、写真、ロゴ、PDF資料はクライアント支給を前提としています。",
    "・お知らせの更新はWordPressでクライアント側運用を想定。静的HTML+更新代行の場合は再見積もり。",
    "・掲載するPDF資料の作成・修正費用は含みません。",
    "・サーバー・ドメインの契約費用(実費)は含みません。",
    "・保守・運用費(月額)は別途お見積もりとなります。",
]

# 見積シート内の固定行(1-indexed)
DETAIL_START = 6            # 明細先頭行
DETAIL_END = DETAIL_START + len(MASTER) - 1  # = 20
ROW_SUBTOTAL = DETAIL_END + 1  # 21
ROW_TAX = ROW_SUBTOTAL + 1     # 22
ROW_TOTAL = ROW_TAX + 1        # 23

MONEY_PATTERN = '#,##0"円"'

# --- 色 ---------------------------------------------------------------------
def rgb(hex_str):
    h = hex_str.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}

C_YELLOW = rgb("ffff00")
C_BLUE = rgb("0000ff")
C_GREEN = rgb("008000")
C_HEADER_BG = rgb("1f4e5f")
C_WHITE = rgb("ffffff")
C_SUBTOTAL_BG = rgb("dce6f1")
C_TOTAL_BG = rgb("fde9d9")


# --- 認証 -------------------------------------------------------------------
# spreadsheet_id: --spreadsheet-id > config.local.json > 環境変数 SPREADSHEET_ID
# 認証キー: 環境変数 GOOGLE_SERVICE_ACCOUNT_JSON(JSON文字列) > credentials_path のファイル
def load_config(cli_id):
    cfg = {}
    cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.local.json")
    if os.path.exists(cfg_path):
        with open(cfg_path, encoding="utf-8") as f:
            cfg = json.load(f)
    spreadsheet_id = cli_id or cfg.get("spreadsheet_id") or os.environ.get("SPREADSHEET_ID")
    creds_path = cfg.get("credentials_path", "credentials/service-account.json")
    if not spreadsheet_id or spreadsheet_id.startswith("Eiji"):
        sys.exit("エラー: spreadsheet_id が未設定です。--spreadsheet-id / config.local.json / 環境変数 SPREADSHEET_ID のいずれかで指定してください。")
    if not os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON") and not os.path.exists(creds_path):
        sys.exit(f"エラー: 認証キーが見つかりません: {creds_path} (環境変数 GOOGLE_SERVICE_ACCOUNT_JSON でも指定可)")
    return spreadsheet_id, creds_path


def open_spreadsheet(spreadsheet_id, creds_path):
    creds_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")
    if creds_json:
        try:
            info = json.loads(creds_json)
        except json.JSONDecodeError as e:
            sys.exit(f"エラー: 環境変数 GOOGLE_SERVICE_ACCOUNT_JSON が JSON として解釈できません: {e}")
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file(creds_path, scopes=SCOPES)
    gc = gspread.authorize(creds)
    return gc.open_by_key(spreadsheet_id)


# --- 値グリッド生成 ----------------------------------------------------------
def pad(rows, width):
    return [r + [""] * (width - len(r)) for r in rows]


def master_values():
    rows = [
        ["単価マスタ(Ace & Web 概算見積もり用)"],
        ["※黄色セル(青文字)の単価は編集可。A案・B案シートの金額が自動再計算されます。"],
        [],
        ["No.", "項目", "単位", "単価", "備考"],
    ]
    for m in MASTER:
        rows.append([m["no"], m["item"], m["unit"], m["price"], m["note"]])
    rows.append([])
    rows.append(["凡例:黄色=編集可 / 黒=数式 / 緑=マスタ参照"])
    rows.append(["単価は市場相場の仮置き。実単価に合わせて修正。"])
    return pad(rows, 5)


def estimate_values(plan):
    rows = [
        [plan["title"]],
        ["件名:とうきょうの森づくり貢献認証制度 専用ホームページ制作"],
        [],
        [],
        ["No.", "項目", "数量", "単位", "単価", "金額", "備考"],
    ]
    for idx, m in enumerate(MASTER):
        mr = 5 + idx          # 単価マスタ内の対応行
        sr = DETAIL_START + idx  # このシート内の行
        rows.append([
            m["no"],
            f"=単価マスタ!B{mr}",
            plan["qty"][idx],
            f"=単価マスタ!C{mr}",
            f"=単価マスタ!D{mr}",
            f"=C{sr}*E{sr}",
            plan["notes"][idx],
        ])
    rows.append(["", "", "", "", "小計", f"=SUM(F{DETAIL_START}:F{DETAIL_END})", ""])
    rows.append(["", "", "", "", "消費税", f"=ROUND(F{ROW_SUBTOTAL}*0.1,0)", ""])
    rows.append(["", "", "", "", "合計", f"=F{ROW_SUBTOTAL}+F{ROW_TAX}", ""])
    rows.append([])
    for line in PREMISES:
        rows.append([line])
    return pad(rows, 7)


def compare_values():
    rows = [
        ["", "A案(成果最大化型)", "B案(ブランディング型)"],
        ["ページ数(テンプレート)", PLAN_A["pages"], PLAN_B["pages"]],
        ["フォーム本数", PLAN_A["forms"], PLAN_B["forms"]],
        ["小計(税抜)", f"={SHEET_A}!F{ROW_SUBTOTAL}", f"={SHEET_B}!F{ROW_SUBTOTAL}"],
        ["消費税(10%)", f"={SHEET_A}!F{ROW_TAX}", f"={SHEET_B}!F{ROW_TAX}"],
        ["合計(税込)", f"={SHEET_A}!F{ROW_TOTAL}", f"={SHEET_B}!F{ROW_TOTAL}"],
        [],
        ["※合計はA案見積・B案見積シートの数量・単価変更に連動して自動更新されます。"],
    ]
    return pad(rows, 3)


# --- 書式リクエスト ----------------------------------------------------------
def _grid(sid, r0, c0, r1, c1):
    return {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1,
            "startColumnIndex": c0, "endColumnIndex": c1}


def _fmt(sid, r0, c0, r1, c1, cell_fmt, fields):
    return {"repeatCell": {"range": _grid(sid, r0, c0, r1, c1),
                           "cell": {"userEnteredFormat": cell_fmt}, "fields": fields}}


def _merge(sid, r0, c0, r1, c1):
    return {"mergeCells": {"range": _grid(sid, r0, c0, r1, c1), "mergeType": "MERGE_ALL"}}


def _money(sid, r0, c0, r1, c1):
    return _fmt(sid, r0, c0, r1, c1,
                {"numberFormat": {"type": "NUMBER", "pattern": MONEY_PATTERN}},
                "userEnteredFormat.numberFormat")


HEADER_FIELDS = "userEnteredFormat.backgroundColor,userEnteredFormat.textFormat,userEnteredFormat.horizontalAlignment"
HEADER_FMT = {"backgroundColor": C_HEADER_BG,
              "textFormat": {"foregroundColor": C_WHITE, "bold": True},
              "horizontalAlignment": "CENTER"}
EDITABLE_FIELDS = "userEnteredFormat.backgroundColor,userEnteredFormat.textFormat"
EDITABLE_FMT = {"backgroundColor": C_YELLOW, "textFormat": {"foregroundColor": C_BLUE}}
GREEN_FMT = {"textFormat": {"foregroundColor": C_GREEN}}
TITLE_FMT = {"textFormat": {"bold": True, "fontSize": 12}}


def master_requests(sid):
    reqs = []
    reqs.append(_merge(sid, 0, 0, 1, 5))
    reqs.append(_fmt(sid, 0, 0, 1, 5, TITLE_FMT, "userEnteredFormat.textFormat"))
    # ヘッダー行(4行目 = index 3)
    reqs.append(_fmt(sid, 3, 0, 4, 5, HEADER_FMT, HEADER_FIELDS))
    # 単価列 D(index 3)明細行: 編集可 + 金額書式
    d_end = 4 + len(MASTER)
    reqs.append(_fmt(sid, 4, 3, d_end, 4, EDITABLE_FMT, EDITABLE_FIELDS))
    reqs.append(_money(sid, 4, 3, d_end, 4))
    reqs.append({"updateSheetProperties": {
        "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 4}},
        "fields": "gridProperties.frozenRowCount"}})
    reqs += _col_widths(sid, {1: 320, 4: 380})  # 項目, 備考
    return reqs


def estimate_requests(sid):
    reqs = []
    reqs.append(_merge(sid, 0, 0, 1, 7))
    reqs.append(_merge(sid, 1, 0, 2, 7))
    reqs.append(_fmt(sid, 0, 0, 1, 7, TITLE_FMT, "userEnteredFormat.textFormat"))
    # ヘッダー行(5行目 = index 4)
    reqs.append(_fmt(sid, 4, 0, 5, 7, HEADER_FMT, HEADER_FIELDS))
    d0 = DETAIL_START - 1          # index 5
    d1 = DETAIL_END                # exclusive end → 明細末尾行を含む
    # 緑文字: 項目 B(1), 単位 D(3)・単価 E(4)
    reqs.append(_fmt(sid, d0, 1, d1, 2, GREEN_FMT, "userEnteredFormat.textFormat"))
    reqs.append(_fmt(sid, d0, 3, d1, 5, GREEN_FMT, "userEnteredFormat.textFormat"))
    # 編集可: 数量 C(2)
    reqs.append(_fmt(sid, d0, 2, d1, 3, EDITABLE_FMT, EDITABLE_FIELDS))
    # 金額書式: 単価 E(4) 明細分、金額 F(5) 明細〜合計
    reqs.append(_money(sid, d0, 4, d1, 5))
    reqs.append(_money(sid, d0, 5, ROW_TOTAL, 6))
    # 小計・消費税 行(18,19 = index 17..19)背景
    reqs.append(_fmt(sid, ROW_SUBTOTAL - 1, 0, ROW_TAX, 7,
                     {"backgroundColor": C_SUBTOTAL_BG}, "userEnteredFormat.backgroundColor"))
    # 合計 行(20 = index 19)背景
    reqs.append(_fmt(sid, ROW_TOTAL - 1, 0, ROW_TOTAL, 7,
                     {"backgroundColor": C_TOTAL_BG}, "userEnteredFormat.backgroundColor"))
    # 小計/消費税/合計 のラベル(E列)を太字
    reqs.append(_fmt(sid, ROW_SUBTOTAL - 1, 4, ROW_TOTAL, 5,
                     {"textFormat": {"bold": True}}, "userEnteredFormat.textFormat"))
    reqs.append({"updateSheetProperties": {
        "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 5}},
        "fields": "gridProperties.frozenRowCount"}})
    reqs += _col_widths(sid, {1: 300, 6: 420})  # 項目, 備考
    return reqs


def compare_requests(sid):
    reqs = []
    # ヘッダー行(1行目 = index 0)
    reqs.append(_fmt(sid, 0, 0, 1, 3, HEADER_FMT, HEADER_FIELDS))
    # 小計・消費税 行(4,5 = index 3..5)背景
    reqs.append(_fmt(sid, 3, 0, 5, 3, {"backgroundColor": C_SUBTOTAL_BG}, "userEnteredFormat.backgroundColor"))
    # 合計 行(6 = index 5)背景
    reqs.append(_fmt(sid, 5, 0, 6, 3, {"backgroundColor": C_TOTAL_BG}, "userEnteredFormat.backgroundColor"))
    # 金額列 B,C(1..3)小計〜合計に金額書式
    reqs.append(_money(sid, 3, 1, 6, 3))
    reqs += _col_widths(sid, {0: 200, 1: 200, 2: 200})
    return reqs


def _col_widths(sid, widths):
    out = []
    for col, px in widths.items():
        out.append({"updateDimensionProperties": {
            "range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": col, "endIndex": col + 1},
            "properties": {"pixelSize": px}, "fields": "pixelSize"}})
    return out


# --- 構築 -------------------------------------------------------------------
def rebuild(sh):
    existing = {ws.title: ws for ws in sh.worksheets()}
    # 削除中に最低1枚を保証するスクラッチ
    scratch = sh.add_worksheet(title="__scratch__", rows=1, cols=1)
    targets = [SHEET_MASTER, SHEET_A, SHEET_B, SHEET_CMP]
    for name in list(targets) + list(DEFAULT_SHEETS):
        if name in existing:
            sh.del_worksheet(existing[name])

    ws_master = sh.add_worksheet(title=SHEET_MASTER, rows=30, cols=6)
    ws_a = sh.add_worksheet(title=SHEET_A, rows=40, cols=8)
    ws_b = sh.add_worksheet(title=SHEET_B, rows=40, cols=8)
    ws_cmp = sh.add_worksheet(title=SHEET_CMP, rows=20, cols=4)
    sh.del_worksheet(scratch)

    # 値(数式は USER_ENTERED)を範囲一括で書き込み
    ws_master.update(values=master_values(), range_name="A1", value_input_option="USER_ENTERED")
    ws_a.update(values=estimate_values(PLAN_A), range_name="A1", value_input_option="USER_ENTERED")
    ws_b.update(values=estimate_values(PLAN_B), range_name="A1", value_input_option="USER_ENTERED")
    ws_cmp.update(values=compare_values(), range_name="A1", value_input_option="USER_ENTERED")

    # 書式を一括 batch_update
    requests = []
    requests += master_requests(ws_master.id)
    requests += estimate_requests(ws_a.id)
    requests += estimate_requests(ws_b.id)
    requests += compare_requests(ws_cmp.id)
    sh.batch_update({"requests": requests})
    return ws_master, ws_a, ws_b, ws_cmp


# --- 検証 -------------------------------------------------------------------
def _num(ws, a1):
    return ws.get(a1, value_render_option="UNFORMATTED_VALUE")[0][0]


def verify_totals(sh):
    ws_a = sh.worksheet(SHEET_A)
    ws_b = sh.worksheet(SHEET_B)
    total_a = _num(ws_a, f"F{ROW_TOTAL}")
    total_b = _num(ws_b, f"F{ROW_TOTAL}")
    print(f"A案 合計(税込): {total_a:,}円  (期待 1,529,000円) {'OK' if total_a == 1529000 else 'NG'}")
    print(f"B案 合計(税込): {total_b:,}円  (期待 1,771,000円) {'OK' if total_b == 1771000 else 'NG'}")
    return total_a == 1529000 and total_b == 1771000


def link_test(sh):
    """単価マスタのNo.1単価を+10,000して両案合計の連動を確認し、元に戻す。"""
    ws_m = sh.worksheet(SHEET_MASTER)
    ws_a = sh.worksheet(SHEET_A)
    ws_b = sh.worksheet(SHEET_B)
    orig = _num(ws_m, "D5")
    before_a, before_b = _num(ws_a, f"F{ROW_TOTAL}"), _num(ws_b, f"F{ROW_TOTAL}")
    try:
        ws_m.update(values=[[orig + 10000]], range_name="D5", value_input_option="USER_ENTERED")
        after_a, after_b = _num(ws_a, f"F{ROW_TOTAL}"), _num(ws_b, f"F{ROW_TOTAL}")
    finally:
        ws_m.update(values=[[orig]], range_name="D5", value_input_option="USER_ENTERED")
    restored_a, restored_b = _num(ws_a, f"F{ROW_TOTAL}"), _num(ws_b, f"F{ROW_TOTAL}")
    # No.1 は A・B とも数量1、税込なので +10,000×1×1.1 = +11,000 の変動を期待
    print(f"連動テスト: 単価D5 {orig:,}→{orig+10000:,} で")
    print(f"  A案合計 {before_a:,} → {after_a:,} (差 {after_a-before_a:+,})")
    print(f"  B案合計 {before_b:,} → {after_b:,} (差 {after_b-before_b:+,})")
    print(f"  復元後 A={restored_a:,} B={restored_b:,} {'OK' if (restored_a, restored_b) == (before_a, before_b) else 'NG'}")
    return after_a > before_a and after_b > before_b and (restored_a, restored_b) == (before_a, before_b)


def main():
    ap = argparse.ArgumentParser(description="概算見積スプレッドシートを構築する")
    ap.add_argument("--spreadsheet-id", help="対象スプレッドシートID(config.local.json より優先)")
    ap.add_argument("--verify", action="store_true", help="構築せず合計を読み戻し検証")
    ap.add_argument("--link-test", action="store_true", help="単価変更→連動→復元の連動テスト")
    args = ap.parse_args()

    spreadsheet_id, creds_path = load_config(args.spreadsheet_id)
    sh = open_spreadsheet(spreadsheet_id, creds_path)

    if args.verify:
        ok = verify_totals(sh)
        print(f"URL: https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit")
        sys.exit(0 if ok else 1)
    if args.link_test:
        sys.exit(0 if link_test(sh) else 1)

    print("4シートを構築中...")
    rebuild(sh)
    print("構築完了。検証中...")
    ok = verify_totals(sh)
    print(f"URL: https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
