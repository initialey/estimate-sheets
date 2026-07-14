# estimate-sheets

Google Sheets API(サービスアカウント認証)を使い、Google スプレッドシート上の
概算見積(A案・B案)を Python から直接構築・更新するツール。

`build_estimate.py` が以下の4シートを **冪等に** 再構築する:

| シート | 内容 |
|---|---|
| 単価マスタ | 全項目の単価(黄色セルのみ編集可) |
| A案見積 | ターゲット別・実利訴求プラン(成果最大化型) |
| B案見積 | 企業中心のストーリー重視プラン(ブランディング型) |
| A・B比較 | 両案の合計を自動集計 |

金額は「マスタ単価 × 数量」の数式で構成され、単価マスタの黄色セルを書き換えると
A案・B案・比較シートの合計まで自動再計算される。

## セットアップ

```bash
python3 -m venv venv && source venv/bin/activate
pip install gspread google-auth
```

1. Google Cloud でプロジェクト作成 → Google Sheets API を有効化
2. サービスアカウントを作成し JSON キーをダウンロード
3. 空のスプレッドシートを作成し、サービスアカウントのメールアドレスに「編集者」で共有
4. JSON キーを `credentials/service-account.json` に配置
5. `config.local.json` を作成(`config.local.json.sample` を参照):

```json
{
  "spreadsheet_id": "<スプレッドシートID>",
  "credentials_path": "credentials/service-account.json"
}
```

`credentials/` と `config.local.json` は `.gitignore` 済み。**コミットに含めないこと。**

## 使い方

```bash
python build_estimate.py                    # config.local.json の対象を構築+検証
python build_estimate.py --spreadsheet-id <ID>   # 別スプレッドシートに構築(案件使い回し)
python build_estimate.py --verify           # 合計の読み戻し検証のみ
python build_estimate.py --link-test        # 単価変更→連動→復元 の連動テスト
```

構築後、A案 合計(税込)= 1,738,000円 / B案 合計(税込)= 2,046,000円 になる。

## 見積の修正

- 数量・単価・項目の変更 → `build_estimate.py` の `MASTER` / `PLAN_A` / `PLAN_B` を編集して再実行
- 新規案件 → `--spreadsheet-id` で別スプレッドシートを指定
