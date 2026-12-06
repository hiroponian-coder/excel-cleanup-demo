# excel-cleanup-demo

**Turn messy sales CSV / Excel files from several stores into one clean table, a formatted Excel summary and a one-page PDF report. Rows it cannot fix are listed with the reason instead of being guessed.**

> **All data is fictional.** The stores, people, products and numbers in `sample/` are made up for this demo. No real company or person is involved.

[日本語の説明は下にあります / Japanese version below](#日本語)

## What it solves

Every store exports its sales in its own way, and a person ends up retyping and merging them by hand. Typical problems:

- Some files are Shift_JIS, some UTF-8, and the wrong choice turns Japanese text into garbage.
- Full-width and half-width characters are mixed (`２０２６／１２／０１`, `ｺｰﾋｰ`, `１，０８０`).
- Dates come in many styles: `2026/12/1`, `R8.12.1`, `令和8年12月1日`, `12月1日`.
- Product codes lost their leading zeros (`00101` became `101`).
- Duplicated lines, blank lines, and a "合計" (total) row in the middle of the data.

This tool reads a folder of such files and writes:

| File | Content |
|---|---|
| `sales_clean.xlsx` | cleaned data (filter, frozen header, column widths, totals), monthly x store summary, store summary, a **要確認 (needs review)** sheet, a log of removed rows |
| `sales_report.pdf` | one A4 page: totals, monthly x store table, store ranking with bars, monthly totals, top products (Japanese font embedded) |
| `sales_clean.csv` | the clean table, UTF-8 with BOM so Excel opens it correctly |

### Before / After

Input (six files, each laid out differently; red = what the tool has to deal with):

![before](docs/before.png)

Output workbook (this picture is drawn from the cells of the real output file, it is not an Excel screenshot):

![after xlsx](docs/after_xlsx.png)

Output PDF (page 1 of the real output file):

![after pdf](docs/after_pdf.png)

## Usage

Python 3.10+ (developed on Windows; nothing platform specific).

```bash
pip install -r requirements.txt

python -m excel_cleanup \
  --input sample/input --output out \
  --products sample/products.csv \
  --aliases sample/aliases.json \
  --default-year 2026 \
  --title "売上集計レポート（架空データ）" \
  --note "All data is fictional / すべて架空のデータです"
```

The result is the same as `sample/output/`. Options:

| Option | Meaning |
|---|---|
| `--input DIR` | folder with `.csv` / `.txt` / `.tsv` / `.xlsx` files (required) |
| `--output DIR` | where to write the results (default `out`) |
| `--products FILE` | product master CSV (`code,name,price`). Codes not in it go to review; product names are taken from it |
| `--aliases FILE` | JSON with store-name variants, e.g. `{"stores": {"梅田本店": "梅田店"}}` |
| `--default-year N` | year to use for dates written without one (`12月1日`). **Without it, such rows go to review** |
| `--code-width N` | digits of a product code (default 5) |
| `--keep-duplicates` | do not remove exact duplicate rows |
| `--title`, `--note` | report title and footer note |

Expected input columns (names can differ, order can differ, see the table below): date, store, person, product code, product name, quantity, unit price, amount.

### What it handles

| Variation | Example | Result |
|---|---|---|
| File encoding | UTF-8, UTF-8 with BOM, UTF-16 with BOM, Shift_JIS (cp932) | detected per file, shown in the 概要 sheet |
| Delimiter | comma, tab, semicolon | detected |
| Title lines above the table | `サンプル珈琲 栄店 売上表` | skipped; header row is searched for |
| Store written above the table, not in a column | `店舗名：栄店` | used for the rows below it |
| Header names | `日付` / `売上日` / `日にち`, `担当` / `担当者`, `品番` / `コード` ... | mapped to one set of columns; spaces in headers ignored |
| Several sheets | one sheet per month | all visible sheets are read |
| Full-width / half-width | `２０２６／１２／０１`, `１，０８０`, `ｺｰﾋｰ` | normalised (NFKC) |
| Date styles | `2026/12/1` `2026-12-01` `2026.12.01` `2026年12月1日` `20261201` | `2026-12-01` |
| Japanese eras | `R8.12.1` `令和8年12月1日` `H30.4.1` `令和元年5月1日` | converted |
| Excel dates / serial numbers | real date cells, `46357` | converted |
| Date without a year | `12月1日` | needs `--default-year`, otherwise review |
| Money / counts with symbols | `￥1,080` `1,080円` `3個` | numbers |
| Negatives | `△600` `▲600` `-600` `(600)` | negative (returns) |
| Product codes without leading zeros | `101`, `101.0`, numeric cell | `00101` |
| Store name variants | `梅田本店`, `大通 店` | unified (`--aliases` for real renames, spaces handled automatically) |
| Person name spacing | `山田 太郎` / `山田　太郎` / `山田太郎` | `山田太郎` |
| Blank rows | | removed, logged |
| Total rows | `合計` `小計` `総計` | removed, logged |
| Exact duplicates | same date, store, person, code, quantity, price, amount | first one kept, others logged with the row they duplicate |

### What goes to the 要確認 sheet (never guessed)

Impossible dates (`2026/11/31`), dates without a year (no `--default-year`), unreadable numbers, empty amount / person / store, product code missing from the master, amount that is not quantity x unit price. Each row keeps its **original values**, the file name, sheet and row number, and the reason. These rows are **not** included in any total; the PDF says how many there are.

## Limits (not supported)

- If no readable row is found, the tool prints a warning and exits with code 1 (no report is written).
- `.xls` (old Excel format), PDF or scanned input. Hidden sheets are skipped, merged cells are not handled.
- Encoding detection is a rule of thumb (UTF-8 if it decodes, otherwise Shift_JIS). Other encodings (EUC-JP etc.) are not detected.
- Two-digit years (`26/12/1`) and day-first dates are ambiguous and go to review.
- Duplicates are judged by content only. Two truly separate but identical sales lines would be treated as duplicates (they are listed in the log; use `--keep-duplicates` to turn this off).
- Amounts must be whole yen. Discounts, tax columns or other currencies are not modelled; a row whose amount differs from quantity x price goes to review.
- Formula cells in xlsx input are read as the last value saved by Excel; a file saved by a script without calculation has none.
- The column set is fixed (see above). Other layouts need a small code change in `excel_cleanup/reader.py` (`HEADER_ALIASES`).
- The PDF is a fixed one-page layout; with many more stores or months than the sample, the tables may not fit.
- The picture of the workbook above is a rendering made by `tools/make_docs_images.py`, not a screenshot; open `sample/output/sales_clean.xlsx` in Excel to see the real thing.

## Layout of this repository

```
excel_cleanup/     the package  (normalize.py = single values, reader.py = files,
                   pipeline.py = rules, report_xlsx.py, report_pdf.py, cli.py)
sample/input/      six fictional input files        sample/output/   result of the command above
tools/             make_sample_data.py (rebuilds the input), make_docs_images.py (README pictures)
tests/             pytest: one test per kind of variation + end to end on the sample
```

Tests: `pip install -r requirements-dev.txt` then `python -m pytest`.

The PDF uses the IPAex Gothic font (bundled in `excel_cleanup/fonts/`, under the IPA Font License, see the license file next to it), so Japanese text looks the same on every machine without installing a font.

License of the code: MIT (`LICENSE`).

---

<a id="日本語"></a>
# 日本語の説明

**店舗ごとにばらばらの書式で作られた売上の CSV / Excel を、1 つのきれいな表にまとめ、書式を整えた Excel の集計と 1 ページの PDF レポートを出します。直せない行は、推測で埋めずに理由をつけて「要確認」に出します。**

> **すべて架空のデータです。** `sample/` の店舗・担当者・商品・数字は、この見本のために作ったものです。実在の会社や人物とは関係ありません。

## 何を解決するか

店舗ごとに売上の出し方が違い、結局は人が手で直して合体させています。よくある困りごと:

- Shift_JIS と UTF-8 のファイルが混ざり、開き方を間違えると日本語が文字化けする
- 全角・半角の混在（`２０２６／１２／０１`、`ｺｰﾋｰ`、`１，０８０`）
- 日付の書式がばらばら（`2026/12/1`、`R8.12.1`、`令和8年12月1日`、`12月1日`）
- 商品コードの先頭の 0 が消える（`00101` が `101` に）
- 重複した行、空行、データの途中に混ざった「合計」行

このツールはフォルダの中のファイルを読み、次を出力します。

| ファイル | 内容 |
|---|---|
| `sales_clean.xlsx` | 整形済みデータ（フィルター・見出し固定・列幅・合計）、月別×店舗別の集計、店舗別の集計、**要確認**シート、除外した行のログ |
| `sales_report.pdf` | A4 1 ページ: 合計、月別×店舗別の表、店舗別の棒グラフ、月別の合計、商品別の上位（日本語フォントを埋め込み済み） |
| `sales_clean.csv` | 整形済みの表。BOM つき UTF-8 なので Excel でそのまま開ける |

入力・出力の画像は上の「Before / After」を見てください（赤は、このツールが処理する乱れ）。

## 使い方

Python 3.10 以上。

```bash
pip install -r requirements.txt

python -m excel_cleanup \
  --input sample/input --output out \
  --products sample/products.csv \
  --aliases sample/aliases.json \
  --default-year 2026 \
  --title "売上集計レポート（架空データ）" \
  --note "All data is fictional / すべて架空のデータです"
```

結果は `sample/output/` と同じになります。オプション:

| オプション | 意味 |
|---|---|
| `--input DIR` | `.csv` / `.txt` / `.tsv` / `.xlsx` を入れたフォルダ（必須） |
| `--output DIR` | 結果の出力先（初期値 `out`） |
| `--products FILE` | 商品マスターの CSV（`code,name,price`）。無いコードは要確認。商品名はこの表から取る |
| `--aliases FILE` | 店名の表記ゆれの JSON。例 `{"stores": {"梅田本店": "梅田店"}}` |
| `--default-year N` | 「12月1日」のように年がない日付に使う年。**指定しないと、その行は要確認に出ます** |
| `--code-width N` | 商品コードの桁数（初期値 5） |
| `--keep-duplicates` | 完全に同じ行を除外しない |
| `--title`, `--note` | レポートの題名と、PDF の下の注記 |

読める行が 1 件もないときは、警告を出して終了コード 1 で終わります。

入力の列: 日付・店舗・担当者・商品コード・商品名・数量・単価・金額（見出しの名前や順番は違ってよい）。

## 扱える揺れの一覧

- 文字コード: UTF-8、BOM つき UTF-8、BOM つき UTF-16、Shift_JIS（ファイルごとに判定して「概要」シートに表示）
- 区切り: カンマ・タブ・セミコロン
- 表の上のタイトル行、表の上に書かれた店舗名（`店舗名：栄店`）
- 見出しの表記違い（`日付`／`売上日`／`日にち`、`担当`／`担当者`、`品番`／`コード` など）、見出しの空白
- 月ごとにシートが分かれた xlsx
- 全角・半角（英数字は半角に、半角カナは全角に）
- 日付: `2026/12/1`、`2026-12-01`、`2026.12.01`、`2026年12月1日`、`20261201`、全角の日付
- 和暦: `R8.12.1`、`令和8年12月1日`、`H30.4.1`、`令和元年5月1日`
- Excel の日付セル・シリアル値
- 年のない日付（`12月1日`）: `--default-year` があるときだけ
- 記号つきの金額・数量（`￥1,080`、`1,080円`、`3個`）、マイナス（`△600`、`▲600`、`-600`、`(600)`）
- 先頭の 0 が消えた商品コード（`101` → `00101`）
- 店舗名の表記ゆれ（`梅田本店`→`梅田店`。空白の違いは自動）、担当者名の空白の違い
- 空行、合計行（合計・小計・総計）、完全に同じ行の重複（残すのは最初の 1 行。他は「除外ログ」に、どの行と同じかを記録）

## 「要確認」に出る行（推測で埋めません）

存在しない日付（`2026/11/31`）、年のない日付（`--default-year` なし）、読めない数値、金額・担当者・店舗が空、商品マスターに無いコード、金額が 数量×単価 と合わない行。元の値・ファイル名・シート名・行番号・理由をそのまま残します。これらの行は合計に入りません。PDF には要確認の行数を表示します。

## 限界（未対応のこと）

- `.xls`（古い Excel 形式）、PDF・スキャン画像の入力。非表示シートは読まず、結合セルは扱いません。
- 文字コードの判定は簡易です（UTF-8 で読めれば UTF-8、だめなら Shift_JIS）。EUC-JP などは判定しません。
- 2 桁の西暦（`26/12/1`）や日・月の順が逆の日付はあいまいなので要確認に出します。
- 重複は内容だけで判定します。実際に別々で同じ内容の売上が 2 行あっても重複として除外します（ログに残ります。`--keep-duplicates` で無効にできます）。
- 金額は整数の円のみ。割引・税の列・外貨は扱わず、金額が 数量×単価 と違う行は要確認に出します。
- 入力 xlsx の数式セルは、Excel が最後に保存した値で読みます。スクリプトで作って計算していないファイルには値がありません。
- 列の種類は固定です。別の構成は `excel_cleanup/reader.py` の `HEADER_ALIASES` を直す小さな改修が要ります。
- PDF は 1 ページ固定のレイアウトです。見本よりずっと多くの店舗・月があると表が収まりません。
- README の xlsx の画像は `tools/make_docs_images.py` で描いた図で、Excel のスクリーンショットではありません。実物は `sample/output/sales_clean.xlsx` を Excel で開いて確認してください。

## テスト

`pip install -r requirements-dev.txt` のあと `python -m pytest`。揺れの種類ごと（日付・数値・コード・文字コード・見出し）のテストと、見本データでの通しのテストがあります。

PDF は IPAex ゴシック（`excel_cleanup/fonts/` に同梱。IPA フォントライセンス）を埋め込むので、フォントを入れていない PC でも同じ見た目になります。コードのライセンスは MIT です。
