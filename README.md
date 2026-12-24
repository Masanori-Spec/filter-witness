# FilterWitness | Excelのフィルター条件と実際の可視行を照合

[配布ZIPをダウンロード](./FilterWitness-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


出荷台帳のAutoFilterが「STATUSはOPENまたは空白」「DEPOTはEAST」でも、条件外の行が表示されたまま、条件内の行が非表示になっていることがあります。条件内の非表示行は手動で隠したのか古いフィルター結果か、保存XMLだけでは区別できません。

FilterWitnessは保存されたリスト選択条件と実際の行非表示フラグを照合し、条件外の可視行だけを隠す修復コピーを作成します。元から非表示の条件内行は利用者が明示した場合に限って再表示。無料ローカルソフトです。

English（配布ZIP内: `README.en.md`） · 元の確認票（配布ZIP内: `examples/scan/review.ja.html`） · 条件外だけ隠す（配布ZIP内: `examples/hide-only/review.ja.html`） · 1行だけ明示再表示（配布ZIP内: `examples/reveal-one/review.ja.html`） · 修復前の印刷（配布ZIP内: `examples/native/stored.pdf`） · 修復後の印刷（配布ZIP内: `examples/native/reveal-one.pdf`） · 実検証（配布ZIP内: `examples/native/verification.json`） · [MIT](LICENSE)

## 使い方

Python3.10以上、lxml（無料・オープンソース）。アカウント、追加課金、オンライン送信、元ファイル変更は不要です。例のHTML/PDFは展開するだけで閲覧できます。

```sh
python -m pip install -r requirements.txt
python filterwitness.py scan examples/dispatch.xlsx Dispatch my-audit --id-col A --amount-col D
python filterwitness.py apply examples/dispatch.xlsx examples/reveal-one.json my-repair
```

1. scanに可視シートの正確な名前、AutoFilter範囲のID列（必須）、数量・金額を集計する整数列（任意）を指定。
2. 条件内・条件外と可視・非表示の組合せを確認。plan.jsonをコピーし、unhide_rowsに再表示を許可した**実際のワークシート行番号**を整数で列挙します。空なら既存非表示は全て維持します。その他の条件・SHA-256は変更しません。
3. 同じ元XLSXと計画をapplyに指定。条件外の可視行を非表示にし、元から非表示の条件内行は明示したものだけ再表示します。範囲外データや式キャッシュ等のリスクがあれば修復を拒否。別フォルダーのrepaired.xlsxを開き、実際に使う表計算ソフトで確認します。

## 合成例

STATUSがOPENまたは本当の空白、かつDEPOT=EASTの2条件。10行の分類は以下の通りです。

- 条件内・可視3行
- 条件外・可視3行（R02、R03、R09）
- 条件内・非表示2行（R04、R08。非表示の理由は不明）
- 条件外・非表示2行

| 表示方法 | 件数 | 数量合計 |
|---|---:|---:|
| 保存時の可視 | 6 | 30 |
| 条件外だけを隠す | 3 | 19 |
| 条件内のR04（シート5行目）を追加で許可 | 4 | 39 |
| 条件内非表示2行とも明示許可 | 5 | 44 |

全条件内行は比較用の試算で、既定で勝手に表示しません。条件外R02（3行目）の再表示を指定したunsafe.jsonは拒否。シートのAutoFilter定義・filterModeフラグは維持し、指定シートの行非表示属性だけを変更。その他のZIP構成ファイルの中身は同一、変更不要なら元ファイルのバイトコピーです。

## 対応範囲と注意

- 通常のTransitional形式マクロなしXLSX。可視シートの1つの通常AutoFilter範囲で、離散リスト選択・本当の空白条件のみ。列間の条件はAND。文字列はASCII大文字から始まるコード（大文字・数字・_・-、64文字以下）、通常inline/shared string。小文字、数値や日付の表示値、式が返す空文字、ワイルドカード、上位・色・日付・カスタム条件等は非対応。
- IDは非空で重複不可、各データ行が物理的に存在。数量列の指定時は±10^12以下のリテラル整数。式の再計算ではありません。数量合計は精度保持のためJSONでは正確な十進整数文字列にしています。結合セルが範囲行に重なる、アウトライン、行高ゼロ、保護、複数/独自ビュー、構造化表、拡張要素等は拒否。
- 行全体が隠れるため、データ行にフィルター列範囲外の値がある場合は修復不可。ブック内にセル式があるとSUBTOTAL等のキャッシュが古くなる恐れがあるため修復不可。外部リンク、クエリー、ピボット、グラフ、描画、スライサーを含む場合も修復不可。対応する条件と値の監査だけは可能な場合があります。
- 64MiBのXLSX・展開128MiB・構成2048・データ2万行・フィルター範囲200列・選択シート20万セル以下。個別の行非表示の理由は推測しません。機密情報の保護や削除のためのソフトではありません。
- **実Calcの例では保存済み可視行と印刷・数量が一致する一方、2列条件の第2列(EAST)がCalc再保存先XMLから消える現象を実測。** 空白条件を外した同じ2列の対照ではCalc再保存でも両列を保持しました。FilterWitness自身の修復XLSXには両条件が残っています。元の修復ファイルを保管し、表計算ソフトで再保存した場合は別途確認してください。特定のバージョン・例における差であり、すべてのExcel/Calcの挙動とは断定しません。
- Microsoft Excel実機、任意のデータでの動作・ブラウザー表示・実端末・アクセシビリティは未検証。元資料の実データと同じ慎重さで確認票を管理してください。

## 既存機能との違い

Excelにはフィルターの再適用、Calcにも条件に合う行を表示する既存機能があります。openpyxlはフィルター設定を書き出しますがフィルター処理自体を実行しません。本作は保存条件と可視状態の差、条件内の非表示を勝手に解除しない行単位の修復案、修復前後の証拠を作る用途に絞りました。表計算ソフトの代わりではありません。

一次資料：[Excelフィルター再適用](https://support.microsoft.com/en-us/excel/reapply-a-filter-and-sort-or-clear-a-filter)、[Excelフィルター](https://support.microsoft.com/en-us/excel/get-started/filter-data-in-a-range-or-table-in-excel)、[OOXML AutoFilter](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.autofilter)、[FilterColumn](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.filtercolumn)、[Filters](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.filters)、[Row.Hidden](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.row.hidden)、[SheetProperties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sheetproperties)、[openpyxl filters](https://openpyxl.readthedocs.io/en/stable/filters.html)、[Calc AutoFilter](https://help.libreoffice.org/latest/en-GB/text/scalc/01/12040100.html)。
