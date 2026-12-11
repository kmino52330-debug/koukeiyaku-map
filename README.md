# 東京都内 公契約条例マップ

`index.html`（地図）・`dashboard.html`（ダッシュボード）・`data.csv`・`pdf` フォルダ・`data` フォルダを同じ場所に置くと動きます。どちらのページも `data.csv` を読むので、更新はExcelの1か所で済みます。

ダッシュボードは `dashboard.html?n=板橋区` のように自治体名を付けると、その自治体を選んだ状態で開きます。

## 内容を更新するとき

1. `koukeiyaku-data.xlsx` の「データ」シートを書き換える。
2. 「CSV UTF-8（コンマ区切り）」形式で `data.csv` という名前で保存し、上書きでアップロードする。

## 労働報酬下限額のPDFを差し替えるとき

1. PDFのファイル名を半角英数字にする（例：`kagengaku-shibuya.pdf`）。
2. `pdf` フォルダにアップロードする。
3. Excelの「資料_労働報酬下限額」に `pdf/kagengaku-shibuya.pdf` のように書き、data.csv を保存し直す。

PDFが見つからないときは、ページにリンクは表示されません。

## ダウンロード用データ（`data` フォルダ）

ページ下の「データのダウンロード」から、一覧をExcel（`.xlsx`）とCSVで配布しています。`data.csv` から作ったもので、次の点が違います。

- 「東京都」の合計行を除いています（東京都の人口はExcelの「説明」シートに記載）。
- PDF資料の場所を、`https://lap-chihyo.github.io/koukeiyaku-map/pdf/...` の完全なURLにしています。
- Excel版には、区分と各列の説明を載せた「説明」シートがあります。

`data.csv` を更新したときは、このファイルも作り直してください。作り直すには、Python と openpyxl が入ったパソコンでこのフォルダを開き、次を実行します（難しければ Claude に頼んでください）。

```
python3 tools/make_download.py .
```

ファイル名の年月（`2026-12`）を変える場合は、`tools/make_download.py` の `NAME` と、`index.html` の中のリンクも合わせて変えます。

## 公開URLを変えるとき

独自ドメイン（例：`map.chihyo.jp`）に移すときは、次の3か所の `https://lap-chihyo.github.io/koukeiyaku-map/` を新しいURLに書き換えます。

- `index.html` と `dashboard.html` の `og:url`・`og:image`（SNSで共有したときの表示）
- `tools/make_download.py` の `BASE`（ダウンロード用データのPDFのURL）。書き換えたら上のコマンドで作り直す

`og.png` はSNSやLINEで共有したときに表示される画像です。

## 毎年の更新（最低賃金）

ダッシュボードの「委託等の推移」に引いている東京都最低賃金の線は、`dashboard.html` の中に書き込んでいます。毎年10月に最低賃金が改定されたら、`dashboard.html` の次の行を書き換えてください（各年度4月時点の額）。

```
const MW={R5:1072,R6:1113,R7:1163,R8:1226}, MW_NEXT=1280;
```

新しい年度（R9）の下限額を `data.csv` に足すときは、グラフの年度もあわせて直す必要があるので、Claude に頼んでください。
