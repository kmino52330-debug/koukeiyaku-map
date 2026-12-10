# 東京都内 公契約条例マップ

`index.html`・`data.csv`・`pdf` フォルダを同じ場所に置くと動きます。

## 内容を更新するとき

1. `koukeiyaku-data.xlsx` の「データ」シートを書き換える。
2. 「CSV UTF-8（コンマ区切り）」形式で `data.csv` という名前で保存し、上書きでアップロードする。

## 労働報酬下限額のPDFを差し替えるとき

1. PDFのファイル名を半角英数字にする（例：`kagengaku-shibuya.pdf`）。
2. `pdf` フォルダにアップロードする。
3. Excelの「資料_労働報酬下限額」に `pdf/kagengaku-shibuya.pdf` のように書き、data.csv を保存し直す。

PDFが見つからないときは、ページにリンクは表示されません。
