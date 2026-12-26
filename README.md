# ImportantInformationDoc

重説チェッカー：不動産取引の重要事項説明書を、PDF（元の書類）からEXCEL（定型書式）へ転記した結果を照合する Windows 11 用アプリです。オフラインで動き、結果をHTMLファイルに出力します。

- 一致度：完全一致／ほぼ一致／まぁまぁ一致／完全に不一致／一致度不明／項目不存在
- 元のEXCELとPDFは変更しません。プログラム内で通信を止めています。
- 画像だけのPDF（スキャン）は読めません。見落としや誤検出があるため、最終確認は人が行ってください。

## 実行（Python）

```
pip install openpyxl pymupdf rapidfuzz
python src/main.py
```

画面を使わない場合：`python src/main.py 成果物.xlsx 元の書類.pdf -o 結果.html`

## exeの作成

```
pip install pyinstaller
cd src
build.bat
```

`src/dist/JusetsuChecker.exe` ができます。

## 構成

| ファイル | 内容 |
|---|---|
| `src/main.py` | 画面と起動処理 |
| `src/pdfread.py` | PDFの文字・囲み・斜線の読み取り |
| `src/engine.py` | 照合 |
| `src/report.py` | HTML出力 |
| `src/app.ico` | アプリのアイコン |
| `src/項目定義.json` | 照合する項目。PDFの見出しの言い方はここに追加 |

## 注意

物件情報や個人情報を含むEXCEL・PDF・結果HTMLは、このリポジトリに入れないでください（`.gitignore` で除外しています）。
