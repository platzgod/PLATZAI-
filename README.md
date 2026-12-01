# PLATZAI-

## 合格一貫カリキュラム マスターテンプレート

- `dist/合格一貫カリキュラム_マスターテンプレート.xlsm` … 生徒1人1ファイルのテンプレート（マクロ有効で開く）
- `dist/前提と仮定の一覧.md` … 作成時に置いた前提・仮定と動作確認の結果

### 作り直し方

```
python3 -I builder/parse_guide.py <講座ガイド.pdf> builder/guide_patterns.json    # 講座ガイドが新しくなったときだけ
python3 builder/make_source.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm /tmp/元.xlsx   # 元の試作ファイルが手元にないとき
python3 builder/build.py <元の試作ファイル.xlsm または /tmp/元.xlsx> dist/合格一貫カリキュラム_マスターテンプレート.xlsm
python3 builder/test_vba.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm   # LibreOffice でマクロを実行して検証
python3 builder/preview.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm <出力フォルダ>   # 見本の画像・PDF
```

- `builder/parse_guide.py` … 2027年度 高校生ウイングネット 学習・講座ガイド（PDF）の『合格一貫カリキュラム』15パターンを読み取る（PyMuPDF）
- `builder/guide_patterns.json` / `builder/guide_data.py` … 読み取った15パターンと講座一覧（管理表の期間への読み替え）
- `builder/data.py` … 教材・志望校・カリキュラムDB のマスターデータ
- `builder/vba/` … VBA ソース（vbaProject.bin はここから生成）
- `builder/vbaproject.py` … VBA プロジェクト（MS-OVBA / CFB）の生成
- `builder/package.py` … .xlsx → .xlsm への変換とボタンの追加
- `builder/make_source.py` … 出来上がったテンプレートから、build.py の入力（元の試作ファイルの代わり）を作る
- `builder/preview.py` … 見本データ（架空の生徒）を入れて、各シートの画像と見本PDFを書き出す
