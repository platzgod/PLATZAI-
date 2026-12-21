# PLATZAI-

## 合格一貫カリキュラム マスターテンプレート

- `dist/合格一貫カリキュラム_マスターテンプレート.xlsm` … 生徒1人1ファイルのテンプレート（マクロ有効で開く）
- `dist/前提と仮定の一覧.md` … 作成時に置いた前提・仮定と動作確認の結果

### 作り直し方

```
python3 -I builder/parse_guide.py <講座ガイド.pdf> builder/guide_patterns.json    # 講座ガイドが新しくなったときだけ
python3 builder/build.py <元の試作ファイル.xlsm> dist/合格一貫カリキュラム_マスターテンプレート.xlsm
python3 builder/test_vba.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm   # LibreOffice でマクロを実行して検証
```

- `builder/parse_guide.py` … 2027年度 高校生ウイングネット 学習・講座ガイド（PDF）の『合格一貫カリキュラム』15パターンを読み取る（PyMuPDF）
- `builder/guide_patterns.json` / `builder/guide_data.py` … 読み取った15パターンと講座一覧（管理表の期間への読み替え）
- `builder/data.py` … 教材・志望校・カリキュラムDB のマスターデータ
- `builder/vba/` … VBA ソース（vbaProject.bin はここから生成）
- `builder/vbaproject.py` … VBA プロジェクト（MS-OVBA / CFB）の生成
- `builder/package.py` … .xlsx → .xlsm への変換とボタンの追加

### 生徒ごとの個（子）別カリキュラム（PLATZのロードマップ版）

```
python3 builder/make_platz_students.py <生徒.json> <参考書ルート.json> <出力フォルダ>
```

- 生徒ごとに `プロフィール.md`・`カリキュラム.md`・`進捗記録.md`（OneDrive「高校生カリキュラム（コー）」のひな形の形）と、
  `合格一貫カリキュラム_<氏名>.xlsm` を作る。
- 教材は PLATZ のロードマップ（英・数・国・社・理）と、参考書ルート一覧の生徒の行から選び、2027年1月〜受験の2月まで月に割り振る（`builder/platz_route.py`）。
- Excel は `dist/` の完成版テンプレートに生徒の情報を入れ、講座はウイングネットのパターン、【塾】【家】の帯は PLATZ の教材に差し替える。
  データシートの「入力したら自動で反映」は「しない」にしてある（反映し直すと【塾】【家】がテンプレートの教材に戻るため）。
- 生徒.json・参考書ルート.json と出力は個人情報なので、リポジトリに入れない。
