# Excelテストデータ自動生成ツール（v1.1）

システム開発の単体・結合・システムテストで使用するテストデータを、Excel上の設定操作のみで高速に自動生成し、CSV / TXT / XLSX / 拡張子なしでファイル出力できる標準VBAツールです（32bit / 64bit両対応、参照設定不要）。

## フォルダ構成

```text
excel_test_data_generator/
├─ 01_specs/                  # 原本仕様書アーカイブ (v1.0 / v1.1)
├─ docs/
│  ├─ setup_and_manual.md     # 導入手順・設計メモ・15データ型早見表
│  └─ user_manual.html        # 新人向け配布用操作マニュアル (スタンドアロンHTML / PDF印刷対応)
├─ samples/
│  ├─ sample_order_test.tdt   # 受注テスト用テンプレートサンプル
│  └─ sample_all_15_types.tdt # 全15データ型＋数式NULL伝播網羅サンプル
├─ scripts/
│  ├─ convert_vba_sjis.ps1    # UTF-8 → CP932(Shift-JIS)+CRLF 変換・配布物同期
│  ├─ lint_vba.ps1            # 決定論的静的解析・辞書/テンプレート検証
│  ├─ build_xlsm.ps1          # Excel COM 経由 .xlsm 自動ビルドスクリプト
│  └─ test_e2e_excel.ps1      # 実機Excel向け E2E 自動検証スクリプト
├─ src/
│  ├─ dicts/
│  │  └─ standard_dictionaries.tsv  # 標準5辞書マスタ (377件)
│  └─ vba/                    # VBA正本ソース (UTF-8 / 10モジュール)
└─ dist/                      # 実務PC持参用配布一式 (CP932変換済みVBA・ビルドスクリプト等)
```

## 実務PC（Excel環境）での利用開始手順

1. `dist/` フォルダ一式を Excel がインストールされた Windows PC へコピーします。
2. `dist/build_xlsm.bat` を実行すると、`ExcelTestDataGenerator_v1.1.xlsm` が自動生成されます。
   - ※「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」が無効な場合は、空のマクロ有効ブックの VBE 画面へ `dist/vba_sjis/*.bas`（Shift-JIS変換済み）をドラッグ＆ドロップし、`BuildAllSheets` マクロを1回実行するだけでツールが完成します。
3. 詳細は [docs/setup_and_manual.md](./docs/setup_and_manual.md) を参照してください。

## 関連ドキュメント

- 確定仕様書（SSOT）: [01_specs/ssot_v1.1.md](./01_specs/ssot_v1.1.md)
- 導入手順・設計メモ: [docs/setup_and_manual.md](./docs/setup_and_manual.md)
- 新人向け操作マニュアル: [docs/user_manual.html](./docs/user_manual.html)

## ライセンス

[MIT License](./LICENSE)
