# Monthly Attendance Expense Tool

作業実績表PDFから出勤日を読み取り、既存の月経費Excelテンプレートへ交通費申請を自動入力する小さなMac向けツールです。

## Features

- PDFファイル名から対象年月を判定
- PDFテキスト抽出、または画像ベースPDFの表格線解析で出勤日を検出
- Excelテンプレートをコピーして、交通費申請シートへ出勤日・駅名・定期券金額を入力
- AppleScriptアプリ化により、PDFをドラッグ&ドロップして実行可能

## Requirements

- macOS
- Python 3.10+
- `qlmanage` が使える環境
- Python packages:

```bash
pip install -r requirements.txt
```

## Setup

```bash
cp settings.example.json settings.json
```

`settings.json` を自分の環境に合わせて編集します。

- `template_path`: コピー元のExcelテンプレート
- `output_dir`: 生成したExcelの保存先
- `from_station`: 出発駅
- `to_station`: 到着駅
- `monthly_pass_amount`: 定期券金額
- `commuter_pass_threshold`: 定期券金額を入力する出勤日数のしきい値

## Usage

```bash
python3 generate_expense.py "/path/to/作業実績表.pdf"
```

出力例:

```text
出勤日: 2, 3, 4, 5, 9, ...
出勤日数: 18
出力: /path/to/output/【03月経費-Your Name】.xlsx
```

## Drag & Drop App

`monthly_expense_generator.applescript` の `toolDir` と `pythonPath` を自分の環境に合わせて変更し、以下で `.app` 化できます。

```bash
osacompile -o "月経費生成.app" monthly_expense_generator.applescript
```

作成したアプリに作業実績PDFをドラッグすると、Excelが生成されます。

## Notes

このリポジトリには実際のPDF、Excelテンプレート、生成済み経費ファイル、個人設定ファイルは含めません。公開用には `settings.example.json` のみを置いています。
