# eoat-selection-db

KOGANEIのロボットEOAT選定DBを構築するための作業リポジトリです。
複数の個別Excel DBを将来的に統合し、「工程 × ワーク条件 × ロボット分類 × EOAT方式 × 対応可否」で検索・判定できる選定支援DBを作ることを目的とします。

## プロジェクト目的

本プロジェクトでは、単なる製品カタログではなく、以下を結び付けるEOAT選定DBの構築を目指します。

- 顧客工程
- ワーク条件
- 推奨ロボット分類
- EOAT方式
- 対応可否
- 推奨理由
- 制約条件
- 技術確認事項
- 営業向け説明
- 参照元情報

初回段階では、統合Excelの完成版は作成せず、リポジトリ構成、スキーマ初期案、分類値初期案、個別DBの構造調査スクリプト、調査レポート出力までを対象とします。

## フォルダ構成

```text
eoat-selection-db/
  AGENTS.md
  README.md
  source/
    partner_robot_db/
    vacuum_chuck_eoat_db/
    mechanical_chuck_eoat_db/
    other_eoat_db/
    competitor_robot_db/
    robot_eoat_process_db/
  schema/
    workbook_schema.yaml
    master_values.yaml
  scripts/
    profile_source_workbooks.py
  checks/
  output/
  docs/
```

## source配下に置く6つのDB

`source/` 配下には、元Excel DBを以下の分類ごとに配置します。元ファイルは読み取り専用として扱い、編集・上書きしません。

| フォルダ | 内容 |
| --- | --- |
| `source/partner_robot_db/` | 提携先ロボットDB |
| `source/vacuum_chuck_eoat_db/` | 真空チャックEOAT DB |
| `source/mechanical_chuck_eoat_db/` | メカチャックEOAT DB |
| `source/other_eoat_db/` | その他EOAT DB |
| `source/competitor_robot_db/` | 競合ロボットDB |
| `source/robot_eoat_process_db/` | ロボット+EOAT活用工程DB |

## 初回に実行するスクリプト

```bash
python scripts/profile_source_workbooks.py
```

このスクリプトは、`source/**/*.xlsx` と `source/**/*.xlsm` を再帰的に読み取り、各Excelファイル・各シートの構造を調査します。Excelの一時ファイル・ロックファイル（例: `~$*.xlsx`, `~$*.xlsm`）は除外します。

## 構造調査レポートの出力先

```text
output/source_profile_report.xlsx
output/source_profile_report.md
```

## Python依存ライブラリ

- Python 3.10以上を推奨
- `openpyxl`（任意。インストールできる環境では推奨）
- `PyYAML` は現時点では必須ではありませんが、今後スキーマYAMLを読む処理で利用する可能性があります。

ネットワーク制限などで `openpyxl` をインストールできない場合でも、スクリプトは標準ライブラリだけで `.xlsx` / `.xlsm` の基本構造調査を試行します。その場合は、`pip install` に失敗しても次のコマンドへ進んでください。

## 元ファイルを変更しない運用ルール

- `source/` 配下のExcelファイルは読み取り専用として扱います。
- 調査・変換・生成結果は `output/` 配下に出力します。
- 日本語ファイル名、日本語シート名、日本語列名は維持します。
- 推測した分類や判断は、確定情報として扱わず、レポート内で推測であることを明示します。

## 今後の予定作業

1. `source/` 配下に配置された6つの個別DBの構造調査
2. 調査レポートの人手レビュー
3. 各DBの列定義・キー候補・重複注意列の確認
4. source mappingの検討
5. 統合版DBスキーマの精緻化
6. データ品質チェック方針の作成
7. 08A工程別適用判定DBの登録ルール設計
8. 統合Excel生成スクリプトの設計・実装

## バイナリファイルの扱い

このPR作成環境では、Excelなどのバイナリファイル差分がサポートされない場合があります。そのため、以下のファイルはGit管理対象外とします。

- `source/**/*.xlsx`
- `source/**/*.xlsm`
- `output/*.xlsx`
- `output/*.xlsm`

Excel元ファイルは、ローカル環境または承認済みの社内ストレージに配置してください。構造調査を行う場合は、ローカルの `source/` 配下にExcelファイルを置いたうえで、以下を実行します。`openpyxl` をインストールできない社内ネットワーク環境でも、標準ライブラリによる簡易読取で基本的なシート名・列名・空欄率などの調査を試行します。

```bash
python scripts/profile_source_workbooks.py
```

Markdownレポート `output/source_profile_report.md` はテキスト差分としてレビューしやすいため、必要に応じてGit管理できます。一方、Excelレポート `output/source_profile_report.xlsx` はローカル生成物として扱い、PRには含めません。
