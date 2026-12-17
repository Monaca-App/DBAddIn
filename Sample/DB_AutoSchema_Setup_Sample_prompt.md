# サンプルガイド：DB_AutoSchema_Setup_Sample

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 1. 概要・同梱ファイル一覧および参照ドキュメント

空のローカル SQLite DB 等に対して、Excel の見出し行とサンプル行から安全な識別子バリデーション済み `CREATE TABLE` / `ALTER TABLE` 案を自動推定・プレビュー生成（`DbAutoSchemaGenerator` / `DbAutoSchemaDialog`）し、テーブル構築後にそのまま測定データ記録まで完走するサンプルです。

### 同梱ファイル
* `DB_AutoSchema_Setup_Sample.csv`: スキーマ構築後の初期登録・確認シーケンス定義（Shift-JIS・CRLF）
* `DB_AutoSchema_Setup_Sample_prompt.md`: 本サンプルガイド兼 AI 自動生成指示書（UTF-8 with BOM・CRLF）
* `DB_AutoSchema_Setup_Sample.xlsx`: Excel マクロテンプレートワークブック（`SchemaDef` シート付き）
* `BulkTest_SQLite.demu.xml`: DbEmulator 用 SQLite 仮想チャネル設定ファイル（UTF-8 with BOM・CRLF）

### 参照ドキュメント・準拠規格
* **最優先参照**: `Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md`
* **個別コマンドリファレンス**: `Manual/Apr/DBAddIn/Commands/*.Md`（`Db_Open`, `Db_InsertRow`, `Db_SelectToRange`, `Db_Close`）
* **規約マスター**: `Apr/rule/サンプル生成規約.md`

## 2. システム絶対制約（全製品共通）

* 表記言語は日本語標準とし、`.csv` は **Shift-JIS（CP932・BOM なし）＋ CRLF**、`.md` / `.xml` は **UTF-8 with BOM ＋ CRLF** で保存すること。
* `PARAM` 6 大鉄則、`PARAM` 行と `SEQUENCE` 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（`Db_*`）厳守。
* テーブル名および全カラム名は必ず識別子バリデーション（`^[A-Za-z_][A-Za-z0-9_\.]*$`）を通過させること。

## 3. 対象仕様および接続条件定義

* **対象 DB 方言**: SQLite（全 9 DB 方言へそのまま横展開可能）
* **接続プロファイル**: `Local_Factory_QC`（新規 SQLite ファイルまたは `DbEmulator`）
* **対象テーブル**: `qc_inspections`（自動生成見出し例: `serial_no`, `part_no`, `volt_measured`, `retry_count`, `is_pass`, `inspected_at`）

## 4. 実装すべき `COMMAND` ブロックと設計仕様

* `COMMAND, "DB_AutoSchema_Setup_Sample", "RESULT"`
  * `PARAM`: `PROFILE`（接続プロファイル）, `TABLE_NAME`（作成済みテーブル名）, `HEADER_RANGE`（見出し行範囲）, `VALUE_RANGE`（初期データ行範囲）
  * `SEQUENCE`: `Db_Open` → `Db_InsertRow` → `Db_SelectToRange` → `Db_Close` → `Exit`

## 5. 実機レス実行・再現手順（エミュレータ連携）

1. `DB.exe` を起動し、`Local_Factory_QC` へ接続する。
2. メニュー「接続 → スキーマ差分チェック ＆ CREATE TABLE 安全生成...」（または左スキーマツリー右クリック）を開く。
3. Excel の見出し行とサンプル行を貼り付け、「型を自動推定 ＆ DDL プレビュー生成」をクリックして `CREATE TABLE` / `ALTER TABLE` 案を確認し、「接続中 DB へ実行」でテーブルを作成する。
4. 続けて `DB_AutoSchema_Setup_Sample.csv` を実行し、作成したテーブルへデータ登録・SELECT 確認が完走することを確認する。

## 6. 出力チェックリスト・検証要件

* `.csv` が Shift-JIS（BOM なし）＋ CRLF、`_prompt.md` が UTF-8 with BOM ＋ CRLF であること。
* 不正識別子（`; DROP TABLE` 等）を含む見出し行が DDL 生成前に例外で遮断されること。
