# サンプルガイド：DB_BulkInsert_1000Rows_Sample

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 1. 概要・同梱ファイル一覧および参照ドキュメント

Excel シート上の 1,000 行規模の測定データ表を、1 行ループではなく 1 トランザクション内のパラメータ化バッチ INSERT（`Db_BulkInsertRange`）で高速一括登録し、処理件数および所要時間（`BULK_OK:<件数>/<ms>ms`）を検証するサンプルです。途中エラー時の自動ロールバック安全性も確認できます。

### 同梱ファイル
* `DB_BulkInsert_1000Rows_Sample.csv`: `Db_BulkInsertRange` 高速バルク登録シーケンス定義（Shift-JIS・CRLF）
* `DB_BulkInsert_1000Rows_Sample_prompt.md`: 本サンプルガイド兼 AI 自動生成指示書（UTF-8 with BOM・CRLF）
* `DB_BulkInsert_1000Rows_Sample.xlsx`: Excel マクロテンプレートワークブック（`DataSheet` シート付き）
* `BulkTest_SQLite.demu.xml`: DbEmulator 用 SQLite バルク検証チャネル設定ファイル（UTF-8 with BOM・CRLF）

### 参照ドキュメント・準拠規格
* **最優先参照**: `Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md`
* **個別コマンドリファレンス**: `Manual/Apr/DBAddIn/Commands/*.Md`（`Db_Open`, `Db_BulkInsertRange`, `Db_SelectToRange`, `Db_Close`）
* **規約マスター**: `Apr/rule/サンプル生成規約.md`

## 2. システム絶対制約（全製品共通）

* 表記言語は日本語標準とし、`.csv` は **Shift-JIS（CP932・BOM なし）＋ CRLF**、`.md` / `.xml` は **UTF-8 with BOM ＋ CRLF** で保存すること。
* `PARAM` 6 大鉄則（6 種データ型・表示名/初期値省略禁止・`List` 生カンマ禁止・`Work` 分離）、`PARAM` 行と `SEQUENCE` 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（`Db_*`）厳守。
* ローカル絶対パス（`C:\Users\...` 等）および平文パスワード・実トークンの記載は厳禁とし、相対パスおよび `DpapiProfileStore` 管理を徹底すること。

## 3. 対象仕様および接続条件定義

* **対象 DB 方言**: SQLite（ローカルファイル `factory_qc.db` または `DbEmulator` SQLite チャネル）
* **接続プロファイル**: `Local_Factory_QC`（書き込み許可 `IsReadOnly="false"`）
* **対象テーブル**: `qc_inspections`（`serial_no`, `part_no`, `volt_measured`, `judgement`）

## 4. 実装すべき `COMMAND` ブロックと設計仕様

* `COMMAND, "DB_BulkInsert_1000Rows_Sample", "RESULT"`
  * `PARAM`: `PROFILE`（接続プロファイル）, `TABLE_NAME`（対象テーブル名）, `COLS_RANGE`（見出し範囲）, `ROWS_RANGE`（1,000 行データ範囲）, `BATCH_SIZE`（バッチ通知単位: `100` / `500` / `1000`）
  * `SEQUENCE`: `Db_Open` → `Db_BulkInsertRange` → `Db_SelectToRange`（登録後の先頭 20 件確認）→ `Db_Close` → `Exit`

## 5. 実機レス実行・再現手順（エミュレータ連携）

1. `DbEmulator.exe` を起動して SQLite チャネルを開始する（またはローカル SQLite プロファイル `Local_Factory_QC` を準備する）。
2. `DB.exe` または Excel の `DBAddIn` リボンから `DB_BulkInsert_1000Rows_Sample.csv` を読み込む。
3. 対象シートの `DataSheet!B2:E2` にヘッダ、`DataSheet!B3:E1002` にダミー測定データを配置して実行すると、結果セルへ `BULK_OK:1000/<ms>ms` が返却され、全件が 1 トランザクションで登録されることを確認する。

## 6. 出力チェックリスト・検証要件

* `.csv` が Shift-JIS（BOM なし）＋ CRLF、`_prompt.md` が UTF-8 with BOM ＋ CRLF であること。
* `PARAM` 行と `SEQUENCE` 行の間に空行 1 行があり、独立行コメント原則に準拠していること。
* Read-Only プロファイル実行時に `Db_BulkInsertRange` が安全にブロックされること。
