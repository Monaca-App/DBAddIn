# サンプルガイド：DB_SpcControlChart_Sample

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 1. 概要・同梱ファイル一覧および参照ドキュメント

`Db_SelectToRange` で DB から抽出したロット測定実績テーブルの数値列に対し、平均（CL）・標本標準偏差（σ）・上方管理限界（UCL = 平均 + 3σ）・下方管理限界（LCL = 平均 - 3σ）・管理限界外／規格外判定を自動計算し、Excel ワークシートへ管理図テーブルと折れ線グラフを自動生成するサンプルです。

### 同梱ファイル
* `DB_SpcControlChart_Sample.csv`: 測定実績抽出シーケンス定義（Shift-JIS・CRLF）
* `DB_SpcControlChart_Sample_prompt.md`: 本サンプルガイド兼 AI 自動生成指示書（UTF-8 with BOM・CRLF）
* `DB_SpcControlChart_Sample.xlsx`: Excel マクロテンプレートワークブック
* `BulkTest_SQLite.demu.xml`: DbEmulator 用 SQLite 仮想チャネル設定ファイル（UTF-8 with BOM・CRLF）

### 参照ドキュメント・準拠規格
* **最優先参照**: `Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md`
* **個別コマンドリファレンス**: `Manual/Apr/DBAddIn/Commands/*.Md`（`Db_Open`, `Db_SelectToRange`, `Db_Close`）
* **規約マスター**: `Apr/rule/サンプル生成規約.md`

## 2. システム絶対制約（全製品共通）

* 表記言語は日本語標準とし、`.csv` は **Shift-JIS（CP932・BOM なし）＋ CRLF**、`.md` / `.xml` は **UTF-8 with BOM ＋ CRLF** で保存すること。
* `PARAM` 6 大鉄則、`PARAM` 行と `SEQUENCE` 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（`Db_*`）厳守。
* ローカル絶対パスおよび平文パスワード・実トークンの記載は厳禁とすること。

## 3. 対象仕様および接続条件定義

* **対象 DB 方言**: SQLite / `DbEmulator`（`qc_inspections` テーブル）
* **接続プロファイル**: `Local_Factory_QC`
* **解析対象列**: `volt_measured`（数値列）

## 4. 実装すべき `COMMAND` ブロックと設計仕様

* `COMMAND, "DB_SpcControlChart_Sample", "RESULT"`
  * `PARAM`: `PROFILE`（接続プロファイル）, `SELECT_SQL`（抽出クエリ）, `OUT_CELL`（結果展開先起点セル）, `MAX_ROWS`（最大取得行数）
  * `SEQUENCE`: `Db_Open` → `Db_SelectToRange` → `Db_Close` → `Exit`

## 5. 実機レス実行・再現手順（エミュレータ連携）

1. Excel を起動し、`DBAddIn` リボンの「測定シート作成」ウィザードで「管理図 (UCL/LCL) グラフ自動連動」にチェックを入れて新規シートを作成する（または既存シートで `DB_SpcControlChart_Sample.csv` を実行し `Db_SelectToRange` 結果を展開する）。
2. 展開された結果表（見出し行を含む範囲）を選択し、`DBAddIn` リボンの「管理図生成」ボタンをクリックする。
3. 結果表の右側へ平均（CL）・σ・UCL(+3σ)・LCL(-3σ)・判定テーブルおよび管理図折れ線グラフが自動生成されることを確認する。

## 6. 出力チェックリスト・検証要件

* `.csv` が Shift-JIS（BOM なし）＋ CRLF、`_prompt.md` が UTF-8 with BOM ＋ CRLF であること。
* 数値列から平均・σ・UCL/LCL・規格外判定が正確に算出され、折れ線グラフへ反映されること。
