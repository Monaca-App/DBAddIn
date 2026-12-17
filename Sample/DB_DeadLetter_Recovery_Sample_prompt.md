# サンプルガイド：DB_DeadLetter_Recovery_Sample

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 1. 概要・同梱ファイル一覧および参照ドキュメント

ネットワーク瞬断後に退避キュー（Store & Forward）から再送した際、一意制約違反や型不一致等で `FAILED`（Dead-Letter）へ隔離されたレコードを、`Monaca DB` メイン画面の退避キューグリッドからダブルクリックまたは右クリック「失敗行を修正して個別再送...」で修正・復旧させる手順を体験するサンプルです。

### 同梱ファイル
* `DB_DeadLetter_Recovery_Sample.csv`: 退避投入・同期・Dead-Letter 復旧確認シーケンス定義（Shift-JIS・CRLF）
* `DB_DeadLetter_Recovery_Sample_prompt.md`: 本サンプルガイド兼 AI 自動生成指示書（UTF-8 with BOM・CRLF）
* `DB_DeadLetter_Recovery_Sample.xlsx`: Excel マクロテンプレートワークブック（`DataSheet` シート付き）
* `ConstraintFault.demu.xml`: DbEmulator 用一意制約違反フォルト注入チャネル設定ファイル（UTF-8 with BOM・CRLF）

### 参照ドキュメント・準拠規格
* **最優先参照**: `Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md`
* **個別コマンドリファレンス**: `Manual/Apr/DBAddIn/Commands/*.Md`（`Db_Open`, `Db_InsertRow`, `Db_SyncQueue`, `Db_SelectToRange`, `Db_Close`）
* **規約マスター**: `Apr/rule/サンプル生成規約.md`

## 2. システム絶対制約（全製品共通）

* 表記言語は日本語標準とし、`.csv` は **Shift-JIS（CP932・BOM なし）＋ CRLF**、`.md` / `.xml` は **UTF-8 with BOM ＋ CRLF** で保存すること。
* `PARAM` 6 大鉄則、`PARAM` 行と `SEQUENCE` 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（`Db_*`）厳守。
* ローカル絶対パスおよび平文パスワード・実トークンの記載は厳禁とすること。

## 3. 対象仕様および接続条件定義

* **対象 DB 方言**: SQLite / `DbEmulator`（一意制約付き `qc_inspections` テーブル）
* **接続プロファイル**: `Local_Factory_QC`（`EnableOfflineQueue="true"`）
* **検証対象 UI**: `DbMainForm` 退避キューグリッド → `DbDeadLetterEditDialog`

## 4. 実装すべき `COMMAND` ブロックと設計仕様

* `COMMAND, "DB_DeadLetter_Recovery_Sample", "RESULT"`
  * `PARAM`: `PROFILE`（接続プロファイル）, `TABLE_NAME`（登録テーブル名）, `OFFLINE_OPT`（オフライン退避: `ON` / `OFF`）, `SYNC_MAX`（最大再送件数）
  * `SEQUENCE`: `Db_Open` → `Db_InsertRow`（退避キュー有効）→ `Db_SyncQueue`（再送・制約違反時は `FAILED` 隔離）→ `Db_SelectToRange` → `Db_Close` → `Exit`

## 5. 実機レス実行・再現手順（エミュレータ連携）

1. `DB.exe` を起動し、`Local_Factory_QC` プロファイルを選択する。
2. 退避キューへ制約違反を起こすレコードが `FAILED`（赤色行）として隔離された状態を確認する。
3. 退避キューグリッドの `FAILED` 行をダブルクリック（または右クリック「失敗行を修正して個別再送...」）し、エラー詳細を確認した上で SQL またはパラメータ値（重複シリアル番号等）を修正し、「修正して個別再送」をクリックする。
4. 該当行が `Sent`（緑色行）へ遷移し、DB へ正常登録されることを確認する。

## 6. 出力チェックリスト・検証要件

* `.csv` が Shift-JIS（BOM なし）＋ CRLF、`_prompt.md` が UTF-8 with BOM ＋ CRLF であること。
* `FAILED` 行の編集・個別再送後に DPAPI 暗号化キュー永続ファイルへ状態が保存されること。
