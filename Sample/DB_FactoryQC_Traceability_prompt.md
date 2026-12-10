# サンプルガイド：DB_FactoryQC_Traceability

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 概要
`DBAddIn` および `Monaca DB` コンソール向けの検査工程トレーサビリティ一気通貫サンプルです。規格マスタ参照（`Db_Lookup`）からトランザクション付き 1 行登録（`Db_InsertRow`）・オフライン退避同期（`Db_SyncQueue`）・Excel 集計展開（`Db_SelectToRange`）までを実機 DB なしで検証できます。

## 同梱ファイル
* `DB_FactoryQC_Traceability.csv`: 実行・`SeqAnalyzer` 解析対応シーケンス定義
* `DB_FactoryQC_Traceability.demu.xml`: `DbEmulator` 読込用チャネル定義（`Factory_QC` プリセット）

## 実行手順
1. `DbEmulator.exe` を起動し、メニュー「ファイル → 定義ファイルを開く」から `DB_FactoryQC_Traceability.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` リボンからプロファイル `Local_Factory_QC` を選択し、`DB_FactoryQC_Traceability.csv` を実行します。
3. 結果セルへ `OK` が返却され、`qc_inspections` の最新レコードが展開されることを確認します。

## 参照ドキュメント・準拠規格

* **最優先参照**: Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md
* **個別コマンドリファレンス**: Manual/Apr/DBAddIn/Commands/*.Md（Db_Open, Db_Lookup, Db_Begin, Db_InsertRow, Db_Commit, Db_SyncQueue, Db_SelectToRange, Db_NativeSql, Db_Close）
* **規約マスター**: Apr/rule/サンプル生成規約.md

## システム絶対制約（全製品共通）

* 日本語標準、.csv は **Shift-JIS（CP932・BOM なし）＋ CRLF**、.md / .xml は **UTF-8 with BOM ＋ CRLF** で保存すること。
* PARAM 6 大鉄則、PARAM 行と SEQUENCE 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（Db_*）厳守、相対パス厳守。
* 平文パスワード・実トークンの記載は厳禁とし、_Profile_Sample.xml は必ず EncryptedSecret="" で配布すること。

## 対象仕様および接続条件・COMMAND 設計仕様

* **接続・プロファイル前提**: 接続プロファイル `Local_Factory_QC`（`DbEmulator` `Factory_QC` プリセット）
* **主要スクリプト**: DB_FactoryQC_Traceability.csv（標準トランザクション・退避同期・集計展開フロー）および DB_FactoryQC_Traceability.demu.xml（DbEmulator 定義）
* **再現・検証手順**: 上記「実行手順」および Excel サンプルブックの 使い方 シートに準拠。

## 出力チェックリスト・検証要件

* SeqAnalyzer check エラー 0 件、.csv Shift-JIS+CRLF、.demu.xml / _Profile_Sample.xml XML パースエラー 0 件・BackendProfileName 一致、DbEmulator 疎通合格を確認すること。
