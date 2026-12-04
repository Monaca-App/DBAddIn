# サンプルガイド：DB_FactoryQC_Traceability

## 概要
`DBAddIn` および `Monaca DB` コンソール向けの検査工程トレーサビリティ一気通貫サンプルです。規格マスタ参照（`Db_Lookup`）からトランザクション付き 1 行登録（`Db_InsertRow`）・オフライン退避同期（`Db_SyncQueue`）・Excel 集計展開（`Db_SelectToRange`）までを実機 DB なしで検証できます。

## 同梱ファイル
* `DB_FactoryQC_Traceability.csv`: 実行・`SeqAnalyzer` 解析対応シーケンス定義
* `DB_FactoryQC_Traceability.demu.xml`: `DbEmulator` 読込用チャネル定義（`Factory_QC` プリセット）

## 実行手順
1. `DbEmulator.exe` を起動し、メニュー「ファイル → 定義ファイルを開く」から `DB_FactoryQC_Traceability.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` リボンからプロファイル `Local_Factory_QC` を選択し、`DB_FactoryQC_Traceability.csv` を実行します。
3. 結果セルへ `OK` が返却され、`qc_inspections` の最新レコードが展開されることを確認します。