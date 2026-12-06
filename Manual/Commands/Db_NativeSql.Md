# Db_NativeSql コマンド

## 機能概要

SQL ベテラン向けに、接続中の DB 拡張プロバイダ（SQLite / SQL Server / PostgreSQL / MySQL / Oracle / Access / ODBC / DuckDB / InfluxDB）へ特化した **DB 固有のネイティブ SQL・管理コマンド（`PRAGMA` / `EXPLAIN ANALYZE` / `EXEC sp_*` / `SHOW TABLE STATUS` / `read_parquet` 等）を変換なしで直接送信** します。

* **拡張側への分散実装・固有文法チェック（Zero-Hardcode）**: `Db_NativeSql` の構文検証（`ValidateAndResolveNativeSql`）およびテンプレート提供（`GetNativeSqlTemplates`）は本体へハードコードせず、全 9 種の各 DB 拡張 DLL（`DbAnalysis.*`）側へ分散実装されています（例：Oracle 単一 SQL の末尾 `;` 事前検出、SQLite の `PRAGMA` 書き込み判定、DuckDB の `SUMMARIZE`、InfluxDB の `InfluxQL` / `Flux` 判定等）。
* **プロバイダ一致ガード**: 第 1 引数で対象プロバイダ（例：`postgresql`）を明示指定することで、別の DB へ誤送信する事故を防止します（`*` 指定時は接続中プロバイダ無条件許可）。
* **Read-Only ガード連携**: Read-Only プロファイルでは各拡張が許可する読み取り系ネイティブ文のみ実行でき、更新系・DDL 系ネイティブ SQL は自動ブロックします。
* **各拡張配下のサンプル CSV**: 各拡張プロジェクトの `Sample/` フォルダ（`Apr/DB/ExtAnalysis/DbAnalysis.<拡張>/Sample/*_NativeSql_Sample.csv`）に拡張別の実行サンプルを配置しています。
* **`DB.exe` GUI 連携**: `DB.exe` の SQL コンソール上にある「拡張直接SQL」ボタンおよび「拡張例▼」テンプレート（導入済み拡張 DLL から動的取得）から対話的にも直接送信できます。

---

## 書式

```csv
,SEQUENCE, <ステップ>, Db_NativeSql, "<対象プロバイダ または *>", "<ネイティブ SQL 文>", "[実行モード]", "[パラメータ1]", "[パラメータ2]"
```

| 引数位置 | 必須 | 説明 | 例 |
| :---: | :---: | :--- | :--- |
| **第 1 引数** | 必須 | 対象 DB 拡張プロバイダ ID（`sqlite` / `sqlserver` / `postgresql` / `mysql` / `oracle` / `access` / `odbc` / `duckdb` / `influxdb`、または `*`） | `"postgresql"` |
| **第 2 引数** | 必須 | 接続先 DB へ直接送信するネイティブ SQL / 管理コマンド文（`@p1` / `@p2` バインド併用可） | `"EXPLAIN ANALYZE SELECT * FROM qc_results LIMIT 50"` |
| **第 3 引数** | 任意 | 実行モード（`Auto` 既定 / `Query` / `NonQuery` / `Scalar`） | `"Query"` |
| **第 4〜5 引数** | 任意 | パラメータ化バインド値（`@p1`, `@p2`） | `"$PART_NO$"` |

---

## 記述例

```csv
; SQLite 専用: WAL チェックポイントを実行（他 DB 接続時は自動エラー停止）
,SEQUENCE, 010, Db_NativeSql, "sqlite", "PRAGMA wal_checkpoint(TRUNCATE);", "NonQuery"

; PostgreSQL 専用: 実行計画を直接取得
,SEQUENCE, 020, Db_NativeSql, "postgresql", "EXPLAIN ANALYZE SELECT * FROM qc_results WHERE part_no=@p1 LIMIT 50", "Query", "$PART_NO$"

; SQL Server 専用: ストアドプロシージャ実行
,SEQUENCE, 030, Db_NativeSql, "sqlserver", "EXEC sp_spaceused 'qc_results'", "Query"

; DuckDB 専用: Parquet ファイルを直接集計
,SEQUENCE, 040, Db_NativeSql, "duckdb", "SELECT COUNT(*) FROM read_parquet('wave_2026.parquet')", "Scalar"
```

---

## 関連項目

- [データベース操作基本ガイド](../データベース操作基本.Md)
- [Db_Execute](./Db_Execute.Md) / [Db_Query](./Db_Query.Md) / [Db_Scalar](./Db_Scalar.Md)
