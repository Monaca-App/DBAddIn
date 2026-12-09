# コマンドリファレンス：Db_NativeSql

👉 [← マクロスクリプト取扱説明書に戻る](../マクロスクリプト取扱説明書.Md)

## 1. 概要

`Db_NativeSql` コマンドは、接続中の DB 拡張プロバイダ（SQLite / SQL Server / PostgreSQL / MySQL / Oracle / Access / ODBC / DuckDB / InfluxDB）に対して、 **DB 固有のネイティブ SQL や管理コマンド（`PRAGMA` / `EXPLAIN ANALYZE` / `EXEC sp_*` / `SHOW TABLE STATUS` / `read_parquet` 等）を変換なしで直接送信** します。

* 構文検証（`ValidateAndResolveNativeSql`）およびテンプレート提供は本体へハードコードせず、各 DB 拡張 DLL（`DbAnalysis.*`）側へ分散実装されています。
* 第 1 引数で対象プロバイダ ID を明示指定することで、別種 DB への誤送信を防止します（`*` 指定時は接続中プロバイダを無条件許可）。
* Read-Only プロファイルでは読み取り系ネイティブ文のみ許可し、更新系・DDL 系ネイティブ SQL は自動ブロックします。

---

## 2. 書式・パラメータ仕様

```csv
,SEQUENCE, [ステップキー], Db_NativeSql, "<対象プロバイダ または *>", "<ネイティブ SQL 文>", "[実行モード]", "[パラメータ1]", "[パラメータ2]"
```

| 引数位置 | パラメータ名 | 必須/任意 | 型 | 既定値 | 説明 |
| :---: | :--- | :---: | :---: | :---: | :--- |
| 第 1 引数 | `ProviderId` | 必須 | 文字列 | — | 対象プロバイダ ID（`sqlite` / `sqlserver` / `postgresql` / `mysql` / `oracle` / `access` / `odbc` / `duckdb` / `influxdb`、または `*`） |
| 第 2 引数 | `NativeSql` | 必須 | 文字列 | — | 接続先 DB へ直接送信するネイティブ SQL / 管理コマンド文（`@p1` / `@p2` バインド併用可） |
| 第 3 引数 | `ExecMode` | 任意 | 文字列 | `Auto` | 実行モード（`Auto` / `Query` / `NonQuery` / `Scalar`） |
| 第 4 引数 | `Param1` | 任意 | 文字列 | 空文字 | SQL パラメータ `@p1` へバインドする値 |
| 第 5 引数 | `Param2` | 任意 | 文字列 | 空文字 | SQL パラメータ `@p2` へバインドする値 |

---

## 3. 特殊置換規約

* **`$変数名$`**: すべての引数（`ProviderId`, `NativeSql`, `ExecMode`, `Param1`, `Param2`）でシーケンス変数およびコマンドパラメータの動的置換に対応します。
* **`@p1` / `@p2`**: `NativeSql` 内の名前付きパラメータプレースホルダーは第 4 引数・第 5 引数と安全にパラメータ化バインドされ、SQL インジェクションを防止します。
* **カンマエスケープ**: SQL 文中にカンマを含む場合は二重引用符 `"..."` で囲んで記述します。

---

## 4. 動作例

```csv
COMMAND, "Sample_NativeSql", "RESULT"
,PARAM, PART_NO, Text, "品番", "P-1001"
,SEQUENCE, 010, Db_Open, "MainSQLite"
,SEQUENCE, 020, Db_NativeSql, "sqlite", "PRAGMA integrity_check;", "Scalar"
,SEQUENCE, 030, Db_NativeSql, "sqlite", "EXPLAIN QUERY PLAN SELECT * FROM qc_results WHERE part_no=@p1 LIMIT 50", "Query", "$PART_NO$"
,SEQUENCE, 040, Db_Close
,SEQUENCE, 050, Exit
```

* **実行前の状態**: `Db_Open` により対象 DB プロファイルへのセッションが開かれている状態。
* **実行後の状態**: `Scalar` / `Query` モード時は取得値またはタブ区切り（TSV）テキスト、`NonQuery` モード時は `OK (<rows> rows)` がコマンド結果変数（`RESULT` 等）および Excel の `Result` セルへ格納されます。
* **未接続・セッション解決フォールバック**: セッション未指定時は既定セッション（`default`）を参照します。また `Db_Open` 時に `DbEmulator` へ自動フォールバック接続している場合も同一構文で透過実行されます。

---

## 5. 動作フロー

```mermaid
sequenceDiagram
    autonumber
    participant S as "Excel / SequenceEngine"
    participant H as "DbUnifiedAnalysisHost"
    participant A as "IDbProviderAdapter (拡張DLL)"
    participant D as "対象データベース"

    S->>H: Db_NativeSql(ProviderId, NativeSql, ExecMode, Param1, Param2)
    H->>H: 接続状態・ProviderId 一致・Read-Only ガード検証
    alt 接続未確立（既定プロファイル未設定）またはプロバイダ不一致・Read-Only 違反
        H-->>S: Failure(エラーメッセージ返却・ステップ停止)
    else 未接続かつ既定プロファイル設定済み
        H-->>S: Success(既定プロファイルへフォールバックし NATIVE_PREPARED[...] 返却)
    else 接続済み・検証合格
        H->>A: ValidateAndResolveNativeSql(NativeSql)
        A-->>H: 検証済み SQL
        H->>D: パラメータ化バインド実行 (Scalar / Query / NonQuery)
        D-->>H: 実行結果
        H-->>S: Success(スカラー値 / TSV / OK (rows))
    end
```

---

## 6. エラーハンドリング

| 異常ケース | 検出条件 | システム挙動・戻り値 |
| :--- | :--- | :--- |
| **DB 未接続（既定プロファイル未設定時）** | `Db_Open` 未実行かつ既定プロファイルも未設定の状態で `Db_NativeSql` を呼び出した場合（※既定プロファイルが存在する場合は自動で既定プロファイルへフォールバックして `NATIVE_PREPARED[...]` を実行・返却） | 既定プロファイルも存在しない場合はステップ失敗（`ERR:` メッセージ返却）、`ErrorLogger.LogError` へ記録してシーケンス停止 |
| **プロバイダ不一致** | 第 1 引数の `ProviderId` が接続中プロバイダと一致しない場合（`*` 除く） | 誤送信防止のため実行を拒否し、プロバイダ不一致エラーを返却 |
| **Read-Only 書き込み拒否** | Read-Only プロファイルで更新系・DDL 系ネイティブ文を実行した場合 | 各拡張の安全ガードにより実行前にブロックしエラー返却 |
| **SQL 構文・実行エラー** | 対象 DB が構文エラーやタイムアウト例外を送出した場合 | 例外を捕捉して `ErrorLogger.LogCritical` へ記録し、エラー詳細を返却 |

---

## 7. ユニットテスト仕様

| テストID | 観点 | 入力条件 | 期待結果 |
| :---: | :--- | :--- | :--- |
| `UT-NS-01` | 正常系（SQLite Scalar） | `Db_Open` 後に `sqlite`, `"PRAGMA user_version;"`, `"Scalar"` を実行 | `Success` および数値文字列が返却されること |
| `UT-NS-02` | 異常系（プロバイダ不一致） | SQLite 接続中に `ProviderId="postgresql"` を指定 | 実行前ガードにより `Failed` が返却されること |
| `UT-NS-03` | 準正常系（`Db_Open` 省略・既定プロファイルフォールバック） | `Db_Open` 未実行の状態で、既定プロファイルが存在する環境から `Db_NativeSql` を実行 | 既定プロファイルへ自動フォールバックし、`NATIVE_PREPARED[...]` が返却されること（既定プロファイル未設定時のみ未接続エラー `Failed`） |
| `UT-NS-04` | 異常系（Read-Only ガード） | Read-Only 接続で更新系ネイティブ SQL を指定 | 安全ガードによりブロックされ `Failed` が返却されること |
