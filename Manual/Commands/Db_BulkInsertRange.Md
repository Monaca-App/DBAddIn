# コマンドリファレンス：Db_BulkInsertRange

👉 [← マクロスクリプト取扱説明書に戻る](../マクロスクリプト取扱説明書.Md)

## 概要

**Db_BulkInsertRange** は、DBAddIn 共通基盤（`DbAnalysis.Core.dll`）が提供する高速一括登録コマンドです。Excel シート上の 100〜10,000 行規模の測定データ表を、1 行ループではなく **1 トランザクション内のパラメータ化バッチ INSERT** で高速に一括登録します。

> 💡 **補足**  
> 本コマンドは DPAPI 保護プロファイル・Read-Only ガード・識別子厳格検証・パラメータ化 SQL を前提として動作し、途中行で型不一致や制約違反が発生した場合は自動ロールバックしてデータ不整合を防止します。結果セルへは `BULK_OK:<件数>/<ms>ms` または `ERR:...` を返却します。

---

## 💡 書式・パラメータ仕様

### コマンド構文

```csv
,SEQUENCE, 020, Db_BulkInsertRange, "qc_inspections", "DataSheet!B2:E2", "DataSheet!B3:E1002", "500"
```

### パラメータ（引数）一覧

| 引数位置 | 引数名 | 説明 | 指定方法 / 有効な入力値 |
| :--- | :--- | :--- | :--- |
| 引数1 | `tableName` | 登録先テーブル名（必須） | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数2 | `columnsRange` | カラム名見出しセル範囲（必須、例: `DataSheet!B2:E2`） | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数3 | `rowsRange` | 一括登録するデータ行セル範囲（必須、例: `DataSheet!B3:E1002`） | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数4 | `batchSize` | 進捗通知バッチサイズ（任意、既定 `500`） | 固定値または `$PARAMキー$` 動的置換対応 |

* **結果セル戻り値**: `BULK_OK:<件数>/<ms>ms` / `ERR:...`

---

## 🔄 特殊置換規約・分岐規約の適用

本コマンドの引数における特殊記法および解釈ルールです。
* **動的置換（`$`）**: 引数内で `$PARAMキー$` のように記述すると、実行時に変数プール（PARAM）の値へ動的置換され、SQL パラメータ（`DbParameter`）として安全にバインドされます。（適用可能な引数: 全引数対応）
* **ジャンプ先指定（`#`）**: 非適用（結果判定に基づく分岐は後続の `Judge` / `Excel_Judge` コマンドで実施します）。
* **共通コマンド指定（`@`）**: 非適用（アドイン専用コマンドとして直接呼び出します）。
* **カンマのエスケープ**: 引数文字列自体にカンマを含める場合は、必ず `","` と二重引用符で囲んで記述します。
* **エイリアス（別名）**: `DB_BulkInsertRange`

---

## 💡 動作例（正しい構文での記述例）

### スクリプト記述例

※付属サンプル `Sample/DB_BulkInsert_1000Rows_Sample.csv` 収録の定義です。

```csv
COMMAND, "DB_BulkInsert_1000Rows_Sample", "RESULT"
; Excel 範囲上の複数行測定データを 1 トランザクションで高速一括登録し先頭 20 件を確認する
,PARAM, PROFILE, Text, "接続プロファイル", "Local_Factory_QC"
,PARAM, TABLE_NAME, Text, "登録対象テーブル名", "qc_inspections"
,PARAM, COLS_RANGE, Text, "見出し行セル範囲", "DataSheet!B2:E2"
,PARAM, ROWS_RANGE, Text, "データ行セル範囲 (最大1000行)", "DataSheet!B3:E1002"
,PARAM, BATCH_SIZE, List, "進捗通知バッチ単位", "500", "100", "1000"

,SEQUENCE, 010, Db_Open, "$PROFILE$", "default"
,SEQUENCE, 020, Db_BulkInsertRange, "$TABLE_NAME$", "$COLS_RANGE$", "$ROWS_RANGE$", "$BATCH_SIZE$"
,SEQUENCE, 030, Db_SelectToRange, "SELECT serial_no, part_no, volt_measured, judgement FROM qc_inspections LIMIT 20", "G12", "20", "ON"
,SEQUENCE, 040, Db_Close, "default"
,SEQUENCE, 050, Exit
```

#### サンプル内パラメータ説明

* **`PROFILE`** （`Text`／接続プロファイル／既定値: `Local_Factory_QC`）: DPAPI 保護された接続プロファイル名を指定します。
* **`TABLE_NAME`** （`Text`／登録対象テーブル名／既定値: `qc_inspections`）: 登録先テーブル名を指定します。
* **`COLS_RANGE`** （`Text`／見出し行セル範囲／既定値: `DataSheet!B2:E2`）: テーブルのカラム名が並んだヘッダ行のシート名付きセル範囲を指定します。
* **`ROWS_RANGE`** （`Text`／データ行セル範囲／既定値: `DataSheet!B3:E1002`）: 一括登録するデータ行のシート名付きセル範囲を指定します。
* **`BATCH_SIZE`** （`List`／進捗通知バッチ単位／既定値: `500`／選択肢: `500` / `100` / `1000`）: バッチ登録の進捗通知間隔（行数）を指定します。

### 実行時の挙動・変数変化

* **実行前の状態**: 対象プロファイルが `DPAPI` 形式で登録済みであり、`IsReadOnly="false"` で接続が確立されている状態。
* **実行後の状態**: 指定範囲の全行が 1 トランザクション内で一括登録され、結果セルへ `BULK_OK:<件数>/<ms>ms` が格納されます。

---

## 🔄 動作フロー（シーケンス図）

```mermaid
sequenceDiagram
    autonumber
    participant Engine as "シーケンス実行エンジン"
    participant Cmd as "Db_BulkInsertRange コマンド"
    participant Core as "DbAnalysis.Core / Adapter"
    participant DB as "接続先データベース"

    Engine->>Cmd: 実行指示(tableName, columnsRange, rowsRange, batchSize)
    activate Cmd
    Cmd->>Cmd: 識別子検証・Read-Only ガード判定
    Cmd->>Core: Excel 範囲読取・1トランザクション開始
    activate Core
    Core->>DB: パラメータ化バッチ INSERT 実行
    alt 全行正常完了
        DB-->>Core: コミット完了
        Core-->>Cmd: 登録件数・所要時間
        Cmd-->>Engine: 結果セル出力 (BULK_OK:<件数>/<ms>ms)
    else 途中エラー・制約違反・ガード遮断
        DB-->>Core: 例外 / ロールバック
        Core->>Core: 自動ロールバック ＆ ErrorLogger 記録
        Core-->>Cmd: エラー応答
        Cmd-->>Engine: 安全停止 (ERR:...)
    end
    deactivate Core
    deactivate Cmd
```

---

## 🚫 エラーハンドリング・安全設計（仕様制限）

1. **Read-Only ガード違反・不正識別子・SQL インジェクション検知**:
   - `DbCommandEngine.ValidateIdentifier` および `EnforceReadOnlyGuard` が実行前に遮断し、1 行も書き込まずに `ERR:` を返却します。
2. **途中行の型不一致・制約違反**:
   - トランザクション全体を自動ロールバックし、部分登録によるデータ不整合を完全に防止します。

---

## 🔗 関連コマンド

* [`Db_Open`](./Db_Open.Md)
* [`Db_InsertRow`](./Db_InsertRow.Md)
* [`Db_SelectToRange`](./Db_SelectToRange.Md)
* [`Db_Close`](./Db_Close.Md)