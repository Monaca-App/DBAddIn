# コマンドリファレンス：Db_Lookup

👉 [← マクロスクリプト取扱説明書に戻る](../マクロスクリプト取扱説明書.Md)

## 概要

**Db_Lookup** は、DBAddIn 共通基盤（`DbAnalysis.Core.dll`）が提供するデータベース制御コマンドです。規格マスタ等から条件に一致する 1 行を取得し、指定開始セルから横方向へ自動展開します。

> 💡 **補足**  
> 本コマンドは DPAPI 保護プロファイルおよびパラメータ化 SQL を前提として動作し、結果セルへ `OK:1 / NOT_FOUND` を返却します。

---

## 💡 書式・パラメータ仕様

### コマンド構文

```csv
,SEQUENCE, 030, Db_Lookup, "spec_master", "part_no=@p1", "$PART_NO$", "upper_limit,lower_limit", "C5"
```

### パラメータ（引数）一覧

| 引数位置 | 引数名 | 説明 | 指定方法 / 有効な入力値 |
| :--- | :--- | :--- | :--- |
| 引数1 | `Param1` | テーブル名 | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数2 | `Param2` | 検索キー式 | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数3 | `Param3` | 検索値 | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数4 | `Param4` | 取得カラム一覧 | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数5 | `Param5` | 出力先開始セル | 固定値または `$PARAMキー$` 動的置換対応 |

* **結果セル戻り値**: `OK:1 / NOT_FOUND`

---

## 🔄 特殊置換規約・分岐規約の適用

本コマンドの引数における特殊記法および解釈ルールです。
* **動的置換（`$`）**: 引数内で `$PARAMキー$` のように記述すると、実行時に変数プール（PARAM）の値へ動的置換され、SQL パラメータ（`DbParameter`）として安全にバインドされます。（適用可能な引数: 全引数対応）
* **ジャンプ先指定（`#`）**: 非適用（結果判定に基づく分岐は後続の `Judge` / `Excel_Judge` コマンドで実施します）。
* **共通コマンド指定（`@`）**: 非適用（アドイン専用コマンドとして直接呼び出します）。
* **カンマのエスケープ**: 引数文字列自体にカンマを含める場合は、必ず `","` と二重引用符で囲んで記述します。
* **エイリアス（別名）**: なし

---

## 💡 動作例（正しい構文での記述例）

### スクリプト記述例

※付属サンプル `Apr/DB/DBAddIn/Sample/DB_All14Commands_Sample.csv` 収録の定義です。

```csv
; [6/14] Db_Lookup : 規格マスタ等から条件一致の 1 行を取得し指定セルへ横展開
COMMAND, "Cmd_Db_Lookup", "RESULT"
,PARAM, TABLE, Text, "参照テーブル名", "spec_master"
,PARAM, KEY_COL, Text, "検索キーカラム名", "part_no"
,PARAM, KEY_VAL, Text, "検索キー値", "PN-1001"
,PARAM, COLS, Text, "取得カラム一覧 (カンマ区切り)", "lower_limit,upper_limit"
,PARAM, OUT_CELL, Text, "出力先開始セル", "B38"
,PARAM, RESULT, Work, "実行結果", ""
,SEQUENCE, 010, Db_Lookup, "$TABLE$", "$KEY_COL$=@p1", "$KEY_VAL$", "$COLS$", "$OUT_CELL$"
,SEQUENCE, 020, Exit, "$RESULT$", 0
```

#### サンプル内パラメータ説明

* **`TABLE`** （`Text`／参照テーブル名／既定値: `spec_master`）: 操作対象とするテーブル名を指定します。
* **`KEY_COL`** （`Text`／検索キーカラム名／既定値: `part_no`）: 検索・絞り込み・更新・紐づけの条件に使用するキーカラム名を指定します。
* **`KEY_VAL`** （`Text`／検索キー値／既定値: `PN-1001`）: 条件キーカラムと照合する検索・対象値を指定します（パラメータ化 `@p1` / `@p2` として安全にバインド）。
* **`COLS`** （`Text`／取得カラム一覧 (カンマ区切り)／既定値: `lower_limit,upper_limit`）: 取得するカラム名をカンマ区切り（または `*`）で指定します。
* **`OUT_CELL`** （`Text`／出力先開始セル／既定値: `B38`）: 取得結果を展開する Excel シートの開始セル番地を指定します。
* **`RESULT`** （`Work`／実行結果）: コマンドの実行結果（`OK`・件数・取得値・`QUEUED:<id>` 等）を格納するワーク変数です。

### 実行時の挙動・変数変化

* **実行前の状態**: 対象プロファイルが `DPAPI` 形式で登録済みであり、セッションまたはオフライン退避キューが利用可能な状態。
* **実行後の状態**: パラメータ化クエリまたはセッション制御が完了し、結果セルへ `OK:1 / NOT_FOUND` が格納されます。

---

## 🔄 動作フロー（シーケンス図）

```mermaid
sequenceDiagram
    autonumber
    participant Engine as "シーケンス実行エンジン"
    participant Cmd as "Db_Lookup コマンド"
    participant Core as "DbAnalysis.Core / Adapter"
    participant DB as "接続先データベース"

    Engine->>Cmd: 実行指示(引数)
    activate Cmd
    Cmd->>Cmd: 識別子検証・Read-Only ガード判定
    Cmd->>Core: パラメータ化要求発行
    activate Core
    Core->>DB: クエリ / セッション操作送信
    alt 正常完了
        DB-->>Core: 実行結果返却
        Core-->>Cmd: 成功データ
        Cmd-->>Engine: 結果セル出力 (OK)
    else 通信断・制約違反・ガード遮断
        DB-->>Core: 例外 / タイムアウト
        Core->>Core: ErrorLogger 記録 / 必要に応じ Store & Forward 退避
        Core-->>Cmd: エラーまたは QUEUED 応答
        Cmd-->>Engine: 安全停止 / エラー戻り値返却
    end
    deactivate Core
    deactivate Cmd
```

---

## 🚫 エラーハンドリング・安全設計（仕様制限）

1. **Read-Only ガード違反・不正識別子・SQL インジェクション検知**:
   - `DbCommandEngine.ValidateIdentifier` および `EnforceReadOnlyGuard` が実行前に遮断し、`ErrorLogger.LogCritical` へ記録した上で安全にエラーを返却します。
2. **データベース未接続・ネットワーク断絶・タイムアウト**:
   - 未接続時は `ERR:` 戻り値で安全停止し、オフライン退避キュー有効な更新系操作では `OfflineStoreForwardQueue` へ永続退避（`QUEUED:<id>`）してデータ欠損を防止します。

---

## 🧪 ユニットテスト仕様

本コマンドが依存するコアエンジンおよびセキュリティガードは `Apr/DB/DB.Tests`（`DB.Tests.exe`）によって自動検証されます。

### テスト実行前提条件

* **実行トリガー**: `DB.Tests.exe` による自動回帰テストスイート実行
* **有効化条件**: 一時ディレクトリ上で完結し、外部実 DB サーバ不要で実行可能であること
* **検証結果出力**: 標準出力へ `ALL_DBADDIN_TESTS_PASSED=4` を出力し、異常時は `Trace.TraceError` および非 0 終了コードを記録

### テストケース一覧

| No | テストカテゴリ | テスト条件（入力値） | 期待される結果（出力値） | 検証の目的 / 観点 |
| :---: | :--- | :--- | :--- | :--- |
| **1** | 正常系 | 正規パラメータおよび有効プロファイルで `Db_Lookup` の対象処理を実行 | `OK:1 / NOT_FOUND` の正常応答を返却 | 正常系基本動作および方言変換の検証 |
| **2** | 異常系 | Read-Only ガード違反・不正識別子・通信断条件を入力 | 事前遮断または退避キュー隔離されクラッシュしないこと | セキュリティ防御およびデータ保全性の検証 |
