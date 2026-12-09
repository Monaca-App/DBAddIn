# コマンドリファレンス：Db_Begin

👉 [← マクロスクリプト取扱説明書に戻る](../マクロスクリプト取扱説明書.Md)

## 概要

**Db_Begin** は、DBAddIn 共通基盤（`DbAnalysis.Core.dll`）が提供するデータベース制御コマンドです。指定セッションでデータベーストランザクションを開始します。

> 💡 **補足**  
> 本コマンドは DPAPI 保護プロファイルおよびパラメータ化 SQL を前提として動作し、結果セルへ `TX_BEGIN` を返却します。

---

## 💡 書式・パラメータ仕様

### コマンド構文

```csv
,SEQUENCE, 020, Db_Begin, "default", "ReadCommitted"
```

### パラメータ（引数）一覧

| 引数位置 | 引数名 | 説明 | 指定方法 / 有効な入力値 |
| :--- | :--- | :--- | :--- |
| 引数1 | `Param1` | セッション別名（任意） | 固定値または `$PARAMキー$` 動的置換対応 |
| 引数2 | `Param2` | 分離レベル（任意） | 固定値または `$PARAMキー$` 動的置換対応 |

* **結果セル戻り値**: `TX_BEGIN`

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

※付属サンプル `Sample/DB_All14Commands_Sample.csv` 収録の定義です。

```csv
; [3/14] Db_Begin : トランザクション開始
COMMAND, "Cmd_Db_Begin", "RESULT"
,PARAM, SESSION, Text, "セッション別名", "default"
,PARAM, ISOLATION, List, "分離レベル", "ReadCommitted", "ReadUncommitted", "RepeatableRead", "Serializable", "Snapshot"
,PARAM, RESULT, Work, "実行結果", ""
,SEQUENCE, 010, Db_Begin, "$SESSION$", "$ISOLATION$"
,SEQUENCE, 020, Exit, "$RESULT$", 0
```

#### サンプル内パラメータ説明

* **`SESSION`** （`Text`／セッション別名／既定値: `default`）: 操作対象とする DB 接続のセッション別名を指定します（複数 DB 同時接続時に識別）。
* **`ISOLATION`** （`List`／分離レベル／既定値: `ReadCommitted`／選択肢: `ReadCommitted` / `ReadUncommitted` / `RepeatableRead` / `Serializable` / `Snapshot`）: トランザクションの分離レベルをリストから選択します。
  * **`ReadCommitted`** （既定・推奨）: 他トランザクションが確定（`COMMIT`）済みのデータのみを読み取ります。未確定データの誤読（ダーティリード）を防ぎ、性能と整合性のバランスが最も良い標準設定です。
  * **`ReadUncommitted`**: 他トランザクションの未確定データも読み取ります。ロック待ちが少なく高速ですが、後からロールバックされる不確定値を読む可能性があるため、厳密な検査記録には非推奨です。
  * **`RepeatableRead`**: 同一トランザクション内で同じ行を何度読み取っても常に同じ値になることを保証します。処理途中で他から値が書き換わるのを防ぎたい照合・集計に適しています。
  * **`Serializable`**: 複数トランザクションを 1 つずつ順番に実行したのと同じ結果になる最も厳格な分離レベルです。整合性は最高ですが、ロック競合や待機が発生しやすくなります。
  * **`Snapshot`**: トランザクション開始時点の静止スナップショットを参照します。読み取りと書き込みが互いにブロックし合いにくく、同時アクセスが多い環境で有効です（※接続先 DB 側の対応が必要です）。
* **`RESULT`** （`Work`／実行結果）: コマンドの実行結果（`TX_BEGIN`・件数・取得値・`QUEUED:<id>` 等）を格納するワーク変数です。

### 実行時の挙動・変数変化

* **実行前の状態**: 対象プロファイルが `DPAPI` 形式で登録済みであり、セッションまたはオフライン退避キューが利用可能な状態。
* **実行後の状態**: パラメータ化クエリまたはセッション制御が完了し、結果セルへ `TX_BEGIN` が格納されます。

---

## 🔄 動作フロー（シーケンス図）

```mermaid
sequenceDiagram
    autonumber
    participant Engine as "シーケンス実行エンジン"
    participant Cmd as "Db_Begin コマンド"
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

本コマンドが依存するコアエンジンおよびセキュリティガードは 自動回帰テストスイート（DBAddIn 検証テスト）によって自動検証されます。

### テスト実行前提条件

* **実行トリガー**: `DB.Tests.exe` による自動回帰テストスイート実行
* **有効化条件**: 一時ディレクトリ上で完結し、外部実 DB サーバ不要で実行可能であること
* **検証結果出力**: 標準出力へ `ALL_DBADDIN_TESTS_PASSED=5` を出力し、異常時は `Trace.TraceError` および非 0 終了コードを記録

### テストケース一覧

| No | テストカテゴリ | テスト条件（入力値） | 期待される結果（出力値） | 検証の目的 / 観点 |
| :---: | :--- | :--- | :--- | :--- |
| **1** | 正常系 | 正規パラメータおよび有効プロファイルで `Db_Begin` の対象処理を実行 | `TX_BEGIN` の正常応答を返却 | 正常系基本動作および方言変換の検証 |
| **2** | 異常系 | Read-Only ガード違反・不正識別子・通信断条件を入力 | 事前遮断または退避キュー隔離されクラッシュしないこと | セキュリティ防御およびデータ保全性の検証 |
