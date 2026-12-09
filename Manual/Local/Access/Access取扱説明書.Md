# Access（Microsoft Access（.accdb / .mdb）連携）アドイン取扱説明書

👉 [← DBAddIn_Access 製品トップに戻る](https://github.com/Monaca-App/DBAddIn_Access)  
👉 [← プロパティ設定画面取扱説明書（共通）](../../プロパティ設定画面取扱説明書.Md) ／ [← マクロスクリプト取扱説明書（共通）](../../マクロスクリプト取扱説明書.Md)

---

本書は、 **DBAddIn_Access** （`DbAnalysis.Access.dll`：Microsoft Access（.accdb / .mdb）連携アドイン）の **取扱説明書 兼 機能解説書** です。接続プロファイルの設定ポイント、DB 固有の方言・型対応、および共通 15 コマンドの利用方法をまとめています。

* **必須拡張ライセンス**: **`DBAddIn_Access.License`** （実装フェーズ：**Phase 2**、未配置時は 10 分間試用モード対応）
* **使用プロバイダ**: `System.Data.OleDb（ACE）`

---

## 目次

- [1. 機能概要と特長](#1-機能概要と特長)
- [2. 接続プロファイル設定のポイントと画面操作](#2-接続プロファイル設定のポイントと画面操作)
- [3. 共通 15 コマンドの対応とリファレンス](#3-共通-15-コマンドの対応とリファレンス)

---

## 1. 機能概要と特長

* **固有機能・方言吸収**: 既存 `.accdb` / `.mdb` 資産連携・将来の基幹 RDB 移行と同一シーケンス互換
* **本体共通機能の完全継承**: Windows DPAPI 暗号化プロファイル（Excel シート平文パスワード禁止）、パラメータ化クエリ強制、Read-Only ガード、SHA-256 監査ハッシュ、および LAN 断絶時のDPAPI 暗号化オフライン退避キュー（`offline_queue.dat`、Store & Forward）をすべて利用できます。

---

## 2. 接続プロファイル設定のポイントと画面操作

![接続プロファイル管理画面イメージ](./images/db_properties_profile.svg)

| 確認項目 | 説明 | 設定の目安 |
| :--- | :--- | :--- |
| **接続プロファイル名** | Excel シート（`Db_Open`）から参照する識別名 | 現場・用途が分かる英数字名（例：`Prod_QC`）を設定します。 |
| **認証情報（DPAPI 保護）** | ユーザー名・パスワード／トークン | 保存時に Windows DPAPI でローカル暗号化され、`.xlsx` へは一切出力されません。 |
| **Read-Only / 退避キュー** | 誤更新防止・LAN 断絶対策 | マスタ参照専用は Read-Only ON、検査実績登録はオフライン退避 ON を推奨します。 |
| **アドオン・ライセンス確認** | 導入済み DLL とライセンス認証状態 | 必要に応じて ![アドオン管理画面](./images/db_addon_manager.svg) にて正規有効／10 分試用状態を確認します。 |


### [ACCESS] 拡張専用タブ画面（IDbProviderUiExtension 動的提供）

![Access 拡張専用タブ画面イメージ](./images/db_ext_access.svg)

| 配置エリア | 項目・ボタン名 | 種別 | 操作・設定内容 |
| :--- | :--- | :--- | :--- |
| **拡張プロバイダ固有情報** | **表示名 / プロバイダ ID / ライセンス / 識別子クォート例** | 表示エリア | 導入済み拡張 DLL の識別情報・ライセンスファイル名・方言固有クォート記号を確認できます。 |
| **SQL 方言アダプタ出力プレビュー** | **LIMIT / UPSERT 出力例** | 表示エリア | 当該 DB 拡張が生成する方言変換 SQL の実例をリアルタイム確認できます。 |
| **ワーカー設定（拡張固有）** | **ワーカーアーキテクチャ** | ドロップダウン | `Auto`（自動判定） / `X86`（32bit ワーカー強制） / `X64`（64bit ワーカー強制）を選択します。 |
| **下部フッタ** | **保存して閉じる / キャンセル** | ボタン | 変更内容を確定保存して閉じるか、変更前の設定を保持したまま破棄します。 |

1. メイン画面の **[ファイル(F)]** ➔ **[プロパティ設定（DPAPI・監査・アドオン管理）...]** から接続プロファイル管理タブを開きます。
2. DB 種別で **Access** を選択し、接続情報を入力します：Excel と同一ビット数の Microsoft Access Database Engine（ACE）を導入し、`.accdb` / `.mdb` パスを指定します。
3. **[接続テスト]** ボタンで疎通確認（応答時間・サーババージョン表示）を行い、プロファイル名（例：`Prod_Access`）で保存します。

---

## 3. 共通 15 コマンドの対応とリファレンス

本アドオンは DBAddIn 共通の全 15 コマンドに完全対応しています。各コマンドの構文・引数・記述例は個別リファレンスをご参照ください。

* **接続・トランザクション**: [Db_Open](../../Commands/Db_Open.Md) / [Db_Close](../../Commands/Db_Close.Md) / [Db_Begin](../../Commands/Db_Begin.Md) / [Db_Commit](../../Commands/Db_Commit.Md) / [Db_Rollback](../../Commands/Db_Rollback.Md)
* **ノーコード登録・参照**: [Db_Lookup](../../Commands/Db_Lookup.Md) / [Db_InsertRow](../../Commands/Db_InsertRow.Md) / [Db_Upsert](../../Commands/Db_Upsert.Md)
* **抽出・統計・SQL**: [Db_SelectToRange](../../Commands/Db_SelectToRange.Md) / [Db_Query](../../Commands/Db_Query.Md) / [Db_Execute](../../Commands/Db_Execute.Md) / [Db_Scalar](../../Commands/Db_Scalar.Md) / [Db_NativeSql](../../Commands/Db_NativeSql.Md)
* **BLOB・退避同期**: [Db_InsertBlob](../../Commands/Db_InsertBlob.Md) / [Db_SyncQueue](../../Commands/Db_SyncQueue.Md)
