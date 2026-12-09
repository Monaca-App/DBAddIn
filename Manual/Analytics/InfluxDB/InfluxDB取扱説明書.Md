# InfluxDB（InfluxDB 時系列ロギング連携）アドイン取扱説明書

👉 [← DBAddIn_InfluxDB 製品トップに戻る](https://github.com/Monaca-App/DBAddIn_InfluxDB)  
👉 [← プロパティ設定画面取扱説明書（共通）](../../プロパティ設定画面取扱説明書.Md) ／ [← マクロスクリプト取扱説明書（共通）](../../マクロスクリプト取扱説明書.Md)

---

本書は、 **DBAddIn_InfluxDB** （`DbAnalysis.InfluxDB.dll`：InfluxDB 時系列ロギング連携アドイン）の **取扱説明書 兼 機能解説書** です。接続プロファイルの設定ポイント、DB 固有の方言・型対応、および共通 15 コマンドの利用方法をまとめています。

* **必須拡張ライセンス**: **`DBAddIn_InfluxDB.License`** （実装フェーズ：**Phase 3**、未配置時は 10 分間試用モード対応）
* **使用プロバイダ**: `HTTP / REST（Line Protocol / Flux）`

---

## 目次

- [1. 機能概要と特長](#1-機能概要と特長)
- [2. 接続プロファイル設定のポイントと画面操作](#2-接続プロファイル設定のポイントと画面操作)
- [3. 共通 15 コマンドの対応とリファレンス](#3-共通-15-コマンドの対応とリファレンス)

---

## 1. 機能概要と特長

* **固有機能・方言吸収**: 長時間時系列データの高速書込・Grafana 可視化連携・退避キューによる欠損ゼロ保証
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


### [INFLUXDB] 拡張専用タブ画面（IDbProviderUiExtension 動的提供）

![InfluxDB 拡張専用タブ画面イメージ](./images/db_ext_influxdb.svg)

| 配置エリア | 項目・ボタン名 | 種別 | 操作・設定内容 |
| :--- | :--- | :--- | :--- |
| **拡張プロバイダ固有情報** | **表示名 / プロバイダ ID / ライセンス / 識別子クォート例** | 表示エリア | 導入済み拡張 DLL の識別情報・ライセンスファイル名・方言固有クォート記号を確認できます。 |
| **SQL 方言アダプタ出力プレビュー** | **LIMIT / UPSERT 出力例** | 表示エリア | 当該 DB 拡張が生成する方言変換 SQL の実例をリアルタイム確認できます。 |
| **下部フッタ** | **保存して閉じる / キャンセル** | ボタン | 変更内容を確定保存して閉じるか、変更前の設定を保持したまま破棄します。 |

1. メイン画面の **[ファイル(F)]** ➔ **[プロパティ設定（DPAPI・監査・アドオン管理）...]** から接続プロファイル管理タブを開きます。
2. DB 種別で **InfluxDB** を選択し、接続情報を入力します：エンドポイント URL（例：`http://127.0.0.1:8086`）・Org・Bucket・DPAPI 保護 API トークンを設定します。
3. **[接続テスト]** ボタンで疎通確認（応答時間・サーババージョン表示）を行い、プロファイル名（例：`Prod_InfluxDB`）で保存します。

---

## 3. 共通 15 コマンドの対応とリファレンス

本アドオンは時系列データベース（InfluxDB）の特性上、DBAddIn 共通 15 コマンドのうち **`Db_Begin` / `Db_Commit` / `Db_Rollback`（トランザクション）および `Db_InsertBlob`（BLOB 登録）の 4 コマンドは非対応** です。これらを除く **11 コマンドに対応** しています（`Db_InsertRow` / `Db_Upsert` は Line Protocol 送信、`Db_Query` / `Db_SelectToRange` / `Db_Scalar` は Flux クエリとして実行）。各コマンドの構文・引数・記述例は個別リファレンスをご参照ください。

* **接続（対応）**: [Db_Open](../../Commands/Db_Open.Md) / [Db_Close](../../Commands/Db_Close.Md)
* **トランザクション（非対応）**: [Db_Begin](../../Commands/Db_Begin.Md) / [Db_Commit](../../Commands/Db_Commit.Md) / [Db_Rollback](../../Commands/Db_Rollback.Md) ※時系列 DB のため非対応
* **ノーコード登録・参照（対応）**: [Db_Lookup](../../Commands/Db_Lookup.Md) / [Db_InsertRow](../../Commands/Db_InsertRow.Md) / [Db_Upsert](../../Commands/Db_Upsert.Md)
* **抽出・統計・SQL／Flux（対応）**: [Db_SelectToRange](../../Commands/Db_SelectToRange.Md) / [Db_Query](../../Commands/Db_Query.Md) / [Db_Execute](../../Commands/Db_Execute.Md) / [Db_Scalar](../../Commands/Db_Scalar.Md) / [Db_NativeSql](../../Commands/Db_NativeSql.Md)
* **退避同期（対応）／BLOB（非対応）**: [Db_SyncQueue](../../Commands/Db_SyncQueue.Md)（対応） ／ [Db_InsertBlob](../../Commands/Db_InsertBlob.Md)（※時系列 DB のため非対応）
