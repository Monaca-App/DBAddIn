<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn - Excel データベース連携・トレーサビリティアドイン

👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-VSTO%20Add--In%20%2B%20DB%20Addons-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn** は、製造・検査・研究開発現場において **「品番別の規格上限・下限マスタ取得 ➔ 計測器・PLC・カメラによる自動検査 ➔ 測定値・合否・波形・エビデンス画像のトレーサビリティ DB 自動登録 ➔ 過去ロット統計抽出」** を、VBA マクロを一切書かずに安全な標準 `.xlsx` シートから一気通貫で実現する Excel VSTO アドイン兼スタンドアロンツール（`DB.exe`）です。

[TermAddIn](https://github.com/Monaca-App/TermAddIn) と完全同一の **本体基盤 ＋ DB 別独立アドオン（選択購入型）** アーキテクチャを採用しており、共通の 15 コマンド・Windows DPAPI 暗号化プロファイル・Read-Only ガード・監査 SHA-256 ハッシュ・LAN 断絶時の DPAPI 暗号化 XML 自動退避キュー（Store & Forward）を本体基盤へ集約した上で、現場で利用するデータベースのアドオンだけを選択導入できます。

> [!NOTE]
> **公開ステータスおよび詳細マニュアルのご案内**  
> 本製品は **Active (v0.9.7)** 製品です。各種取扱説明書は **[データベース操作基本](./Manual/データベース操作基本.Md)** ・ **[Excelアドイン取扱説明書](./Manual/Excelアドイン取扱説明書.Md)** ・ **[メイン画面取扱説明書](./Manual/メイン画面取扱説明書.Md)** ・ **[プロパティ設定画面取扱説明書](./Manual/プロパティ設定画面取扱説明書.Md)** ・ **[コマンド編集画面取扱説明書](./Manual/コマンド編集画面取扱説明書.Md)** ・ **[マクロスクリプト取扱説明書](./Manual/マクロスクリプト取扱説明書.Md)** を、システム設計の詳細は **DBAddIn設計仕様書.md** をご参照ください。

> [!IMPORTANT]
> ### 💡 本アドイン最大の設計思想・特長
> **「VBA マクロ不要・平文パスワードゼロ・LAN 断絶でもラインを止めない高信頼トレーサビリティ基盤」**
>
> * **標準 `.xlsx` 形式のまま完全動作**: ActiveX ボタンはアドイン側から動的バインドされるため、マクロ有効ブック（`.xlsm`）への変換やセキュリティ警告の心配なく安全に運用・共有できます。
> * **3 重の安全ガード機構**: 認証情報は Windows DPAPI でローカル暗号化保存（Excel シートにはプロファイル名のみ記述）、全 SQL はパラメータ化クエリ強制（SQL インジェクション根絶）、さらにプロファイル単位の Read-Only ガードと SHA-256 監査証跡ハッシュに対応します。
> * **オフライン耐性（Store & Forward 退避キュー）**: 工場 LAN 瞬断時は DPAPI 暗号化 XML ファイル（`%APPDATA%\MonacaApp\DBAddIn\offline_queue.dat`）へ自動退避してライン停止を回避し、復旧後に冪等キー付きで自動再送（重複登録ゼロ）します。

```mermaid
flowchart TD
    Excel["Microsoft Excel (.xlsx) — シーケンスシート・規格セル・結果セル"]
    Excel --> Core["DBAddIn 本体基盤 (全15コマンド / DPAPI認証 / Read-Only / 退避キュー)"]
    Core --> Loader["DB別 動的プラグインローダー (選択導入・個別ライセンス検証)"]

    Loader --> A1["DBAddIn_SQLite (ローカル単体・WAL)"]
    Loader --> A2["DBAddIn_SqlServer (SQL Server / Express / LocalDB)"]
    Loader --> A3["DBAddIn_PostgreSQL (PostgreSQL / TimescaleDB)"]
    Loader --> A4["DBAddIn_ODBC (IBM Db2 / SAP HANA / 汎用ODBC)"]
    Loader --> A5["DBAddIn_MySQL / Oracle / Access (Phase 2)"]
    Loader --> A6["DBAddIn_DuckDB / InfluxDB (Phase 3)"]
```

---

## ✨ 主な機能・特徴

### 1. 選択購入・軽量導入できる DB 別独立アドオン構成（全 9 種）
* 利用するデータベース（例：SQLite のみ、SQL Server のみ、PostgreSQL のみ）のアドオンだけを導入でき、不要な DB ドライバの混在やバージョン衝突を完全に回避します。
* `TermAddIn` とのシーケンス統合配置にも対応し、同一シート内で計測器・PLC 制御と DB 読み書きを 1 ボタンで混在実行できます。

### 2. SQL 不要のノーコード登録・参照から拡張特化ダイレクト SQL まで全 15 コマンド
* `Db_Lookup`（規格マスタ取得）、`Db_InsertRow`（1 行ノーコード登録）、`Db_Upsert`（シリアル／ロット番号キーでの登録・更新）、`Db_SelectToRange`（過去ロットの 2 次元配列一括展開）、`Db_InsertBlob`（オシロ波形・エビデンス画像・PDF のバイナリ保存）を完備しています。

### 3. セキュリティ絶対原則（DPAPI 暗号化・パラメータ化強制・Read-Only・監査ハッシュ）
* Excel ブック（`.xlsx`）へ DB パスワードを平文記載させない設計により、検査シートを社内配布しても認証情報が漏洩しません。
* オプションの監査ハッシュを有効化すると、記録時刻・PC 名・OS ユーザー名・全カラム値から算出した SHA-256 ハッシュを自動付与でき、ISO 9001 / IATF 16949 準拠の改ざん検知要件に対応します。

### 4. ネットワーク断絶時もラインを止めない Store & Forward 退避キュー
* 登録実行時にネットワーク障害やタイムアウトが発生した場合、SQL・パラメータ・一意の `record_uuid` を DPAPI 暗号化 XML 退避キュー（`%APPDATA%\MonacaApp\DBAddIn\offline_queue.dat`）へ自動退避し、結果セルへ `QUEUED:<id>` を返して後続検査を継続できます。
* ネットワーク復旧後は `Db_SyncQueue` またはバックグラウンド再送により順序保証・重複防止付きで本番 DB へ同期されます。

---

## 🗄️ DB 別独立アドオン・ラインナップ（全 9 種）

| グループ | フェーズ | アドオン製品名 | 対象データベース / 接続方式 | 対応ライセンスファイル | 主な用途・特徴 | ページ |
| :---: | :---: | :--- | :--- | :--- | :--- | :---: |
| **Local** | **Phase 1 (MVP)** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | `DBAddIn_SQLite.License` | サーバ不要のローカル単体ロギング、オフライン現場、試用・デモ環境 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Local** | **Phase 1 (MVP)** | **`DBAddIn_ODBC`** | 汎用 ODBC | `DBAddIn_ODBC.License` | IBM Db2 / SAP HANA / Firebird / 社内独自 DB への汎用ブリッジ | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Local** | **Phase 2** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | `DBAddIn_Access.License` | 既存製造現場の Access 資産連携・段階的移行支援 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **RDB** | **Phase 1 (MVP)** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | `DBAddIn_SqlServer.License` | 国内工場標準・Windows AD 統合認証対応の基幹トレーサビリティ連携 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **RDB** | **Phase 1 (MVP)** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | `DBAddIn_PostgreSQL.License` | オープンソース標準 RDB・JSONB 柔軟格納・時系列拡張対応 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **RDB** | **Phase 2** | **`DBAddIn_MySQL`** | MySQL / MariaDB | `DBAddIn_MySQL.License` | 中小製造業・Web 連携・組込み系検査システム向け | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **RDB** | **Phase 2** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体） | `DBAddIn_Oracle.License` | 大手製造業・半導体工場の基幹 MES 連携（Oracle Client 導入不要） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Analytics** | **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB | `DBAddIn_DuckDB.License` | 大量波形・CSV・Parquet ファイルの超高速集計・分析 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Analytics** | **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（Pure C# HTTP/REST：Line Protocol / Flux） | `DBAddIn_InfluxDB.License` | 温度・電圧・振動などの長時間時系列ロギング・Grafana 可視化連携 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

> [!NOTE]
> **正規 DB ドライバ別途導入 ＋ `DbEmulator` ドライバエミュレート方式**:
> 実データベースへ接続する場合は、各ベンダ正規ドライバ（.NET データプロバイダ DLL［GAC または `Drivers\` フォルダ配置］、もしくは正規 ODBC ドライバ）を別途インストールしてください（`SqlServer` は .NET 標準ドライバ、`InfluxDB` は追加ドライバ不要の HTTP/REST 直結）。正規ドライバが未導入の環境でも、`DbEmulator` を起動しておくことで全 9 種の DB ドライバを自動シミュレートして動作確認できます。

---

## 🔌 提供マクロコマンド一覧（全 15 コマンド・全 DB 共通）

| # | コマンド名 | 主な役割・用途 |
| :---: | :--- | :--- |
| 1 | **`Db_Open`** | DPAPI 保護プロファイルを用いて DB 接続を確立（セッション別名指定対応） |
| 2 | **`Db_Close`** | 接続を安全にクローズ・コネクションプールへ返却 |
| 3 | **`Db_Begin`** | トランザクション開始（分離レベル指定対応） |
| 4 | **`Db_Commit`** | トランザクション確定 |
| 5 | **`Db_Rollback`** | トランザクション取り消し |
| 6 | **`Db_InsertRow`** | SQL 不要のノーコード 1 行登録（ヘッダ行＋値範囲から自動パラメータ化 `INSERT`、オフライン退避対応） |
| 7 | **`Db_Upsert`** | シリアル番号・ロット番号等をキーに、存在すれば更新・無ければ新規登録 |
| 8 | **`Db_Lookup`** | 規格マスタ（上限・下限・試験条件）を 1 行取得して指定セルへ展開 |
| 9 | **`Db_SelectToRange`** | 抽出結果を Excel 2 次元配列で高速一括展開（過去ロット一覧・統計表作成） |
| 10 | **`Db_Query`** | 汎用パラメータ化 `SELECT` 実行（ヘッダなし TSV 返却） |
| 11 | **`Db_Execute`** | Read-Only ガード非適用時のみ実行可能なパラメータ化更新 SQL（`INSERT` / `UPDATE` / `DELETE`） |
| 12 | **`Db_Scalar`** | 件数・平均・最大値・最新連番などの単一スカラー値取得 |
| 13 | **`Db_InsertBlob`** | オシロ波形・エビデンス画像・成績書 PDF を DB へバイナリ保存 |
| 14 | **`Db_SyncQueue`** | DPAPI 暗号化 XML 退避キュー（`offline_queue.dat`）に退避された未送信レコードを本番 DB へ冪等キー付き一括再送 |
| 15 | **`Db_NativeSql`** | SQL ベテラン向け：各 DB 拡張固有のネイティブ SQL（`PRAGMA` / `EXPLAIN ANALYZE` / `EXEC` / `read_parquet` 等）を拡張側固有文法チェック＋プロバイダ一致ガード付きで直接送信 |

---

## 🖥️ GUI 画面の構成と操作方法

### 1. メイン画面（スキーマブラウザ・SQL ログ・退避キューモニター）

![DBAddIn メイン画面イメージ](./Manual/images/db_main_gui.svg)

### 2. 接続プロファイル管理・セキュリティ・オフライン退避・アドオン管理

![接続プロファイル管理画面イメージ](./Manual/images/db_properties_profile.svg)

![セキュリティ・監査証跡設定タブイメージ](./Manual/images/db_properties_security.svg)

![オフライン退避設定タブイメージ](./Manual/images/db_properties_offline.svg)

![DB 別独立アドオン・ライセンス管理タブイメージ](./Manual/images/db_addon_manager.svg)

### 3. Excel シーケンス連携・2 次元配列自動展開イメージ

![Excel シーケンスシートおよび過去ロット 2 次元配列自動展開イメージ](./Manual/images/db_excel_sheet.svg)

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須ランタイム** | .NET Framework 4.8 ／ Visual Studio 2010 Tools for Office Runtime (VSTO ランタイム) |
| **認証情報保護** | Windows 標準 DPAPI（`%APPDATA%\MonacaApp\DBAddIn\profiles.xml` に暗号化保存） |
| **試用・オフライン検証** | SQLite アドオン（`:memory:` / ローカル `.db` ファイル即時作成、`Apr/DB/ExtAnalysis/DbAnalysis.SQLite/Sample/` サンプル資材）または `DbEmulator` により外部 DB サーバ不要で即時試用可能 |

---

## 💳 ライセンス体系・試用条件

* **DB 別選択購入型ライセンス**: [TermAddIn](https://github.com/Monaca-App/TermAddIn) と同様、本体基盤は無償同梱とし、利用する DB アドオンごとに個別のライセンスファイル（`DBAddIn_<Db>.License`）を選択導入できる体系を採用しています。
* **10 分間の期間限定試用モード**: ライセンス未配置または無効な状態でも、起動から **10 分間（600 秒）** は全 15 コマンドを動作確認できます（10 分超過後は未保有 DB アドオンのコマンド実行のみスルーし結果セルへ `"NOP"` を転記）。
* **完全なファイル互換性**: 試用環境やノート PC で作成した `.xlsx` シーケンスシートは、ライセンス有りの本番検査 PC へ移行するだけでそのまま制限なく実行できます。
* **価格・決済窓口**: 各 DB アドオンの詳細は本ページおよび各 DB アドオンページをご参照ください。

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **関連製品・コンパニオンツール**: [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) ／ [TermAddIn](https://github.com/Monaca-App/TermAddIn) ／ [VisionAddIn](https://github.com/Monaca-App/VisionAddIn) ／ [SeqAnalyzer](https://github.com/Monaca-App/SeqAnalyzer)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
