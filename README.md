# ログ調査ツール (Invoke-LogAnalysis.ps1)

`logs_today.zip` に含まれるアプリケーションログとミドルウェア (JBoss EAP) ログを解析し、
エラー・警告のレポート、発生件数グラフ、SQL クエリ一覧を Excel ブック (.xlsx) に出力する PowerShell スクリプトです。

- Windows 11 標準の Windows PowerShell 5.1 で動作します (PowerShell 7 でも可)。
- Excel 本体や追加モジュールのインストールは不要です (xlsx を直接生成します)。
- zip は展開せずに読み込みます。`.gz` で圧縮されたログもそのまま解析します。

## 使い方

```powershell
# カレントフォルダーの logs_today.zip を全コンテナ・全サービス対象で解析
.\Invoke-LogAnalysis.ps1

# フロントコンテナの inter-api と intra-api のみ
.\Invoke-LogAnalysis.ps1 -ZipPath D:\work\logs_today.zip -Container front -Service inter-api,intra-api

# バックコンテナの sf-api を 1 分粒度のグラフで出力
.\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -BucketMinutes 1 -OutputPath .\sf-api_back.xlsx
```

スクリプトの実行が実行ポリシーで禁止されている場合は、次のように起動してください。

```powershell
powershell -ExecutionPolicy Bypass -File .\Invoke-LogAnalysis.ps1 -Container front -Service inter-api,intra-api
```

### パラメーター

| パラメーター | 既定値 | 説明 |
|---|---|---|
| `-ZipPath` | `.\logs_today.zip` | 解析対象の zip アーカイブ |
| `-Container` | `all` | 出力対象コンテナ。`front` / `back` / `all` (複数指定可) |
| `-Service` | `all` | 出力対象 ECS サービス。`inter-api` / `intra-api` / `intra-web` / `sf-api` / `all` (複数指定可) |
| `-OutputPath` | zip と同じフォルダーの `LogReport_yyyyMMdd_HHmmss.xlsx` | 出力する xlsx のパス |
| `-BucketMinutes` | `0` (自動) | グラフの集計粒度 (分)。自動の場合はログ期間から 1 分～1 日の範囲で決定 |
| `-MaxDetailRows` | `50000` | エラー一覧／警告一覧の各シートに出力する最大行数 |
| `-MaxSqlRows` | `100000` | SQL一覧シートに出力する最大行数 |
| `-LogEncoding` | `utf-8` | ログファイルの文字コード (例: `shift_jis`) |

上限を超えた分は一覧シートからは省略されますが、分析シート・グラフ・件数には全件が反映されます。

## 対象とする zip の構造

```
logs_today.zip
├─ front/logs/<ECSサービス>/<ログファイル>                         … アプリケーションログ
├─ front/logs/<ECSサービス>/mid/<ECSタスクID>/<ログファイル>       … ミドルウェアログ
├─ front/logs/<ECSサービス>/mid/current/<ログファイル>             … ミドルウェアログ
└─ back/logs/…                                                     … (front と同じ構造)
```

zip の直下に 1 階層フォルダーが挟まっている場合 (`logs_today/front/logs/...`) も認識します。

## 出力される Excel ブック

| シート | 内容 |
|---|---|
| サマリー | 解析条件、コンテナ×ECS サービス別の発生件数、原因分類別件数 |
| グラフ | エラー／警告の発生件数グラフ (時間帯別の推移・ECS サービス別)。AP/MW × エラー/警告の 4 区分 |
| AP_エラー分析 / AP_警告分析 | アプリケーションログ: 同種メッセージごとの件数、初回・最終発生時刻、最多発生時間帯、考えられる原因、推奨対応 |
| AP_エラー一覧 / AP_警告一覧 | アプリケーションログ: 発生 1 件ごとの時刻、ファイル・行番号、内容、例外クラス、考えられる原因 (時刻順) |
| MW_エラー分析 / MW_警告分析 | ミドルウェアログ: 同上 |
| MW_エラー一覧 / MW_警告一覧 | ミドルウェアログ: 同上 (ECS タスクID 列付き) |
| SQL一覧 | ログに出力された SQL クエリの一覧 (出力時刻、コンテナ、サービス、タスクID、ファイル、行番号) |
| SQL集計 | 同一 SQL (リテラル値を `?` に置換) ごとの出力回数、初回・最終出力時刻 |
| グラフデータ | グラフの元データ |
| 対象ファイル | 解析したログファイルの一覧 (行数、期間、件数) |

書式は Meiryo UI、文字色 `#333333`、アクセント (見出し・タイトル) `#1A2B4C`、警告・注意 `#800020` のモノトーン基調です。
一覧系のシートには見出し行の固定、オートフィルター、印刷タイトルを設定しています。

## 解析の仕様

- **エントリの認識**: 行頭のタイムスタンプ (`2026-11-11 10:00:00,123`、`2026/11/11 10:00:00.123`、ISO 8601、`11-Nov-2026 10:00:00.123`、時刻のみ `10:00:00,123`) を 1 件の先頭とし、
  続くタイムスタンプなしの行 (スタックトレース等) は同じ 1 件として扱います。1 行 1 件の JSON 形式ログにも対応します。
  時刻のみのログは、ファイル名に含まれる日付、なければ zip エントリの更新日を日付として補います。
- **レベル**: `ERROR` / `FATAL` / `SEVERE` をエラー、`WARN` / `WARNING` を警告として集計します。
- **考えられる原因**: メッセージ・例外クラス・`Caused by` を定義済みパターン (DB 接続プール枯渇、タイムアウト、デッドロック、OutOfMemoryError、
  JBoss EAP のメッセージ ID、Salesforce API エラーなど) と照合して推定します。確定には前後のログとあわせた確認が必要です。
  パターンはスクリプト内の `$CauseRuleDefs` に追記できます (上から順に評価し、最初に一致したものを採用)。
- **SQL**: Hibernate (`org.hibernate.SQL`、`Hibernate:`)、MyBatis (`==>  Preparing:`)、`jboss.jdbc.spy`、および一般的な
  `SELECT … FROM` / `INSERT INTO` / `UPDATE … SET` / `DELETE FROM` / `MERGE INTO` / `{call …}` を、アプリケーションログとミドルウェアログの両方から抽出します。
  複数行に整形された SQL は 1 行にまとめて出力します。バインドパラメーターの値は SQL と紐付けていません。
- アクセスログなどタイムスタンプで始まらない形式のファイルは、「対象ファイル」シートの備考にその旨を表示し、集計対象外とします。

## 注意事項

- スクリプトファイルは UTF-8 (BOM 付き) です。編集する場合は BOM 付きのまま保存してください (BOM がないと Windows PowerShell 5.1 で日本語が文字化けします)。
