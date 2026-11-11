<#
.SYNOPSIS
    logs_today.zip 内のアプリケーションログ／ミドルウェア(JBoss EAP)ログを解析し、
    エラー・警告のレポートとグラフ、SQL クエリ一覧を Excel(.xlsx) に出力します。

.DESCRIPTION
    zip アーカイブを展開せずに直接読み込み、以下の構造のログを解析します。

      アプリケーションログ : <front|back>/logs/<ECSサービス>/<ログファイル>
      ミドルウェアログ     : <front|back>/logs/<ECSサービス>/mid/<ECSタスクID|current>/<ログファイル>

    出力する Excel ブック(Meiryo UI・モノトーン基調)の構成:
      サマリー / グラフ / AP_エラー分析 / AP_エラー一覧 / AP_警告分析 / AP_警告一覧 /
      MW_エラー分析 / MW_エラー一覧 / MW_警告分析 / MW_警告一覧 / SQL一覧 / SQL集計 /
      グラフデータ / 対象ファイル

    Excel 本体や追加モジュールは不要です(Windows PowerShell 5.1 / PowerShell 7 で動作)。

.PARAMETER ZipPath
    解析対象の zip アーカイブ。既定値は .\logs_today.zip

.PARAMETER Container
    出力対象コンテナ。front / back / all (既定値 all)。複数指定可。

.PARAMETER Service
    出力対象 ECS サービス。inter-api / intra-api / intra-web / sf-api / all (既定値 all)。複数指定可。

.PARAMETER OutputPath
    出力する xlsx のパス。省略時は zip と同じフォルダーに LogReport_yyyyMMdd_HHmmss.xlsx を作成します。

.PARAMETER BucketMinutes
    グラフの集計粒度(分)。0 (既定値) の場合はログ期間から自動決定します。

.PARAMETER MaxDetailRows
    エラー一覧／警告一覧の各シートに出力する最大行数 (既定値 50000)。
    超過分は一覧からは省略されますが、分析シート・グラフ・件数には全件が反映されます。

.PARAMETER MaxSqlRows
    SQL一覧シートに出力する最大行数 (既定値 100000)。

.PARAMETER LogEncoding
    ログファイルの文字コード (既定値 utf-8)。例: shift_jis, euc-jp

.EXAMPLE
    .\Invoke-LogAnalysis.ps1
    カレントフォルダーの logs_today.zip を全コンテナ・全サービス対象で解析します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -ZipPath D:\work\logs_today.zip -Container front -Service inter-api,intra-api
    フロントコンテナの inter-api と intra-api のみを対象にします。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -BucketMinutes 1 -OutputPath .\sf-api_back.xlsx
    バックコンテナの sf-api を 1 分粒度のグラフで出力します。
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$ZipPath = '.\logs_today.zip',

    [string[]]$Container = @('all'),

    [string[]]$Service = @('all'),

    [string]$OutputPath,

    [ValidateRange(0, 1440)]
    [int]$BucketMinutes = 0,

    [ValidateRange(1, 1000000)]
    [int]$MaxDetailRows = 50000,

    [ValidateRange(1, 1000000)]
    [int]$MaxSqlRows = 100000,

    [string]$LogEncoding = 'utf-8'
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

#region ---------- 定数・共通定義 ----------

$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# 配色 (モノトーン基調)
$ColorText   = '333333'   # 文字色: 濃いグレー
$ColorAccent = '1A2B4C'   # アクセント: ミッドナイトネイビー
$ColorAlert  = '800020'   # 警告・注意: バーガンディ
$ColorSeriesFront = '1A2B4C'
$ColorSeriesBack  = '8C8C8C'

$KnownContainers = @('front', 'back')
$ContainerLabel = @{ front = 'フロントコンテナ (front)'; back = 'バックコンテナ (back)' }
$KindLabel = @{ AP = 'アプリケーション'; MW = 'ミドルウェア' }

# レベル → 集計区分
$LevelClass = @{
    FATAL = 'ERROR'; SEVERE = 'ERROR'; ERROR = 'ERROR'; CRITICAL = 'ERROR'
    WARN = 'WARN'; WARNING = 'WARN'
}
$MonthMap = @{ jan = 1; feb = 2; mar = 3; apr = 4; may = 5; jun = 6; jul = 7; aug = 8; sep = 9; oct = 10; nov = 11; dec = 12 }

$MinuteTicks = [long]600000000
$MaxContLinesEvent = 20      # エラー/警告 1 件あたり保持する継続行(スタックトレース)数
$MaxContLinesSql = 200       # 複数行 SQL の最大行数
$MaxCellChars = 32000

#endregion

#region ---------- 正規表現 ----------

$roC  = [System.Text.RegularExpressions.RegexOptions]'Compiled'
$roI  = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase'
$roIC = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, Compiled'
$roIS = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, Singleline, Compiled'
$roM  = [System.Text.RegularExpressions.RegexOptions]'Multiline, Compiled'

$levelTokens = 'FATAL|SEVERE|ERROR|CRITICAL|WARNING|WARN|INFO|DEBUG|TRACE|FINEST|FINER|FINE|CONFIG|NOTICE'

# 行頭タイムスタンプ (先頭にレベルが来る形式にも対応)
#   2026-11-11 10:00:00,123 / 2026/11/11 10:00:00.123 / 2026-11-11T10:00:00.123+09:00
#   11-Nov-2026 10:00:00.123 / 10:00:00,123 (時刻のみ)
$tsFrac = '(?:[.,](?<f>\d{1,9}))?'
$ReTs = New-Object regex((
        '^[\s\[]{0,3}(?:(?<plv>' + $levelTokens + ')\s*\]?:?\s+\[?)?(?:' +
        '(?<y>\d{4})[-/](?<mo>\d{1,2})[-/](?<d>\d{1,2})[T\s](?<h>\d{1,2}):(?<mi>\d{2}):(?<s>\d{2})' + $tsFrac +
        '|(?<d>\d{1,2})[-\s](?<mon>[A-Za-z]{3})[-\s](?<y>\d{4})\s(?<h>\d{1,2}):(?<mi>\d{2}):(?<s>\d{2})' + $tsFrac +
        '|(?<h>\d{2}):(?<mi>\d{2}):(?<s>\d{2})' + $tsFrac + '(?=[\s\]])' +
        ')'), $roC)

$ReLevel = New-Object regex(('(?<![A-Za-z])(?:' + $levelTokens + ')(?![A-Za-z])'), $roC)
# JVM Unified Logging 形式: [2026-11-11T10:00:00.123+0900][warning][gc] ...
$ReLevelLower = New-Object regex('\G\S{0,40}?\[(?<lv>error|warning)\s*\]', $roC)

# JSON 形式ログ
$ReJsonLevel  = New-Object regex('"(?:level|severity|log\.level|levelname|log_level|loglevel)"\s*:\s*"(?<lv>[A-Za-z]+)"', $roIC)
$ReJsonTs     = New-Object regex('"(?:@timestamp|timestamp|time|ts|datetime|date)"\s*:\s*"(?<v>[^"]+)"', $roIC)
$ReJsonMsg    = New-Object regex('"(?:message|msg|log)"\s*:\s*"(?<v>(?:[^"\\]|\\.)*)"', $roIC)
$ReJsonStack  = New-Object regex('"(?:stack_trace|stacktrace|exception|error\.stack_trace|throwable)"\s*:\s*"(?<v>(?:[^"\\]|\\.)*)"', $roIC)
$ReJsonLogger = New-Object regex('"(?:logger_name|logger|loggername|log\.logger)"\s*:\s*"(?<v>[^"]*)"', $roIC)

# ヘッダー行のレベル以降から ロガー / メッセージ を取り出す
$ReHdrJboss   = New-Object regex('^\s*\[(?<lg>[^\]]*)\]\s+\((?<th>[^)]*)\)\s?(?<msg>.*)$', $roC)
$ReHdrSpring  = New-Object regex('^\s*\d+\s+---\s+\[(?<th>[^\]]*)\]\s+(?<lg>\S+)\s*:\s?(?<msg>.*)$', $roC)
$ReHdrLogback = New-Object regex('^[\s\]:|-]*(?:\[(?<th>[^\]]*)\]\s+)?(?<lg>[A-Za-z_][\w$]*(?:\.[\w$]+)+)\s*(?:-|:)\s+(?<msg>.*)$', $roC)
$ReHdrBracket = New-Object regex('^[\s\]:|-]*\[(?<lg>[^\]]*)\]\s*(?:-|:)?\s*(?<msg>.*)$', $roC)

# 例外クラス
$ReException = New-Object regex('(?:[a-z_][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable|Failure|Fault)\b', $roC)
$ReCausedBy  = New-Object regex('^\s*Caused by:\s*(?<ex>[\w.$]+)(?::[ \t]*(?<m>.*))?$', $roM)
$ReStackLine = New-Object regex('^\s*(?:at\s|\.\.\.\s*\d+\s)', $roC)

# メッセージ正規化 (同種メッセージの集約用)
$ReNormUuid = New-Object regex('[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}', $roC)
$ReNormHex  = New-Object regex('\b(?:0x[0-9a-fA-F]+|[0-9a-fA-F]{12,}|(?=[0-9a-fA-F]*\d)(?=[0-9a-fA-F]*[a-fA-F])[0-9a-fA-F]{4,})\b', $roC)
$ReNormNum  = New-Object regex('\d+', $roC)
$ReWs       = New-Object regex('\s+', $roC)

# SQL 抽出
$ReSqlHint = New-Object regex('\b(?:select|insert|update|delete|merge|call)\b|hibernate\.SQL|Preparing:|Hibernate:|jdbc\.s', $roIC)
$ReSqlMarker = New-Object regex('(?:Preparing:|Hibernate:|hibernate\.SQL\]?(?:\s*\([^)\n]*\))?|jdbc\.sql(?:only|timing)\]?(?:\s*\([^)\n]*\))?|\bSQL\s*(?:statement|query)?\s*[:=\[]|\b(?:statement|query)\s*[:=\[])\s*', $roIC)
$sqlKeywords = '(?:select|insert|update|delete|merge|with|create|alter|drop|truncate|call|\{\s*(?:\?\s*=\s*)?call)'
$ReSqlStart = New-Object regex(('\G\s*(?<kw>(?:/\*.*?\*/\s*)?' + $sqlKeywords + '\b)'), $roIS)
$ReSqlGeneric = New-Object regex((
        '(?<![\w.$#-])(?:' +
        'select\s+[^;]{1,4000}?\sfrom\s+[\w."`\[(]' +
        '|select\s+(?:nextval|currval|[\w.]+\.nextval|1\b|now\(\)|current_timestamp|sysdate|version\(\))' +
        '|with\s+[\w"`]+\s+as\s*\(\s*select\s' +
        '|insert\s+into\s+[\w."`\[]+' +
        '|update\s+[\w."`\[\]]+(?:\s+(?:as\s+)?\w+)?\s+set\s+[\w."`\[\]]+\s*=' +
        '|delete\s+from\s+[\w."`\[]+' +
        '|merge\s+into\s+[\w."`\[]+' +
        '|\{\s*(?:\?\s*=\s*)?call\s+[\w.]+' +
        ')'), $roIS)
# 汎用検出した SELECT 文の妥当性確認 (英文中の "select ... from ..." を除外する)
$ReSqlSelectList = New-Object regex('\Gselect\s+(?:distinct\s+|all\s+)?(?<list>.+?)\sfrom\s', $roIS)
$ReSqlListOk = New-Object regex('[*,.()?:"`'']|\bas\s', $roIC)
$ReSqlEnd = New-Object regex('\n\s*(?:at\s+[\w.$]+|Caused by:|\.\.\.\s*\d+\s+more)|\n\s*\n|;\s|;$|\n\s*(?:==>|<==)|\s\{executed in', $roIC)
$ReSqlType = New-Object regex('^(?:/\*.*?\*/\s*)?\{?\s*(?:\?\s*=\s*)?(?<t>[A-Za-z]+)', $roIS)
$ReSqlNormStr = New-Object regex("'(?:[^']|'')*'", $roC)
$ReSqlNormNum = New-Object regex('\b\d+(?:\.\d+)?\b', $roC)
$ReSqlNormIn  = New-Object regex('\(\s*\?(?:\s*,\s*\?)+\s*\)', $roC)

$ReXmlInvalid = New-Object regex('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', $roC)
$ReFileDate   = New-Object regex('(?<!\d)(?<y>20\d{2})[-_.]?(?<m>0[1-9]|1[0-2])[-_.]?(?<d>0[1-9]|[12]\d|3[01])(?!\d)', $roC)
$ReSkipExt    = New-Object regex('\.(?:zip|jar|war|ear|class|hprof|png|jpe?g|gif|pdf|bin|exe|dll|so|7z|tar|tgz|bz2|xz|jfr)$', $roIC)
$ReZipPath    = New-Object regex('(?:^|/)(?<c>front|back)/logs/(?<s>[^/]+)/(?<rest>.+)$', $roIC)

#endregion

#region ---------- 原因推定ルール ----------
# 上から順に評価し、最初に一致したルールを採用する (個別性の高いものを上に置く)
# @(正規表現, 原因分類, 考えられる原因, 推奨対応)
$CauseRuleDefs = @(
    @('OutOfMemoryError|GC overhead limit exceeded|Java heap space|Metaspace|unable to create (?:new )?native thread',
        'メモリ不足',
        'JVM のヒープ／メタスペース／ネイティブメモリが不足しています。高負荷時のメモリ使用量増加、メモリリーク、大量データの一括取得などが考えられます。',
        'ECS タスク定義のメモリ割当と JVM オプション(-Xmx, -XX:MaxMetaspaceSize)、GC ログ、ヒープダンプを確認してください。'),
    @('StackOverflowError',
        'スタックオーバーフロー',
        '再帰呼び出しの無限ループ、またはオブジェクトの循環参照(JSON 変換・toString 等)が考えられます。',
        'スタックトレースで繰り返し出現しているメソッドを特定し、再帰条件・循環参照を確認してください。'),
    @('Too many open files',
        'ファイルディスクリプタ枯渇',
        'オープン可能なファイル／ソケット数の上限に達しています。接続やストリームのクローズ漏れ、同時接続数の過多が考えられます。',
        'ulimit(nofile) の設定値と、接続・ファイルのクローズ漏れを確認してください。'),
    @('No space left on device|ディスク(?:容量|領域).{0,10}不足',
        'ディスク容量不足',
        'コンテナのエフェメラルストレージまたはマウント先ボリュームの空き容量が不足しています。',
        'ログ・一時ファイルの肥大化を確認し、ストレージサイズまたはローテーション設定を見直してください。'),
    @('IJ000453|IJ000655|Unable to get managed connection|No managed connections available|Connection is not available, request timed out|Timeout waiting for (?:idle object|connection)|Unable to acquire JDBC Connection|CannotGetJdbcConnectionException|Could not get JDBC Connection|PoolExhaustedException|connection pool (?:is )?(?:exhausted|full)',
        'DB接続プール枯渇',
        'データソースの接続プールが上限に達し、接続を取得できませんでした。同時リクエスト数に対するプールサイズ不足、スロークエリによる接続の長時間占有、接続のクローズ漏れが考えられます。',
        'データソースの max-pool-size と blocking-timeout、同時刻の SQL 実行時間、接続リークの有無を確認してください。'),
    @('ORA-00060|deadlock detected|Deadlock found|DeadlockLoserDataAccessException|デッドロック',
        'DBデッドロック',
        '複数トランザクションが互いのロック解放を待ち合うデッドロックが発生しました。更新順序の不統一や同一データへの同時更新が考えられます。',
        'DB のデッドロックトレースで競合した SQL を特定し、テーブル／行の更新順序を統一してください。'),
    @('ORA-00054|ORA-30006|Lock wait timeout|could not obtain lock|CannotAcquireLockException|PessimisticLock|LockTimeoutException|LockAcquisitionException',
        'DBロック待ちタイムアウト',
        '他トランザクションが保持しているロックの解放待ちでタイムアウトしました。長時間トランザクションや同一行への更新集中が考えられます。',
        '同時刻に実行されていた更新処理とトランザクション時間を確認してください。'),
    @('OptimisticLock|StaleObjectStateException|StaleStateException|Row was updated or deleted by another transaction|排他(?:制御)?エラー|楽観(?:的)?ロック',
        '楽観ロック競合',
        '同一データが他のトランザクションで先に更新されたため、楽観ロックのバージョン不一致が発生しました。',
        '同一データへの同時更新の有無(負荷試験シナリオのデータ重複、画面の二重送信など)を確認してください。'),
    @('ORA-00001|duplicate key|Duplicate entry|unique constraint|DuplicateKeyException|一意制約|重複(?:キー|登録)',
        '一意制約違反',
        '既に存在するキー値でデータを登録／更新しようとしました。二重送信、採番の重複、試験データの重複が考えられます。',
        '対象テーブルの既存データとリクエスト内容、採番処理を確認してください。'),
    @('ORA-01400|ORA-02291|ORA-02292|ORA-01438|ORA-12899|ORA-01401|value too long|violates (?:not-null|foreign key|check) constraint|DataIntegrityViolationException|hibernate\.exception\.ConstraintViolationException|integrity constraint|Data truncat',
        'DB制約違反',
        'NOT NULL／外部キー／桁数などのテーブル制約に違反するデータを登録／更新しようとしました。',
        'エラーとなった SQL のバインド値とテーブル定義(桁数・必須・外部キー)を確認してください。'),
    @('ORA-00942|ORA-00904|ORA-009\d\d|relation "[^"]*" does not exist|column "[^"]*" does not exist|Table .{1,80} doesn.t exist|Unknown column|BadSqlGrammarException|SQLGrammarException|SQLSyntaxErrorException|syntax error at or near|InvalidDataAccessResourceUsageException',
        'SQL文法・DBオブジェクト不備',
        'SQL の文法エラー、または参照しているテーブル／カラムが存在しません。DDL の適用漏れやスキーマ不一致が考えられます。',
        '対象 SQL と接続先スキーマのテーブル定義、DB マイグレーションの適用状況を確認してください。'),
    @('ORA-01013|ORA-01555|QueryTimeoutException|query timeout|canceling statement due to|Statement cancelled|SQLTimeoutException',
        'SQL実行タイムアウト',
        'SQL の実行がタイムアウトしました。スロークエリ、インデックス不足、ロック待ち、DB の高負荷が考えられます。',
        '対象 SQL の実行計画と、同時刻の DB 負荷(CPU・待機イベント)を確認してください。'),
    @('ORA-125\d\d|ORA-12170|ORA-03113|ORA-03114|ORA-03135|ORA-170\d\d|ORA-0103[34]|Communications link failure|The connection attempt failed|SQLRecoverableException|SQLNonTransientConnectionException|SQLTransientConnectionException|JDBCConnectionException|This connection has been closed|Closed Connection|No operations allowed after connection closed|too many connections|remaining connection slots|too many clients|IJ031084|IJ031041|WFLYJCA0091',
        'DB接続障害',
        'DB との接続確立に失敗、または接続が切断されました。DB の停止／フェイルオーバー、ネットワーク断、DB 側の最大接続数超過、アイドル接続の切断が考えられます。',
        'DB(RDS)のイベント・接続数と、データソースの接続検証設定(validation)を確認してください。'),
    @('IJ000100|IJ000311|IJ000612|IJ000615|IJ000316|IJ03002\d|IJ03004\d|Closing a connection for you|Destroying connection that (?:is not valid|could not be)|connection leak|leak detection',
        'DB接続リーク・接続検証',
        'アプリケーションがクローズしなかった DB 接続を JBoss が強制クローズした、または接続の検証に失敗しました。',
        'スタックトレースの接続取得箇所で close 漏れ(try-with-resources 未使用など)がないか確認してください。'),
    @('ARJUNA012117|ARJUNA012095|ARJUNA012108|ARJUNA012121|ARJUNA012381|ARJUNA016\d+|TransactionReaper|transaction (?:has )?timed out|Transaction timeout|トランザクション.{0,10}タイムアウト',
        'トランザクションタイムアウト',
        'トランザクションが設定時間内に完了せず、トランザクションマネージャーにより中断(ロールバック)されました。スロークエリや外部連携の応答遅延が考えられます。',
        'トランザクションタイムアウト設定値と、該当処理内の SQL／外部呼び出しの所要時間を確認してください。'),
    @('ORA-\d{5}|SQLException|PSQLException|SQLSTATE|SQL Error:|HHH000400|HHH000247|DataAccessException|JDBCException|PersistenceException|SqlExceptionHelper|SQL Warning',
        'DB・SQLエラー(その他)',
        'SQL 実行時に DB からエラー／警告が返却されました。',
        'エラーコード(ORA-xxxxx / SQLSTATE)と対象 SQL、バインド値を確認してください。'),
    @('RollbackException|TransactionRolledback|UnexpectedRollbackException|HeuristicMixedException|TransactionSystemException|setRollbackOnly|ARJUNA\d+|WFLYTX\d+',
        'トランザクション異常',
        'トランザクションがロールバックされた、またはコミットに失敗しました。処理中の例外や、先行するエラーによる rollback-only 指定が考えられます。',
        '同一スレッド／同時刻の直前のエラーログ(根本原因)を確認してください。'),
    @('INVALID_SESSION_ID|Session expired or invalid|invalid_grant|INVALID_LOGIN|LOGIN_MUST_USE_SECURITY_TOKEN',
        'Salesforce認証エラー',
        'Salesforce のセッション(アクセストークン)が無効・期限切れ、または認証情報が不正です。',
        '接続アプリケーション／連携ユーザーの認証情報と、トークン再取得処理を確認してください。'),
    @('REQUEST_LIMIT_EXCEEDED|TotalRequests Limit exceeded|ConcurrentPerOrgLongTxn|ConcurrentRequests|EXCEEDED_ID_LIMIT|QUERY_TIMEOUT|SERVER_UNAVAILABLE',
        'Salesforce APIリミット・過負荷',
        'Salesforce の API コール数上限または同時実行数上限に達した、もしくは Salesforce 側でタイムアウトしました。',
        'Salesforce 組織の API 使用状況と、連携処理の呼び出し頻度・バルク化を確認してください。'),
    @('UNABLE_TO_LOCK_ROW',
        'Salesforceレコードロック競合',
        'Salesforce 上の同一レコード(または親レコード)に対する更新が競合し、行ロックを取得できませんでした。',
        '同一レコード／同一親レコードへの並列更新を避ける、またはリトライ処理を確認してください。'),
    @('INVALID_FIELD|MALFORMED_QUERY|MALFORMED_ID|INVALID_TYPE|FIELD_CUSTOM_VALIDATION_EXCEPTION|REQUIRED_FIELD_MISSING|INSUFFICIENT_ACCESS|INVALID_CROSS_REFERENCE_KEY|DUPLICATE_VALUE|STRING_TOO_LONG|ENTITY_IS_DELETED|FIELD_INTEGRITY_EXCEPTION|CANNOT_INSERT_UPDATE_ACTIVATE_ENTITY|salesforce|sforce|SOQL',
        'Salesforce連携エラー',
        'Salesforce API がエラーを返却しました。項目定義・入力規則・アクセス権限・SOQL の不整合が考えられます。',
        'Salesforce のエラーコードと対象オブジェクト／項目の定義、連携ユーザーの権限を確認してください。'),
    @('ThrottlingException|ProvisionedThroughputExceeded|TooManyRequestsException|Rate exceeded|SlowDown|RequestLimitExceeded|Too Many Requests|status(?: code)?[=: ]+429',
        'APIスロットリング(流量制限)',
        '呼び出し先(AWS サービスまたは外部 API)の流量制限に達しました。',
        '呼び出し頻度、リトライ(バックオフ)設定、サービスクォータを確認してください。'),
    @('is not authorized to perform|ExpiredToken|InvalidClientTokenId|UnrecognizedClientException|SignatureDoesNotMatch|Unable to load (?:AWS )?credentials|CredentialsProviderException|(?:amazon|aws)\S*AccessDenied',
        'AWS認証・権限エラー',
        'AWS API の呼び出しに必要な認証情報または IAM 権限が不足しています。',
        'ECS タスクロールの IAM ポリシーと対象リソースのポリシーを確認してください。'),
    @('AmazonServiceException|SdkClientException|AwsServiceException|software\.amazon\.awssdk|com\.amazonaws|NoSuchKey|NoSuchBucket|S3Exception|SqsException|DynamoDbException|SecretsManagerException',
        'AWSサービス呼び出しエラー',
        'AWS サービス(S3 / SQS / DynamoDB / Secrets Manager 等)の呼び出しでエラーが発生しました。',
        'エラーコードと対象リソース名、ネットワーク経路(VPC エンドポイント等)を確認してください。'),
    @('Broken pipe|Connection reset by peer|ClientAbortException|UT010029|UT000128|UT005013|EofException|ClosedChannelException|An established connection was aborted|AsyncRequestNotUsableException|Remote peer closed|クライアント.{0,10}切断',
        'クライアント切断',
        'レスポンス送信前にクライアント(ブラウザ／負荷試験ツール／ALB／呼び出し元 API)が接続を切断しました。クライアント側タイムアウト、ALB のアイドルタイムアウト、試験の強制停止が考えられます。',
        '同時刻のレスポンスタイムと、クライアント・ALB 側のタイムアウト設定を確認してください。'),
    @('UnknownHostException|Name or service not known|nodename nor servname|Temporary failure in name resolution|名前解決',
        '名前解決失敗',
        '接続先ホスト名を DNS で解決できませんでした。接続先 URL の設定誤り、DNS／サービスディスカバリの不調が考えられます。',
        '接続先ホスト名の設定値と、VPC の DNS 設定・Cloud Map の登録状況を確認してください。'),
    @('SSLHandshakeException|SSLException|PKIX path|CertificateException|certificate (?:has )?expired|unable to find valid certification path|SSLPeerUnverifiedException',
        'SSL/TLSエラー',
        'TLS ハンドシェイクに失敗しました。証明書の期限切れ、信頼されていない証明書、TLS バージョン／暗号スイートの不一致が考えられます。',
        '接続先の証明書と、トラストストアの内容を確認してください。'),
    @('RejectedExecutionException|UT005071|UT005035|Task \S+ rejected|thread pool (?:is )?(?:exhausted|full)|WFLYEJB0378|WFLYEJB0241|Could not obtain (?:a )?(?:permit|instance)|Thread starvation|no (?:more )?threads? available|stuck thread',
        'スレッド・同時実行数枯渇',
        'ワーカースレッドまたはインスタンスプールが上限に達し、処理を受け付けられませんでした。高負荷や、後続処理(DB・外部 API)の遅延によるスレッド滞留が考えられます。',
        'スレッドプール設定(task-max-threads 等)と、同時刻のスレッドダンプ／後続処理の応答時間を確認してください。'),
    @('SocketTimeoutException|Read timed out|connect timed out|ConnectTimeoutException|HttpTimeoutException|TimeoutException|timed out|timeout exceeded|Gateway Time-?out|status(?: code)?[=: ]+504|WFLYCTL0348|タイムアウト',
        'タイムアウト',
        '連携先(他の ECS サービス／外部 API／DB など)からの応答が時間内に返らず、タイムアウトしました。連携先の高負荷・処理遅延やネットワーク遅延が考えられます。',
        '連携先サービスの同時刻のログ・レスポンスタイムと、タイムアウト設定値を確認してください。'),
    @('Connection refused|ConnectException|NoRouteToHostException|No route to host|Network is unreachable|Failed to connect to|HttpHostConnectException|Connection reset|Bad Gateway|Service Unavailable|status(?: code)?[=: ]+50[23]|ResourceAccessException|I/O error on \w+ request|接続.{0,10}(?:失敗|できません|拒否)',
        '連携先への接続失敗',
        '連携先(他の ECS サービス／外部 API)に接続できませんでした。連携先タスクの停止・再起動、ポート／セキュリティグループの設定誤り、接続先の過負荷が考えられます。',
        '連携先サービスの稼働状況(ECS タスクの起動・停止イベント、ヘルスチェック)と接続先設定を確認してください。'),
    @('FileNotFoundException|NoSuchFileException|FileSystemException|\(Permission denied\)|\(No such file or directory\)|java\.nio\.file\.AccessDeniedException|ファイル.{0,20}(?:存在しません|見つかりません|開けません)',
        'ファイルI/Oエラー',
        'ファイルが存在しない、またはアクセス権限がありません。パス設定の誤りやボリュームのマウント漏れが考えられます。',
        '対象パスの設定値と、コンテナ内のファイル配置・権限を確認してください。'),
    @('Unauthorized|AuthenticationException|BadCredentials|InvalidTokenException|JwtException|ExpiredJwtException|token (?:has |is )?expired|invalid[_ ]token|Full authentication is required|LoginException|status(?: code)?[=: ]+401|ELY\d+|WFLYSEC\d+|PBOX\d+|認証.{0,10}(?:失敗|エラー)',
        '認証エラー',
        '認証に失敗しました。トークンの期限切れ・不正、資格情報の誤り、未ログイン状態でのアクセスが考えられます。',
        'リクエストの認証情報(トークン有効期限など)と、認証基盤側のログを確認してください。'),
    @('Forbidden|AccessDeniedException|Access is denied|status(?: code)?[=: ]+403|not permitted|権限.{0,10}(?:ありません|不足|エラー)',
        '認可(権限)エラー',
        'アクセス権限のないリソースへのアクセスが拒否されました。ロール設定の不足や不正な URL へのアクセスが考えられます。',
        '対象ユーザーのロール／権限設定とアクセス先 URL を確認してください。'),
    @('MaxUploadSizeExceededException|SizeLimitExceededException|UT000020|RequestTooBigException|Payload Too Large|status(?: code)?[=: ]+413',
        'リクエストサイズ超過',
        'リクエストボディまたはアップロードファイルのサイズが上限を超えています。',
        'max-post-size 等の上限設定と、送信データのサイズを確認してください。'),
    @('JsonParseException|JsonMappingException|JsonProcessingException|HttpMessageNotReadableException|MismatchedInputException|UnrecognizedPropertyException|InvalidFormatException|JsonbException|JsonSyntaxException|SAXParseException|UnmarshalException|Unexpected character|RESTEASY002305|RESTEASY008200',
        'リクエスト・電文形式不正',
        'リクエストまたは連携先レスポンスの JSON／XML を解析できませんでした。項目の型不一致、想定外の項目、文字コード不正、電文仕様の不整合が考えられます。',
        '該当リクエスト／レスポンスの電文内容とインターフェース仕様を確認してください。'),
    @('MethodArgumentNotValidException|ConstraintViolationException|web\.bind|validation\.BindException|ValidationException|HV\d{6}|MissingServletRequestParameterException|MethodArgumentTypeMismatchException|MissingRequestHeaderException|TypeMismatchException|validation (?:failed|error)|入力チェック|バリデーション|必須項目',
        '入力値検証エラー',
        'リクエストパラメーターが入力チェック(必須・桁数・形式)に違反しています。',
        'エラーとなった項目名と送信値(負荷試験シナリオのテストデータ等)を確認してください。'),
    @('HttpRequestMethodNotSupportedException|HttpMediaTypeNot(?:Supported|Acceptable)Exception|NoHandlerFoundException|NoResourceFoundException|NotAllowedException|NotSupportedException|NotAcceptableException|RESTEASY003210|RESTEASY003650|Request method \S+ (?:is )?not supported|UT005032|status(?: code)?[=: ]+40[456]',
        '不正なリクエスト(URL・メソッド)',
        '存在しない URL、または許可されていない HTTP メソッド／Content-Type でリクエストされました。',
        '呼び出し元(クライアント／負荷試験シナリオ)のリクエスト URL・メソッド・ヘッダーを確認してください。'),
    @('session (?:has |is |was )?(?:expired|timed out|invalid)|UT000010|InvalidCsrfToken|MissingCsrfToken|CSRF|ViewExpiredException|セッション.{0,10}(?:タイムアウト|切れ|無効)',
        'セッション切れ・CSRF',
        'セッションのタイムアウト／無効化、または CSRF トークンの不一致が発生しました。',
        'セッションタイムアウト値と、タスク間のセッション共有(スティッキーセッション／レプリケーション)設定を確認してください。'),
    @('HttpClientErrorException|WebClientResponseException|RestClientResponseException|NotFoundException|BadRequestException|ClientErrorException|status(?: code)?[=: ]+4\d\d|\b4\d\d (?:Bad Request|Not Found|Conflict|Unprocessable)',
        '連携先API クライアントエラー(4xx)',
        '連携先 API が 4xx 応答を返しました。リクエスト内容の不備や、対象データが連携先に存在しないことが考えられます。',
        '連携先へ送信したリクエスト内容と、連携先サービス側のログを確認してください。'),
    @('HttpServerErrorException|ServerErrorException|InternalServerErrorException|status(?: code)?[=: ]+5\d\d|Internal Server Error',
        '連携先API サーバーエラー(5xx)',
        '連携先 API が 5xx 応答を返しました。連携先サービス内部でエラーが発生しています。',
        '連携先サービス側の同時刻のエラーログを確認してください。'),
    @('ClassNotFoundException|NoClassDefFoundError|NoSuchMethodError|NoSuchFieldError|LinkageError|UnsatisfiedLinkError|IncompatibleClassChangeError|ModuleNotFoundException|ModuleLoadException|WFLYSRV0059|WFLYSRV0018',
        'ライブラリ・モジュール不整合',
        '必要なクラス／モジュールが見つからない、またはライブラリのバージョンが不整合です。',
        'デプロイ資材に含まれる jar のバージョンと、JBoss モジュール依存関係(jboss-deployment-structure.xml)を確認してください。'),
    @('java\.net\.BindException|Address already in use',
        'ポート競合',
        '使用しようとしたポートが既に他のプロセスで使用されています。',
        'ポート設定と、同一コンテナ内のプロセス起動状況を確認してください。'),
    @('WFLYCTL0013|WFLYCTL0186|WFLYCTL0180|WFLYCTL0190|WFLYCTL0412|WFLYSRV0026|WFLYSRV0153|WFLYSRV0021|WFLYUT0022|MSC000001|DeploymentUnitProcessingException|StartException|DeploymentException|WELD-\d+|UnsatisfiedResolutionException|BeanCreationException|UnsatisfiedDependencyException|NoSuchBeanDefinitionException|ApplicationContextException|APPLICATION FAILED TO START|Failed to start service',
        '起動・デプロイ失敗',
        'JBoss EAP のサービス起動またはアプリケーションのデプロイに失敗しました。設定不備、依存リソース(データソース等)の未起動、DI 定義の不整合が考えられます。',
        '直後に出力されている「Caused by」と WFLYCTL0186 のサービス依存関係レポートを確認してください。'),
    @('Could not resolve placeholder|MissingResourceException|NoSuchMessageException|WFLYCTL0211|property \S+ (?:is )?(?:not found|not set|missing|undefined)|設定(?:値|ファイル).{0,20}(?:不正|存在しません|見つかりません|未設定)',
        '設定不備',
        '必要な設定値(プロパティ／環境変数／メッセージ定義)が見つかりません。',
        'タスク定義の環境変数・Secrets と、設定ファイルの内容を確認してください。'),
    @('LazyInitializationException|could not initialize proxy|HHH000315|HHH000346|HHH000010',
        'Hibernateセッション・遅延ロード',
        'セッション(トランザクション)終了後に遅延ロード対象へアクセスした、またはバッチ／フラッシュ処理で失敗しました。',
        'エンティティの取得タイミング(フェッチ戦略)とトランザクション境界を確認してください。'),
    @('HHH000104|HHH000444|HHH90003004|applying in memory',
        'Hibernate性能警告',
        'コレクションフェッチとページングの併用等により、DB ではなくメモリ上で絞り込みが行われています。データ量増加時に性能劣化・メモリ逼迫の原因になります。',
        '該当クエリのフェッチ方法(JOIN FETCH とページング)を見直してください。'),
    @('HHH000100|HHH000179|HHH015007|HHH9000\d+|deprecat|非推奨',
        '非推奨機能・設定',
        '非推奨の機能／設定が使用されています。現時点で動作に支障はありませんが、将来のバージョンで削除される可能性があります。',
        'メッセージに示されている代替の機能／設定への移行を検討してください。'),
    @('NullPointerException',
        'NullPointerException',
        'null のオブジェクトに対してメソッド呼び出し／フィールド参照を行いました。想定外のデータ(DB 値・連携先レスポンスの欠落)や初期化漏れが考えられます。',
        'スタックトレース先頭の自アプリケーションのクラス・行番号と、その時点の入力データを確認してください。'),
    @('ClassCastException|NumberFormatException|ArrayIndexOutOfBounds|IndexOutOfBounds|ArithmeticException|DateTimeParseException|ParseException|NoSuchElementException|ConcurrentModificationException|UnsupportedOperationException|NegativeArraySizeException',
        'アプリケーション不具合(想定外データ)',
        '想定外の値・形式・件数のデータを処理した際に例外が発生しました。入力チェック漏れやデータ不整合が考えられます。',
        'スタックトレース先頭の自アプリケーションのクラス・行番号と、処理対象データを確認してください。'),
    @('IllegalArgumentException|IllegalStateException',
        '不正な引数・状態',
        'メソッドに不正な引数が渡された、またはオブジェクトが処理可能な状態ではありませんでした。',
        'メッセージとスタックトレースから呼び出し元の処理と入力値を確認してください。'),
    @('slow query|SlowQuery|long[- ]running|took \d+ ?ms|execution time|処理時間.{0,10}超過|遅延',
        '処理遅延',
        '処理時間が閾値を超過しています。スロークエリ、連携先の応答遅延、リソース(CPU・メモリ)逼迫が考えられます。',
        '同時刻の CPU／メモリ使用率、SQL 実行時間、連携先の応答時間を確認してください。'),
    @('Pause Full|Full GC|Allocation Failure|to-space exhausted|GC pause|Allocation Stall',
        'GC負荷',
        'Full GC やメモリ割当失敗が発生しており、ヒープが逼迫しています。応答遅延の原因になります。',
        'GC ログからヒープ使用量の推移を確認し、ヒープサイズまたはメモリ使用量を見直してください。'),
    @('ISPN\d+|JGRP\d+|jgroups|infinispan|SuspectException|WFLYCLWEB\d+|WFLYCLINF\d+|WFLYCLSV\d+',
        'クラスタ・キャッシュ',
        'クラスタ通信(JGroups)／分散キャッシュ(Infinispan)で異常が発生しました。タスクの増減やネットワーク断によるメンバー離脱が考えられます。',
        'ECS タスクの起動・停止イベントと、クラスタメンバー間の通信可否を確認してください。'),
    @('AMQ\d+|ActiveMQ|JMSException|WFLYMSG\d+',
        'メッセージング',
        'メッセージング(JMS／ActiveMQ)の処理で異常が発生しました。',
        'ブローカーの稼働状況と、キューの滞留・接続設定を確認してください。'),
    @('MessagingException|MailSendException|SMTP|javax\.mail|jakarta\.mail',
        'メール送信エラー',
        'メールサーバー(SMTP)への接続または送信に失敗しました。',
        'SMTP サーバーの稼働状況と、宛先・認証設定を確認してください。'),
    @('MalformedInputException|UnsupportedEncodingException|CharacterCodingException|UnmappableCharacterException|文字コード|文字化け',
        '文字コード不正',
        '想定と異なる文字コードのデータ、または変換できない文字が含まれています。',
        '入力データ・連携電文の文字コードを確認してください。'),
    @('WFLYEJB0034|EJBException|EJBTransactionRolledbackException|WFLYEJB\d+',
        'EJB呼び出しエラー',
        'EJB メソッドの実行中に例外が発生しました。',
        '続けて出力されているスタックトレースの「Caused by」(根本原因)を確認してください。'),
    @('UT005023|Exception handling request|Servlet\.service\(\) for servlet|Unhandled exception|Unexpected error|予期(?:しない|せぬ)',
        'リクエスト処理中の未捕捉例外',
        'リクエスト処理中にアプリケーションで捕捉されなかった例外が発生しました(クライアントには HTTP 500 が返却されます)。',
        '続けて出力されているスタックトレースの「Caused by」(根本原因)と対象 URL を確認してください。'),
    @('SLF4J|log4j:WARN|logback|No appenders could be found|WFLYLOG\d+|LogManager',
        'ログ設定',
        'ロギングライブラリの設定／バインディングに関する警告です。通常は業務処理への影響はありません。',
        'ログ設定ファイルとロギングライブラリの重複を確認してください。'),
    @('WFLY[A-Z]+\d+|UT\d{6}|JBWEB\d+|JBAS\d+|RESTEASY\d+|MSC\d+|XNIO\d+|IJ\d{6}|HHH\d+',
        'JBoss EAP ミドルウェア(その他)',
        'JBoss EAP／同梱コンポーネントが出力したメッセージです。',
        'メッセージ ID(WFLYxxx / UTxxx 等)で Red Hat ナレッジベースを検索し、発生条件を確認してください。'),
    @('BusinessException|ApplicationException|BizException|ServiceException|業務(?:エラー|例外)',
        '業務エラー',
        'アプリケーションが業務ルール上のエラーとして検知した事象です。入力内容やデータ状態が業務条件を満たしていません。',
        'メッセージ内容と対象データの状態を確認してください。'),
    @('存在しません|見つかりません|not found|does not exist|該当(?:データ|なし)',
        'データ・リソース不存在',
        '参照しようとしたデータまたはリソースが存在しません。',
        '対象のキー値と、データの登録状況(試験データの準備状況)を確認してください。'),
    @('Exception|Error|失敗|異常',
        '未分類の例外・エラー',
        '定義済みパターンに一致しないエラーです。',
        'メッセージとスタックトレース(詳細列)、同時刻の前後のログを個別に確認してください。')
)
$DefaultCause = @('未分類', '定義済みパターンに一致しないメッセージです。', 'メッセージ内容と同時刻の前後のログを個別に確認してください。')

$CauseRules = New-Object System.Collections.Generic.List[object]
foreach ($def in $CauseRuleDefs) {
    $CauseRules.Add([pscustomobject]@{
            Regex    = New-Object regex($def[0], $roI)
            Category = $def[1]
            Cause    = $def[2]
            Action   = $def[3]
        })
}

#endregion

#region ---------- 解析用関数 ----------

function Expand-ListArgument {
    # "-File" 実行時にカンマ区切りが 1 つの文字列で渡されるケースにも対応する
    param([string[]]$Values)
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($v in $Values) {
        if ($null -eq $v) { continue }
        foreach ($p in ($v -split '[,;\s]+')) {
            if ($p.Length -gt 0) { $result.Add($p.Trim().ToLowerInvariant()) }
        }
    }
    return , $result.ToArray()
}

function Get-MatchTime {
    # $ReTs の一致結果から DateTime を生成する (失敗時は $null)
    param($M, [datetime]$FallbackDate)
    try {
        $g = $M.Groups
        $ms = 0
        $fg = $g['f']
        if ($fg.Success) { $ms = [int]$fg.Value.PadRight(3, '0').Substring(0, 3) }
        $yg = $g['y']
        if ($yg.Success) {
            if ($g['mon'].Success) {
                $mo = $script:MonthMap[$g['mon'].Value]
                if ($null -eq $mo) { return $null }
            }
            else {
                $mo = [int]$g['mo'].Value
            }
            return [datetime]::new([int]$yg.Value, $mo, [int]$g['d'].Value, [int]$g['h'].Value, [int]$g['mi'].Value, [int]$g['s'].Value, $ms)
        }
        return $FallbackDate.Date.AddMilliseconds((([int]$g['h'].Value * 60 + [int]$g['mi'].Value) * 60 + [int]$g['s'].Value) * 1000 + $ms)
    }
    catch {
        return $null
    }
}

function Get-Truncated {
    param([string]$Text, [int]$Max)
    if ($null -eq $Text) { return '' }
    if ($Text.Length -le $Max) { return $Text }
    return $Text.Substring(0, $Max) + ' …(省略)'
}

function Find-CauseRule {
    param([string]$Text)
    foreach ($r in $script:CauseRules) {
        if ($r.Regex.IsMatch($Text)) { return $r }
    }
    return $null
}

function Get-BalancedCut {
    # 開き括弧の直後から始まる文字列を、対応する閉じ括弧の手前で切り出す
    param([string]$Text, [char]$Open, [char]$Close)
    $depth = 1
    for ($i = 0; $i -lt $Text.Length; $i++) {
        $ch = $Text[$i]
        if ($ch -eq $Open) { $depth++ }
        elseif ($ch -eq $Close) {
            $depth--
            if ($depth -eq 0) { return $Text.Substring(0, $i) }
        }
    }
    return $Text
}

function Get-SqlFromText {
    # ログ 1 エントリ分のテキストから SQL 文を抽出する (見つからない場合は $null)
    param([string]$Text)
    $start = -1
    $m = $script:ReSqlMarker.Match($Text)
    while ($m.Success -and $start -lt 0) {
        $k = $script:ReSqlStart.Match($Text, $m.Index + $m.Length)
        if ($k.Success) { $start = $k.Groups['kw'].Index }
        else { $m = $m.NextMatch() }
    }
    if ($start -lt 0) {
        $g = $script:ReSqlGeneric.Match($Text)
        while ($g.Success -and $start -lt 0) {
            $start = $g.Index
            $lm = $script:ReSqlSelectList.Match($Text, $g.Index)
            if ($lm.Success) {
                # 選択リストが「単一の項目」でも「SQL らしい記号を含む」でもなければ文章とみなす
                $list = $lm.Groups['list'].Value.Trim()
                if ($list.IndexOf(' ') -ge 0 -and -not $script:ReSqlListOk.IsMatch($list)) {
                    $start = -1
                    $g = $g.NextMatch()
                }
            }
        }
        if ($start -lt 0) { return $null }
    }
    $sql = $Text.Substring($start)
    if ($start -gt 0) {
        $prev = $Text[$start - 1]
        if ($prev -eq '[') { $sql = Get-BalancedCut $sql '[' ']' }
        elseif ($prev -eq '(') { $sql = Get-BalancedCut $sql '(' ')' }
    }
    $e = $script:ReSqlEnd.Match($sql)
    if ($e.Success) { $sql = $sql.Substring(0, $e.Index) }
    $sql = $script:ReWs.Replace($sql, ' ').Trim().TrimEnd(';')
    if ($sql.Length -lt 10) { return $null }
    if ($sql.Length -gt 8000) { $sql = $sql.Substring(0, 8000) + ' …(省略)' }
    return $sql
}

function Add-SqlRecord {
    param($File, [datetime]$Time, [int]$LineNo, [string]$Sql)

    $type = ''
    $tm = $script:ReSqlType.Match($Sql)
    if ($tm.Success) { $type = $tm.Groups['t'].Value.ToUpperInvariant() }

    $File.Sql++
    $script:SqlTotal++
    $scopeKey = $File.Container + '|' + $File.Service
    $script:SqlCounts[$scopeKey] = [int]$script:SqlCounts[$scopeKey] + 1

    if ($script:SqlRows.Count -lt $script:MaxSqlRows) {
        $script:SqlRows.Add(@($Time, $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $type, $Sql))
    }

    # 集計用: リテラルをプレースホルダーに置き換えて同一 SQL をまとめる
    $norm = $script:ReSqlNormStr.Replace($Sql, '?')
    $norm = $script:ReSqlNormNum.Replace($norm, '?')
    $norm = $script:ReSqlNormIn.Replace($norm, '(?, ...)')
    $grp = $null
    if (-not $script:SqlGroups.TryGetValue($norm, [ref]$grp)) {
        $grp = [pscustomobject]@{
            Type = $type; Sql = $norm; Count = 0; First = $Time; Last = $Time
            Scopes = (New-Object 'System.Collections.Generic.SortedDictionary[string,int]')
            SampleFile = ($File.Container + '/' + $File.Service + '/' + $File.RelPath); SampleLine = $LineNo
        }
        $script:SqlGroups.Add($norm, $grp)
    }
    $grp.Count++
    if ($Time -lt $grp.First) { $grp.First = $Time }
    if ($Time -gt $grp.Last) { $grp.Last = $Time }
    $sk = $File.Container + '/' + $File.Service
    if (-not $grp.Scopes.ContainsKey($sk)) { $grp.Scopes[$sk] = 1 }
}

function Add-LogEvent {
    # エラー／警告 1 件を集計・一覧に登録する
    param($File, [datetime]$Time, [string]$Level, [string]$Class, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText)

    if ($Class -eq 'ERROR') { $File.Err++ } else { $File.Warn++ }

    $all = $Message
    if ($ContText.Length -gt 0) { $all = $Message + "`n" + $ContText }

    $exClass = ''
    $em = $script:ReException.Match($all)
    if ($em.Success) { $exClass = $em.Value }

    $root = ''
    $rootClass = ''
    if ($ContText.Length -gt 0) {
        $cm = $script:ReCausedBy.Matches($ContText)
        if ($cm.Count -gt 0) {
            $last = $cm[$cm.Count - 1]
            $rootClass = $last.Groups['ex'].Value
            $root = $rootClass
            if ($last.Groups['m'].Success -and $last.Groups['m'].Value.Trim().Length -gt 0) {
                $root = $rootClass + ': ' + (Get-Truncated $last.Groups['m'].Value.Trim() 300)
            }
        }
    }

    # 同種メッセージの集約キー (可変値をプレースホルダー化)
    $norm = $Message
    if ($norm.Length -gt 300) { $norm = $norm.Substring(0, 300) }
    $norm = $script:ReNormUuid.Replace($norm, '<ID>')
    $norm = $script:ReNormHex.Replace($norm, '<HEX>')
    $norm = $script:ReNormNum.Replace($norm, '<N>')
    if ($norm.Length -gt 160) { $norm = $norm.Substring(0, 160) }
    $key = $File.Kind + '|' + $Class + '|' + $File.Container + '|' + $File.Service + '|' + $Logger + '|' + $norm + '|' + $exClass + '|' + $rootClass

    $grp = $null
    if (-not $script:Groups.TryGetValue($key, [ref]$grp)) {
        # 原因推定: メッセージ + 例外行 (スタックフレーム行は除外)
        $sbc = New-Object System.Text.StringBuilder
        [void]$sbc.Append($Message)
        if ($ContText.Length -gt 0) {
            foreach ($cl in $ContText.Split("`n")) {
                if (-not $script:ReStackLine.IsMatch($cl)) { [void]$sbc.Append("`n").Append($cl) }
            }
        }
        $rule = Find-CauseRule $sbc.ToString()
        if ($null -eq $rule -and $Logger.Length -gt 0) { $rule = Find-CauseRule $Logger }
        if ($null -ne $rule) {
            $cat = $rule.Category; $cause = $rule.Cause; $action = $rule.Action
        }
        else {
            $cat = $script:DefaultCause[0]; $cause = $script:DefaultCause[1]; $action = $script:DefaultCause[2]
        }
        $grp = [pscustomobject]@{
            Kind = $File.Kind; Class = $Class; Container = $File.Container; Service = $File.Service
            Level = $Level; Logger = $Logger; Message = (Get-Truncated $Message 600)
            Exception = $exClass; Root = $root
            Category = $cat; Cause = $cause; Action = $action
            Count = 0; First = $Time; Last = $Time
            Minutes = (New-Object 'System.Collections.Generic.Dictionary[long,int]')
            SampleFile = $File.RelPath; SampleLine = $LineNo
        }
        $script:Groups.Add($key, $grp)
    }
    $grp.Count++
    if ($Time -lt $grp.First) { $grp.First = $Time }
    if ($Time -gt $grp.Last) { $grp.Last = $Time }

    $ticks = $Time.Ticks
    $minute = $ticks - ($ticks % $script:MinuteTicks)
    $cur = 0
    [void]$grp.Minutes.TryGetValue($minute, [ref]$cur)
    $grp.Minutes[$minute] = $cur + 1

    $kc = $File.Kind + '|' + $Class
    $seriesKey = $kc + '|' + $File.Container + '|' + $File.Service
    $series = $null
    if (-not $script:SeriesMap.TryGetValue($seriesKey, [ref]$series)) {
        $series = New-Object 'System.Collections.Generic.Dictionary[long,int]'
        $script:SeriesMap.Add($seriesKey, $series)
    }
    $cur = 0
    [void]$series.TryGetValue($minute, [ref]$cur)
    $series[$minute] = $cur + 1

    $script:Counts[$seriesKey] = [int]$script:Counts[$seriesKey] + 1
    $catKey = $kc + '|' + $grp.Category
    $script:CatCounts[$catKey] = [int]$script:CatCounts[$catKey] + 1

    $list = $script:Details[$kc]
    if ($list.Count -lt $script:MaxDetailRows) {
        $msgCell = $Message
        if ($msgCell.Length -gt 1000) { $msgCell = $msgCell.Substring(0, 1000) + ' …(省略)' }
        $detailCell = $ContText
        if ($detailCell.Length -gt 2500) { $detailCell = $detailCell.Substring(0, 2500) + ' …(省略)' }
        $list.Add(@(
                $Time, $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Level, $Logger,
                $msgCell, $exClass, $root, $grp.Category, $grp.Cause, $grp.Action, $detailCell
            ))
    }
}

function Complete-TextEntry {
    # テキスト形式ログの 1 エントリ (ヘッダー行 + 継続行) を確定する
    param($File, [datetime]$Time, [string]$Level, $Class, [int]$LineNo, [string]$Rest, $Cont, [bool]$SqlHint)

    if ($null -eq $Class) {
        # SQL 抽出のみが目的のエントリ (INFO / DEBUG など)
        $full = $Rest
        if ($Cont.Count -gt 0) { $full = $Rest + "`n" + [string]::Join("`n", $Cont.ToArray()) }
        $sql = Get-SqlFromText $full
        if ($null -ne $sql) { Add-SqlRecord $File $Time $LineNo $sql }
        return
    }

    $logger = ''
    $msg = $Rest
    $mm = $script:ReHdrJboss.Match($Rest)
    if (-not $mm.Success) { $mm = $script:ReHdrSpring.Match($Rest) }
    if (-not $mm.Success) { $mm = $script:ReHdrLogback.Match($Rest) }
    if (-not $mm.Success) { $mm = $script:ReHdrBracket.Match($Rest) }
    if ($mm.Success) {
        $logger = $mm.Groups['lg'].Value.Trim()
        $msg = $mm.Groups['msg'].Value
    }
    $msg = $msg.Trim().TrimStart(':', '-', '|', ']').Trim()

    $contText = ''
    if ($Cont.Count -gt 0) { $contText = [string]::Join("`n", $Cont.ToArray()) }

    $evMsg = $msg
    if ($evMsg.Length -eq 0) {
        foreach ($cl in $Cont) {
            if ($cl.Trim().Length -gt 0) { $evMsg = $cl.Trim(); break }
        }
    }
    Add-LogEvent $File $Time $Level $Class $LineNo $logger $evMsg $contText

    # エラー／警告メッセージ内に含まれる SQL (例: "could not execute statement [insert ...]")
    $full = $msg
    if ($contText.Length -gt 0) { $full = $msg + "`n" + $contText }
    if ($script:ReSqlHint.IsMatch($full)) {
        $sql = Get-SqlFromText $full
        if ($null -ne $sql) { Add-SqlRecord $File $Time $LineNo $sql }
    }
}

#endregion

#region ---------- Excel(xlsx) 出力用関数 ----------

$script:ColNames = New-Object string[] 80
for ($i = 0; $i -lt 80; $i++) {
    if ($i -lt 26) { $script:ColNames[$i] = [string][char](65 + $i) }
    else { $script:ColNames[$i] = [string][char](64 + [int][Math]::Floor($i / 26)) + [string][char](65 + ($i % 26)) }
}
$script:RowSb = New-Object System.Text.StringBuilder 4096
# XML エスケープまたは除去が必要な文字 (含まれないセルはそのまま出力して高速化する)
$script:XmlSpecialChars = [char[]](@(38, 60, 62, 0xFFFE, 0xFFFF) + (0..8) + @(11, 12) + (14..31))
$script:SheetDefs = New-Object System.Collections.Generic.List[object]

# セルスタイル番号 (styles.xml の cellXfs の並びと一致させること)
$S_DEFAULT = 0; $S_TITLE = 1; $S_SECTION = 2; $S_HEADER = 3; $S_WRAP = 4; $S_TEXT = 5; $S_INT = 6; $S_DT = 7
$S_ALERT_B = 8; $S_ALERT_C = 9; $S_LABEL = 10; $S_NOTE = 11; $S_ALERT_NOTE = 12; $S_INT_ALERT_B = 13
$S_CENTER = 14; $S_INT_ALERT = 15; $S_INT_LABEL = 16

function ConvertTo-XmlText {
    param([string]$Text)
    if ($Text.Length -gt $script:MaxCellChars) { $Text = $Text.Substring(0, $script:MaxCellChars) + ' …(省略)' }
    $Text = $script:ReXmlInvalid.Replace($Text, '')
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
}

function Add-ZipTextEntry {
    param($Zip, [string]$Name, [string]$Content)
    $entry = $Zip.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal)
    $sw = New-Object System.IO.StreamWriter($entry.Open(), $script:Utf8NoBom)
    try { $sw.Write($Content) } finally { $sw.Dispose() }
}

function Open-XlsxSheet {
    param($Zip, [string]$Name, [double[]]$ColWidths, [int]$FreezeRow = 0, [switch]$Selected)

    $sheetNo = $script:SheetDefs.Count + 1
    $def = [pscustomobject]@{ No = $sheetNo; Name = $Name; FilterRef = $null; TitleRow = $FreezeRow; DrawingNo = 0 }
    $script:SheetDefs.Add($def)

    $entry = $Zip.CreateEntry(('xl/worksheets/sheet{0}.xml' -f $sheetNo), [System.IO.Compression.CompressionLevel]::Optimal)
    $sw = New-Object System.IO.StreamWriter($entry.Open(), $script:Utf8NoBom, 65536)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$sb.Append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"')
    if ($Selected) { [void]$sb.Append(' tabSelected="1"') }
    if ($FreezeRow -gt 0) {
        [void]$sb.Append('><pane ySplit="').Append($FreezeRow).Append('" topLeftCell="A').Append($FreezeRow + 1)
        [void]$sb.Append('" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A').Append($FreezeRow + 1)
        [void]$sb.Append('" sqref="A').Append($FreezeRow + 1).Append('"/></sheetView>')
    }
    else {
        [void]$sb.Append('/>')
    }
    [void]$sb.Append('</sheetViews><sheetFormatPr defaultRowHeight="15.75"/><cols>')
    for ($i = 0; $i -lt $ColWidths.Length; $i++) {
        [void]$sb.Append('<col min="').Append($i + 1).Append('" max="').Append($i + 1).Append('" width="')
        [void]$sb.Append($ColWidths[$i].ToString($script:Inv)).Append('" customWidth="1"/>')
    }
    [void]$sb.Append('</cols><sheetData>')
    $sw.Write($sb.ToString())
    return [pscustomobject]@{ Writer = $sw; Def = $def }
}

function Write-XlsxRow {
    # Values: セル値 (string / DateTime / 数値 / $null)、Styles: セルごとのスタイル番号 (-1 はセルを出力しない)
    param($Sheet, [int]$Row, [object[]]$Values, [int[]]$Styles, [double]$Height = 0)

    $sb = $script:RowSb
    [void]$sb.Clear()
    [void]$sb.Append('<row r="').Append($Row).Append('"')
    if ($Height -gt 0) { [void]$sb.Append(' ht="').Append($Height.ToString($script:Inv)).Append('" customHeight="1"') }
    [void]$sb.Append('>')
    for ($i = 0; $i -lt $Values.Length; $i++) {
        $s = $Styles[$i]
        if ($s -lt 0) { continue }
        $v = $Values[$i]
        [void]$sb.Append('<c r="').Append($script:ColNames[$i]).Append($Row).Append('" s="').Append($s).Append('"')
        if ($null -eq $v) {
            [void]$sb.Append('/>')
        }
        elseif ($v -is [string]) {
            if ($v.Length -eq 0) { [void]$sb.Append('/>') }
            else {
                if ($v.Length -gt $script:MaxCellChars -or $v.IndexOfAny($script:XmlSpecialChars) -ge 0) { $v = ConvertTo-XmlText $v }
                [void]$sb.Append(' t="inlineStr"><is><t xml:space="preserve">').Append($v).Append('</t></is></c>')
            }
        }
        elseif ($v -is [datetime]) {
            [void]$sb.Append('><v>').Append($v.ToOADate().ToString('R', $script:Inv)).Append('</v></c>')
        }
        else {
            [void]$sb.Append('><v>').Append(([double]$v).ToString('R', $script:Inv)).Append('</v></c>')
        }
    }
    [void]$sb.Append('</row>')
    $Sheet.Writer.Write($sb.ToString())
}

function Close-XlsxSheet {
    param($Sheet, [string]$AutoFilterRef, [string[]]$Merges, [int]$DrawingNo = 0)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('</sheetData>')
    if ($AutoFilterRef) {
        [void]$sb.Append('<autoFilter ref="').Append($AutoFilterRef).Append('"/>')
        $Sheet.Def.FilterRef = $AutoFilterRef
    }
    if ($null -ne $Merges -and $Merges.Length -gt 0) {
        [void]$sb.Append('<mergeCells count="').Append($Merges.Length).Append('">')
        foreach ($mref in $Merges) { [void]$sb.Append('<mergeCell ref="').Append($mref).Append('"/>') }
        [void]$sb.Append('</mergeCells>')
    }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>')
    [void]$sb.Append('<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>')
    [void]$sb.Append('<headerFooter><oddHeader>&amp;L&amp;A</oddHeader><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter>')
    if ($DrawingNo -gt 0) {
        [void]$sb.Append('<drawing r:id="rId1"/>')
        $Sheet.Def.DrawingNo = $DrawingNo
    }
    [void]$sb.Append('</worksheet>')
    $Sheet.Writer.Write($sb.ToString())
    $Sheet.Writer.Dispose()
}

function Write-TableSheet {
    # タイトル(1行目) / 注記(2行目) / 見出し(4行目) / データ(5行目～) の一覧シートを出力する
    # Columns: @{ H = 見出し; W = 列幅; S = スタイル番号; I = 行データ内の位置 (-1 は連番) }
    param($Zip, [string]$Name, [string]$Title, [string]$Note, [bool]$NoteIsAlert, [object[]]$Columns, $Rows)

    $n = $Columns.Length
    $widths = New-Object double[] $n
    $styles = New-Object int[] $n
    $index = New-Object int[] $n
    $headers = New-Object object[] $n
    $hStyles = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $widths[$i] = [double]$Columns[$i].W
        $styles[$i] = [int]$Columns[$i].S
        $index[$i] = [int]$Columns[$i].I
        $headers[$i] = [string]$Columns[$i].H
        $hStyles[$i] = $script:S_HEADER
    }

    $sheet = Open-XlsxSheet -Zip $Zip -Name $Name -ColWidths $widths -FreezeRow 4
    Write-XlsxRow $sheet 1 @($Title) @($script:S_TITLE) 27
    $noteStyle = $script:S_NOTE
    if ($NoteIsAlert) { $noteStyle = $script:S_ALERT_NOTE }
    Write-XlsxRow $sheet 2 @($Note) @($noteStyle)
    Write-XlsxRow $sheet 4 $headers $hStyles 30

    $r = 4
    $vals = New-Object object[] $n
    foreach ($row in $Rows) {
        $r++
        for ($i = 0; $i -lt $n; $i++) {
            if ($index[$i] -lt 0) { $vals[$i] = $r - 4 } else { $vals[$i] = $row[$index[$i]] }
        }
        Write-XlsxRow $sheet $r $vals $styles
    }
    if ($r -eq 4) {
        $r++
        Write-XlsxRow $sheet $r @('該当するデータはありません。') @($script:S_NOTE)
        Close-XlsxSheet $sheet $null $null
    }
    else {
        Close-XlsxSheet $sheet ('A4:' + $script:ColNames[$n - 1] + $r) $null
    }
}

function Get-StylesXml {
    $t = $script:ColorText; $a = $script:ColorAccent; $w = $script:ColorAlert
    $fontTail = '<name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy/mm/dd\ hh:mm:ss.000"/><numFmt numFmtId="165" formatCode="#,##0"/></numFmts>')
    # fonts: 0 標準 / 1 太字 / 2 タイトル / 3 見出し(白) / 4 警告太字 / 5 警告 / 6 セクション / 7 注記
    [void]$sb.Append('<fonts count="8">')
    [void]$sb.Append('<font><sz val="10"/><color rgb="FF' + $t + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF' + $t + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="16"/><color rgb="FF' + $a + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FFFFFFFF"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF' + $w + '"/>' + $fontTail)
    [void]$sb.Append('<font><sz val="10"/><color rgb="FF' + $w + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="12"/><color rgb="FF' + $a + '"/>' + $fontTail)
    [void]$sb.Append('<font><sz val="9"/><color rgb="FF7F7F7F"/>' + $fontTail)
    [void]$sb.Append('</fonts>')
    # fills: 0 なし / 1 gray125(予約) / 2 ネイビー / 3 ライトグレー
    [void]$sb.Append('<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $a + '"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FFEDEDED"/><bgColor indexed="64"/></patternFill></fill></fills>')
    # borders: 0 なし / 1 細線グレー / 2 下線ネイビー
    $edge = ' style="thin"><color rgb="FFBFBFBF"/></'
    [void]$sb.Append('<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>')
    [void]$sb.Append('<border><left' + $edge + 'left><right' + $edge + 'right><top' + $edge + 'top><bottom' + $edge + 'bottom><diagonal/></border>')
    [void]$sb.Append('<border><left/><right/><top/><bottom style="medium"><color rgb="FF' + $a + '"/></bottom><diagonal/></border></borders>')
    [void]$sb.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment vertical="center"/></xf></cellStyleXfs>')
    $xf = {
        param([int]$NumFmt, [int]$Font, [int]$Fill, [int]$Border, [string]$Align)
        '<xf numFmtId="{0}" fontId="{1}" fillId="{2}" borderId="{3}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment {4}/></xf>' -f $NumFmt, $Font, $Fill, $Border, $Align
    }
    [void]$sb.Append('<cellXfs count="17">')
    [void]$sb.Append((& $xf 0 0 0 0 'vertical="center"'))                                   # 0 標準
    [void]$sb.Append((& $xf 0 2 0 0 'vertical="center"'))                                   # 1 タイトル
    [void]$sb.Append((& $xf 0 6 0 2 'vertical="center"'))                                   # 2 セクション見出し
    [void]$sb.Append((& $xf 0 3 2 1 'horizontal="center" vertical="center" wrapText="1"'))  # 3 表見出し
    [void]$sb.Append((& $xf 0 0 0 1 'vertical="top" wrapText="1"'))                         # 4 文字列(折り返し)
    [void]$sb.Append((& $xf 0 0 0 1 'vertical="top"'))                                      # 5 文字列
    [void]$sb.Append((& $xf 165 0 0 1 'horizontal="right" vertical="top"'))                 # 6 整数
    [void]$sb.Append((& $xf 164 0 0 1 'horizontal="left" vertical="top"'))                  # 7 日時
    [void]$sb.Append((& $xf 0 4 0 1 'vertical="top" wrapText="1"'))                         # 8 警告(太字・折り返し)
    [void]$sb.Append((& $xf 0 5 0 1 'horizontal="center" vertical="top"'))                  # 9 警告(中央)
    [void]$sb.Append((& $xf 0 1 3 1 'vertical="top" wrapText="1"'))                         # 10 ラベル
    [void]$sb.Append((& $xf 0 7 0 0 'vertical="center"'))                                   # 11 注記
    [void]$sb.Append((& $xf 0 5 0 0 'vertical="center"'))                                   # 12 警告注記
    [void]$sb.Append((& $xf 165 4 0 1 'horizontal="right" vertical="top"'))                 # 13 整数(警告・太字)
    [void]$sb.Append((& $xf 0 0 0 1 'horizontal="center" vertical="top"'))                  # 14 文字列(中央)
    [void]$sb.Append((& $xf 165 5 0 1 'horizontal="right" vertical="top"'))                 # 15 整数(警告)
    [void]$sb.Append((& $xf 165 1 3 1 'horizontal="right" vertical="top"'))                 # 16 整数(ラベル)
    [void]$sb.Append('</cellXfs>')
    [void]$sb.Append('<cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles>')
    [void]$sb.Append('<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
    [void]$sb.Append('</styleSheet>')
    return $sb.ToString()
}

function Get-ChartTextXml {
    # グラフ用テキスト書式 (Meiryo UI)
    param([string]$Tag, [int]$Size, [bool]$Bold, [string]$Color, [string]$Attr = '')
    $b = '0'
    if ($Bold) { $b = '1' }
    return ('<{0}{4} sz="{1}" b="{2}"><a:solidFill><a:srgbClr val="{3}"/></a:solidFill><a:latin typeface="Meiryo UI"/><a:ea typeface="Meiryo UI"/><a:cs typeface="Meiryo UI"/></{0}>' -f $Tag, $Size, $b, $Color, $Attr)
}

function Get-ChartXml {
    # 縦棒グラフ (Stacked: 積み上げ / それ以外: 集合)
    # Series: @{ Name = 凡例名; ValRef = 値の参照; Color = 塗り色 }
    param([string]$Title, [string]$CatRef, [object[]]$Series, [bool]$Stacked, [int]$AxisId, [bool]$Outline = $true)

    $txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>' + (Get-ChartTextXml 'a:defRPr' 900 $false $script:ColorText) + '</a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$sb.Append('<c:roundedCorners val="0"/><c:chart>')
    [void]$sb.Append('<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>').Append((Get-ChartTextXml 'a:defRPr' 1100 $true $script:ColorAccent)).Append('</a:pPr>')
    [void]$sb.Append('<a:r>').Append((Get-ChartTextXml 'a:rPr' 1100 $true $script:ColorAccent ' lang="ja-JP"'))
    [void]$sb.Append('<a:t>').Append((ConvertTo-XmlText $Title)).Append('</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')
    [void]$sb.Append('<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>')
    if ($Stacked) { [void]$sb.Append('<c:grouping val="stacked"/>') } else { [void]$sb.Append('<c:grouping val="clustered"/>') }
    [void]$sb.Append('<c:varyColors val="0"/>')
    for ($i = 0; $i -lt $Series.Length; $i++) {
        $s = $Series[$i]
        [void]$sb.Append('<c:ser><c:idx val="').Append($i).Append('"/><c:order val="').Append($i).Append('"/>')
        [void]$sb.Append('<c:tx><c:v>').Append((ConvertTo-XmlText $s.Name)).Append('</c:v></c:tx>')
        [void]$sb.Append('<c:spPr><a:solidFill><a:srgbClr val="').Append($s.Color).Append('"/></a:solidFill>')
        # 棒同士の境目を示す白い輪郭線 (棒が細くなる場合は塗りが隠れるため付けない)
        if ($Outline) { [void]$sb.Append('<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>') }
        else { [void]$sb.Append('<a:ln><a:noFill/></a:ln></c:spPr>') }
        [void]$sb.Append('<c:invertIfNegative val="0"/>')
        [void]$sb.Append('<c:cat><c:strRef><c:f>').Append($CatRef).Append('</c:f></c:strRef></c:cat>')
        [void]$sb.Append('<c:val><c:numRef><c:f>').Append($s.ValRef).Append('</c:f></c:numRef></c:val></c:ser>')
    }
    if ($Stacked) { [void]$sb.Append('<c:gapWidth val="40"/><c:overlap val="100"/>') } else { [void]$sb.Append('<c:gapWidth val="80"/><c:overlap val="0"/>') }
    [void]$sb.Append('<c:axId val="').Append($AxisId).Append('"/><c:axId val="').Append($AxisId + 1).Append('"/></c:barChart>')
    # 項目軸
    [void]$sb.Append('<c:catAx><c:axId val="').Append($AxisId).Append('"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>')
    [void]$sb.Append('<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>')
    [void]$sb.Append('<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill></a:ln></c:spPr>').Append($txPr)
    [void]$sb.Append('<c:crossAx val="').Append($AxisId + 1).Append('"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
    # 数値軸
    [void]$sb.Append('<c:valAx><c:axId val="').Append($AxisId + 1).Append('"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>')
    [void]$sb.Append('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E0E0E0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>')
    [void]$sb.Append('<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>')
    [void]$sb.Append('<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>').Append($txPr)
    [void]$sb.Append('<c:crossAx val="').Append($AxisId).Append('"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    [void]$sb.Append('<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>')
    [void]$sb.Append('<c:legend><c:legendPos val="b"/><c:overlay val="0"/>').Append($txPr).Append('</c:legend>')
    [void]$sb.Append('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>')
    [void]$sb.Append('<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>').Append($txPr)
    [void]$sb.Append('</c:chartSpace>')
    return $sb.ToString()
}

function Get-AnchorXml {
    param([int]$ChartNo, [int]$Col1, [int]$Row1, [int]$Col2, [int]$Row2)
    return ('<xdr:twoCellAnchor><xdr:from><xdr:col>{1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
        '<xdr:to><xdr:col>{3}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{4}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{5}" name="Chart {0}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
        '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId{0}"/>' +
        '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>') -f $ChartNo, $Col1, $Row1, $Col2, $Row2, ($ChartNo + 1)
}

#endregion

#region ---------- 1. 入力チェック・対象ファイルの抽出 ----------

$zipFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ZipPath)
if (-not (Test-Path -LiteralPath $zipFull -PathType Leaf)) {
    throw "zip ファイルが見つかりません: $zipFull"
}

$selContainers = Expand-ListArgument $Container
$selServices = Expand-ListArgument $Service
foreach ($c in $selContainers) {
    if ($c -ne 'all' -and $KnownContainers -notcontains $c) {
        throw "-Container には front / back / all のいずれかを指定してください (指定値: $c)"
    }
}
$allContainers = ($selContainers.Length -eq 0) -or ($selContainers -contains 'all')
$allServices = ($selServices.Length -eq 0) -or ($selServices -contains 'all')

try {
    $encoding = [System.Text.Encoding]::GetEncoding($LogEncoding)
}
catch {
    throw "-LogEncoding に指定された文字コードは使用できません: $LogEncoding"
}

if (-not $OutputPath) {
    $OutputPath = Join-Path (Split-Path -Parent $zipFull) ('LogReport_{0}.xlsx' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
}
$outFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([System.IO.Path]::GetExtension($outFull) -ne '.xlsx') { $outFull = $outFull + '.xlsx' }
$outDir = Split-Path -Parent $outFull
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }

Write-Host ('[1/3] zip を読み込んでいます: {0}' -f $zipFull)
$zip = [System.IO.Compression.ZipFile]::OpenRead($zipFull)
try {
    $files = New-Object System.Collections.Generic.List[object]
    $foundServices = New-Object 'System.Collections.Generic.SortedDictionary[string,int]'
    $skippedEntries = 0

    foreach ($entry in $zip.Entries) {
        if ($entry.Name.Length -eq 0) { continue }                    # ディレクトリ
        $path = $entry.FullName.Replace('\', '/')
        $pm = $ReZipPath.Match($path)
        if (-not $pm.Success) { $skippedEntries++; continue }
        $cont = $pm.Groups['c'].Value.ToLowerInvariant()
        $svc = $pm.Groups['s'].Value
        $rest = $pm.Groups['rest'].Value
        if ($rest.EndsWith('/')) { continue }
        $parts = $rest.Split('/')

        $kind = $null
        $task = '-'
        if ($parts.Length -eq 1) {
            $kind = 'AP'
        }
        elseif ($parts[0] -eq 'mid') {
            $kind = 'MW'
            if ($parts.Length -ge 3) { $task = $parts[1] }
        }
        if ($null -eq $kind -or $ReSkipExt.IsMatch($rest)) { $skippedEntries++; continue }

        $foundServices[$svc.ToLowerInvariant()] = 1
        if (-not $allContainers -and $selContainers -notcontains $cont) { continue }
        if (-not $allServices -and $selServices -notcontains $svc.ToLowerInvariant()) { continue }

        # 時刻のみのログ用の基準日: ファイル名の日付 → zip エントリの更新日
        $baseDate = $entry.LastWriteTime.DateTime.Date
        $dm = $ReFileDate.Match($parts[$parts.Length - 1])
        if ($dm.Success) {
            try { $baseDate = New-Object datetime([int]$dm.Groups['y'].Value, [int]$dm.Groups['m'].Value, [int]$dm.Groups['d'].Value) } catch { }
        }

        $files.Add([pscustomobject]@{
                Entry = $entry; ZipPath = $path; Container = $cont; Service = $svc; Kind = $kind; Task = $task
                RelPath = $rest; Size = $entry.Length; BaseDate = $baseDate
                Lines = 0; First = $null; Last = $null; Err = 0; Warn = 0; Sql = 0; Note = ''
            })
    }

    if (-not $allServices) {
        foreach ($s in $selServices) {
            if ($s -ne 'all' -and -not $foundServices.ContainsKey($s)) {
                Write-Warning ("指定された ECS サービス '{0}' は zip 内に見つかりません。(zip 内のサービス: {1})" -f $s, ($foundServices.Keys -join ', '))
            }
        }
    }
    if ($files.Count -eq 0) {
        throw ("対象となるログファイルがありません。zip 内の構造 (<front|back>/logs/<サービス>/...) と -Container / -Service の指定を確認してください。(zip 内のサービス: {0})" -f ($foundServices.Keys -join ', '))
    }

    $files = @($files | Sort-Object @{ Expression = { [Array]::IndexOf($KnownContainers, $_.Container) } }, Service, Kind, Task, RelPath)

    # 出力対象の コンテナ / サービス (表示順)
    $scopeContainers = @($KnownContainers | Where-Object { $c = $_; @($files | Where-Object { $_.Container -eq $c }).Count -gt 0 })
    $scopeServices = @($files | ForEach-Object { $_.Service } | Sort-Object -Unique)

    #endregion

    #region ---------- 2. ログ解析 ----------

    $script:MaxDetailRows = $MaxDetailRows
    $script:MaxSqlRows = $MaxSqlRows
    $script:Groups = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $script:SeriesMap = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $script:Counts = @{}
    $script:CatCounts = @{}
    $script:Details = @{
        'AP|ERROR' = (New-Object 'System.Collections.Generic.List[object[]]')
        'AP|WARN'  = (New-Object 'System.Collections.Generic.List[object[]]')
        'MW|ERROR' = (New-Object 'System.Collections.Generic.List[object[]]')
        'MW|WARN'  = (New-Object 'System.Collections.Generic.List[object[]]')
    }
    $script:SqlRows = New-Object 'System.Collections.Generic.List[object[]]'
    $script:SqlGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $script:SqlCounts = @{}
    $script:SqlTotal = 0

    Write-Host ('[2/3] ログを解析しています (対象 {0} ファイル)' -f $files.Count)
    $totalBytes = [long]0
    foreach ($f in $files) { $totalBytes += [long]$f.Size }
    if ($totalBytes -le 0) { $totalBytes = 1 }
    $doneBytes = [long]0
    $fileNo = 0
    $pCont = New-Object System.Collections.Generic.List[string]

    foreach ($f in $files) {
        $fileNo++
        $pct = [int][Math]::Min(100, [Math]::Floor(($doneBytes * 100) / $totalBytes))
        Write-Progress -Activity 'ログ解析中' -Status ('{0}/{1}  {2}' -f $fileNo, $files.Count, $f.ZipPath) -PercentComplete $pct
        $reader = $null
        try {
            $stream = $f.Entry.Open()
            if ($f.RelPath.EndsWith('.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
                $stream = New-Object System.IO.Compression.GZipStream($stream, [System.IO.Compression.CompressionMode]::Decompress)
            }
            $reader = New-Object System.IO.StreamReader($stream, $encoding, $true, 1048576)

            $baseDate = $f.BaseDate
            $lineNo = 0
            $firstM = $null
            $lastM = $null
            $pActive = $false
            $pTime = $baseDate; $pLevel = ''; $pClass = $null; $pLineNo = 0; $pRest = ''; $pSql = $false; $pMax = 0

            while ($null -ne ($line = $reader.ReadLine())) {
                $lineNo++
                $len = $line.Length
                if ($len -lt 8) {
                    if ($pActive -and $pCont.Count -lt $pMax) { $pCont.Add($line) }
                    continue
                }

                # ----- JSON 形式 (1 行 1 エントリ) -----
                if ($line[0] -eq '{') {
                    $jm = $ReJsonLevel.Match($line)
                    if ($jm.Success) {
                        if ($pActive) {
                            Complete-TextEntry $f $pTime $pLevel $pClass $pLineNo $pRest $pCont $pSql
                            $pActive = $false
                        }
                        $jt = $ReJsonTs.Match($line)
                        $tsm = $null
                        if ($jt.Success) {
                            $tsm = $ReTs.Match($jt.Groups['v'].Value)
                            if ($tsm.Success) {
                                if ($null -eq $firstM) { $firstM = $tsm }
                                $lastM = $tsm
                            }
                            else { $tsm = $null }
                        }
                        $lv = $jm.Groups['lv'].Value.ToUpperInvariant()
                        $cls = $LevelClass[$lv]
                        $sqlHint = $ReSqlHint.IsMatch($line)
                        if ($null -ne $cls -or $sqlHint) {
                            $time = $null
                            if ($null -ne $tsm) { $time = Get-MatchTime $tsm $baseDate }
                            if ($null -eq $time) { $time = $baseDate }
                            $jmsg = ''
                            $x = $ReJsonMsg.Match($line)
                            if ($x.Success) { $jmsg = [regex]::Unescape($x.Groups['v'].Value) }
                            if ($null -ne $cls) {
                                $jlogger = ''
                                $x = $ReJsonLogger.Match($line)
                                if ($x.Success) { $jlogger = $x.Groups['v'].Value }
                                $jstack = ''
                                $x = $ReJsonStack.Match($line)
                                if ($x.Success) { $jstack = [regex]::Unescape($x.Groups['v'].Value).Replace("`r", '') }
                                $jlines = $jmsg.Replace("`r", '').Split("`n")
                                $jhead = $jlines[0].Trim()
                                if ($jlines.Length -gt 1) {
                                    $jrest = [string]::Join("`n", $jlines, 1, $jlines.Length - 1)
                                    if ($jstack.Length -gt 0) { $jstack = $jrest + "`n" + $jstack } else { $jstack = $jrest }
                                }
                                Add-LogEvent $f $time $lv $cls $lineNo $jlogger $jhead $jstack
                            }
                            if ($sqlHint) {
                                $sql = Get-SqlFromText $jmsg
                                if ($null -ne $sql) { Add-SqlRecord $f $time $lineNo $sql }
                            }
                        }
                        continue
                    }
                }

                # ----- テキスト形式 -----
                $m = $ReTs.Match($line)
                if ($m.Success) {
                    # ヘッダー行: 直前のエントリを確定する
                    if ($pActive) {
                        Complete-TextEntry $f $pTime $pLevel $pClass $pLineNo $pRest $pCont $pSql
                        $pActive = $false
                    }
                    if ($null -eq $firstM) { $firstM = $m }
                    $lastM = $m

                    $start = $m.Length
                    $lv = $null
                    $g = $m.Groups['plv']
                    if ($g.Success) {
                        $lv = $g.Value
                    }
                    else {
                        $n = $len - $start
                        if ($n -gt 120) { $n = 120 }
                        $lm = $ReLevel.Match($line, $start, $n)
                        if ($lm.Success) {
                            $lv = $lm.Value
                            $start = $lm.Index + $lm.Length
                        }
                        else {
                            $lm = $ReLevelLower.Match($line, $start)
                            if ($lm.Success) {
                                $lv = $lm.Groups['lv'].Value.ToUpperInvariant()
                                $start = $lm.Index + $lm.Length
                            }
                        }
                    }
                    $cls = $null
                    if ($null -ne $lv) { $cls = $LevelClass[$lv] }

                    if ($null -ne $cls) {
                        $pActive = $true; $pSql = $false; $pMax = $MaxContLinesEvent
                    }
                    elseif ($ReSqlHint.IsMatch($line)) {
                        $pActive = $true; $pSql = $true; $pMax = $MaxContLinesSql
                    }
                    if ($pActive) {
                        $pTime = Get-MatchTime $m $baseDate
                        if ($null -eq $pTime) { $pTime = $baseDate }
                        $pLevel = $lv; $pClass = $cls; $pLineNo = $lineNo
                        $pRest = $line.Substring($start)
                        $pCont.Clear()
                    }
                }
                else {
                    # 継続行 (スタックトレース、複数行 SQL など)
                    if ($line.StartsWith('Hibernate:', [System.StringComparison]::Ordinal)) {
                        if ($pActive) {
                            Complete-TextEntry $f $pTime $pLevel $pClass $pLineNo $pRest $pCont $pSql
                        }
                        $pActive = $true; $pSql = $true; $pMax = $MaxContLinesSql
                        $pTime = $null
                        if ($null -ne $lastM) { $pTime = Get-MatchTime $lastM $baseDate }
                        if ($null -eq $pTime) { $pTime = $baseDate }
                        $pLevel = ''; $pClass = $null; $pLineNo = $lineNo; $pRest = $line
                        $pCont.Clear()
                    }
                    elseif ($pActive) {
                        if ($pCont.Count -lt $pMax) { $pCont.Add($line) }
                        elseif ($null -ne $pClass -and $pCont.Count -lt ($pMax + 10) -and $line.StartsWith('Caused by:', [System.StringComparison]::Ordinal)) {
                            # 保持上限を超えた後も根本原因 (Caused by) の行は残す
                            $pCont.Add($line)
                        }
                    }
                }

                if (($lineNo % 200000) -eq 0) {
                    Write-Progress -Activity 'ログ解析中' -Status ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $files.Count, $f.ZipPath, $lineNo) -PercentComplete $pct
                }
            }
            if ($pActive) {
                Complete-TextEntry $f $pTime $pLevel $pClass $pLineNo $pRest $pCont $pSql
            }

            $f.Lines = $lineNo
            if ($null -ne $firstM) { $f.First = Get-MatchTime $firstM $baseDate }
            if ($null -ne $lastM) { $f.Last = Get-MatchTime $lastM $baseDate }
            if ($lineNo -gt 0 -and $null -eq $firstM) { $f.Note = 'タイムスタンプ付きの行なし (解析対象外の形式)' }
        }
        catch {
            $f.Note = '読み込みエラー: ' + $_.Exception.Message
            Write-Warning ('{0} の解析中にエラーが発生しました: {1}' -f $f.ZipPath, $_.Exception.Message)
        }
        finally {
            if ($null -ne $reader) { $reader.Dispose() }
        }
        $doneBytes += [long]$f.Size
    }
    Write-Progress -Activity 'ログ解析中' -Completed
}
finally {
    $zip.Dispose()
}

#endregion

#region ---------- 3. 集計 ----------

$kindClasses = @(
    [pscustomobject]@{ Key = 'AP|ERROR'; Short = 'APエラー'; Long = 'アプリケーションログ：エラー'; Sheet = 'AP_エラー'; IsMw = $false; Word = 'エラー' },
    [pscustomobject]@{ Key = 'AP|WARN'; Short = 'AP警告'; Long = 'アプリケーションログ：警告'; Sheet = 'AP_警告'; IsMw = $false; Word = '警告' },
    [pscustomobject]@{ Key = 'MW|ERROR'; Short = 'MWエラー'; Long = 'ミドルウェアログ：エラー'; Sheet = 'MW_エラー'; IsMw = $true; Word = 'エラー' },
    [pscustomobject]@{ Key = 'MW|WARN'; Short = 'MW警告'; Long = 'ミドルウェアログ：警告'; Sheet = 'MW_警告'; IsMw = $true; Word = '警告' }
)

function Get-Count {
    param([string]$KindClass, [string]$Cont, [string]$Svc)
    return [int]$script:Counts[$KindClass + '|' + $Cont + '|' + $Svc]
}
function Get-KindTotal {
    param([string]$KindClass)
    $t = 0
    foreach ($c in $script:scopeContainers) { foreach ($s in $script:scopeServices) { $t += (Get-Count $KindClass $c $s) } }
    return $t
}

# ログ期間
$periodFirst = $null
$periodLast = $null
$totalLines = [long]0
foreach ($f in $files) {
    $totalLines += [long]$f.Lines
    if ($null -ne $f.First -and ($null -eq $periodFirst -or $f.First -lt $periodFirst)) { $periodFirst = $f.First }
    if ($null -ne $f.Last -and ($null -eq $periodLast -or $f.Last -gt $periodLast)) { $periodLast = $f.Last }
    if ($null -ne $f.First -and ($null -eq $periodLast -or $f.First -gt $periodLast)) { $periodLast = $f.First }
    if ($null -ne $f.Last -and ($null -eq $periodFirst -or $f.Last -lt $periodFirst)) { $periodFirst = $f.Last }
}
# 発生イベントの範囲も含める
foreach ($minuteMap in $script:SeriesMap.Values) {
    foreach ($k in $minuteMap.Keys) {
        $t = New-Object datetime($k)
        if ($null -eq $periodFirst -or $t -lt $periodFirst) { $periodFirst = $t }
        if ($null -eq $periodLast -or $t -gt $periodLast) { $periodLast = $t }
    }
}
if ($null -eq $periodFirst) { $periodFirst = (Get-Date).Date; $periodLast = $periodFirst }

# グラフの集計粒度
$firstMinute = $periodFirst.Ticks - ($periodFirst.Ticks % $MinuteTicks)
$lastMinute = $periodLast.Ticks - ($periodLast.Ticks % $MinuteTicks)
$spanMinutes = [long](($lastMinute - $firstMinute) / $MinuteTicks) + 1
$bucket = $BucketMinutes
if ($bucket -gt 0 -and ($spanMinutes / $bucket) -gt 2000) {
    Write-Warning ('-BucketMinutes {0} ではグラフの区間数が多すぎるため、粒度を自動調整します。' -f $bucket)
    $bucket = 0
}
if ($bucket -le 0) {
    $bucket = 1440
    foreach ($cand in @(1, 5, 10, 15, 30, 60, 120, 180, 360, 720, 1440)) {
        if (($spanMinutes / $cand) -le 120) { $bucket = $cand; break }
    }
}
$bucketTicks = [long]$bucket * $MinuteTicks
$firstBucket = $firstMinute - ($firstMinute % $bucketTicks)
$lastBucket = $lastMinute - ($lastMinute % $bucketTicks)
$bucketCount = [int](($lastBucket - $firstBucket) / $bucketTicks) + 1
if ($bucketCount -gt 5000) {
    # 極端に離れた日付のログが混在している場合の保護
    $bucketTicks = $bucketTicks * [long][Math]::Ceiling($bucketCount / 2000)
    $firstBucket = $firstMinute - ($firstMinute % $bucketTicks)
    $lastBucket = $lastMinute - ($lastMinute % $bucketTicks)
    $bucketCount = [int](($lastBucket - $firstBucket) / $bucketTicks) + 1
    $bucket = [int]($bucketTicks / $MinuteTicks)
}
$sameDay = ($periodFirst.Date -eq $periodLast.Date)
if ($bucket -ge 1440) { $bucketFormat = 'yyyy/MM/dd' }
elseif ($sameDay) { $bucketFormat = 'HH:mm' }
else { $bucketFormat = 'MM/dd HH:mm' }
if ($bucket -ge 1440) { $bucketText = ('{0} 日' -f ($bucket / 1440)) }
elseif ($bucket -ge 60 -and ($bucket % 60) -eq 0) { $bucketText = ('{0} 時間' -f ($bucket / 60)) }
else { $bucketText = ('{0} 分' -f $bucket) }

# 時間帯別件数: $bucketData[区分|コンテナ] = int[区間数]
$bucketData = @{}
foreach ($kc in $kindClasses) {
    foreach ($c in $scopeContainers) { $bucketData[$kc.Key + '|' + $c] = New-Object int[] $bucketCount }
}
foreach ($pair in $script:SeriesMap.GetEnumerator()) {
    $kp = $pair.Key.Split('|')
    $arr = $bucketData[$kp[0] + '|' + $kp[1] + '|' + $kp[2]]
    foreach ($mp in $pair.Value.GetEnumerator()) {
        $idx = [int]((($mp.Key - ($mp.Key % $bucketTicks)) - $firstBucket) / $bucketTicks)
        if ($idx -ge 0 -and $idx -lt $bucketCount) { $arr[$idx] += $mp.Value }
    }
}

function Get-PeakText {
    # 集約グループ内で最も件数の多い時間帯
    param($Minutes)
    $agg = @{}
    foreach ($mp in $Minutes.GetEnumerator()) {
        $b = $mp.Key - ($mp.Key % $script:bucketTicks)
        $agg[$b] = [int]$agg[$b] + $mp.Value
    }
    $bestKey = [long]0
    $bestVal = -1
    foreach ($k in $agg.Keys) {
        if ($agg[$k] -gt $bestVal -or ($agg[$k] -eq $bestVal -and $k -lt $bestKey)) { $bestKey = $k; $bestVal = $agg[$k] }
    }
    if ($bestVal -lt 0) { return '' }
    $fmt = 'yyyy/MM/dd HH:mm'
    if ($script:bucket -ge 1440) { $fmt = 'yyyy/MM/dd' }
    return ('{0} ({1:N0}件)' -f (New-Object datetime($bestKey)).ToString($fmt), $bestVal)
}

#endregion

#region ---------- 4. Excel 出力 ----------

Write-Host ('[3/3] レポートを出力しています: {0}' -f $outFull)

$scopeContainerText = (($scopeContainers | ForEach-Object { $ContainerLabel[$_] }) -join '、')
$scopeServiceText = ($scopeServices -join '、')
$scopeNote = ('対象: {0} ／ {1}' -f $scopeContainerText, $scopeServiceText)
$generatedAt = Get-Date

if (Test-Path -LiteralPath $outFull) { Remove-Item -LiteralPath $outFull -Force }
$outStream = New-Object System.IO.FileStream($outFull, [System.IO.FileMode]::CreateNew)
$xlsx = New-Object System.IO.Compression.ZipArchive($outStream, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    # ===== サマリー =====
    $sheet = Open-XlsxSheet -Zip $xlsx -Name 'サマリー' -ColWidths @(30, 22, 15, 15, 15, 15, 15, 15) -Selected
    $merges = New-Object System.Collections.Generic.List[string]
    $r = 1
    Write-XlsxRow $sheet $r @('ログ調査レポート') @($S_TITLE) 30
    $r++
    Write-XlsxRow $sheet $r @(('生成日時: {0}' -f $generatedAt.ToString('yyyy/MM/dd HH:mm:ss'))) @($S_NOTE)

    $r += 2
    Write-XlsxRow $sheet $r @('■ 解析条件', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $conditions = @(
        @('入力ファイル', $zipFull),
        @('対象コンテナ', $scopeContainerText),
        @('対象 ECS サービス', $scopeServiceText),
        @('ログ期間', ('{0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss'))),
        @('対象ファイル数 / 総行数', ('{0:N0} ファイル / {1:N0} 行' -f $files.Count, $totalLines)),
        @('グラフの集計粒度', $bucketText),
        @('ログの文字コード', $encoding.WebName)
    )
    foreach ($cnd in $conditions) {
        $r++
        Write-XlsxRow $sheet $r @($cnd[0], $cnd[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP)
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ 発生件数サマリー', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $r++
    Write-XlsxRow $sheet $r @('コンテナ', 'ECS サービス', 'APエラー', 'AP警告', 'MWエラー', 'MW警告', 'SQL 出力件数', '対象ファイル数') @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 24
    $tot = @(0, 0, 0, 0, 0, 0)
    foreach ($c in $scopeContainers) {
        foreach ($s in $scopeServices) {
            $fc = @($files | Where-Object { $_.Container -eq $c -and $_.Service -eq $s }).Count
            if ($fc -eq 0) { continue }
            $v = @(
                (Get-Count 'AP|ERROR' $c $s), (Get-Count 'AP|WARN' $c $s), (Get-Count 'MW|ERROR' $c $s), (Get-Count 'MW|WARN' $c $s),
                [int]$script:SqlCounts[$c + '|' + $s], $fc
            )
            for ($i = 0; $i -lt 6; $i++) { $tot[$i] += $v[$i] }
            $st = @($S_TEXT, $S_TEXT, $S_INT, $S_INT, $S_INT, $S_INT, $S_INT, $S_INT)
            if ($v[0] -gt 0) { $st[2] = $S_INT_ALERT_B }
            if ($v[1] -gt 0) { $st[3] = $S_INT_ALERT }
            if ($v[2] -gt 0) { $st[4] = $S_INT_ALERT_B }
            if ($v[3] -gt 0) { $st[5] = $S_INT_ALERT }
            $r++
            Write-XlsxRow $sheet $r @($c, $s, $v[0], $v[1], $v[2], $v[3], $v[4], $v[5]) $st
        }
    }
    $r++
    Write-XlsxRow $sheet $r @('合計', $null, $tot[0], $tot[1], $tot[2], $tot[3], $tot[4], $tot[5]) @($S_LABEL, $S_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL)
    $merges.Add(('A{0}:B{0}' -f $r))

    $r += 2
    Write-XlsxRow $sheet $r @('■ 原因分類別件数', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $r++
    Write-XlsxRow $sheet $r @('原因分類', $null, 'APエラー', 'AP警告', 'MWエラー', 'MW警告', '合計') @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 24
    $merges.Add(('A{0}:B{0}' -f $r))
    $catTable = @{}
    foreach ($ck in $script:CatCounts.Keys) {
        $cp = $ck.Split('|')
        $cat = $cp[2]
        if (-not $catTable.ContainsKey($cat)) { $catTable[$cat] = @(0, 0, 0, 0, 0) }
        for ($i = 0; $i -lt 4; $i++) {
            if ($kindClasses[$i].Key -eq ($cp[0] + '|' + $cp[1])) {
                $catTable[$cat][$i] += [int]$script:CatCounts[$ck]
                $catTable[$cat][4] += [int]$script:CatCounts[$ck]
            }
        }
    }
    if ($catTable.Count -eq 0) {
        $r++
        Write-XlsxRow $sheet $r @('エラー・警告は検出されませんでした。') @($S_NOTE)
    }
    foreach ($cat in @($catTable.Keys | Sort-Object @{ Expression = { $catTable[$_][4] }; Descending = $true }, @{ Expression = { $_ } })) {
        $v = $catTable[$cat]
        $r++
        Write-XlsxRow $sheet $r @($cat, $null, $v[0], $v[1], $v[2], $v[3], $v[4]) @($S_WRAP, $S_WRAP, $S_INT, $S_INT, $S_INT, $S_INT, $S_INT)
        $merges.Add(('A{0}:B{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ シート構成', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $sheetGuide = @(
        @('グラフ', 'エラー／警告の発生件数グラフ (時間帯別・ECS サービス別)'),
        @('AP_エラー分析 / AP_警告分析', 'アプリケーションログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応'),
        @('AP_エラー一覧 / AP_警告一覧', 'アプリケーションログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)'),
        @('MW_エラー分析 / MW_警告分析', 'ミドルウェア(JBoss EAP)ログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応'),
        @('MW_エラー一覧 / MW_警告一覧', 'ミドルウェア(JBoss EAP)ログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)'),
        @('SQL一覧 / SQL集計', 'ログに出力された SQL クエリの一覧 (出力時刻・ファイル・行番号) と、同一 SQL ごとの集計'),
        @('グラフデータ', 'グラフの元データ (時間帯別件数・ECS サービス別件数)'),
        @('対象ファイル', '解析したログファイルの一覧 (行数・期間・件数)')
    )
    foreach ($sg in $sheetGuide) {
        $r++
        Write-XlsxRow $sheet $r @($sg[0], $sg[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP)
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('※「考えられる原因」「推奨対応」はログメッセージのパターンに基づく推定です。確定には該当時刻の前後のログや関連サービスのログをあわせて確認してください。') @($S_NOTE)
    foreach ($kc in $kindClasses) {
        $cnt = Get-KindTotal $kc.Key
        if ($cnt -gt $MaxDetailRows) {
            $r++
            Write-XlsxRow $sheet $r @(('※ 注意: {0} は {1:N0} 件のうち {2:N0} 件のみ一覧シートに出力しています (分析シート・グラフ・件数は全件を反映)。' -f $kc.Short, $cnt, $MaxDetailRows)) @($S_ALERT_NOTE)
        }
    }
    if ($script:SqlTotal -gt $MaxSqlRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: SQL は {0:N0} 件のうち {1:N0} 件のみ SQL一覧シートに出力しています (SQL集計は全件を反映)。' -f $script:SqlTotal, $MaxSqlRows)) @($S_ALERT_NOTE)
    }
    $failed = @($files | Where-Object { $_.Note -like '読み込みエラー*' }).Count
    if ($failed -gt 0) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: {0} ファイルで読み込みエラーが発生しました。「対象ファイル」シートの備考を確認してください。' -f $failed)) @($S_ALERT_NOTE)
    }
    Close-XlsxSheet $sheet $null $merges.ToArray()

    # ===== グラフ =====
    $nC = $scopeContainers.Length
    $nS = $scopeServices.Length
    $dataSheetName = 'グラフデータ'
    $timeHeaderRow = 5                                   # グラフデータ: 時間帯別の見出し行
    $timeFirstRow = $timeHeaderRow + 1
    $timeLastRow = $timeHeaderRow + $bucketCount
    $svcHeaderRow = $timeLastRow + 4                     # グラフデータ: サービス別の見出し行
    $svcFirstRow = $svcHeaderRow + 1
    $svcLastRow = $svcHeaderRow + $nS

    $chartWidths = New-Object double[] 24
    for ($i = 0; $i -lt 24; $i++) { $chartWidths[$i] = 9.5 }
    $sheet = Open-XlsxSheet -Zip $xlsx -Name 'グラフ' -ColWidths $chartWidths
    Write-XlsxRow $sheet 1 @('エラー・警告 発生件数グラフ') @($S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ ログ期間: {1} ～ {2} ／ 集計粒度: {3} (元データは「{4}」シート)' -f $scopeNote, $periodFirst.ToString('yyyy/MM/dd HH:mm'), $periodLast.ToString('yyyy/MM/dd HH:mm'), $bucketText, $dataSheetName)) @($S_NOTE)

    $chartRows = 19
    $anchors = New-Object System.Text.StringBuilder
    $chartXmls = New-Object System.Collections.Generic.List[string]
    $sectionStyles = New-Object int[] 24
    for ($i = 0; $i -lt 24; $i++) { $sectionStyles[$i] = $S_SECTION }
    $sectionValues = New-Object object[] 24
    for ($k = 0; $k -lt $kindClasses.Length; $k++) {
        $kc = $kindClasses[$k]
        $headRow = 4 + $k * ($chartRows + 2)
        $sectionValues[0] = ('■ {0}発生件数 (合計 {1:N0} 件)' -f $kc.Long, (Get-KindTotal $kc.Key))
        Write-XlsxRow $sheet $headRow $sectionValues $sectionStyles 22

        $timeSeries = @()
        $svcSeries = @()
        for ($ci = 0; $ci -lt $nC; $ci++) {
            $col = $script:ColNames[1 + $k * $nC + $ci]
            $color = $ColorSeriesBack
            if ($scopeContainers[$ci] -eq 'front') { $color = $ColorSeriesFront }
            $timeSeries += @{ Name = $ContainerLabel[$scopeContainers[$ci]]; Color = $color
                ValRef = ("'{0}'!`${1}`${2}:`${1}`${3}" -f $dataSheetName, $col, $timeFirstRow, $timeLastRow)
            }
            $svcSeries += @{ Name = $ContainerLabel[$scopeContainers[$ci]]; Color = $color
                ValRef = ("'{0}'!`${1}`${2}:`${1}`${3}" -f $dataSheetName, $col, $svcFirstRow, $svcLastRow)
            }
        }
        $timeCat = ("'{0}'!`$A`${1}:`$A`${2}" -f $dataSheetName, $timeFirstRow, $timeLastRow)
        $svcCat = ("'{0}'!`$A`${1}:`$A`${2}" -f $dataSheetName, $svcFirstRow, $svcLastRow)

        $chartXmls.Add((Get-ChartXml -Title ('{0}件数の推移 ({1}ごと)' -f $kc.Word, $bucketText) -CatRef $timeCat -Series $timeSeries -Stacked $true -AxisId (1000 + $k * 10) -Outline ($bucketCount -le 60)))
        [void]$anchors.Append((Get-AnchorXml $chartXmls.Count 0 $headRow 15 ($headRow + $chartRows)))
        $chartXmls.Add((Get-ChartXml -Title ('ECS サービス別 {0}件数' -f $kc.Word) -CatRef $svcCat -Series $svcSeries -Stacked $false -AxisId (1005 + $k * 10)))
        [void]$anchors.Append((Get-AnchorXml $chartXmls.Count 15 $headRow 24 ($headRow + $chartRows)))
    }
    Close-XlsxSheet $sheet $null $null 1
    $chartSheetNo = $sheet.Def.No

    # ===== 分析・一覧 (AP/MW × エラー/警告) =====
    foreach ($kc in $kindClasses) {
        $total = Get-KindTotal $kc.Key

        # --- 分析シート (同種メッセージごと) ---
        $kp = $kc.Key.Split('|')
        $grpList = @($script:Groups.Values | Where-Object { $_.Kind -eq $kp[0] -and $_.Class -eq $kp[1] } |
            Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'First' })
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($g in $grpList) {
            $exText = $g.Exception
            if ($g.Root.Length -gt 0 -and $g.Root -ne $g.Exception) {
                if ($exText.Length -gt 0) { $exText = $exText + "`n" + '根本原因: ' + $g.Root } else { $exText = '根本原因: ' + $g.Root }
            }
            $rows.Add(@($g.Container, $g.Service, $g.Count, $g.First, $g.Last, (Get-PeakText $g.Minutes), $g.Level, $g.Logger,
                    $g.Message, $exText, $g.Category, $g.Cause, $g.Action, ('{0} ({1}行目)' -f $g.SampleFile, $g.SampleLine)))
        }
        $cols = @(
            @{ H = 'No'; W = 6; S = $S_INT; I = -1 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 0 },
            @{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 1 },
            @{ H = '件数'; W = 9; S = $S_INT; I = 2 },
            @{ H = '初回発生時刻'; W = 23; S = $S_DT; I = 3 },
            @{ H = '最終発生時刻'; W = 23; S = $S_DT; I = 4 },
            @{ H = ('最多発生時間帯' + "`n" + '(' + $bucketText + '単位)'); W = 25; S = $S_TEXT; I = 5 },
            @{ H = 'レベル'; W = 9; S = $S_ALERT_C; I = 6 },
            @{ H = 'ロガー'; W = 30; S = $S_WRAP; I = 7 },
            @{ H = ($kc.Word + 'の内容 (代表メッセージ)'); W = 60; S = $S_WRAP; I = 8 },
            @{ H = '例外クラス / 根本原因'; W = 40; S = $S_WRAP; I = 9 },
            @{ H = '原因分類'; W = 24; S = $S_ALERT_B; I = 10 },
            @{ H = '考えられる原因'; W = 60; S = $S_WRAP; I = 11 },
            @{ H = '推奨対応'; W = 55; S = $S_WRAP; I = 12 },
            @{ H = '代表ログ (ファイル・行)'; W = 38; S = $S_WRAP; I = 13 }
        )
        $note = ('{0} ／ {1:N0} 件 ({2:N0} 種類) ／ 同種のメッセージを集約し、件数の多い順に表示' -f $scopeNote, $total, $grpList.Length)
        Write-TableSheet -Zip $xlsx -Name ($kc.Sheet + '分析') -Title ($kc.Long + '分析') -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

        # --- 一覧シート (発生 1 件ごと・時刻順) ---
        $list = $script:Details[$kc.Key]
        $items = $list.ToArray()
        if ($items.Length -gt 1) {
            $keys = New-Object long[] $items.Length
            for ($i = 0; $i -lt $items.Length; $i++) { $keys[$i] = $items[$i][0].Ticks }
            [Array]::Sort($keys, $items)
        }
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'No'; W = 7; S = $S_INT; I = -1 })
        $cols.Add(@{ H = '発生時刻'; W = 23; S = $S_DT; I = 0 })
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
        $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 })
        if ($kc.IsMw) {
            $cols.Add(@{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 3 })
            $cols.Add(@{ H = 'ログファイル'; W = 52; S = $S_TEXT; I = 4 })
        }
        else {
            $cols.Add(@{ H = 'ログファイル'; W = 34; S = $S_TEXT; I = 4 })
        }
        $cols.Add(@{ H = '行番号'; W = 9; S = $S_INT; I = 5 })
        $cols.Add(@{ H = 'レベル'; W = 9; S = $S_ALERT_C; I = 6 })
        $cols.Add(@{ H = 'ロガー'; W = 32; S = $S_WRAP; I = 7 })
        $cols.Add(@{ H = ($kc.Word + 'の内容 (メッセージ)'); W = 70; S = $S_WRAP; I = 8 })
        $cols.Add(@{ H = '例外クラス'; W = 40; S = $S_WRAP; I = 9 })
        $cols.Add(@{ H = '根本原因 (Caused by)'; W = 45; S = $S_WRAP; I = 10 })
        # 詳細は折り返さず 1 行表示 (右隣の列が常に値を持つため、列幅を超えた分は表示されない。全文はセル選択で確認)
        $cols.Add(@{ H = ('詳細 (スタックトレース抜粋)' + "`n" + '※全文はセルを選択して確認'); W = 50; S = $S_TEXT; I = 14 })
        $cols.Add(@{ H = '原因分類'; W = 24; S = $S_ALERT_B; I = 11 })
        $cols.Add(@{ H = '考えられる原因'; W = 60; S = $S_WRAP; I = 12 })
        $cols.Add(@{ H = '推奨対応'; W = 55; S = $S_WRAP; I = 13 })
        $noteAlert = $false
        if ($total -gt $items.Length) {
            $note = ('{0} ／ 注意: {1:N0} 件のうち {2:N0} 件のみ出力 (上限 -MaxDetailRows。全件の傾向は分析シートを参照)' -f $scopeNote, $total, $items.Length)
            $noteAlert = $true
        }
        else {
            $note = ('{0} ／ {1:N0} 件 ／ 発生時刻順' -f $scopeNote, $total)
        }
        Write-TableSheet -Zip $xlsx -Name ($kc.Sheet + '一覧') -Title ($kc.Long + '一覧') -Note $note -NoteIsAlert $noteAlert -Columns $cols.ToArray() -Rows $items
    }

    # ===== SQL一覧 =====
    $items = $script:SqlRows.ToArray()
    if ($items.Length -gt 1) {
        $keys = New-Object long[] $items.Length
        for ($i = 0; $i -lt $items.Length; $i++) { $keys[$i] = $items[$i][0].Ticks }
        [Array]::Sort($keys, $items)
    }
    $cols = @(
        @{ H = 'No'; W = 8; S = $S_INT; I = -1 },
        @{ H = '出力時刻'; W = 23; S = $S_DT; I = 0 },
        @{ H = 'ログ種別'; W = 16; S = $S_TEXT; I = 1 },
        @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 2 },
        @{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 3 },
        @{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 4 },
        @{ H = 'ログファイル'; W = 52; S = $S_TEXT; I = 5 },
        @{ H = '行番号'; W = 9; S = $S_INT; I = 6 },
        @{ H = 'SQL 種別'; W = 10; S = $S_CENTER; I = 7 },
        @{ H = 'SQL クエリ'; W = 150; S = $S_WRAP; I = 8 }
    )
    $noteAlert = $false
    if ($script:SqlTotal -gt $items.Length) {
        $note = ('{0} ／ 注意: {1:N0} 件のうち {2:N0} 件のみ出力 (上限 -MaxSqlRows。全件の傾向は SQL集計シートを参照)' -f $scopeNote, $script:SqlTotal, $items.Length)
        $noteAlert = $true
    }
    else {
        $note = ('{0} ／ {1:N0} 件 ／ 出力時刻順 (アプリケーションログ・ミドルウェアログの両方から抽出)' -f $scopeNote, $script:SqlTotal)
    }
    Write-TableSheet -Zip $xlsx -Name 'SQL一覧' -Title 'SQL クエリ一覧' -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items

    # ===== SQL集計 =====
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($g in @($script:SqlGroups.Values | Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'First' })) {
        $rows.Add(@($g.Type, $g.Count, $g.First, $g.Last, ($g.Scopes.Keys -join "`n"), ('{0} ({1}行目)' -f $g.SampleFile, $g.SampleLine), $g.Sql))
    }
    $cols = @(
        @{ H = 'No'; W = 7; S = $S_INT; I = -1 },
        @{ H = 'SQL 種別'; W = 10; S = $S_CENTER; I = 0 },
        @{ H = '出力回数'; W = 10; S = $S_INT; I = 1 },
        @{ H = '初回出力時刻'; W = 23; S = $S_DT; I = 2 },
        @{ H = '最終出力時刻'; W = 23; S = $S_DT; I = 3 },
        @{ H = '出力元 (コンテナ/サービス)'; W = 22; S = $S_WRAP; I = 4 },
        @{ H = '代表ログ (ファイル・行)'; W = 44; S = $S_WRAP; I = 5 },
        @{ H = 'SQL クエリ (リテラル値は ? に置換)'; W = 130; S = $S_WRAP; I = 6 }
    )
    $note = ('{0} ／ {1:N0} 種類 (延べ {2:N0} 件) ／ 同一 SQL を集約し、出力回数の多い順に表示' -f $scopeNote, $script:SqlGroups.Count, $script:SqlTotal)
    Write-TableSheet -Zip $xlsx -Name 'SQL集計' -Title 'SQL クエリ集計' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

    # ===== グラフデータ =====
    $nCols = 1 + 4 * $nC
    $widths = New-Object double[] $nCols
    $widths[0] = 20
    for ($i = 1; $i -lt $nCols; $i++) { $widths[$i] = 15 }
    $hdr = New-Object object[] $nCols
    $hdrStyles = New-Object int[] $nCols
    $rowStyles = New-Object int[] $nCols
    $secStyles = New-Object int[] $nCols
    $secValues = New-Object object[] $nCols
    $hdrStyles[0] = $S_HEADER; $rowStyles[0] = $S_TEXT; $secStyles[0] = $S_SECTION
    for ($k = 0; $k -lt 4; $k++) {
        for ($ci = 0; $ci -lt $nC; $ci++) {
            $j = 1 + $k * $nC + $ci
            $hdr[$j] = $kindClasses[$k].Short + "`n" + $scopeContainers[$ci]
            $hdrStyles[$j] = $S_HEADER; $rowStyles[$j] = $S_INT; $secStyles[$j] = $S_SECTION
        }
    }
    $sheet = Open-XlsxSheet -Zip $xlsx -Name $dataSheetName -ColWidths $widths
    Write-XlsxRow $sheet 1 @('グラフデータ') @($S_TITLE) 27
    Write-XlsxRow $sheet 2 @($scopeNote) @($S_NOTE)
    $secValues[0] = ('■ 時間帯別 発生件数 ({0}ごと)' -f $bucketText)
    Write-XlsxRow $sheet ($timeHeaderRow - 1) $secValues $secStyles 22
    $hdr[0] = '時間帯 (開始時刻)'
    Write-XlsxRow $sheet $timeHeaderRow $hdr $hdrStyles 32
    $vals = New-Object object[] $nCols
    for ($b = 0; $b -lt $bucketCount; $b++) {
        $vals[0] = (New-Object datetime($firstBucket + [long]$b * $bucketTicks)).ToString($bucketFormat)
        for ($k = 0; $k -lt 4; $k++) {
            for ($ci = 0; $ci -lt $nC; $ci++) {
                $vals[1 + $k * $nC + $ci] = $bucketData[$kindClasses[$k].Key + '|' + $scopeContainers[$ci]][$b]
            }
        }
        Write-XlsxRow $sheet ($timeFirstRow + $b) $vals $rowStyles
    }
    $secValues[0] = '■ ECS サービス別 発生件数'
    Write-XlsxRow $sheet ($svcHeaderRow - 1) $secValues $secStyles 22
    $hdr[0] = 'ECS サービス'
    Write-XlsxRow $sheet $svcHeaderRow $hdr $hdrStyles 32
    for ($si = 0; $si -lt $nS; $si++) {
        $vals[0] = $scopeServices[$si]
        for ($k = 0; $k -lt 4; $k++) {
            for ($ci = 0; $ci -lt $nC; $ci++) {
                $vals[1 + $k * $nC + $ci] = Get-Count $kindClasses[$k].Key $scopeContainers[$ci] $scopeServices[$si]
            }
        }
        Write-XlsxRow $sheet ($svcFirstRow + $si) $vals $rowStyles
    }
    Close-XlsxSheet $sheet $null $null

    # ===== 対象ファイル =====
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($f in $files) {
        $rows.Add(@($KindLabel[$f.Kind], $f.Container, $f.Service, $f.Task, $f.ZipPath, $f.Size, $f.Lines, $f.First, $f.Last, $f.Err, $f.Warn, $f.Sql, $f.Note))
    }
    $cols = @(
        @{ H = 'No'; W = 6; S = $S_INT; I = -1 },
        @{ H = 'ログ種別'; W = 16; S = $S_TEXT; I = 0 },
        @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 },
        @{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 },
        @{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 3 },
        @{ H = 'zip 内のパス'; W = 90; S = $S_TEXT; I = 4 },
        @{ H = 'サイズ (バイト)'; W = 15; S = $S_INT; I = 5 },
        @{ H = '行数'; W = 12; S = $S_INT; I = 6 },
        @{ H = 'ログ開始時刻'; W = 23; S = $S_DT; I = 7 },
        @{ H = 'ログ終了時刻'; W = 23; S = $S_DT; I = 8 },
        @{ H = 'エラー件数'; W = 11; S = $S_INT; I = 9 },
        @{ H = '警告件数'; W = 11; S = $S_INT; I = 10 },
        @{ H = 'SQL 件数'; W = 11; S = $S_INT; I = 11 },
        @{ H = '備考'; W = 50; S = $S_ALERT_B; I = 12 }
    )
    $note = ('{0} ／ {1:N0} ファイル ／ {2:N0} 行' -f $scopeNote, $files.Count, $totalLines)
    Write-TableSheet -Zip $xlsx -Name '対象ファイル' -Title '解析対象ファイル一覧' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

    # ===== ブック構成ファイル =====
    $nsBase = 'http://schemas.openxmlformats.org'
    $nSheets = $script:SheetDefs.Count

    for ($i = 0; $i -lt $chartXmls.Count; $i++) {
        Add-ZipTextEntry $xlsx ('xl/charts/chart{0}.xml' -f ($i + 1)) $chartXmls[$i]
    }
    Add-ZipTextEntry $xlsx 'xl/drawings/drawing1.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="' + $nsBase + '/drawingml/2006/spreadsheetDrawing" xmlns:a="' + $nsBase + '/drawingml/2006/main">' + $anchors.ToString() + '</xdr:wsDr>')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships">')
    for ($i = 1; $i -le $chartXmls.Count; $i++) {
        [void]$sb.Append(('<Relationship Id="rId{0}" Type="{1}/officeDocument/2006/relationships/chart" Target="../charts/chart{0}.xml"/>' -f $i, $nsBase))
    }
    [void]$sb.Append('</Relationships>')
    Add-ZipTextEntry $xlsx 'xl/drawings/_rels/drawing1.xml.rels' $sb.ToString()
    Add-ZipTextEntry $xlsx ('xl/worksheets/_rels/sheet{0}.xml.rels' -f $chartSheetNo) ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships"><Relationship Id="rId1" Type="' + $nsBase + '/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>')

    Add-ZipTextEntry $xlsx 'xl/styles.xml' (Get-StylesXml)

    # workbook.xml
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + $nsBase + '/spreadsheetml/2006/main" xmlns:r="' + $nsBase + '/officeDocument/2006/relationships">')
    [void]$sb.Append('<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300" tabRatio="900"/></bookViews><sheets>')
    foreach ($d in $script:SheetDefs) {
        [void]$sb.Append(('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (ConvertTo-XmlText $d.Name), $d.No))
    }
    [void]$sb.Append('</sheets><definedNames>')
    foreach ($d in $script:SheetDefs) {
        if ($d.FilterRef) {
            $fp = $d.FilterRef.Split(':')
            $abs = [regex]::Replace($fp[0], '^([A-Z]+)(\d+)$', '$$$1$$$2') + ':' + [regex]::Replace($fp[1], '^([A-Z]+)(\d+)$', '$$$1$$$2')
            [void]$sb.Append(('<definedName name="_xlnm._FilterDatabase" localSheetId="{0}" hidden="1">{1}!{2}</definedName>' -f ($d.No - 1), ("'" + $d.Name + "'"), $abs))
        }
    }
    foreach ($d in $script:SheetDefs) {
        if ($d.TitleRow -gt 0) {
            [void]$sb.Append(('<definedName name="_xlnm.Print_Titles" localSheetId="{0}">{1}!${2}:${2}</definedName>' -f ($d.No - 1), ("'" + $d.Name + "'"), $d.TitleRow))
        }
    }
    [void]$sb.Append('</definedNames><calcPr calcId="191029"/></workbook>')
    Add-ZipTextEntry $xlsx 'xl/workbook.xml' $sb.ToString()

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships">')
    for ($i = 1; $i -le $nSheets; $i++) {
        [void]$sb.Append(('<Relationship Id="rId{0}" Type="{1}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $i, $nsBase))
    }
    [void]$sb.Append(('<Relationship Id="rId{0}" Type="{1}/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' -f ($nSheets + 1), $nsBase))
    Add-ZipTextEntry $xlsx 'xl/_rels/workbook.xml.rels' $sb.ToString()

    Add-ZipTextEntry $xlsx '_rels/.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships"><Relationship Id="rId1" Type="' + $nsBase + '/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')

    $ct = 'application/vnd.openxmlformats-officedocument'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="' + $nsBase + '/package/2006/content-types">')
    [void]$sb.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    [void]$sb.Append('<Override PartName="/xl/workbook.xml" ContentType="' + $ct + '.spreadsheetml.sheet.main+xml"/>')
    [void]$sb.Append('<Override PartName="/xl/styles.xml" ContentType="' + $ct + '.spreadsheetml.styles+xml"/>')
    for ($i = 1; $i -le $nSheets; $i++) {
        [void]$sb.Append(('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="{1}.spreadsheetml.worksheet+xml"/>' -f $i, $ct))
    }
    [void]$sb.Append('<Override PartName="/xl/drawings/drawing1.xml" ContentType="' + $ct + '.drawing+xml"/>')
    for ($i = 1; $i -le $chartXmls.Count; $i++) {
        [void]$sb.Append(('<Override PartName="/xl/charts/chart{0}.xml" ContentType="{1}.drawingml.chart+xml"/>' -f $i, $ct))
    }
    [void]$sb.Append('</Types>')
    Add-ZipTextEntry $xlsx '[Content_Types].xml' $sb.ToString()
}
finally {
    $xlsx.Dispose()
    $outStream.Dispose()
}

#endregion

#region ---------- 5. 結果表示 ----------

Write-Host ''
Write-Host '===== 解析結果 ====='
Write-Host ('対象            : {0} ／ {1}' -f ($scopeContainers -join ', '), ($scopeServices -join ', '))
Write-Host ('ログ期間        : {0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss'))
Write-Host ('対象ファイル    : {0:N0} ファイル / {1:N0} 行' -f $files.Count, $totalLines)
Write-Host ('エラー / 警告   : AP エラー {0:N0} 件 / AP 警告 {1:N0} 件 / MW エラー {2:N0} 件 / MW 警告 {3:N0} 件' -f (Get-KindTotal 'AP|ERROR'), (Get-KindTotal 'AP|WARN'), (Get-KindTotal 'MW|ERROR'), (Get-KindTotal 'MW|WARN'))
Write-Host ('SQL クエリ      : {0:N0} 件 ({1:N0} 種類)' -f $script:SqlTotal, $script:SqlGroups.Count)
Write-Host ('出力ファイル    : {0}' -f $outFull)

#endregion
