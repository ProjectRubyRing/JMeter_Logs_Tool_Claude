<#
.SYNOPSIS
    logs_today.zip 内のアプリケーションログ／ミドルウェア(JBoss EAP)ログを解析し、
    エラー・警告のレポートとグラフ、SQL クエリ一覧を Excel(.xlsx) に出力します。

.DESCRIPTION
    zip アーカイブを展開せずに直接読み込み、以下の構造のログを解析します。

      アプリケーションログ : <front|back>/logs/<ECSサービス>/<ログファイル>
      ミドルウェアログ     : <front|back>/logs/<ECSサービス>/mid/<ECSタスクID|current>/<ログファイル>

    mid フォルダー配下にある perf フォルダー内のファイルは調査対象から除外します (解析・検索とも行いません)。

    出力する Excel ブック(Meiryo UI・モノトーン基調)の構成:
      サマリー / グラフ / AP_エラー分析 / AP_エラー一覧 / AP_警告分析 / AP_警告一覧 /
      MW_エラー分析 / MW_エラー一覧 / MW_警告分析 / MW_警告一覧 / SQL一覧 / SQL集計 /
      tracelog抽出 / accesslog一覧 / 検索結果 (-SearchText 指定時) / グラフデータ / 対象ファイル

    ファイル名に tracelog を含むログからは、ApiAuthInterceptor を含み、かつ RequestHeaders または 入力情報 を含む行を
    抽出し、出力日時とともに「tracelog抽出」シートに出力します。

    ファイル名に accesslog を含むアプリケーションログからは、XML で出力されている内容を要素・属性ごとの列に展開し、
    出力日時とともに 1 件 1 行で「accesslog一覧」シートに出力します。

    SQL 文にパラメーター (?) があり、SQL 文のあとにカンマ区切りで実値が出力されている場合は、? を実値に置き換えて
    そのまま実行できる SQL 文に変換し、「SQL一覧」シートに出力します (例: "... WHERE ID = ?, 100" → "... WHERE ID = '100'")。

    ログ形式は、日付・連番などのサフィックスを除いたファイル名ごとに、最初に読み込んだファイルで判定し、
    同じ名前のファイルには以降その形式を適用します。

    解析はファイル単位で作業フォルダーに保存しながら進めます。途中で終了した場合は、同じ条件で再実行すると
    解析済みのファイルを読み飛ばして続きから再開します。

    Excel 本体や追加モジュールは不要です(Windows PowerShell 5.1 / PowerShell 7 で動作)。

    画面から zip ファイル・出力対象・出力先を選んで実行する場合は、同じフォルダーの Invoke-LogAnalysis.bat を
    ダブルクリックします (画面は Invoke-LogAnalysisGui.ps1)。

.PARAMETER ZipPath
    解析対象の zip アーカイブ。既定値は .\logs_today.zip

.PARAMETER Container
    出力対象コンテナ。front / back / all (既定値 all)。複数指定可。

.PARAMETER Service
    出力対象 ECS サービス。inter-api / intra-api / intra-web / sf-api / all (既定値 all)。複数指定可。

.PARAMETER SearchText
    検索する文字列 (複数指定可)。いずれかを含む行を「検索結果」シートに出力します。
    -Container / -Service の指定にかかわらず、zip に含まれるすべてのログを検索します。

.PARAMETER SearchCaseSensitive
    -SearchText の大文字・小文字を区別します (既定では区別しません)。

.PARAMETER SearchTargetOnly
    -SearchText の検索対象を、-Container / -Service で指定した出力対象のログに限定します。

.PARAMETER OutputPath
    出力する xlsx のパス。省略時は zip と同じフォルダーに、出力対象の ECS サービス名とコンテナ名を含む
    LogReport_<ECSサービス名>_<コンテナ名>_yyyyMMdd_HHmmss.xlsx を作成します
    (例: LogReport_inter-api+intra-api_front_20261112_101500.xlsx)。
    既存のフォルダーを指定した場合は、そのフォルダーに同じ規則のファイル名で作成します。

.PARAMETER BucketHours
    グラフ (時間帯別の推移) の集計単位(時間)。1 / 3 / 6 のいずれか (既定値 6)。
    出力した Excel の「グラフ」シートでは、プルダウンで 1 時間 / 3 時間 / 6 時間 を切り替えられます。
    指定した単位が、グラフの初期表示と、分析シートの「最多発生時間帯」の単位になります。

.PARAMETER BucketMinutes
    1 時間 / 3 時間 / 6 時間 以外の集計単位(分)を使う場合に指定します (1～1440)。
    指定した単位をグラフの切り替えの選択肢に加え、初期表示の単位にします (-BucketHours より優先)。

.PARAMETER PeriodDays
    グラフの表示期間(日)。3 / 7 / 14 で直近の日数 (ログの最終日を含む日数)、0 (既定値) ですべての期間。
    出力した Excel の「グラフ」シートでは、プルダウンで 直近 3 日間 / 直近 7 日間 / 直近 14 日間 / すべて を切り替えられます。
    指定した期間がグラフの初期表示になります。

.PARAMETER MaxDetailRows
    エラー一覧／警告一覧の各シートに出力する最大行数 (既定値 50000)。
    超過分は一覧からは省略されますが、分析シート・グラフ・件数には全件が反映されます。

.PARAMETER MaxSqlRows
    SQL一覧シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxSearchRows
    検索結果シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxTraceRows
    tracelog抽出シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxAccessRows
    accesslog一覧シートに出力する最大行数 (既定値 100000)。

.PARAMETER LogEncoding
    ログファイルの文字コード (既定値 utf-8)。例: shift_jis, euc-jp

.PARAMETER WorkPath
    再開用の解析結果を保存する作業フォルダー。省略時は <zip のパス>.work を使用します。
    正常終了時に削除されます。

.PARAMETER Restart
    前回の途中結果を破棄し、最初から解析し直します。

.PARAMETER KeepWork
    正常終了後も作業フォルダーを削除しません。

.PARAMETER PassThru
    レポートの出力後、出力した xlsx ファイル (FileInfo) を返します。
    画面 (Invoke-LogAnalysisGui.ps1) が出力ファイルを受け取るために使います。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1
    カレントフォルダーの logs_today.zip を全コンテナ・全サービス対象で解析します。
    途中で終了した場合は、同じコマンドを再実行すると続きから再開します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -SearchText 'REQ-20261111-0001', 'OutOfMemoryError'
    指定した文字列のいずれかを含む行を、zip 内のすべてのログから「検索結果」シートに出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -ZipPath D:\work\logs_today.zip -Container front -Service inter-api,intra-api
    フロントコンテナの inter-api と intra-api のみを対象にします。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -BucketHours 1 -OutputPath .\sf-api_back.xlsx
    バックコンテナの sf-api を、グラフの初期表示を 1 時間単位にして出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -BucketMinutes 10
    グラフの集計単位の選択肢に 10 分を加え、初期表示を 10 分単位にして出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -BucketHours 1 -PeriodDays 3
    グラフの初期表示を、直近 3 日間・1 時間単位にして出力します。
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$ZipPath = '.\logs_today.zip',

    [string[]]$Container = @('all'),

    [string[]]$Service = @('all'),

    [string[]]$SearchText,

    [switch]$SearchCaseSensitive,

    [switch]$SearchTargetOnly,

    [string]$OutputPath,

    [ValidateSet('1', '3', '6')]
    [int]$BucketHours = 6,

    [ValidateRange(0, 1440)]
    [int]$BucketMinutes = 0,

    [ValidateSet('0', '3', '7', '14')]
    [int]$PeriodDays = 0,

    [ValidateRange(1, 1000000)]
    [int]$MaxDetailRows = 50000,

    [ValidateRange(1, 1000000)]
    [int]$MaxSqlRows = 100000,

    [ValidateRange(1, 1000000)]
    [int]$MaxSearchRows = 100000,

    [ValidateRange(1, 1000000)]
    [int]$MaxTraceRows = 100000,

    [ValidateRange(1, 1000000)]
    [int]$MaxAccessRows = 100000,

    [string]$LogEncoding = 'utf-8',

    [string]$WorkPath,

    [switch]$Restart,

    [switch]$KeepWork,

    [switch]$PassThru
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
$KindLabel = @{ AP = 'アプリケーション'; MW = 'ミドルウェア'; OT = 'その他' }

# レベル → 集計区分
$LevelClass = @{
    FATAL = 'ERROR'; SEVERE = 'ERROR'; ERROR = 'ERROR'; CRITICAL = 'ERROR'
    WARN = 'WARN'; WARNING = 'WARN'
}
$MonthMap = @{ jan = 1; feb = 2; mar = 3; apr = 4; may = 5; jun = 6; jul = 7; aug = 8; sep = 9; oct = 10; nov = 11; dec = 12 }

$MinuteTicks = [long]600000000
$GraphUnitMinutes = @(60, 180, 360)   # グラフ (時間帯別の推移) で切り替えられる集計単位 (分): 1 時間 / 3 時間 / 6 時間
$MaxGraphBuckets = 5000      # グラフ 1 つあたりの最大区間数 (超える集計単位は選択肢から除外する)
$GraphPeriodDays = @(3, 7, 14, 0)     # グラフで切り替えられる表示期間 (日): 直近 3 日間 / 7 日間 / 14 日間 (ログの最終日を含む日数) / すべて (0)
$MaxContLinesEvent = 20      # エラー/警告 1 件あたり保持する継続行(スタックトレース)数
$MaxContLinesSql = 200       # 複数行 SQL の最大行数
$MaxCellChars = 32000
$FormatSampleLines = 300     # ログ形式の判定に使う先頭行数
$CkptMagic = 'LGCK5'         # 再開用ファイルの形式識別子 (保存内容を変更した場合は値を変えること)

# SQL のパラメーター (?) の置換の状態 (0: ? なし / 1: 実値に置換済 / 2: 実値を特定できないため未置換) の表示名
$SqlBindLabels = @('-', '置換済', '未置換')
# 型付きの値 (MyBatis 形式: 値(型)) のうち、数値のまま埋め込む型
$SqlNumericTypes = @{ Integer = 1; Long = 1; Short = 1; Byte = 1; BigDecimal = 1; BigInteger = 1; Double = 1; Float = 1 }

# アプリケーションログでは、レベルにかかわらず、この文字列を含む行もエラーとして扱う (大文字・小文字を区別する)
$ApErrorText = '例外が発生しました'
$OrdinalCmp = [System.StringComparison]::Ordinal

# tracelog 抽出: ファイル名に $TraceFileWord を含むログから、$TraceRequired を含み、かつ $TraceKeywords のいずれかを含む行を抽出する
# (いずれも大文字・小文字を区別しない)
$TraceFileWord = 'tracelog'
$TraceRequired = 'ApiAuthInterceptor'
$TraceKeywords = @('RequestHeaders', '入力情報')
$TraceSheetName = 'tracelog抽出'
$TraceCmp = [System.StringComparison]::OrdinalIgnoreCase

# accesslog 一覧: ファイル名に $AccessFileWord を含むアプリケーションログから、XML で出力されている内容を列に展開して出力する
# (ファイル名の大文字・小文字は区別しない)
$AccessFileWord = 'accesslog'
$AccessSheetName = 'accesslog一覧'
$MaxAccessEntryChars = 200000   # 1 件 (タイムスタンプ行 + 継続行) として読み込む最大文字数
$MaxAccessEntryLines = 3000     # 同 最大行数
$MaxAccessPairs = 300           # 1 件から取り出す項目 (要素・属性) の最大数
$MaxAccessCols = 250            # シートに列として出力する項目の最大数 (超過分は「その他の項目」列にまとめる)
$AccessTextName = '(テキスト)'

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
$ReSqlEnd = New-Object regex('\n\s*(?:at\s+[\w.$]+|Caused by:|\.\.\.\s*\d+\s+more)|\n\s*\n|;\s|;$|\n\s*(?:==>|<==|###)|\s\{executed in', $roIC)
$ReSqlType = New-Object regex('^(?:/\*.*?\*/\s*)?\{?\s*(?:\?\s*=\s*)?(?<t>[A-Za-z]+)', $roIS)
$ReSqlNormStr = New-Object regex("'(?:[^']|'')*'", $roC)
$ReSqlNormNum = New-Object regex('\b\d+(?:\.\d+)?\b', $roC)
$ReSqlNormIn  = New-Object regex('\(\s*\?(?:\s*,\s*\?)+\s*\)', $roC)

# SQL のパラメーター (?) の実値への置き換え
# 字句: 文字列リテラル / 引用符で囲んだ識別子 / コメント (これらの中の ? はプレースホルダーではない) / プレースホルダー (JPQL の ?1 は除く)
$ReSqlLex = New-Object regex((
        "'(?:[^']|'')*(?:'|\z)" +
        '|"[^"]*(?:"|\z)' +
        '|`[^`]*(?:`|\z)' +
        '|/\*[\s\S]*?(?:\*/|\z)' +
        '|--[^\r\n]*' +
        '|\?(?![0-9])'), $roC)
$ReSqlOpen  = New-Object regex('[(\[{]', $roC)
$ReSqlClose = New-Object regex('[)\]}]', $roC)
# 実値を SQL 文のあとに続けて出力しない SQL の出力 (MyBatis の ==> Preparing:、Hibernate の SQL ログ (Hibernate: / org.hibernate.SQL)、
# log4jdbc の jdbc.sqlonly / jdbc.sqltiming、jboss.jdbc.spy、MyBatis の例外メッセージ (### SQL:))。ロガー名とメッセージの両方に使う
$ReSqlNoInline = New-Object regex((
        '==>\s*Preparing:|(?-i:Hibernate:)|(?-i:(?:org|o)\.(?:hibernate|h)\.SQL)(?:_SLOW)?(?![\w.])' +
        '|(?<![\w.])jdbc\.sql(?:only|timing)|jboss\.jdbc\.spy|###\s*SQL\s*:'), $roIC)
# 実値の前に付く見出し (params: / params= / bind => / パラメータ： など)
$sqlBindLabel = '(?<![\w$#.])(?:(?:bind[ _-]?(?:param(?:eter)?s?|values?|variables?|vars?)|binds?|param(?:eter)?s?|args?|arguments?|values?)[ \t]*(?:=>|[:=])' +
    '|(?:バインド(?:値|変数|パラメー?ター?)?|パラメー?ター?|引数|値)[ \t]*(?:=>|[:=：＝]))'
$ReSqlBindLabel = New-Object regex($sqlBindLabel, $roIC)
# 括弧で囲まれた SQL 文の閉じ括弧のあとに続く、実値の並びの始まり (", 値" / ", params=[値]" / "params=[値]")
$ReSqlBindTailHead = New-Object regex(('^[ \t]*(?:,[ \t]*(?:' + $sqlBindLabel + '[ \t]*)?|' + $sqlBindLabel + '[ \t]*)'), $roIC)
# SQL 文の終わりとして不自然な末尾 (演算子・キーワードで終わっている)
$ReSqlIncomplete = New-Object regex((
        '(?:[=<>!+\-,(.|]|(?<!/)\*|(?<!\*)/|\b(?:AND|OR|NOT|WHERE|FROM|SELECT|SET|BY|ON|JOIN|IN|IS|LIKE|BETWEEN|VALUES|INTO|UPDATE|AS|WHEN|THEN|ELSE|CASE|' +
        'HAVING|UNION|DISTINCT|ESCAPE|EXISTS|CALL|WITH|USING|TOP|LIMIT|OFFSET|FETCH|ALL|ANY|SOME|MERGE|INSERT|DELETE|TABLE))\s*\z'), $roIC)
# 最後のプレースホルダーのあとが「, 値」だけになっていないか (区切りのカンマを含む値で区切り位置を誤っていないか) の判定用
$ReSqlLeadComma = New-Object regex('^\s*,', $roC)
$ReSqlStructure = New-Object regex((
        '[()=<>|]|\b(?:FROM|WHERE|AND|OR|ORDER|GROUP|BY|HAVING|UNION|INTERSECT|EXCEPT|MINUS|JOIN|ON|SET|VALUES|SELECT|LIMIT|OFFSET|FETCH|FOR|RETURNING|INTO|' +
        'WHEN|THEN|ELSE|END|AS|IN|IS|NOT|LIKE|BETWEEN|ESCAPE|CONNECT|START|WITH|ROWS|ONLY|NULL|CASE|ASC|DESC|NULLS|USING|DEFAULT|SYSDATE|SYSTIMESTAMP|' +
        'CURRENT_DATE|CURRENT_TIMESTAMP)\b'), $roIC)
# 整数を数値のまま埋め込むプレースホルダーの直前 (LIMIT ? / LIMIT ?, ? / OFFSET ? / TOP (?) / FETCH FIRST ? / ROWNUM <= ?)
$ReSqlNumContext = New-Object regex('(?:\b(?:LIMIT|OFFSET|TOP|FIRST|NEXT)|\bROWNUM\s*<=?|\bLIMIT\s+[^\s,]+\s*,)\s*\(?\s*\z', $roIC)
# 型付きの値 (MyBatis 形式: 値(型))
$ReSqlBindTyped = New-Object regex((
        '^(?<v>[\s\S]*?)\((?<t>String|Integer|Long|Short|Byte|BigDecimal|BigInteger|Double|Float|Boolean|Character|Timestamp|Date|Time|' +
        'LocalDate|LocalDateTime|LocalTime|OffsetDateTime|ZonedDateTime|Instant|UUID|Object|byte\[\])\)\z'), $roC)
$ReSqlQuoted  = New-Object regex("^'(?:[^']|'')*'\z", $roC)
$ReSqlInteger = New-Object regex('^[0-9]+\z', $roC)
$ReSqlNumber  = New-Object regex('^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\z', $roC)
$SqlBracketChars = [char[]]'[]'

$ReXmlInvalid = New-Object regex('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', $roC)
$ReFileDate   = New-Object regex('(?<!\d)(?<y>20\d{2})[-_.]?(?<m>0[1-9]|1[0-2])[-_.]?(?<d>0[1-9]|[12]\d|3[01])(?!\d)', $roC)
$ReSkipExt    = New-Object regex('\.(?:zip|jar|war|ear|class|hprof|png|jpe?g|gif|pdf|bin|exe|dll|so|7z|tar|tgz|bz2|xz|jfr)$', $roIC)
$ReZipPath    = New-Object regex('(?:^|/)(?<c>front|back)/logs/(?<s>[^/]+)/(?<rest>.+)$', $roIC)
# 調査対象から除外するパス: mid フォルダー配下にある perf フォルダー内のファイル (mid/perf/... 、mid/<ECSタスクID>/perf/... など)
$ReExcludePath = New-Object regex('(?:^|/)mid/(?:[^/]+/)*?perf/', $roIC)
# 出力ファイル名に使えない文字 (名前の区切りに使う + と空白も置換する)
$ReFileNameInvalid = New-Object regex('[\\/:*?"<>|+\s\x00-\x1F]', $roC)

# accesslog の XML 解析
$ReXmlTagStart  = New-Object regex('<(?:[A-Za-z_][\w.:-]*[\s/>]|\?xml\s)', $roC)                  # XML の開始位置
$ReXmlOpen      = New-Object regex('<[A-Za-z_][^<>]*(?<!/)>', $roC)                                # 開始タグ
$ReXmlClose     = New-Object regex('</[A-Za-z_][^<>]*>', $roC)                                     # 終了タグ
$ReXmlSelfClose = New-Object regex('<[A-Za-z_][^<>]*/>', $roC)                                     # 空要素タグ
$ReXmlHasClose  = New-Object regex('</[A-Za-z_]|/>', $roC)
$ReXmlProlog    = New-Object regex('<\?xml\b[^>]*\?>|<!DOCTYPE[^>\[]*(?:\[[^\]]*\])?\s*>', $roIC)   # XML 宣言・DOCTYPE
$ReXmlBareAmp   = New-Object regex('&(?![A-Za-z][A-Za-z0-9]{0,31};|#[0-9]{1,7};|#x[0-9A-Fa-f]{1,6};)', $roC)   # エスケープされていない &
$ReXmlLeaf      = New-Object regex('<(?<n>[A-Za-z_][\w.:-]*)(?:\s[^<>]*)?>(?<v>[^<>]*)</\k<n>\s*>', $roC)    # 簡易抽出用: <名前>値</名前>

# ファイル名からサフィックス (圧縮拡張子・日付・タスクID・連番) を除くための正規表現
$ReNameCompress = New-Object regex('\.(?:gz|bz2|z)$', $roIC)
$ReNameDate     = New-Object regex('[-_.]?(?<!\d)20\d{2}[-_.]?(?:0[1-9]|1[0-2])[-_.]?(?:0[1-9]|[12]\d|3[01])(?:[-_.T]?\d{2}(?:[-_.:]?\d{2}){0,2})?(?!\d)', $roC)
$ReNameHexId    = New-Object regex('[-_.]?(?<![0-9a-f])[0-9a-f]{32}(?![0-9a-f])', $roIC)
$ReNameSeq      = New-Object regex('[-_.]\d{1,6}(?=$|[-_.])', $roC)

#endregion

#region ---------- ログ形式の定義 ----------
# 日付・連番などのサフィックスを除いたファイル名ごとに、最初に読み込んだファイルの先頭行から形式を判定し、
# 同じ名前のファイルには以降その形式を適用する。
# @(ID, 表示名, ヘッダー行の正規表現) を上から順に評価する (個別性の高いものを上に置く)。
# 正規表現のグループ: y/mo/d/h/mi/s/f = 日時、lv = レベル、lg = ロガー、th = スレッド、msg = メッセージ
$tsFullPat = '(?<y>\d{4})[-/](?<mo>\d{1,2})[-/](?<d>\d{1,2})[T\s](?<h>\d{1,2}):(?<mi>\d{2}):(?<s>\d{2})' + $tsFrac + '(?:Z|[+-]\d{2}:?\d{2})?'
$tsTimePat = '(?<h>\d{2}):(?<mi>\d{2}):(?<s>\d{2})' + $tsFrac
$lvPat = '(?<lv>' + $levelTokens + ')'
$jbossTail = '\s+' + $lvPat + '\s+\[(?<lg>[^\]]*)\]\s+\((?<th>(?:[^()]|\([^()]*\))*)\)\s?(?<msg>.*)$'
$LogFormatDefs = @(
    @('jboss', 'JBoss EAP 標準 (日時 レベル [ロガー] (スレッド) メッセージ)',
        ('^' + $tsFullPat + $jbossTail)),
    @('jboss-time', 'JBoss EAP コンソール (時刻 レベル [ロガー] (スレッド) メッセージ)',
        ('^' + $tsTimePat + $jbossTail)),
    @('spring', 'Spring Boot 標準 (日時 レベル PID --- [スレッド] ロガー : メッセージ)',
        ('^' + $tsFullPat + '\s+' + $lvPat + '\s+\d+\s+---\s+(?:\[[^\]]*\]\s+)?\[(?<th>[^\]]*)\]\s+(?<lg>\S+)\s*:\s?(?<msg>.*)$')),
    @('logback-thread', 'Logback / Log4j (日時 [スレッド] レベル ロガー - メッセージ)',
        ('^' + $tsFullPat + '\s+\[(?<th>[^\]]*)\]\s+' + $lvPat + '\s+(?<lg>[^\s:]+)\s*(?:-|:)\s?(?<msg>.*)$')),
    @('logback-level', 'Logback / Log4j (日時 レベル [スレッド] ロガー - メッセージ)',
        ('^' + $tsFullPat + '\s+\[?' + $lvPat + '\]?\s+(?:\[(?<th>[^\]]*)\]\s+)?(?<lg>[A-Za-z_][\w$]*(?:\.[\w$]+)*)\s*(?:-|:)\s+(?<msg>.*)$')),
    @('level-first', 'レベル先頭 ([レベル] 日時 メッセージ)',
        ('^\[?' + $lvPat + '\s*\]?:?\s+\[?' + $tsFullPat + '\]?\s*(?<msg>.*)$')),
    @('jvm', 'JVM 統合ログ ([日時][レベル][タグ] メッセージ)',
        ('^\[' + $tsFullPat + '\]\[(?<lv>[A-Za-z]+)\s*\](?:\[(?<lg>[^\]]*)\])?\s*(?<msg>.*)$'))
)
$LogFormats = New-Object System.Collections.Generic.List[object]
$LogFormatById = @{}
foreach ($def in $LogFormatDefs) {
    $fmtObj = [pscustomobject]@{ Id = $def[0]; Name = $def[1]; Regex = (New-Object regex($def[2], $roC)) }
    $LogFormats.Add($fmtObj)
    $LogFormatById[$def[0]] = $fmtObj
}
# 個別の正規表現を持たない形式 (行ごとに JSON / 行頭タイムスタンプ + レベルを自動認識して解析する)
$FmtJson = [pscustomobject]@{ Id = 'json'; Name = 'JSON (1 行 1 エントリ)'; Regex = $null }
$FmtGeneric = [pscustomobject]@{ Id = 'generic'; Name = '汎用 (行頭の日時 + レベルを自動認識)'; Regex = $null }
$LogFormatById['json'] = $FmtJson
$LogFormatById['generic'] = $FmtGeneric

# 形式の判定方法 (再開用ファイルに保存するコード → 表示名)
$FormatByLabel = @{
    'new'      = 'このファイルで判定'
    'cache'    = '同名ファイルの判定結果を適用'
    'redetect' = '同名ファイルの形式と一致しないため再判定'
    'none'     = '判定不可 (汎用形式で解析)'
}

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

function Get-FileNamePart {
    # 出力ファイル名に埋め込む名前の並び (例: inter-api+intra-api)。
    # ファイル名に使えない文字は _ に置き換え、長くなりすぎる場合は末尾を「+他N件」に省略する
    param([string[]]$Names, [int]$MaxLength = 80)
    $sb = New-Object System.Text.StringBuilder
    $used = 0
    foreach ($n in $Names) {
        $safe = $script:ReFileNameInvalid.Replace([string]$n, '_').Trim('.')
        if ($safe.Length -eq 0) { $safe = '_' }
        if ($safe.Length -gt $MaxLength) { $safe = $safe.Substring(0, $MaxLength) }
        if ($used -gt 0) {
            if (($sb.Length + 1 + $safe.Length) -gt $MaxLength) { break }
            [void]$sb.Append('+')
        }
        [void]$sb.Append($safe)
        $used++
    }
    if ($used -eq 0) { return 'none' }
    if ($used -lt $Names.Length) { [void]$sb.Append(('+他{0}件' -f ($Names.Length - $used))) }
    return $sb.ToString()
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

function Find-SqlBracket {
    # Text の Index にある [ に対応する ] の位置、または ] に対応する [ の位置を返す (見つからない場合は -1)
    param([string]$Text, [int]$Index)
    $forward = ($Text[$Index] -eq '[')
    $depth = 0
    $i = $Index
    while ($i -ge 0 -and $i -lt $Text.Length) {
        if ($forward) { $i = $Text.IndexOfAny($script:SqlBracketChars, $i) }
        else { $i = $Text.LastIndexOfAny($script:SqlBracketChars, $i) }
        if ($i -lt 0) { return -1 }
        if ($Text[$i] -eq '[') { $depth++ } else { $depth-- }
        if ($depth -eq 0) { return $i }
        if ($forward) { $i++ } else { $i-- }
    }
    return -1
}

function Get-SqlBindTokens {
    # Text の Lo～Hi の範囲を末尾から順にカンマで区切り、値を取り出す (最大 Max 個)。
    # 単一引用符で囲まれた値 ('a,b' など) は、中のカンマでは区切らない。
    # 戻り値: @(区切りのカンマの位置, 値) の List (末尾の値から順)。範囲の先頭の値の区切りの位置は Lo - 1
    param([string]$Text, [int]$Lo, [int]$Hi, [int]$Max)
    $list = New-Object System.Collections.Generic.List[object]
    $quote = [char]39
    $end = $Hi
    while ($list.Count -lt $Max) {
        $e = $end
        while ($e -gt $Lo -and [char]::IsWhiteSpace($Text[$e - 1])) { $e-- }
        $vs = -1
        $sep = $Lo - 1
        if ($e -gt ($Lo + 1) -and $Text[$e - 1] -eq $quote) {
            # 単一引用符で囲まれた値: 対応する開きの引用符を探す ('' は引用符を重ねたもの)
            $q = $e - 2
            while ($q -ge $Lo) {
                $q = $Text.LastIndexOf($quote, $q, $q - $Lo + 1)
                if ($q -lt 0) { break }
                if ($q -gt $Lo -and $Text[$q - 1] -eq $quote) { $q -= 2 } else { break }
            }
            if ($q -ge $Lo) {
                $p = $q
                while ($p -gt $Lo -and [char]::IsWhiteSpace($Text[$p - 1])) { $p-- }
                if ($p -eq $Lo) { $vs = $q }
                elseif ($Text[$p - 1] -eq ',') { $vs = $q; $sep = $p - 1 }
            }
        }
        if ($vs -lt 0) {
            if ($end -gt $Lo) { $sep = $Text.LastIndexOf([char]',', $end - 1, $end - $Lo) }
            if ($sep -lt $Lo) { $sep = $Lo - 1 }
            $vs = $sep + 1
        }
        $list.Add(@($sep, $Text.Substring($vs, $e - $vs)))
        if ($sep -lt $Lo) { break }
        $end = $sep
    }
    return , $list
}

function Split-SqlBindList {
    # 実値の並び ("値, 値" または "[値, 値]") を値ごとに分割する (並びとみなせない場合は $null)
    param([string]$Text)
    $t = $Text.Trim()
    if ($t.Length -gt 0 -and $t[0] -eq '[') {
        $c = Find-SqlBracket $t 0
        if ($c -lt 0) { return $null }
        $t = $t.Substring(1, $c - 1).Trim()
    }
    elseif ($t.IndexOf([char]10) -ge 0) {
        return $null        # 括弧で囲まれていない並びは 1 行に限る
    }
    $result = New-Object System.Collections.Generic.List[string]
    if ($t.Length -gt 0) {
        $toks = Get-SqlBindTokens $t 0 $t.Length ([int]::MaxValue)
        for ($i = $toks.Count - 1; $i -ge 0; $i--) { $result.Add([string]$toks[$i][1]) }
    }
    return , $result
}

function Test-SqlBindBoundary {
    # Text の Pos より前を SQL 文、後ろを Count 個の実値とみなせるかを判定する
    # Lex: Text の字句 ($ReSqlLex の一致結果)、Ph: プレースホルダーの位置 (昇順)
    param([string]$Text, $Lex, $Ph, [int]$Pos, [int]$Count)

    # Pos より前のプレースホルダーの個数が、実値の個数と一致する
    $n = 0
    $last = -1
    foreach ($i in $Ph) {
        if ($i -ge $Pos) { break }
        $n++
        $last = $i
    }
    if ($n -eq 0 -or $n -ne $Count) { return $false }

    # 文字列リテラル・コメントの途中で区切っておらず、括弧の対応がとれている
    $sb = New-Object System.Text.StringBuilder
    $at = 0
    foreach ($x in $Lex) {
        $xi = $x.Index
        if ($xi -ge $Pos) { break }
        if ($x.Length -eq 1 -and $Text[$xi] -eq '?') { continue }
        if (($xi + $x.Length) -gt $Pos) { return $false }
        [void]$sb.Append($Text, $at, $xi - $at)
        $at = $xi + $x.Length
    }
    [void]$sb.Append($Text, $at, $Pos - $at)
    $plain = $sb.ToString()
    if ($script:ReSqlOpen.Matches($plain).Count -ne $script:ReSqlClose.Matches($plain).Count) { return $false }

    # SQL 文が演算子・キーワードで終わっていない
    $sqlText = $Text.Substring(0, $Pos).TrimEnd()
    if ($sqlText.Length -eq 0) { return $false }
    if ($sqlText.Length -gt 40) { $sqlText = $sqlText.Substring($sqlText.Length - 40) }
    if ($script:ReSqlIncomplete.IsMatch($sqlText)) { return $false }

    # 最後のプレースホルダーのあとが「, 値」だけになっていない (区切りのカンマを含む値で、区切り位置を誤っていない)
    $after = $Text.Substring($last + 1, $Pos - $last - 1)
    if ($script:ReSqlLeadComma.IsMatch($after) -and -not $script:ReSqlStructure.IsMatch($after)) { return $false }
    return $true
}

function ConvertTo-SqlLiteral {
    # パラメーターの実値 1 つを、SQL 文に埋め込むリテラルに変換する。Before: プレースホルダーの直前の SQL 文
    #   - 型の分からない値は、数値も含めて文字列リテラル ('...') にする
    #     (数値の列にも暗黙の型変換で一致し、文字列の列では索引を使った検索になるため、そのまま実行でき実行計画も変わらない)
    #   - null は NULL、すでに '...' で囲まれた値はそのまま、"..." で囲まれた値は引用符を除いた文字列
    #   - LIMIT / OFFSET / TOP / FETCH FIRST / ROWNUM の直後の整数は数値のまま
    #   - MyBatis 形式の型付きの値 (例: 1(Integer)、abc(String)) は、数値型・Boolean はそのまま、それ以外は文字列リテラル
    param([string]$Value, [string]$Before)
    $v = $Value.Trim()
    $type = ''
    if ($v.EndsWith(')', $script:OrdinalCmp)) {
        $tm = $script:ReSqlBindTyped.Match($v)
        if ($tm.Success) {
            $v = $tm.Groups['v'].Value
            $type = $tm.Groups['t'].Value
        }
    }
    if ($type.Length -eq 0) {
        if ($v -eq 'null') { return 'NULL' }
        if ($v.Length -gt 0 -and $v[0] -eq "'" -and $script:ReSqlQuoted.IsMatch($v)) { return $v }
        if ($v.Length -ge 2 -and $v[0] -eq '"' -and $v[$v.Length - 1] -eq '"') { $v = $v.Substring(1, $v.Length - 2) }
        elseif ($script:ReSqlInteger.IsMatch($v) -and $script:ReSqlNumContext.IsMatch($Before)) { return $v }
    }
    elseif ($script:SqlNumericTypes.ContainsKey($type)) {
        if ($script:ReSqlNumber.IsMatch($v)) { return $v }
    }
    elseif ($type -eq 'Boolean' -and ($v -eq 'true' -or $v -eq 'false')) {
        return $v.ToLowerInvariant()
    }
    return "'" + $v.Replace("'", "''") + "'"
}

function Merge-SqlBindValue {
    # SQL 文のパラメーター (?) を、SQL 文のあとにカンマ区切りで出力されている実値に置き換え、そのまま実行できる SQL 文にする。
    #   Text  : SQL 文と、そのあとに続く実値
    #   Tail  : SQL 文が括弧で囲まれていた場合の、閉じ括弧より後ろ (同じ行のみ)。括弧で囲まれていない場合は $null
    #   Inline: SQL 文のあとに実値が続く出力か ($false の場合はプレースホルダーの有無だけを判定する)
    # 実値の並びとして扱う形式:
    #   SQL, 値, 値 / SQL, [値, 値] / SQL [値, 値] / SQL, params: 値, 値 / SQL params=[値, 値] (見出しは $ReSqlBindLabel) /
    #   [SQL], 値, 値 / sql=[SQL], params=[値, 値]
    # 戻り値: @(状態, 実値を埋め込んだ SQL 文, 埋め込む前の SQL 文)。状態は 0: プレースホルダーなし / 1: 置換済 / 2: 未置換
    param([string]$Text, $Tail, [bool]$Inline)

    $lex = $script:ReSqlLex.Matches($Text)
    $ph = New-Object System.Collections.Generic.List[int]
    foreach ($x in $lex) {
        if ($x.Length -eq 1 -and $Text[$x.Index] -eq '?') { $ph.Add($x.Index) }
    }
    if ($ph.Count -eq 0) { return , @(0, $null, $null) }
    if (-not $Inline) { return , @(2, $null, $null) }

    $values = $null
    $sqlEnd = $Text.Length       # SQL 文の終わり (この位置より後ろが実値)
    if ($null -ne $Tail) {
        # 括弧で囲まれた SQL 文: 閉じ括弧のあとの「, 値, 値」「, params=[値, 値]」
        $hm = $script:ReSqlBindTailHead.Match($Tail)
        if ($hm.Success) {
            $list = Split-SqlBindList $Tail.Substring($hm.Length)
            if ($null -ne $list -and (Test-SqlBindBoundary $Text $lex $ph $sqlEnd $list.Count)) { $values = $list }
        }
    }
    else {
        # (1) 見出し (params= など) のあとの実値 (後ろの見出しから順に試す)
        $labels = $script:ReSqlBindLabel.Matches($Text)
        for ($i = $labels.Count - 1; $i -ge 0 -and $null -eq $values; $i--) {
            $lm = $labels[$i]
            $list = Split-SqlBindList $Text.Substring($lm.Index + $lm.Length)
            if ($null -eq $list) { continue }
            $p = $lm.Index
            while ($p -gt 0 -and ([char]::IsWhiteSpace($Text[$p - 1]) -or ',/|'.IndexOf($Text[$p - 1]) -ge 0)) { $p-- }
            if (Test-SqlBindBoundary $Text $lex $ph $p $list.Count) {
                $values = $list
                $sqlEnd = $p
            }
        }

        # (2) 末尾の [値, 値]
        if ($null -eq $values) {
            $e = $Text.Length
            while ($e -gt 0 -and [char]::IsWhiteSpace($Text[$e - 1])) { $e-- }
            if ($e -gt 0 -and $Text[$e - 1] -eq ']') {
                $o = Find-SqlBracket $Text ($e - 1)
                if ($o -gt 0) {
                    $p = $o
                    while ($p -gt 0 -and [char]::IsWhiteSpace($Text[$p - 1])) { $p-- }
                    $sepOk = ($p -lt $o)
                    if ($p -gt 0 -and $Text[$p - 1] -eq ',') {
                        $sepOk = $true
                        $p--
                        while ($p -gt 0 -and [char]::IsWhiteSpace($Text[$p - 1])) { $p-- }
                    }
                    if ($sepOk) {
                        $list = Split-SqlBindList $Text.Substring($o, $e - $o)
                        if ($null -ne $list -and (Test-SqlBindBoundary $Text $lex $ph $p $list.Count)) {
                            $values = $list
                            $sqlEnd = $p
                        }
                    }
                }
            }
        }

        # (3) 末尾のカンマ区切りの実値。末尾から値を 1 つずつ増やし、区切りより前のプレースホルダーの個数と値の個数が一致する位置で区切る
        if ($null -eq $values) {
            $toks = Get-SqlBindTokens $Text 0 $Text.Length ($ph.Count + 1)
            $n = $ph.Count
            for ($m = 1; $m -le $toks.Count; $m++) {
                $sep = [int]$toks[$m - 1][0]
                if ($sep -lt 0) { break }
                while ($n -gt 0 -and $ph[$n - 1] -gt $sep) { $n-- }
                if ($n -lt $m) { break }
                if ($n -eq $m) {
                    # 実値は、SQL 文の最後に続けて 1 行で出力されているものに限る
                    if ($Text.IndexOf([char]10, $sep) -lt 0 -and (Test-SqlBindBoundary $Text $lex $ph $sep $m)) {
                        $values = New-Object string[] $m
                        for ($j = 0; $j -lt $m; $j++) { $values[$j] = [string]$toks[$m - 1 - $j][1] }
                        $sqlEnd = $sep
                    }
                    break
                }
            }
        }
    }
    if ($null -eq $values) { return , @(2, $null, $null) }

    # 実値を埋め込んだ SQL 文を組み立てる (文字列リテラル内の空白・改行はそのまま、それ以外の連続する空白・改行は 1 つの空白にする)
    $sb = New-Object System.Text.StringBuilder
    $at = 0
    $k = 0
    foreach ($x in $lex) {
        $xi = $x.Index
        if ($xi -ge $sqlEnd) { break }
        if ($xi -gt $at) { [void]$sb.Append($script:ReWs.Replace($Text.Substring($at, $xi - $at), ' ')) }
        $c = $Text[$xi]
        if ($x.Length -eq 1 -and $c -eq '?') {
            $c0 = [Math]::Max(0, $xi - 40)
            [void]$sb.Append((ConvertTo-SqlLiteral $values[$k] $Text.Substring($c0, $xi - $c0)))
            $k++
        }
        elseif ($c -eq '-') {
            # 行コメントは、1 行にまとめても後ろの SQL を打ち消さないようブロックコメントにする
            [void]$sb.Append('/*').Append($script:ReWs.Replace($x.Value.Substring(2).Replace('*/', '* /'), ' ')).Append(' */')
        }
        elseif ($c -eq '/') {
            [void]$sb.Append($script:ReWs.Replace($x.Value, ' '))
        }
        else {
            [void]$sb.Append($x.Value)
        }
        $at = $xi + $x.Length
    }
    if ($at -lt $sqlEnd) { [void]$sb.Append($script:ReWs.Replace($Text.Substring($at, $sqlEnd - $at), ' ')) }
    return , @(1, $sb.ToString(), $script:ReWs.Replace($Text.Substring(0, $sqlEnd), ' '))
}

function Get-SqlFromText {
    # ログ 1 エントリ分のテキストから SQL 文を抽出する (見つからない場合は $null)
    # SQL 文にパラメーター (?) があり、SQL 文のあとにカンマ区切りで実値が出力されている場合は、実値を埋め込んでそのまま実行できる形にする
    #   Logger: ロガー名 (実値を SQL 文のあとに続けて出力しないロガーかの判定に使う)
    # 戻り値: @(SQL 文, 実値を埋め込む前の SQL 文 (集計用。埋め込まなかった場合は空文字), パラメーターの置換の状態 (0: ? なし / 1: 置換済 / 2: 未置換))
    param([string]$Text, [string]$Logger)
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
    # MyBatis の Preparing、Hibernate の SQL ログなどは実値を別の行に出力するため、SQL 文のあとに続く値を実値とみなさない
    $inline = -not $script:ReSqlNoInline.IsMatch($Logger)
    if ($inline -and $start -gt 0 -and $script:ReSqlNoInline.Match($Text, 0, $start).Success) { $inline = $false }

    $sql = $Text.Substring($start)
    $tail = $null
    if ($start -gt 0) {
        $prev = $Text[$start - 1]
        $cut = $null
        if ($prev -eq '[') { $cut = Get-BalancedCut $sql '[' ']' }
        elseif ($prev -eq '(') { $cut = Get-BalancedCut $sql '(' ')' }
        if ($null -ne $cut) {
            if ($cut.Length -lt $sql.Length) {
                # 閉じ括弧より後ろ (同じ行のみ): "[SQL], 値, 値" の形式の実値
                $tail = $sql.Substring($cut.Length + 1)
                $nl = $tail.IndexOf([char]10)
                if ($nl -ge 0) { $tail = $tail.Substring(0, $nl) }
            }
            $sql = $cut
        }
    }
    $e = $script:ReSqlEnd.Match($sql)
    if ($e.Success) { $sql = $sql.Substring(0, $e.Index) }

    $template = ''
    $state = 0
    if ($sql.IndexOf([char]'?') -ge 0) {
        try {
            $mv = Merge-SqlBindValue $sql $tail $inline
            $state = [int]$mv[0]
            if ($state -eq 1) {
                $sql = [string]$mv[1]
                $template = ([string]$mv[2]).Trim().TrimEnd(';')
            }
        }
        catch {
            # 想定外の形式で置き換えに失敗した場合も、ログの解析は続ける (置き換えずに出力する)
            $state = 2
        }
    }
    if ($state -ne 1) { $sql = $script:ReWs.Replace($sql, ' ') }
    $sql = $sql.Trim().TrimEnd(';')
    if ($sql.Length -lt 10) { return $null }
    if ($sql.Length -gt 8000) { $sql = $sql.Substring(0, 8000) + ' …(省略)' }
    if ($template.Length -gt 8000) { $template = $template.Substring(0, 8000) + ' …(省略)' }
    return , @($sql, $template, $state)
}

function Add-SqlRecord {
    # Template: パラメーター (?) を実値に置き換える前の SQL 文 (置き換えていない場合は空文字)
    # Bind: パラメーターの置換の状態 (0: ? なし / 1: 置換済 / 2: 未置換)
    param($File, [datetime]$Time, [int]$LineNo, [string]$Sql, [string]$Template, [int]$Bind)

    $type = ''
    $tm = $script:ReSqlType.Match($Sql)
    if ($tm.Success) { $type = $tm.Groups['t'].Value.ToUpperInvariant() }

    $File.Sql++
    $script:SqlTotal++
    $script:SqlBindCounts[$Bind]++
    $scopeKey = $File.Container + '|' + $File.Service
    $script:SqlCounts[$scopeKey] = [int]$script:SqlCounts[$scopeKey] + 1

    if ($script:SqlRows.Count -lt $script:MaxSqlRows) {
        $script:SqlRows.Add(@($Time, $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $type, $Sql, $script:SqlBindLabels[$Bind]))
    }

    # 集計用: リテラルをプレースホルダーに置き換えたものをキーにして同一 SQL をまとめる
    # (パラメーターを実値に置き換えた SQL 文は、置き換える前の SQL 文でまとめる)
    # (表示には、代表ログ (グループを作成した出力) の SQL を実際の値のまま使う)
    $norm = $Sql
    if ($Template.Length -gt 0) { $norm = $Template }
    $norm = $script:ReSqlNormStr.Replace($norm, '?')
    $norm = $script:ReSqlNormNum.Replace($norm, '?')
    $norm = $script:ReSqlNormIn.Replace($norm, '(?, ...)')
    $grp = $null
    if (-not $script:SqlGroups.TryGetValue($norm, [ref]$grp)) {
        $grp = [pscustomobject]@{
            Type = $type; Count = 0; First = $Time; Last = $Time
            Scopes = (New-Object 'System.Collections.Generic.SortedDictionary[string,int]')
            SampleFile = ($File.Container + '/' + $File.Service + '/' + $File.RelPath); SampleLine = $LineNo; SampleSql = $Sql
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
    # テキスト形式ログの 1 エントリ (ヘッダー行 + 継続行) を確定し、再開用ファイルに記録する
    # Logger: 判定済みのログ形式で取り出したロガー名 ($null の場合は Rest から推定する)
    param([datetime]$Time, [string]$Level, $Class, [int]$LineNo, $Logger, [string]$Rest, $Cont)

    if ($null -eq $Class) {
        # SQL 抽出のみが目的のエントリ (INFO / DEBUG など)
        $full = $Rest
        if ($Cont.Count -gt 0) { $full = $Rest + "`n" + [string]::Join("`n", $Cont.ToArray()) }
        $sql = Get-SqlFromText $full ([string]$Logger)
        if ($null -ne $sql) { Write-SqlRecord $Time $LineNo $sql }
        return
    }

    if ($null -ne $Logger) {
        $logger = [string]$Logger
        $msg = $Rest.Trim()
    }
    else {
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
    }

    $contText = ''
    if ($Cont.Count -gt 0) { $contText = [string]::Join("`n", $Cont.ToArray()) }

    $evMsg = $msg
    if ($evMsg.Length -eq 0) {
        foreach ($cl in $Cont) {
            if ($cl.Trim().Length -gt 0) { $evMsg = $cl.Trim(); break }
        }
    }
    Write-EventRecord $Time $Level $Class $LineNo $logger $evMsg $contText

    # エラー／警告メッセージ内に含まれる SQL (例: "could not execute statement [insert ...]")
    $full = $msg
    if ($contText.Length -gt 0) { $full = $msg + "`n" + $contText }
    if ($script:ReSqlHint.IsMatch($full)) {
        $sql = Get-SqlFromText $full $logger
        if ($null -ne $sql) { Write-SqlRecord $Time $LineNo $sql }
    }
}

function Add-SearchHit {
    # 検索文字列を含む行 1 件を集計・一覧に登録する (Ticks = 0 は時刻不明)
    param($File, [long]$Ticks, [int]$LineNo, [string]$WordIndexes, [string]$Text)

    $File.Hits++
    $script:SearchTotal++
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($p in $WordIndexes.Split(',')) {
        $i = [int]$p
        $script:SearchCounts[$i]++
        $names.Add($script:searchWords[$i])
    }
    if ($script:SearchRows.Count -lt $script:MaxSearchRows) {
        $time = $null
        if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
        $script:SearchRows.Add(@($time, [string]::Join(' / ', $names.ToArray()), $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.ZipPath, $LineNo, $Text))
    }
}

function Add-TraceHit {
    # tracelog から抽出した行 1 件を集計・一覧に登録する (Ticks = 0 は時刻不明)
    param($File, [long]$Ticks, [int]$LineNo, [string]$KeywordIndexes, [string]$Text)

    $File.TraceHits++
    $script:TraceTotal++
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($p in $KeywordIndexes.Split(',')) {
        $i = [int]$p
        $script:TraceCounts[$i]++
        $names.Add($script:TraceKeywords[$i])
    }
    if ($script:TraceRows.Count -lt $script:MaxTraceRows) {
        $time = $null
        if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
        $script:TraceRows.Add(@($time, [string]::Join(' / ', $names.ToArray()), $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Text))
    }
}

function Add-AccessRow {
    # accesslog の 1 件 (XML を展開した「項目名 → 値」) を集計・一覧に登録する (Ticks = 0 は時刻不明)
    # 項目名は初めて出現した順にシートの列として割り当てる
    param($File, [long]$Ticks, [int]$LineNo, [string]$Root, [string]$Note, [string]$Other, [string]$Raw, [string[]]$Names, [string[]]$Values)

    $File.AccessRows++
    $script:AccessTotal++
    if ($script:AccessRows.Count -ge $script:MaxAccessRows) { return }

    $n = $Names.Length
    $idx = New-Object int[] $n
    $vals = New-Object string[] $n
    $used = 0
    $over = ''
    for ($i = 0; $i -lt $n; $i++) {
        $v = $Values[$i]
        $ci = 0
        if (-not $script:AccessColIndex.TryGetValue($Names[$i], [ref]$ci)) {
            if ($script:AccessColNames.Count -ge $script:MaxAccessCols) {
                # 列数の上限を超えた項目は「その他の項目」列にまとめる
                if ($over.Length -lt 8000) {
                    if ($over.Length -gt 0) { $over += "`n" }
                    $over += ($Names[$i] + '=' + $v)
                }
                continue
            }
            $ci = $script:AccessColNames.Count
            $script:AccessColIndex.Add($Names[$i], $ci)
            $script:AccessColNames.Add($Names[$i])
            $script:AccessColWidth.Add(0)
        }
        $idx[$used] = $ci
        $vals[$used] = $v
        $used++
        # 列幅の目安 (全角文字は 2 文字分として数える)
        if ($script:AccessColWidth[$ci] -lt 60) {
            $wv = 40
            if ($v.Length -gt 60) { $wv = 60 }
            elseif ($v.IndexOf("`n") -lt 0) { $wv = [int](($v.Length + [System.Text.Encoding]::UTF8.GetByteCount($v)) / 2) }
            if ($wv -gt $script:AccessColWidth[$ci]) { $script:AccessColWidth[$ci] = $wv }
        }
    }
    if ($over.Length -gt 0) { $script:AccessHasOver = $true }
    if ($Note.Length -gt 0) { $script:AccessHasNote = $true }

    $time = $null
    if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
    # 0 時刻 / 1 コンテナ / 2 サービス / 3 ファイル / 4 行番号 / 5 ルート要素 / 6 XML 以外 / 7 XML 全文 / 8 備考 / 9 その他の項目 /
    # 10 列位置 (int[]) / 11 値 (string[]) / 12 項目数
    $script:AccessRows.Add(@($time, $File.Container, $File.Service, $File.RelPath, $LineNo, $Root, $Other, $Raw, $Note, $over, $idx, $vals, $used))
}

function Get-TimeSortedRows {
    # 行データ (先頭要素が DateTime、時刻不明は $null) を時刻順に並べ替える。
    # 同時刻の行は登録順 (ファイル順・行番号順) を保ち、時刻不明の行は末尾に置く
    param($List)
    $items = $List.ToArray()
    $n = $items.Length
    if ($n -lt 2) { return , $items }
    $keys = New-Object long[] $n
    $order = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $t = $items[$i][0]
        if ($null -eq $t) { $keys[$i] = [long]::MaxValue } else { $keys[$i] = $t.Ticks }
        $order[$i] = $i
    }
    [Array]::Sort($keys, $order)
    $i = 0
    while ($i -lt $n) {
        $j = $i + 1
        $k = $keys[$i]
        while ($j -lt $n -and $keys[$j] -eq $k) { $j++ }
        if (($j - $i) -gt 1) { [Array]::Sort($order, $i, $j - $i) }
        $i = $j
    }
    $sorted = New-Object object[] $n
    for ($i = 0; $i -lt $n; $i++) { $sorted[$i] = $items[$order[$i]] }
    return , $sorted
}

#endregion

#region ---------- ログ形式の判定 ----------

function Get-FormatKey {
    # 形式判定の単位: ログ種別 + サフィックス (圧縮拡張子・日付・タスクID・連番) を除いたファイル名
    param([string]$Kind, [string]$FileName)
    $n = $FileName.ToLowerInvariant()
    $n = $script:ReNameCompress.Replace($n, '')
    $n = $script:ReNameDate.Replace($n, '')
    $n = $script:ReNameHexId.Replace($n, '')
    $n = $script:ReNameSeq.Replace($n, '')
    $n = $n.Trim('-', '_', '.')
    if ($n.Length -eq 0) { $n = $FileName.ToLowerInvariant() }
    return $Kind + ':' + $n
}

function Get-LogFormat {
    # 先頭行のサンプルからログ形式を判定する (ログとして認識できる行がない場合は $null)
    param($Sample)
    $n = $script:LogFormats.Count
    $scores = New-Object int[] $n
    $tsLines = 0
    $jsonLines = 0
    foreach ($line in $Sample) {
        if ($line.Length -lt 8) { continue }
        if ($line[0] -eq '{') {
            if ($script:ReJsonLevel.IsMatch($line)) { $jsonLines++ }
            continue
        }
        if (-not $script:ReTs.IsMatch($line)) { continue }
        $tsLines++
        for ($i = 0; $i -lt $n; $i++) {
            if ($script:LogFormats[$i].Regex.IsMatch($line)) { $scores[$i]++; break }
        }
    }
    if (($tsLines + $jsonLines) -eq 0) { return $null }
    if ($jsonLines -gt $tsLines) { return $script:FmtJson }
    $best = 0
    for ($i = 1; $i -lt $n; $i++) {
        if ($scores[$i] -gt $scores[$best]) { $best = $i }
    }
    # タイムスタンプで始まる行の大半が一致する場合のみ個別形式を採用する (混在している場合は汎用形式)
    if ($scores[$best] -gt 0 -and ($scores[$best] * 10) -ge ($tsLines * 8)) { return $script:LogFormats[$best] }
    return $script:FmtGeneric
}

function Test-LogFormat {
    # サンプル内に、指定の形式で解釈できる行が 1 行でもあるか
    param($Format, $Sample)
    if ($null -eq $Format.Regex) { return $true }
    foreach ($line in $Sample) {
        if ($Format.Regex.IsMatch($line)) { return $true }
    }
    return $false
}

#endregion

#region ---------- 再開用ファイル (チェックポイント) ----------
# 1 ログファイルの解析結果を 1 ファイルに保存する。.tmp に書き出し、最後まで解析できた時点で .ckpt に改名するため、
# .ckpt が存在するファイルは解析済みとみなせる。集計は常にこのファイルを読み戻して行う (再開時も同じ結果になる)。
#   ヘッダー: 識別子, zip 内パス, サイズ, 解析対象か, 形式ID, 形式の判定方法
#   レコード: 1 = エラー/警告, 2 = SQL (SQL 文, 実値を埋め込む前の SQL 文, パラメーターの置換の状態), 3 = 検索一致行,
#             4 = tracelog 抽出行, 5 = accesslog (XML を展開した 1 件), 9 = 終端 (行数, 開始時刻, 終了時刻, 備考)

function Open-CheckpointWriter {
    param([string]$Path, $File, [string]$FormatId, [string]$FormatBy)
    $fs = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 65536)
    try {
        $ds = New-Object System.IO.Compression.DeflateStream($fs, [System.IO.Compression.CompressionLevel]::Fastest)
        $bw = New-Object System.IO.BinaryWriter((New-Object System.IO.BufferedStream($ds, 65536)), $script:Utf8NoBom)
    }
    catch {
        $fs.Dispose()
        throw
    }
    $bw.Write([string]$script:CkptMagic)
    $bw.Write([string]$File.ZipPath)
    $bw.Write([long]$File.Size)
    $bw.Write([bool]$File.Analyze)
    $bw.Write([string]$FormatId)
    $bw.Write([string]$FormatBy)
    return $bw
}

function Open-CheckpointReader {
    param([string]$Path)
    $fs = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read, 65536)
    try {
        $ds = New-Object System.IO.Compression.DeflateStream($fs, [System.IO.Compression.CompressionMode]::Decompress)
        return New-Object System.IO.BinaryReader((New-Object System.IO.BufferedStream($ds, 65536)), $script:Utf8NoBom)
    }
    catch {
        $fs.Dispose()
        throw
    }
}

function Read-CheckpointHeader {
    # ヘッダーのみを読み込む (読み込めない場合は $null)
    param([string]$Path)
    $br = $null
    try {
        $br = Open-CheckpointReader $Path
        if ($br.ReadString() -cne $script:CkptMagic) { return $null }
        $zp = $br.ReadString()
        $size = $br.ReadInt64()
        $analyze = $br.ReadBoolean()
        $fid = $br.ReadString()
        $fby = $br.ReadString()
        return [pscustomobject]@{ ZipPath = $zp; Size = $size; Analyze = $analyze; FormatId = $fid; FormatBy = $fby }
    }
    catch {
        return $null
    }
    finally {
        if ($null -ne $br) { $br.Dispose() }
    }
}

function Write-EventRecord {
    param([datetime]$Time, [string]$Level, [string]$Class, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText)
    if ($Message.Length -gt 8000) { $Message = $Message.Substring(0, 8000) + ' …(省略)' }
    if ($ContText.Length -gt 16000) { $ContText = $ContText.Substring(0, 16000) + "`n" + '…(省略)' }
    $w = $script:Ckpt
    $w.Write([byte]1)
    $w.Write([long]$Time.Ticks)
    $w.Write([string]$Level)
    $w.Write([string]$Class)
    $w.Write([int]$LineNo)
    $w.Write([string]$Logger)
    $w.Write([string]$Message)
    $w.Write([string]$ContText)
    if ($Class -eq 'ERROR') { $script:CkErr++ } else { $script:CkWarn++ }
}

function Write-SqlRecord {
    # Sql: Get-SqlFromText の戻り値 @(SQL 文, 実値を埋め込む前の SQL 文, パラメーターの置換の状態)
    param([datetime]$Time, [int]$LineNo, $Sql)
    $w = $script:Ckpt
    $w.Write([byte]2)
    $w.Write([long]$Time.Ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$Sql[0])
    $w.Write([string]$Sql[1])
    $w.Write([byte]$Sql[2])
    $script:CkSql++
}

function Get-LineTicks {
    # 行の時刻 (Ticks) を返す。その行のタイムスタンプ、なければ直前のヘッダー行 (LastMatch) の時刻。不明の場合は 0
    param([string]$Line, $LastMatch, [datetime]$BaseDate)

    $tm = $null
    if ($Line.Length -gt 0 -and $Line[0] -eq '{') {
        $jt = $script:ReJsonTs.Match($Line)
        if ($jt.Success) { $tm = $script:ReTs.Match($jt.Groups['v'].Value) }
    }
    else {
        $tm = $script:ReTs.Match($Line)
    }
    if ($null -eq $tm -or -not $tm.Success) { $tm = $LastMatch }
    $ticks = [long]0
    if ($null -ne $tm) {
        $t = Get-MatchTime $tm $BaseDate
        if ($null -ne $t) { $ticks = $t.Ticks }
    }
    return $ticks
}

function Write-TraceRecord {
    # tracelog の抽出対象行 ($TraceRequired を含む行) のうち、$TraceKeywords のいずれかを含む行を記録する
    param([string]$Line, [int]$LineNo, $LastMatch, [datetime]$BaseDate)

    $idx = New-Object System.Collections.Generic.List[string]
    for ($k = 0; $k -lt $script:TraceKeywords.Length; $k++) {
        if ($Line.IndexOf($script:TraceKeywords[$k], $script:TraceCmp) -ge 0) { $idx.Add([string]$k) }
    }
    if ($idx.Count -eq 0) { return }

    $ticks = Get-LineTicks $Line $LastMatch $BaseDate
    if ($Line.Length -gt $script:MaxCellChars) { $Line = $Line.Substring(0, $script:MaxCellChars) + ' …(省略)' }
    $w = $script:Ckpt
    $w.Write([byte]4)
    $w.Write([long]$ticks)
    $w.Write([int]$LineNo)
    $w.Write([string][string]::Join(',', $idx.ToArray()))
    $w.Write([string]$Line)
    $script:CkTrace++
}

# accesslog の XML 解析用の作業領域 (1 件ごとに使い回す)
$script:AxIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
$script:AxNames = New-Object System.Collections.Generic.List[string]
$script:AxValues = New-Object System.Collections.Generic.List[string]
$script:AxLvPath = New-Object System.Collections.Generic.List[string]        # 階層ごと: 要素のパス
$script:AxLvChild = New-Object System.Collections.Generic.List[bool]         # 階層ごと: 子要素を持つか
$script:AxLvText = New-Object System.Collections.Generic.List[object]        # 階層ごと: 要素のテキスト (StringBuilder)
$script:XnElement = [System.Xml.XmlNodeType]::Element
$script:XnEndElement = [System.Xml.XmlNodeType]::EndElement
$script:XnText = [System.Xml.XmlNodeType]::Text
$script:XnCData = [System.Xml.XmlNodeType]::CDATA

function Add-AxPair {
    # 解析中の 1 件に「項目名 → 値」を追加する (同じ項目名が複数回現れた場合は改行でつなぐ)
    param([string]$Name, [string]$Value)
    if ($Value.Length -gt 8000) { $Value = $Value.Substring(0, 8000) + ' …(省略)' }
    $i = 0
    if ($script:AxIndex.TryGetValue($Name, [ref]$i)) {
        if ($script:AxValues[$i].Length -lt 16000) { $script:AxValues[$i] = $script:AxValues[$i] + "`n" + $Value }
    }
    elseif ($script:AxNames.Count -lt $script:MaxAccessPairs) {
        $script:AxIndex.Add($Name, $script:AxNames.Count)
        $script:AxNames.Add($Name)
        $script:AxValues.Add($Value)
    }
}

function Write-AccessRecord {
    # accesslog の 1 件 (タイムスタンプ行 + 継続行) から XML を取り出し、要素・属性を「項目名 → 値」に展開して記録する。
    #   項目名: 要素のパス (例: request/url)、属性は 要素のパス@属性名 (例: request@method)
    #   最上位の要素が 1 つで子要素を持つ場合は、その要素名を「ルート要素」とし、項目名からは省く
    # XML を含まない場合は何も記録しない
    param([string]$Text, [int]$LineNo, $TimeMatch, [datetime]$BaseDate)

    $sm = $script:ReXmlTagStart.Match($Text)
    if (-not $sm.Success) { return }
    $end = $Text.LastIndexOf('>')
    if ($end -le $sm.Index) { return }
    $xml = $Text.Substring($sm.Index, $end - $sm.Index + 1)
    if (-not $script:ReXmlHasClose.IsMatch($xml)) { return }

    $ticks = [long]0
    if ($null -ne $TimeMatch) {
        $t = Get-MatchTime $TimeMatch $BaseDate
        if ($null -ne $t) { $ticks = $t.Ticks }
    }

    # XML 以外の部分 (先頭のタイムスタンプは除く)
    $head = $Text.Substring(0, $sm.Index)
    $hm = $script:ReTs.Match($head)
    if ($hm.Success) {
        $plvText = ''
        if ($hm.Groups['plv'].Success) { $plvText = $hm.Groups['plv'].Value + ' ' }
        $head = $plvText + $head.Substring($hm.Length)
    }
    $other = $script:ReWs.Replace($head, ' ').Trim()
    $tail = $script:ReWs.Replace($Text.Substring($end + 1), ' ').Trim()
    if ($tail.Length -gt 0) { $other = ($other + ' [XML] ' + $tail).Trim() }
    if ($other.Length -gt 2000) { $other = $other.Substring(0, 2000) + ' …(省略)' }

    $script:AxIndex.Clear(); $script:AxNames.Clear(); $script:AxValues.Clear()
    $note = ''
    $topName = ''
    $topCount = 0

    # XML 宣言・DOCTYPE を除き、仮のルート要素で囲んで解析する (最上位に複数の要素が並んでいても解析できるようにするため)
    $body = $script:ReXmlProlog.Replace($xml, '')
    if ($body.IndexOf('&') -ge 0) { $body = $script:ReXmlBareAmp.Replace($body, '&amp;') }
    $rd = $null
    try {
        $rd = [System.Xml.XmlTextReader]::new([System.IO.TextReader](New-Object System.IO.StringReader(('<r>' + $body + '</r>'))))
        $rd.Namespaces = $false                                        # 名前空間接頭辞が未定義でも解析する
        $rd.DtdProcessing = [System.Xml.DtdProcessing]::Ignore
        $rd.XmlResolver = $null
        $lvPath = $script:AxLvPath; $lvChild = $script:AxLvChild; $lvText = $script:AxLvText
        $level = -2                                                    # -1 = 仮のルート要素、0 = 最上位の要素
        while ($rd.Read()) {
            $nt = $rd.NodeType
            if ($nt -eq $script:XnElement) {
                $level++
                if ($level -lt 0) { continue }
                $name = $rd.Name
                if ($level -eq 0) {
                    $path = $name
                    $topCount++
                    if ($topCount -eq 1) { $topName = $name }
                }
                else {
                    $path = $lvPath[$level - 1] + '/' + $name
                    $lvChild[$level - 1] = $true
                }
                if ($lvPath.Count -le $level) {
                    $lvPath.Add($path); $lvChild.Add($false); $lvText.Add((New-Object System.Text.StringBuilder))
                }
                else {
                    $lvPath[$level] = $path; $lvChild[$level] = $false; [void]$lvText[$level].Clear()
                }
                $isEmpty = $rd.IsEmptyElement
                $hasAttr = $false
                if ($rd.HasAttributes) {
                    while ($rd.MoveToNextAttribute()) {
                        $an = $rd.Name
                        if ($an -ceq 'xmlns' -or $an.StartsWith('xmlns:', [System.StringComparison]::Ordinal)) { continue }
                        $hasAttr = $true
                        Add-AxPair ($path + '@' + $an) $rd.Value
                    }
                    [void]$rd.MoveToElement()
                }
                if ($isEmpty) {
                    # 空要素 (<a/>): 属性がなければ空の値として記録する
                    if (-not $hasAttr) { Add-AxPair $path '' }
                    $level--
                }
            }
            elseif ($nt -eq $script:XnText -or $nt -eq $script:XnCData) {
                if ($level -ge 0) { [void]$lvText[$level].Append($rd.Value) }
            }
            elseif ($nt -eq $script:XnEndElement) {
                if ($level -ge 0) {
                    $tx = $lvText[$level].ToString().Trim()
                    # 子要素を持たない要素は値として記録する。子要素を持つ要素は、テキストがある場合のみ記録する
                    if (-not $lvChild[$level] -or $tx.Length -gt 0) { Add-AxPair $lvPath[$level] $tx }
                }
                $level--
            }
        }
    }
    catch {
        # XML として解析できない場合 (閉じタグの不足・途中で切れた XML など) は、<名前>値</名前> の組を簡易的に取り出す
        $script:AxIndex.Clear(); $script:AxNames.Clear(); $script:AxValues.Clear()
        $topName = ''
        $topCount = 0
        $note = 'XML として解析できないため、タグと値の組を簡易抽出: ' + (Get-Truncated $_.Exception.GetBaseException().Message 200)
        foreach ($lm in $script:ReXmlLeaf.Matches($xml)) {
            Add-AxPair $lm.Groups['n'].Value ([System.Net.WebUtility]::HtmlDecode($lm.Groups['v'].Value).Trim())
        }
    }
    finally {
        if ($null -ne $rd) { $rd.Close() }
    }

    # 最上位の要素が 1 つで子要素を持つ場合は、その要素名をルート要素とし、項目名から省く
    $root = ''
    if ($topCount -eq 1) {
        $ord = [System.StringComparison]::Ordinal
        $p1 = $topName + '/'
        $p2 = $topName + '@'
        $hasChild = $false
        foreach ($nm in $script:AxNames) {
            if ($nm.StartsWith($p1, $ord)) { $hasChild = $true; break }
        }
        if ($hasChild) {
            $root = $topName
            for ($i = 0; $i -lt $script:AxNames.Count; $i++) {
                $nm = $script:AxNames[$i]
                if ($nm.StartsWith($p1, $ord)) { $script:AxNames[$i] = $nm.Substring($p1.Length) }
                elseif ($nm.StartsWith($p2, $ord)) { $script:AxNames[$i] = $nm.Substring($topName.Length) }
                elseif ($nm -ceq $topName) { $script:AxNames[$i] = $script:AccessTextName }
            }
        }
    }

    $raw = $script:ReWs.Replace($xml, ' ')
    if ($raw.Length -gt $script:MaxCellChars) { $raw = $raw.Substring(0, $script:MaxCellChars) + ' …(省略)' }
    $w = $script:Ckpt
    $w.Write([byte]5)
    $w.Write([long]$ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$root)
    $w.Write([string]$note)
    $w.Write([string]$other)
    $w.Write([string]$raw)
    $w.Write([int]$script:AxNames.Count)
    for ($i = 0; $i -lt $script:AxNames.Count; $i++) {
        $w.Write([string]$script:AxNames[$i])
        $w.Write([string]$script:AxValues[$i])
    }
    $script:CkAccess++
}

function Write-HitRecord {
    # 検索文字列を含む行を記録する。時刻はその行のタイムスタンプ、なければ直前のヘッダー行 (LastMatch) の時刻
    param([string]$Line, [int]$LineNo, $LastMatch, [datetime]$BaseDate)

    $ticks = Get-LineTicks $Line $LastMatch $BaseDate

    $idx = New-Object System.Collections.Generic.List[string]
    for ($k = 0; $k -lt $script:searchWords.Length; $k++) {
        if ($Line.IndexOf($script:searchWords[$k], $script:searchCmp) -ge 0) { $idx.Add([string]$k) }
    }
    if ($Line.Length -gt 8000) { $Line = $Line.Substring(0, 8000) + ' …(省略)' }
    $w = $script:Ckpt
    $w.Write([byte]3)
    $w.Write([long]$ticks)
    $w.Write([int]$LineNo)
    $w.Write([string][string]::Join(',', $idx.ToArray()))
    $w.Write([string]$Line)
    $script:CkHit++
}

function Read-Checkpoint {
    # 再開用ファイルを読み戻し、集計に反映する
    param($File, [string]$Path)
    $br = Open-CheckpointReader $Path
    try {
        if ($br.ReadString() -cne $script:CkptMagic) { throw "再開用ファイルの形式が不正です: $Path" }
        [void]$br.ReadString()
        [void]$br.ReadInt64()
        [void]$br.ReadBoolean()
        $fid = $br.ReadString()
        $fby = $br.ReadString()
        if ($File.Analyze -and $fid.Length -gt 0) {
            $File.Format = $script:LogFormatById[$fid].Name
            $File.FormatBy = $script:FormatByLabel[$fby]
        }
        while ($true) {
            $tag = $br.ReadByte()
            if ($tag -eq 1) {
                $ticks = $br.ReadInt64()
                $lv = $br.ReadString()
                $cls = $br.ReadString()
                $ln = $br.ReadInt32()
                $lg = $br.ReadString()
                $msg = $br.ReadString()
                $ct = $br.ReadString()
                Add-LogEvent $File ([datetime]::new($ticks)) $lv $cls $ln $lg $msg $ct
            }
            elseif ($tag -eq 2) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $sql = $br.ReadString()
                $tpl = $br.ReadString()
                $bind = $br.ReadByte()
                Add-SqlRecord $File ([datetime]::new($ticks)) $ln $sql $tpl $bind
            }
            elseif ($tag -eq 3) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $wi = $br.ReadString()
                $text = $br.ReadString()
                Add-SearchHit $File $ticks $ln $wi $text
            }
            elseif ($tag -eq 4) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $wi = $br.ReadString()
                $text = $br.ReadString()
                Add-TraceHit $File $ticks $ln $wi $text
            }
            elseif ($tag -eq 5) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $axRoot = $br.ReadString()
                $axNote = $br.ReadString()
                $axOther = $br.ReadString()
                $axRaw = $br.ReadString()
                $axN = $br.ReadInt32()
                $axNames = New-Object string[] $axN
                $axValues = New-Object string[] $axN
                for ($ai = 0; $ai -lt $axN; $ai++) {
                    $axNames[$ai] = $br.ReadString()
                    $axValues[$ai] = $br.ReadString()
                }
                Add-AccessRow $File $ticks $ln $axRoot $axNote $axOther $axRaw $axNames $axValues
            }
            elseif ($tag -eq 9) {
                $File.Lines = $br.ReadInt32()
                $t1 = $br.ReadInt64()
                $t2 = $br.ReadInt64()
                if ($t1 -gt 0) { $File.First = [datetime]::new($t1) }
                if ($t2 -gt 0) { $File.Last = [datetime]::new($t2) }
                $File.Note = $br.ReadString()
                break
            }
            else {
                throw "再開用ファイルの内容が不正です: $Path"
            }
        }
    }
    finally {
        $br.Dispose()
    }
}

function Clear-WorkFiles {
    # 作業フォルダー内の、このスクリプトが作成したファイルのみを削除する
    param([string]$Dir, [switch]$RemoveDir)
    if (-not (Test-Path -LiteralPath $Dir -PathType Container)) { return }
    $di = New-Object System.IO.DirectoryInfo($Dir)
    foreach ($fi in $di.GetFiles()) {
        if ($fi.Name -eq 'signature.txt' -or $fi.Name.EndsWith('.ckpt') -or $fi.Name.EndsWith('.ckpt.tmp')) { $fi.Delete() }
    }
    if ($RemoveDir -and $di.GetFileSystemInfos().Length -eq 0) { $di.Delete() }
}

#endregion

#region ---------- Excel(xlsx) 出力用関数 ----------

$script:ColNames = New-Object string[] 702      # A ～ ZZ
for ($i = 0; $i -lt 702; $i++) {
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
$S_CENTER = 14; $S_INT_ALERT = 15; $S_INT_LABEL = 16; $S_UNIT_LABEL = 17; $S_UNIT_INPUT = 18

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
    # FreezeRow: 固定する行数 (印刷タイトルの行にもなる) / ActiveCell: 開いたときに選択するセル (省略時は固定行の直下の A 列)
    param($Zip, [string]$Name, [double[]]$ColWidths, [int]$FreezeRow = 0, [switch]$Selected, [string]$ActiveCell)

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
        $cell = 'A' + ($FreezeRow + 1)
        if ($ActiveCell) { $cell = $ActiveCell }
        [void]$sb.Append('><pane ySplit="').Append($FreezeRow).Append('" topLeftCell="A').Append($FreezeRow + 1)
        [void]$sb.Append('" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="').Append($cell)
        [void]$sb.Append('" sqref="').Append($cell).Append('"/></sheetView>')
    }
    elseif ($ActiveCell) {
        [void]$sb.Append('><selection activeCell="').Append($ActiveCell).Append('" sqref="').Append($ActiveCell).Append('"/></sheetView>')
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
    # Values: セル値 (string / DateTime / 数値 / $null / 数式 @{ F = 数式; V = 計算結果の文字列 })、Styles: セルごとのスタイル番号 (-1 はセルを出力しない)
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
        elseif ($v -is [hashtable]) {
            # 文字列を返す数式 (V は Excel が再計算するまでの表示値)
            [void]$sb.Append(' t="str"><f>').Append((ConvertTo-XmlText $v.F)).Append('</f><v>').Append((ConvertTo-XmlText $v.V)).Append('</v></c>')
        }
        else {
            [void]$sb.Append('><v>').Append(([double]$v).ToString('R', $script:Inv)).Append('</v></c>')
        }
    }
    [void]$sb.Append('</row>')
    $Sheet.Writer.Write($sb.ToString())
}

function Close-XlsxSheet {
    # ValidationXml: 入力規則 (<dataValidations> 要素)
    param($Sheet, [string]$AutoFilterRef, [string[]]$Merges, [int]$DrawingNo = 0, [string]$ValidationXml)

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
    if ($ValidationXml) { [void]$sb.Append($ValidationXml) }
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
    # borders: 0 なし / 1 細線グレー / 2 下線ネイビー / 3 細線ネイビー (入力欄)
    $edge = ' style="thin"><color rgb="FFBFBFBF"/></'
    $edgeA = ' style="thin"><color rgb="FF' + $a + '"/></'
    [void]$sb.Append('<borders count="4"><border><left/><right/><top/><bottom/><diagonal/></border>')
    [void]$sb.Append('<border><left' + $edge + 'left><right' + $edge + 'right><top' + $edge + 'top><bottom' + $edge + 'bottom><diagonal/></border>')
    [void]$sb.Append('<border><left/><right/><top/><bottom style="medium"><color rgb="FF' + $a + '"/></bottom><diagonal/></border>')
    [void]$sb.Append('<border><left' + $edgeA + 'left><right' + $edgeA + 'right><top' + $edgeA + 'top><bottom' + $edgeA + 'bottom><diagonal/></border></borders>')
    [void]$sb.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment vertical="center"/></xf></cellStyleXfs>')
    $xf = {
        param([int]$NumFmt, [int]$Font, [int]$Fill, [int]$Border, [string]$Align)
        '<xf numFmtId="{0}" fontId="{1}" fillId="{2}" borderId="{3}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment {4}/></xf>' -f $NumFmt, $Font, $Fill, $Border, $Align
    }
    [void]$sb.Append('<cellXfs count="19">')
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
    [void]$sb.Append((& $xf 0 1 0 0 'vertical="center"'))                                   # 17 集計単位の見出し
    [void]$sb.Append((& $xf 0 6 0 3 'horizontal="center" vertical="center"'))               # 18 集計単位の入力欄 (プルダウン)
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
    # Series: @{ Name = 凡例名; ValRef = 値の参照; Color = 塗り色; Cache = 値のキャッシュ (int[]。省略可) }
    # CatRef / ValRef にはセル範囲のほか、範囲を返す名前 ('シート名'!名前) も指定できる
    # TitleRef: タイトルを連動させるセル (指定時、Title はセルの値を Excel が読み込むまでの表示値)
    # CatCache / Series の Cache: 参照先の値のキャッシュ。Excel は開くときに参照先から読み直すが、
    #   名前の参照に対応していないアプリケーション (LibreOffice など) はキャッシュの値を表示する
    param([string]$Title, [string]$CatRef, [object[]]$Series, [bool]$Stacked, [int]$AxisId, [bool]$Outline = $true, [string]$TitleRef, [string[]]$CatCache)

    $txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>' + (Get-ChartTextXml 'a:defRPr' 900 $false $script:ColorText) + '</a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
    $catCacheXml = ''
    if ($null -ne $CatCache -and $CatCache.Length -gt 0) {
        $cb = New-Object System.Text.StringBuilder
        [void]$cb.Append('<c:strCache><c:ptCount val="').Append($CatCache.Length).Append('"/>')
        for ($p = 0; $p -lt $CatCache.Length; $p++) {
            [void]$cb.Append('<c:pt idx="').Append($p).Append('"><c:v>').Append((ConvertTo-XmlText $CatCache[$p])).Append('</c:v></c:pt>')
        }
        $catCacheXml = $cb.Append('</c:strCache>').ToString()
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$sb.Append('<c:roundedCorners val="0"/><c:chart>')
    if ($TitleRef) {
        [void]$sb.Append('<c:title><c:tx><c:strRef><c:f>').Append($TitleRef).Append('</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>')
        [void]$sb.Append((ConvertTo-XmlText $Title)).Append('</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/>')
        [void]$sb.Append('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>').Append((Get-ChartTextXml 'a:defRPr' 1100 $true $script:ColorAccent)).Append('</a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:title>')
    }
    else {
        [void]$sb.Append('<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>').Append((Get-ChartTextXml 'a:defRPr' 1100 $true $script:ColorAccent)).Append('</a:pPr>')
        [void]$sb.Append('<a:r>').Append((Get-ChartTextXml 'a:rPr' 1100 $true $script:ColorAccent ' lang="ja-JP"'))
        [void]$sb.Append('<a:t>').Append((ConvertTo-XmlText $Title)).Append('</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')
    }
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
        [void]$sb.Append('<c:cat><c:strRef><c:f>').Append($CatRef).Append('</c:f>').Append($catCacheXml).Append('</c:strRef></c:cat>')
        [void]$sb.Append('<c:val><c:numRef><c:f>').Append($s.ValRef).Append('</c:f>')
        if ($s.ContainsKey('Cache')) {
            $cache = [int[]]$s.Cache
            [void]$sb.Append('<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="').Append($cache.Length).Append('"/>')
            for ($p = 0; $p -lt $cache.Length; $p++) { [void]$sb.Append('<c:pt idx="').Append($p).Append('"><c:v>').Append($cache[$p]).Append('</c:v></c:pt>') }
            [void]$sb.Append('</c:numCache>')
        }
        [void]$sb.Append('</c:numRef></c:val></c:ser>')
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

# 出力先。-OutputPath を省略した場合、または既存のフォルダーを指定した場合は、出力対象の ECS サービス名・コンテナ名を含む
# ファイル名を自動で付ける (出力対象は zip を読み込んでから確定するため、ファイル名はその後で決定する)
$startedAt = Get-Date
$outFull = $null
if ($OutputPath) {
    $outFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    if (Test-Path -LiteralPath $outFull -PathType Container) {
        $outDir = $outFull
        $outFull = $null
    }
    else {
        if ([System.IO.Path]::GetExtension($outFull) -ne '.xlsx') { $outFull = $outFull + '.xlsx' }
        $outDir = Split-Path -Parent $outFull
    }
}
else {
    $outDir = Split-Path -Parent $zipFull
}

# 検索文字列 (空文字・重複を除く)
$searchCmp = [System.StringComparison]::OrdinalIgnoreCase
if ($SearchCaseSensitive) { $searchCmp = [System.StringComparison]::Ordinal }
$wordList = New-Object System.Collections.Generic.List[string]
if ($null -ne $SearchText) {
    foreach ($w in $SearchText) {
        if ([string]::IsNullOrEmpty($w)) { continue }
        $dup = $false
        foreach ($e in $wordList) {
            if ([string]::Equals($w, $e, $searchCmp)) { $dup = $true; break }
        }
        if (-not $dup) { $wordList.Add($w) }
    }
}
$searchWords = $wordList.ToArray()
$nSearch = $searchWords.Length
$hasSearch = ($nSearch -gt 0)
$searchAll = ($hasSearch -and -not $SearchTargetOnly)       # 出力対象外のログも検索するか

if (-not $WorkPath) { $WorkPath = $zipFull + '.work' }
$workDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkPath)

Write-Host ('[1/4] zip を読み込んでいます: {0}' -f $zipFull)
$zip = [System.IO.Compression.ZipFile]::OpenRead($zipFull)
try {
    $files = New-Object System.Collections.Generic.List[object]          # 解析対象 (エラー・警告・SQL の抽出 + 検索)
    $searchFiles = New-Object System.Collections.Generic.List[object]    # 検索のみ (出力対象外のログ)
    $excludedFiles = New-Object System.Collections.Generic.List[object]  # 調査対象外 (mid 配下の perf フォルダー内)
    $foundServices = New-Object 'System.Collections.Generic.SortedDictionary[string,int]'

    foreach ($entry in $zip.Entries) {
        if ($entry.Name.Length -eq 0) { continue }                    # ディレクトリ
        $path = $entry.FullName.Replace('\', '/')
        if ($path.EndsWith('/')) { continue }

        # mid フォルダー配下の perf フォルダー内のファイルは調査対象から除外する (解析・検索とも行わない)
        if ($ReExcludePath.IsMatch($path)) {
            $exCont = '-'
            $exSvc = '-'
            $exm = $ReZipPath.Match($path)
            if ($exm.Success) {
                $exCont = $exm.Groups['c'].Value.ToLowerInvariant()
                $exSvc = $exm.Groups['s'].Value
            }
            $excludedFiles.Add([pscustomobject]@{ ZipPath = $path; Container = $exCont; Service = $exSvc; Size = $entry.Length })
            continue
        }
        if ($ReSkipExt.IsMatch($path)) { continue }

        $cont = '-'
        $svc = '-'
        $task = '-'
        $rest = $path
        $kind = 'OT'
        $pm = $ReZipPath.Match($path)
        if ($pm.Success) {
            $cont = $pm.Groups['c'].Value.ToLowerInvariant()
            $svc = $pm.Groups['s'].Value
            $rest = $pm.Groups['rest'].Value
            $parts = $rest.Split('/')
            if ($parts.Length -eq 1) {
                $kind = 'AP'
            }
            elseif ($parts[0] -eq 'mid') {
                $kind = 'MW'
                if ($parts.Length -ge 3) { $task = $parts[1] }
            }
        }

        $analyze = $false
        if ($kind -ne 'OT') {
            $foundServices[$svc.ToLowerInvariant()] = 1
            $analyze = ($allContainers -or $selContainers -contains $cont) -and ($allServices -or $selServices -contains $svc.ToLowerInvariant())
        }
        if (-not $analyze -and -not $searchAll) { continue }

        # 時刻のみのログ用の基準日: ファイル名の日付 → zip エントリの更新日
        $baseDate = $entry.LastWriteTime.DateTime.Date
        $dm = $ReFileDate.Match($entry.Name)
        if ($dm.Success) {
            try { $baseDate = New-Object datetime([int]$dm.Groups['y'].Value, [int]$dm.Groups['m'].Value, [int]$dm.Groups['d'].Value) } catch { }
        }

        $fileObj = [pscustomobject]@{
            Entry = $entry; ZipPath = $path; Container = $cont; Service = $svc; Kind = $kind; Task = $task
            RelPath = $rest; Size = $entry.Length; BaseDate = $baseDate
            Analyze = $analyze; FormatKey = (Get-FormatKey $kind $entry.Name); Format = '-'; FormatBy = '-'; CkName = ''
            Lines = 0; First = $null; Last = $null; Err = 0; Warn = 0; Sql = 0; Hits = 0; Note = ''
            # tracelog 抽出の対象か (出力対象のログのうち、ファイル名に tracelog を含むもの)
            Trace = ($analyze -and $entry.Name.IndexOf($TraceFileWord, $TraceCmp) -ge 0); TraceHits = 0
            # accesslog 一覧の対象か (出力対象のアプリケーションログのうち、ファイル名に accesslog を含むもの)
            Access = ($analyze -and $kind -eq 'AP' -and $entry.Name.IndexOf($AccessFileWord, $TraceCmp) -ge 0); AccessRows = 0
        }
        if ($analyze) { $files.Add($fileObj) } else { $searchFiles.Add($fileObj) }
    }

    if (-not $allServices) {
        foreach ($s in $selServices) {
            if ($s -ne 'all' -and -not $foundServices.ContainsKey($s)) {
                Write-Warning ("指定された ECS サービス '{0}' は zip 内に見つかりません。(zip 内のサービス: {1})" -f $s, ($foundServices.Keys -join ', '))
            }
        }
    }
    if ($excludedFiles.Count -gt 0) {
        Write-Host ('      mid 配下の perf フォルダー内の {0:N0} ファイルを調査対象から除外しました。' -f $excludedFiles.Count)
    }
    if ($files.Count -eq 0) {
        throw ("対象となるログファイルがありません。zip 内の構造 (<front|back>/logs/<サービス>/...) と -Container / -Service の指定を確認してください。(zip 内のサービス: {0})" -f ($foundServices.Keys -join ', '))
    }

    $files = @($files | Sort-Object @{ Expression = { [Array]::IndexOf($KnownContainers, $_.Container) } }, Service, Kind, Task, RelPath)
    $searchFiles = @($searchFiles | Sort-Object ZipPath)
    $allFiles = @($files) + @($searchFiles)
    for ($i = 0; $i -lt $allFiles.Length; $i++) { $allFiles[$i].CkName = ('{0:D6}.ckpt' -f ($i + 1)) }

    # 出力対象の コンテナ / サービス (表示順)
    $scopeContainers = @($KnownContainers | Where-Object { $c = $_; @($files | Where-Object { $_.Container -eq $c }).Count -gt 0 })
    $scopeServices = @($files | ForEach-Object { $_.Service } | Sort-Object -Unique)
    $traceFiles = @($files | Where-Object { $_.Trace })
    $accessFiles = @($files | Where-Object { $_.Access })

    # 出力ファイル名 (自動): LogReport_<ECSサービス名>_<コンテナ名>_<実行日時>.xlsx
    if ($null -eq $outFull) {
        $outFull = Join-Path $outDir ('LogReport_{0}_{1}_{2}.xlsx' -f (Get-FileNamePart $scopeServices), (Get-FileNamePart $scopeContainers), $startedAt.ToString('yyyyMMdd_HHmmss'))
    }
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }

    # ----- 作業フォルダー (再開用) -----
    # 解析結果に影響する条件が前回と同じ場合のみ、前回の途中結果を引き継ぐ
    $zipInfo = New-Object System.IO.FileInfo($zipFull)
    $sigContainers = 'all'
    if (-not $allContainers) { $sigContainers = (@($selContainers | Sort-Object -Unique) -join ',') }
    $sigServices = 'all'
    if (-not $allServices) { $sigServices = (@($selServices | Sort-Object -Unique) -join ',') }
    $signature = [string]::Join("`n", @(
            $CkptMagic, $zipFull.ToLowerInvariant(), [string]$zipInfo.Length, [string]$zipInfo.LastWriteTimeUtc.Ticks,
            $encoding.WebName, ('container=' + $sigContainers), ('service=' + $sigServices),
            ('search=' + [string]::Join([string][char]1, $searchWords)),
            ('caseSensitive=' + [bool]$SearchCaseSensitive), ('searchAll=' + $searchAll)
        ))
    $sigFile = Join-Path $workDir 'signature.txt'
    $resumable = $false
    if (Test-Path -LiteralPath $workDir -PathType Container) {
        $hasPrev = (@(Get-ChildItem -LiteralPath $workDir -Filter '*.ckpt' -File).Count -gt 0)
        $prevSig = $null
        if (Test-Path -LiteralPath $sigFile) { $prevSig = [System.IO.File]::ReadAllText($sigFile, $script:Utf8NoBom) }
        if ($Restart) {
            if ($hasPrev) { Write-Host '      -Restart が指定されたため、前回の途中結果を破棄して最初から解析します。' }
            Clear-WorkFiles $workDir
        }
        elseif ($prevSig -ceq $signature) {
            $resumable = $hasPrev
            # 書き込み途中だったファイルは破棄する
            foreach ($tmp in @(Get-ChildItem -LiteralPath $workDir -Filter '*.ckpt.tmp' -File)) { Remove-Item -LiteralPath $tmp.FullName -Force }
        }
        else {
            if ($hasPrev) { Write-Host '      前回と解析条件 (zip・対象・検索文字列など) が異なるため、途中結果を破棄して最初から解析します。' }
            Clear-WorkFiles $workDir
        }
    }
    else {
        [void](New-Item -ItemType Directory -Path $workDir -Force)
    }
    [System.IO.File]::WriteAllText($sigFile, $signature, $script:Utf8NoBom)
    if ($resumable) {
        Write-Host ('      前回の途中結果が見つかりました。解析済みのファイルを読み飛ばして再開します。(作業フォルダー: {0})' -f $workDir)
    }

    #endregion

    #region ---------- 2. ログ解析 ----------

    if ($hasSearch -and $searchAll) {
        Write-Host ('[2/4] ログを解析しています (解析対象 {0} ファイル + 検索のみ {1} ファイル)' -f $files.Length, $searchFiles.Length)
    }
    else {
        Write-Host ('[2/4] ログを解析しています (解析対象 {0} ファイル)' -f $files.Length)
    }
    $totalBytes = [long]0
    foreach ($f in $allFiles) { $totalBytes += [long]$f.Size }
    if ($totalBytes -le 0) { $totalBytes = 1 }
    $doneBytes = [long]0        # 処理済みバイト数 (読み飛ばした解析済みファイルを含む)
    $runBytes = [long]0         # 今回の実行で解析したバイト数 (残り時間の推定用)
    $runWatch = [System.Diagnostics.Stopwatch]::StartNew()
    $fileNo = 0
    $nAll = $allFiles.Length
    $numWidth = ([string]$nAll).Length
    $resumedCount = 0
    $formatCache = @{}          # 形式判定の単位 (Get-FormatKey) → 判定済みのログ形式
    $sample = New-Object System.Collections.Generic.List[string]
    $pCont = New-Object System.Collections.Generic.List[string]
    $aSb = New-Object System.Text.StringBuilder          # accesslog: 読み込み中の 1 件 (タイムスタンプ行 + 継続行)

    foreach ($f in $allFiles) {
        $fileNo++
        $pct = [int][Math]::Min(100, [Math]::Floor(($doneBytes * 100) / $totalBytes))
        $label = ('      [{0}/{1}] {2,3}%  {3}' -f ([string]$fileNo).PadLeft($numWidth), $nAll, $pct, $f.ZipPath)
        $progress = @{ Activity = 'ログ解析中'; Status = ('{0}/{1}  {2}' -f $fileNo, $nAll, $f.ZipPath); PercentComplete = $pct }
        if ($runBytes -gt 0 -and $runWatch.Elapsed.TotalSeconds -ge 2) {
            $progress['SecondsRemaining'] = [int][Math]::Min(359999, (($totalBytes - $doneBytes) * $runWatch.Elapsed.TotalSeconds) / $runBytes)
        }
        Write-Progress @progress

        $ckFinal = Join-Path $workDir $f.CkName
        $ckTmp = $ckFinal + '.tmp'

        # ----- 前回の実行で解析済みのファイルは読み飛ばす -----
        if (Test-Path -LiteralPath $ckFinal) {
            $hd = Read-CheckpointHeader $ckFinal
            if ($null -ne $hd -and $hd.ZipPath -ceq $f.ZipPath -and $hd.Size -eq $f.Size -and $hd.Analyze -eq $f.Analyze) {
                # 形式の判定結果を引き継ぐ
                if (($hd.FormatBy -eq 'new' -or $hd.FormatBy -eq 'cache') -and -not $formatCache.ContainsKey($f.FormatKey)) {
                    $formatCache[$f.FormatKey] = $LogFormatById[$hd.FormatId]
                }
                $resumedCount++
                $doneBytes += [long]$f.Size
                Write-Host ($label + '  … 解析済み (読み飛ばし)')
                continue
            }
            Remove-Item -LiteralPath $ckFinal -Force
        }

        $fileWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $reader = $null
        $script:Ckpt = $null
        $script:CkErr = 0; $script:CkWarn = 0; $script:CkSql = 0; $script:CkHit = 0; $script:CkTrace = 0; $script:CkAccess = 0
        $isTrace = $f.Trace
        $isAp = ($f.Kind -eq 'AP')
        $isAccess = $f.Access
        $baseDate = $f.BaseDate
        $lineNo = 0
        $chars = [long]0
        $firstM = $null
        $lastM = $null
        $note = ''
        $fmtName = ''
        $fmtBy = ''
        try {
            try {
                $stream = $f.Entry.Open()
                $isGz = $f.RelPath.EndsWith('.gz', [System.StringComparison]::OrdinalIgnoreCase)
                if ($isGz) {
                    $stream = New-Object System.IO.Compression.GZipStream($stream, [System.IO.Compression.CompressionMode]::Decompress)
                }
                $reader = New-Object System.IO.StreamReader($stream, $encoding, $true, 1048576)

                if (-not $f.Analyze) {
                    # ----- 検索のみのファイル -----
                    $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' ''
                    while ($null -ne ($line = $reader.ReadLine())) {
                        $lineNo++
                        $chars += $line.Length + 1
                        $m = $ReTs.Match($line)
                        if ($m.Success) {
                            if ($null -eq $firstM) { $firstM = $m }
                            $lastM = $m
                        }
                        for ($k = 0; $k -lt $nSearch; $k++) {
                            if ($line.IndexOf($searchWords[$k], $searchCmp) -ge 0) {
                                Write-HitRecord $line $lineNo $lastM $baseDate
                                break
                            }
                        }
                        if (($lineNo % 200000) -eq 0) {
                            $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                            if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                            Write-Progress @progress
                        }
                    }
                }
                else {
                    # ----- 解析対象のファイル -----
                    # 先頭行を読み込み、ログ形式を決定する (同名ファイルで判定済みの場合はその形式を適用)
                    $sample.Clear()
                    while ($sample.Count -lt $FormatSampleLines -and $null -ne ($line = $reader.ReadLine())) { $sample.Add($line) }
                    $detected = Get-LogFormat $sample
                    $cached = $formatCache[$f.FormatKey]
                    if ($null -ne $cached) {
                        if ($null -eq $detected -or $detected.Id -eq $cached.Id -or (Test-LogFormat $cached $sample)) {
                            $fmt = $cached; $fmtBy = 'cache'
                        }
                        else {
                            $fmt = $detected; $fmtBy = 'redetect'
                        }
                    }
                    elseif ($null -ne $detected) {
                        $fmt = $detected; $fmtBy = 'new'
                        $formatCache[$f.FormatKey] = $detected
                    }
                    else {
                        $fmt = $FmtGeneric; $fmtBy = 'none'
                    }
                    $fmtRegex = $fmt.Regex
                    $fmtName = $fmt.Name
                    $script:Ckpt = Open-CheckpointWriter $ckTmp $f $fmt.Id $fmtBy

                    $pActive = $false
                    $pTime = $baseDate; $pLevel = ''; $pClass = $null; $pLineNo = 0; $pLogger = $null; $pRest = ''; $pMax = 0
                    $aActive = $false
                    $aTm = $null; $aLineNo = 0; $aLines = 0; $aDepth = 0; $aSeenTag = $false
                    $si = 0
                    $sampleCount = $sample.Count

                    while ($true) {
                        if ($si -lt $sampleCount) {
                            $line = $sample[$si]
                            $si++
                        }
                        else {
                            $line = $reader.ReadLine()
                            if ($null -eq $line) { break }
                        }
                        $lineNo++
                        $len = $line.Length
                        $chars += $len + 1

                        if ($hasSearch) {
                            for ($k = 0; $k -lt $nSearch; $k++) {
                                if ($line.IndexOf($searchWords[$k], $searchCmp) -ge 0) {
                                    Write-HitRecord $line $lineNo $lastM $baseDate
                                    break
                                }
                            }
                        }

                        # tracelog: ApiAuthInterceptor を含み、かつ RequestHeaders / 入力情報 を含む行を抽出する
                        if ($isTrace -and $line.IndexOf($TraceRequired, $TraceCmp) -ge 0) {
                            Write-TraceRecord $line $lineNo $lastM $baseDate
                        }

                        # accesslog: タイムスタンプ行から XML の終わりまでを 1 件として読み込み、XML の内容を記録する
                        if ($isAccess) {
                            $am = $ReTs.Match($line)
                            $aStart = $false
                            if ($am.Success) {
                                # タイムスタンプ行: 読み込み中の 1 件を確定し、新しい 1 件を開始する
                                if ($aActive) { Write-AccessRecord ($aSb.ToString()) $aLineNo $aTm $baseDate }
                                $aTm = $am
                                $aStart = $true
                            }
                            elseif (-not $aActive -and $ReXmlTagStart.IsMatch($line)) {
                                # タイムスタンプのない行から始まる XML (時刻は直前のログの時刻)
                                $aTm = $lastM
                                $aStart = $true
                            }
                            if ($aStart) {
                                $aActive = $true
                                $aLineNo = $lineNo; $aLines = 0; $aDepth = 0; $aSeenTag = $false
                                [void]$aSb.Clear()
                            }
                            if ($aActive) {
                                if ($aLines -gt 0) { [void]$aSb.Append("`n") }
                                [void]$aSb.Append($line)
                                $aLines++
                                if ($line.IndexOf('<') -ge 0) {
                                    # タグの対応から XML の終わりを判定する
                                    $xo = $ReXmlOpen.Matches($line).Count
                                    $xc = $ReXmlClose.Matches($line).Count
                                    if (($xo + $xc) -gt 0 -or $ReXmlSelfClose.IsMatch($line)) {
                                        $aSeenTag = $true
                                        $aDepth += $xo - $xc
                                    }
                                }
                                if (($aSeenTag -and $aDepth -le 0) -or $aSb.Length -gt $MaxAccessEntryChars -or $aLines -ge $MaxAccessEntryLines) {
                                    Write-AccessRecord ($aSb.ToString()) $aLineNo $aTm $baseDate
                                    $aActive = $false
                                }
                            }
                        }

                        if ($len -lt 8) {
                            if ($pActive -and $pCont.Count -lt $pMax) { $pCont.Add($line) }
                            continue
                        }

                        # ----- 判定済みのログ形式 -----
                        if ($null -ne $fmtRegex) {
                            $m = $fmtRegex.Match($line)
                            if ($m.Success) {
                                if ($pActive) {
                                    Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont
                                    $pActive = $false
                                }
                                if ($null -eq $firstM) { $firstM = $m }
                                $lastM = $m
                                $g = $m.Groups
                                $lv = $g['lv'].Value
                                $cls = $LevelClass[$lv]
                                # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                                if ($isAp -and $cls -ne 'ERROR' -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) { $cls = 'ERROR' }
                                if ($null -ne $cls) {
                                    $pActive = $true; $pMax = $MaxContLinesEvent
                                }
                                elseif ($ReSqlHint.IsMatch($line)) {
                                    $pActive = $true; $pMax = $MaxContLinesSql
                                }
                                if ($pActive) {
                                    $pTime = Get-MatchTime $m $baseDate
                                    if ($null -eq $pTime) { $pTime = $baseDate }
                                    $pLevel = $lv.ToUpperInvariant(); $pClass = $cls; $pLineNo = $lineNo
                                    $pLogger = $g['lg'].Value.Trim()
                                    $pRest = $g['msg'].Value
                                    $pCont.Clear()
                                }
                                continue
                            }
                        }

                        # ----- 汎用: JSON 形式 (1 行 1 エントリ) -----
                        # 判定済みの形式に一致しない行も、ここ以降の汎用処理で解釈を試みる
                        if ($line[0] -eq '{') {
                            $jm = $ReJsonLevel.Match($line)
                            if ($jm.Success) {
                                if ($pActive) {
                                    Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont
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
                                # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                                if ($isAp -and $cls -ne 'ERROR') {
                                    $kwHit = ($line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0)
                                    if (-not $kwHit -and $line.IndexOf('\u', $OrdinalCmp) -ge 0) {
                                        # 日本語が \uXXXX 形式でエスケープされている場合
                                        try { $kwHit = ([regex]::Unescape($line).IndexOf($ApErrorText, $OrdinalCmp) -ge 0) } catch { }
                                    }
                                    if ($kwHit) { $cls = 'ERROR' }
                                }
                                $sqlHint = $ReSqlHint.IsMatch($line)
                                if ($null -ne $cls -or $sqlHint) {
                                    $time = $null
                                    if ($null -ne $tsm) { $time = Get-MatchTime $tsm $baseDate }
                                    if ($null -eq $time) { $time = $baseDate }
                                    $jmsg = ''
                                    $x = $ReJsonMsg.Match($line)
                                    if ($x.Success) { $jmsg = [regex]::Unescape($x.Groups['v'].Value) }
                                    $jlogger = ''
                                    $x = $ReJsonLogger.Match($line)
                                    if ($x.Success) { $jlogger = $x.Groups['v'].Value }
                                    if ($null -ne $cls) {
                                        $jstack = ''
                                        $x = $ReJsonStack.Match($line)
                                        if ($x.Success) { $jstack = [regex]::Unescape($x.Groups['v'].Value).Replace("`r", '') }
                                        $jlines = $jmsg.Replace("`r", '').Split("`n")
                                        $jhead = $jlines[0].Trim()
                                        if ($jlines.Length -gt 1) {
                                            $jrest = [string]::Join("`n", $jlines, 1, $jlines.Length - 1)
                                            if ($jstack.Length -gt 0) { $jstack = $jrest + "`n" + $jstack } else { $jstack = $jrest }
                                        }
                                        Write-EventRecord $time $lv $cls $lineNo $jlogger $jhead $jstack
                                    }
                                    if ($sqlHint) {
                                        $sql = Get-SqlFromText $jmsg $jlogger
                                        if ($null -ne $sql) { Write-SqlRecord $time $lineNo $sql }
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
                                Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont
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
                            # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                            if ($isAp -and $cls -ne 'ERROR' -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) { $cls = 'ERROR' }

                            if ($null -ne $cls) {
                                $pActive = $true; $pMax = $MaxContLinesEvent
                            }
                            elseif ($ReSqlHint.IsMatch($line)) {
                                $pActive = $true; $pMax = $MaxContLinesSql
                            }
                            if ($pActive) {
                                $pTime = Get-MatchTime $m $baseDate
                                if ($null -eq $pTime) { $pTime = $baseDate }
                                $pLevel = $lv; $pClass = $cls; $pLineNo = $lineNo; $pLogger = $null
                                $pRest = $line.Substring($start)
                                $pCont.Clear()
                            }
                        }
                        else {
                            # 継続行 (スタックトレース、複数行 SQL など)
                            if ($isAp -and -not ($pActive -and $pClass -eq 'ERROR') -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) {
                                # アプリケーションログ: 継続行に「例外が発生しました」を含む場合もエラーとする
                                if ($pActive) {
                                    # 警告 / SQL 抽出のみのエントリの継続行: そのエントリをエラーに変更する
                                    $pClass = 'ERROR'
                                    if ($pCont.Count -lt $pMax) { $pCont.Add($line) }
                                }
                                else {
                                    # 集計対象外のレベル (INFO など) のエントリの継続行: この行を先頭とするエラーとして扱う
                                    $pActive = $true; $pMax = $MaxContLinesEvent
                                    $pTime = $null
                                    if ($null -ne $lastM) { $pTime = Get-MatchTime $lastM $baseDate }
                                    if ($null -eq $pTime) { $pTime = $baseDate }
                                    $pLevel = ''; $pClass = 'ERROR'; $pLineNo = $lineNo; $pLogger = $null; $pRest = $line
                                    $pCont.Clear()
                                }
                            }
                            elseif ($line.StartsWith('Hibernate:', [System.StringComparison]::Ordinal)) {
                                if ($pActive) {
                                    Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont
                                }
                                $pActive = $true; $pMax = $MaxContLinesSql
                                $pTime = $null
                                if ($null -ne $lastM) { $pTime = Get-MatchTime $lastM $baseDate }
                                if ($null -eq $pTime) { $pTime = $baseDate }
                                $pLevel = ''; $pClass = $null; $pLineNo = $lineNo; $pLogger = $null; $pRest = $line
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
                            $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                            if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                            Write-Progress @progress
                        }
                    }
                    if ($pActive) {
                        Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont
                    }
                    if ($aActive) {
                        Write-AccessRecord ($aSb.ToString()) $aLineNo $aTm $baseDate
                    }
                    if ($lineNo -gt 0 -and $null -eq $firstM) { $note = 'タイムスタンプ付きの行なし (解析対象外の形式)' }
                }
            }
            catch {
                # 読み込めたところまでの結果を残し、次のファイルへ進む
                $note = '読み込みエラー: ' + $_.Exception.GetBaseException().Message
                Write-Warning ('{0} の解析中にエラーが発生しました: {1}' -f $f.ZipPath, $_.Exception.GetBaseException().Message)
                if ($null -eq $script:Ckpt) { $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' '' }
            }

            # 終端レコード
            $t1 = [long]0
            $t2 = [long]0
            if ($null -ne $firstM) { $t = Get-MatchTime $firstM $baseDate; if ($null -ne $t) { $t1 = $t.Ticks } }
            if ($null -ne $lastM) { $t = Get-MatchTime $lastM $baseDate; if ($null -ne $t) { $t2 = $t.Ticks } }
            $script:Ckpt.Write([byte]9)
            $script:Ckpt.Write([int]$lineNo)
            $script:Ckpt.Write([long]$t1)
            $script:Ckpt.Write([long]$t2)
            $script:Ckpt.Write([string]$note)
        }
        finally {
            if ($null -ne $reader) { $reader.Dispose() }
            if ($null -ne $script:Ckpt) {
                $script:Ckpt.Dispose()
                $script:Ckpt = $null
            }
        }
        # 最後まで書き出せたファイルのみ「解析済み」として確定する
        Move-Item -LiteralPath $ckTmp -Destination $ckFinal -Force

        $doneBytes += [long]$f.Size
        $runBytes += [long]$f.Size
        $resultText = ('{0:N0} 行' -f $lineNo)
        if ($f.Analyze) { $resultText += (' / エラー {0:N0} / 警告 {1:N0} / SQL {2:N0}' -f $script:CkErr, $script:CkWarn, $script:CkSql) }
        if ($isTrace) { $resultText += (' / tracelog 抽出 {0:N0}' -f $script:CkTrace) }
        if ($isAccess) { $resultText += (' / accesslog {0:N0}' -f $script:CkAccess) }
        if ($hasSearch) { $resultText += (' / 検索一致 {0:N0}' -f $script:CkHit) }
        $resultText += (' ({0:N1} 秒)' -f $fileWatch.Elapsed.TotalSeconds)
        if ($note.StartsWith('読み込みエラー')) { $resultText += ' ※読み込みエラーのため途中まで' }
        Write-Host ($label + '  … ' + $resultText)
        if ($fmtName.Length -gt 0 -and $fmtBy -ne 'cache') {
            Write-Host (''.PadLeft(8 + $numWidth * 2) + ('ログ形式: {0} [{1}]' -f $fmtName, $FormatByLabel[$fmtBy]))
        }
    }
    Write-Progress -Activity 'ログ解析中' -Completed
    if ($resumedCount -gt 0) {
        Write-Host ('      解析済みのため読み飛ばしたファイル: {0} / {1}' -f $resumedCount, $nAll)
    }
}
finally {
    $zip.Dispose()
}

#endregion

#region ---------- 3. 集計 ----------

# ファイルごとの解析結果 (再開用ファイル) を読み戻して集計する
$script:MaxDetailRows = $MaxDetailRows
$script:MaxSqlRows = $MaxSqlRows
$script:MaxSearchRows = $MaxSearchRows
$script:MaxTraceRows = $MaxTraceRows
$script:MaxAccessRows = $MaxAccessRows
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
$script:SqlBindCounts = New-Object int[] 3      # パラメーター (?) の置換の状態ごとの件数 (0: ? なし / 1: 置換済 / 2: 未置換)
$script:SearchRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:SearchCounts = New-Object int[] ([Math]::Max(1, $nSearch))
$script:SearchTotal = 0
$script:TraceRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:TraceCounts = New-Object int[] ($TraceKeywords.Length)
$script:TraceTotal = 0
$script:AccessRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:AccessColIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
$script:AccessColNames = New-Object System.Collections.Generic.List[string]     # XML の項目名 (シートの列。出現順)
$script:AccessColWidth = New-Object System.Collections.Generic.List[int]        # 列幅の目安
$script:AccessTotal = 0
$script:AccessHasOver = $false
$script:AccessHasNote = $false

Write-Host '[3/4] 解析結果を集計しています'
$fileNo = 0
foreach ($f in $allFiles) {
    $fileNo++
    if (($fileNo % 10) -eq 1) {
        Write-Progress -Activity '集計中' -Status ('{0}/{1}  {2}' -f $fileNo, $nAll, $f.ZipPath) -PercentComplete ([int](($fileNo - 1) * 100 / $nAll))
    }
    Read-Checkpoint $f (Join-Path $workDir $f.CkName)
}
Write-Progress -Activity '集計中' -Completed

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

# グラフ (時間帯別の推移) の集計単位
#   1 時間 / 3 時間 / 6 時間 (-BucketMinutes を指定した場合はその単位も) ごとに集計して「グラフデータ」シートに表を出力し、
#   「グラフ」シートのプルダウンで、グラフに表示する集計単位を切り替えられるようにする
$firstMinute = $periodFirst.Ticks - ($periodFirst.Ticks % $MinuteTicks)
$lastMinute = $periodLast.Ticks - ($periodLast.Ticks % $MinuteTicks)
$spanMinutes = [long](($lastMinute - $firstMinute) / $MinuteTicks) + 1
$sameDay = ($periodFirst.Date -eq $periodLast.Date)

function New-GraphUnit {
    # 集計単位 (分) の区間の定義。区間の開始時刻は単位の倍数にそろえる (1 / 3 / 6 時間は 0 時起点)
    param([int]$Minutes)
    $ticks = [long]$Minutes * $script:MinuteTicks
    $first = $script:firstMinute - ($script:firstMinute % $ticks)
    $buckets = [long]((($script:lastMinute - ($script:lastMinute % $ticks)) - $first) / $ticks) + 1
    if (($Minutes % 1440) -eq 0) { $text = ('{0} 日' -f ($Minutes / 1440)) }
    elseif (($Minutes % 60) -eq 0) { $text = ('{0} 時間' -f ($Minutes / 60)) }
    else { $text = ('{0} 分' -f $Minutes) }
    if ($Minutes -ge 1440) { $fmt = 'yyyy/MM/dd' }
    elseif ($script:sameDay) { $fmt = 'HH:mm' }
    else { $fmt = 'MM/dd HH:mm' }
    # Col: 「グラフデータ」シートでの表の先頭列 (0 起点) / Data: 区分 × コンテナの列ごとの時間帯別件数 (int[区間数])
    # Starts: 表示期間ごとの、表示を始める区間の位置 (0 起点)
    return [pscustomobject]@{ Minutes = $Minutes; Ticks = $ticks; First = $first; Buckets = $buckets; Text = $text; Format = $fmt; Col = 0; Data = $null; Starts = $null }
}

$graphCandidates = @($GraphUnitMinutes)
if ($BucketMinutes -gt 0 -and $graphCandidates -notcontains $BucketMinutes) {
    $graphCandidates = @(@($graphCandidates) + $BucketMinutes | Sort-Object)
}
$graphUnits = New-Object System.Collections.Generic.List[object]
$droppedUnits = New-Object System.Collections.Generic.List[string]
foreach ($m in $graphCandidates) {
    $u = New-GraphUnit $m
    if ($u.Buckets -le $MaxGraphBuckets) { $graphUnits.Add($u) } else { $droppedUnits.Add($u.Text) }
}
if ($graphUnits.Count -eq 0) {
    # 極端に離れた日付のログが混在している場合の保護 (区間数が 2,000 程度に収まる日数単位で集計し、切り替えはできない)
    $graphUnits.Add((New-GraphUnit (1440 * [int][Math]::Ceiling($spanMinutes / 1440.0 / 2000))))
}
# 初期表示の集計単位: 指定した単位 (区間数が多すぎて使用できない場合は、それより大きい単位のうち最小のもの)
$graphRequest = $BucketHours * 60
if ($BucketMinutes -gt 0) { $graphRequest = $BucketMinutes }
$graphInit = $graphUnits.Count - 1
for ($i = 0; $i -lt $graphUnits.Count; $i++) {
    if ($graphUnits[$i].Minutes -ge $graphRequest) { $graphInit = $i; break }
}
$unitTexts = @($graphUnits | ForEach-Object { $_.Text })
$graphSwitchable = ($graphUnits.Count -gt 1)
if ($droppedUnits.Count -gt 0) {
    Write-Warning ('ログ期間が長く、グラフの区間数が {0:N0} を超えるため、集計単位 {1} は使用できません。グラフの集計単位: {2} (初期表示: {3})' -f $MaxGraphBuckets, ($droppedUnits.ToArray() -join ' / '), ($unitTexts -join ' / '), $graphUnits[$graphInit].Text)
}
# 分析シートの「最多発生時間帯」は、初期表示の集計単位で求める
$bucket = $graphUnits[$graphInit].Minutes
$bucketTicks = $graphUnits[$graphInit].Ticks
$bucketText = $graphUnits[$graphInit].Text

# 時間帯別件数: 集計単位ごとに Data[区分 × コンテナの列番号] = int[区間数]
$seriesCol = @{}
for ($k = 0; $k -lt $kindClasses.Length; $k++) {
    for ($ci = 0; $ci -lt $scopeContainers.Length; $ci++) { $seriesCol[$kindClasses[$k].Key + '|' + $scopeContainers[$ci]] = $k * $scopeContainers.Length + $ci }
}
foreach ($u in $graphUnits) {
    $ut = $u.Ticks
    $uf = $u.First
    $un = [int]$u.Buckets
    $unitData = New-Object object[] ($seriesCol.Count)
    for ($i = 0; $i -lt $unitData.Length; $i++) { $unitData[$i] = New-Object int[] $un }
    foreach ($pair in $script:SeriesMap.GetEnumerator()) {
        $kp = $pair.Key.Split('|')
        $col = $seriesCol[$kp[0] + '|' + $kp[1] + '|' + $kp[2]]
        if ($null -eq $col) { continue }
        $arr = $unitData[$col]
        foreach ($mp in $pair.Value.GetEnumerator()) {
            $idx = [int]((($mp.Key - ($mp.Key % $ut)) - $uf) / $ut)
            if ($idx -ge 0 -and $idx -lt $un) { $arr[$idx] += $mp.Value }
        }
    }
    $u.Data = $unitData
}

# グラフの表示期間: 直近 3 日間 / 7 日間 / 14 日間 (ログの最終日を含む日数) / すべて
#   Start: 期間の開始時刻 (Ticks。最終日の N - 1 日前の 0 時。0 時起点のため 1 / 3 / 6 時間の区間の区切りと一致する)
#   Counts: [区分|コンテナ|サービス] = 期間内の件数
$graphPeriods = New-Object System.Collections.Generic.List[object]
foreach ($pd in $GraphPeriodDays) {
    if ($pd -gt 0) {
        $graphPeriods.Add([pscustomobject]@{ Days = $pd; Text = ('直近 {0} 日間' -f $pd); Start = $periodLast.Date.AddDays(-($pd - 1)).Ticks; Counts = @{} })
    }
    else {
        $graphPeriods.Add([pscustomobject]@{ Days = 0; Text = 'すべて'; Start = [long]0; Counts = $script:Counts })
    }
}
foreach ($pair in $script:SeriesMap.GetEnumerator()) {
    foreach ($gp in $graphPeriods) {
        if ($gp.Days -eq 0) { continue }
        $n = 0
        foreach ($mp in $pair.Value.GetEnumerator()) { if ($mp.Key -ge $gp.Start) { $n += $mp.Value } }
        $gp.Counts[$pair.Key] = $n
    }
}
$periodInit = $graphPeriods.Count - 1
for ($i = 0; $i -lt $graphPeriods.Count; $i++) {
    if ($graphPeriods[$i].Days -eq $PeriodDays) { $periodInit = $i; break }
}
$periodTexts = @($graphPeriods | ForEach-Object { $_.Text })
# 集計単位ごとの、各表示期間で表示を始める区間 (期間の開始時刻を含む区間。すべての場合は先頭)
foreach ($u in $graphUnits) {
    $u.Starts = New-Object int[] ($graphPeriods.Count)
    for ($i = 0; $i -lt $graphPeriods.Count; $i++) {
        $startIdx = 0
        $ws = $graphPeriods[$i].Start
        if ($graphPeriods[$i].Days -gt 0 -and $ws -gt $u.First) {
            $diff = $ws - $u.First
            $startIdx = [int](($diff - ($diff % $u.Ticks)) / $u.Ticks)
            if ($startIdx -gt $u.Buckets - 1) { $startIdx = [int]$u.Buckets - 1 }
        }
        $u.Starts[$i] = $startIdx
    }
}

function Get-PeriodTotal {
    # 表示期間内の、区分ごとの件数の合計 (出力対象のコンテナ・サービス)
    param($Period, [string]$KindClass)
    $t = 0
    foreach ($c in $script:scopeContainers) { foreach ($s in $script:scopeServices) { $t += [int]$Period.Counts[$KindClass + '|' + $c + '|' + $s] } }
    return $t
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

Write-Host ('[4/4] レポートを出力しています: {0}' -f $outFull)

$scopeContainerText = (($scopeContainers | ForEach-Object { $ContainerLabel[$_] }) -join '、')
$scopeServiceText = ($scopeServices -join '、')
$scopeNote = ('対象: {0} ／ {1}' -f $scopeContainerText, $scopeServiceText)
$generatedAt = Get-Date
$accessCondText = ('ファイル名に {0} を含むアプリケーションログ ({1:N0} ファイル) の XML を列に展開して出力: {2:N0} 行 / XML の項目 {3:N0} 列' -f $AccessFileWord, $accessFiles.Length, $script:AccessTotal, $script:AccessColNames.Count)
$traceCondText = ('ファイル名に {0} を含むログ ({1:N0} ファイル) のうち、{2} を含み、かつ {3} のいずれかを含む行' -f $TraceFileWord, $traceFiles.Length, $TraceRequired, ($TraceKeywords -join ' / '))

# 一時ファイルに書き出し、完成後に出力ファイル名へ改名する (途中で終了しても壊れた xlsx を残さない)
$outTmp = $outFull + '.tmp'
$outStream = New-Object System.IO.FileStream($outTmp, [System.IO.FileMode]::Create)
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
    $graphUnitNote = $bucketText
    if ($graphSwitchable) { $graphUnitNote = ('{0} (「グラフ」シートのプルダウンで {1} に切り替えられます)' -f $bucketText, ($unitTexts -join ' / ')) }
    elseif ($droppedUnits.Count -gt 0) { $graphUnitNote = ('{0} (ログ期間が長いため、この単位のみで集計しています)' -f $bucketText) }
    $graphPeriodNote = ('{0} (「グラフ」シートのプルダウンで {1} に切り替えられます。直近 N 日間は、ログの最終日 {2} を含む N 日間)' -f $periodTexts[$periodInit], ($periodTexts -join ' / '), $periodLast.ToString('yyyy/MM/dd'))
    $conditions = @(
        @('入力ファイル', $zipFull),
        @('対象コンテナ', $scopeContainerText),
        @('対象 ECS サービス', $scopeServiceText),
        @('ログ期間', ('{0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss'))),
        @('対象ファイル数 / 総行数', ('{0:N0} ファイル / {1:N0} 行' -f $files.Count, $totalLines)),
        @('グラフの集計単位', $graphUnitNote),
        @('グラフの表示期間', $graphPeriodNote),
        @('ログの文字コード', $encoding.WebName),
        @('エラー / 警告の判定', ('エラー: レベル ERROR / FATAL / SEVERE / CRITICAL、またはアプリケーションログで「{0}」を含む行 ／ 警告: レベル WARN / WARNING' -f $ApErrorText)),
        @('調査対象から除外', ('mid フォルダー配下の perf フォルダー内のファイル: {0:N0} ファイル' -f $excludedFiles.Count)),
        @('SQL のパラメーター (?)', ('SQL 文のあとにカンマ区切りで出力されている実値を ? に埋め込み、そのまま実行できる SQL 文として SQL一覧シートに出力 (置換済 {0:N0} 件 / 未置換 {1:N0} 件)' -f $script:SqlBindCounts[1], $script:SqlBindCounts[2])),
        @('tracelog 抽出条件', $traceCondText),
        @('accesslog 一覧', $accessCondText)
    )
    if ($hasSearch) {
        $caseText = '大文字・小文字を区別しない'
        if ($SearchCaseSensitive) { $caseText = '大文字・小文字を区別する' }
        $conditions += , @('検索文字列', (($searchWords -join '  /  ') + '  (' + $caseText + ')'))
        if ($searchAll) {
            $conditions += , @('検索対象', ('zip 内のすべてのログ ({0:N0} ファイル。うち出力対象外 {1:N0} ファイル)' -f $allFiles.Length, $searchFiles.Length))
        }
        else {
            $conditions += , @('検索対象', ('出力対象のログのみ ({0:N0} ファイル)' -f $files.Length))
        }
    }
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
    Write-XlsxRow $sheet $r @(('■ tracelog 抽出行数 ({0} を含む行)' -f $TraceRequired), $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $r++
    Write-XlsxRow $sheet $r @('抽出区分 (あわせて含む文字列)', $null, '抽出行数') @($S_HEADER, $S_HEADER, $S_HEADER) 24
    $merges.Add(('A{0}:B{0}' -f $r))
    for ($i = 0; $i -lt $TraceKeywords.Length; $i++) {
        $r++
        Write-XlsxRow $sheet $r @($TraceKeywords[$i], $null, $script:TraceCounts[$i]) @($S_WRAP, $S_WRAP, $S_INT)
        $merges.Add(('A{0}:B{0}' -f $r))
    }
    $r++
    Write-XlsxRow $sheet $r @('合計 (いずれかを含む行)', $null, $script:TraceTotal) @($S_LABEL, $S_LABEL, $S_INT_LABEL)
    $merges.Add(('A{0}:B{0}' -f $r))
    if ($traceFiles.Length -eq 0) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 出力対象のログに、ファイル名に {0} を含むファイルはありませんでした。' -f $TraceFileWord)) @($S_NOTE)
    }

    if ($hasSearch) {
        $r += 2
        Write-XlsxRow $sheet $r @('■ 検索文字列別 一致行数', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
        $r++
        Write-XlsxRow $sheet $r @('検索文字列', $null, '一致行数') @($S_HEADER, $S_HEADER, $S_HEADER) 24
        $merges.Add(('A{0}:B{0}' -f $r))
        for ($i = 0; $i -lt $nSearch; $i++) {
            $r++
            Write-XlsxRow $sheet $r @($searchWords[$i], $null, $script:SearchCounts[$i]) @($S_WRAP, $S_WRAP, $S_INT)
            $merges.Add(('A{0}:B{0}' -f $r))
        }
        $r++
        Write-XlsxRow $sheet $r @('合計 (いずれかを含む行)', $null, $script:SearchTotal) @($S_LABEL, $S_LABEL, $S_INT_LABEL)
        $merges.Add(('A{0}:B{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ シート構成', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $graphGuide = ('エラー／警告の発生件数グラフ (時間帯別・ECS サービス別)。表示期間 ({0}) をプルダウンで切り替えられます' -f ($periodTexts -join ' / '))
    if ($graphSwitchable) { $graphGuide += ('。時間帯別のグラフの集計単位 ({0}) も切り替えられます' -f ($unitTexts -join ' / ')) }
    $sheetGuide = @(
        @('グラフ', $graphGuide),
        @('AP_エラー分析 / AP_警告分析', 'アプリケーションログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応'),
        @('AP_エラー一覧 / AP_警告一覧', 'アプリケーションログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)'),
        @('MW_エラー分析 / MW_警告分析', 'ミドルウェア(JBoss EAP)ログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応'),
        @('MW_エラー一覧 / MW_警告一覧', 'ミドルウェア(JBoss EAP)ログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)'),
        @('SQL一覧 / SQL集計', 'ログに出力された SQL クエリの一覧 (パラメーター ? を実値に置き換えた、そのまま実行できる形式。出力時刻・ファイル・行番号) と、同一 SQL ごとの集計')
    )
    $sheetGuide += , @($TraceSheetName, ('ファイル名に {0} を含むログから抽出した、{1} を含み、かつ {2} を含む行の一覧 (出力日時・ファイル・行番号)' -f $TraceFileWord, $TraceRequired, ($TraceKeywords -join ' / ')))
    $sheetGuide += , @($AccessSheetName, ('ファイル名に {0} を含むアプリケーションログの XML を、要素・属性ごとの列に展開した一覧 (出力日時・ファイル・行番号。1 件 1 行)' -f $AccessFileWord))
    if ($hasSearch) {
        $sheetGuide += , @('検索結果', '-SearchText で指定した文字列を含む行の一覧 (時刻・ファイル・行番号)')
    }
    $sheetGuide += , @('グラフデータ', 'グラフの元データ (表示期間ごとの ECS サービス別件数・集計単位ごとの時間帯別件数)')
    $sheetGuide += , @('対象ファイル', '読み込んだログファイルの一覧 (ログ形式・行数・期間・件数)')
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
    if ($script:TraceTotal -gt $MaxTraceRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: tracelog 抽出は {0:N0} 行のうち {1:N0} 行のみ {2}シートに出力しています (抽出行数は全件を反映)。' -f $script:TraceTotal, $MaxTraceRows, $TraceSheetName)) @($S_ALERT_NOTE)
    }
    if ($script:AccessTotal -gt $MaxAccessRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: accesslog は {0:N0} 行のうち {1:N0} 行のみ {2}シートに出力しています。' -f $script:AccessTotal, $MaxAccessRows, $AccessSheetName)) @($S_ALERT_NOTE)
    }
    if ($script:SearchTotal -gt $MaxSearchRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: 検索結果は {0:N0} 行のうち {1:N0} 行のみ 検索結果シートに出力しています (一致行数は全件を反映)。' -f $script:SearchTotal, $MaxSearchRows)) @($S_ALERT_NOTE)
    }
    $failed = @($allFiles | Where-Object { $_.Note -like '読み込みエラー*' }).Count
    if ($failed -gt 0) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: {0} ファイルで読み込みエラーが発生しました。「対象ファイル」シートの備考を確認してください。' -f $failed)) @($S_ALERT_NOTE)
    }
    Close-XlsxSheet $sheet $null $merges.ToArray()

    # ===== グラフ =====
    $nC = $scopeContainers.Length
    $nS = $scopeServices.Length
    $nV = 4 * $nC                                        # グラフデータ: 表 1 つあたりの件数の列数 (区分 × コンテナ)
    $dataSheetName = 'グラフデータ'
    # グラフデータ: 上段に表示期間ごとの ECS サービス別の表、下段に集計単位ごとの時間帯別の表を、それぞれ横に並べる (表の間は 1 列空ける)
    $tableStride = $nV + 2                               # グラフデータ: 横に並べる表の間隔 (列数)
    $svcHeaderRow = 5                                    # グラフデータ: サービス別の見出し行
    $svcFirstRow = $svcHeaderRow + 1
    $svcLastRow = $svcHeaderRow + $nS
    $timeHeaderRow = $svcLastRow + 4                     # グラフデータ: 時間帯別の見出し行
    $timeFirstRow = $timeHeaderRow + 1
    $timeRowCount = 0                                    # 時間帯別の表の最大行数
    for ($j = 0; $j -lt $graphUnits.Count; $j++) {
        $graphUnits[$j].Col = $j * $tableStride
        if ($graphUnits[$j].Buckets -gt $timeRowCount) { $timeRowCount = [int]$graphUnits[$j].Buckets }
    }
    $unitInit = $graphUnits[$graphInit]
    $periodSel = $graphPeriods[$periodInit]
    $lastDayText = $periodLast.ToString('yyyy/MM/dd')
    # グラフデータのセル・範囲の参照 (列は 0 起点)
    $cellRef = { param([int]$Col, [int]$Row) ("'{0}'!`${1}`${2}" -f $dataSheetName, $script:ColNames[$Col], $Row) }
    $rangeRef = { param([int]$Col, [int]$Row1, [int]$Row2) ("'{0}'!`${1}`${2}:`${1}`${3}" -f $dataSheetName, $script:ColNames[$Col], $Row1, $Row2) }

    # グラフの切り替え: 「グラフ」シートのプルダウン (C3: 集計単位、F3: 表示期間) で選んだ値に応じて、グラフが参照する範囲を名前で切り替える
    #   GraphPeriodNo / GraphUnitNo    : 選んだ表示期間 / 集計単位の番号 (1 起点。空欄などの場合は初期表示の値)
    #   GraphStart<j>                  : 集計単位 j の表で、選んだ表示期間の最初の行 (表の中での 1 起点の位置)
    #   GraphTimeCat / GraphTimeVal<n> : 時間帯別グラフの 時間帯 / 件数 (選んだ集計単位の表のうち、選んだ表示期間の部分)
    #   GraphSvcCat / GraphSvcVal<n>   : ECS サービス別グラフの サービス名 / 件数 (選んだ表示期間の表)
    #   (GraphTimeCat などグラフが参照する名前は「グラフデータ」シートの名前。グラフからは 'グラフデータ'!名前 で参照する。
    #    グラフの参照をすべて名前にしておくと、名前の参照に対応していないアプリケーションはキャッシュの値でグラフを表示する)
    $unitList = (@($unitTexts | ForEach-Object { '"' + $_ + '"' }) -join ',')
    $periodList = (@($periodTexts | ForEach-Object { '"' + $_ + '"' }) -join ',')
    $graphNames = New-Object System.Collections.Generic.List[object]
    $graphNames.Add(@{ Name = 'GraphPeriodNo'; Sheet = $null; F = ('IFERROR(MATCH({0},{1},0),{2})' -f "'グラフ'!`$F`$3", ('{' + $periodList + '}'), ($periodInit + 1)) })
    if ($graphSwitchable) {
        $graphNames.Add(@{ Name = 'GraphUnitNo'; Sheet = $null; F = ('IFERROR(MATCH({0},{1},0),{2})' -f "'グラフ'!`$C`$3", ('{' + $unitList + '}'), ($graphInit + 1)) })
    }
    for ($j = 0; $j -lt $graphUnits.Count; $j++) {
        $graphNames.Add(@{ Name = ('GraphStart{0}' -f ($j + 1)); Sheet = $null; F = ('CHOOSE(GraphPeriodNo,{0})' -f ((@($graphUnits[$j].Starts | ForEach-Object { $_ + 1 })) -join ',')) })
    }
    for ($tc = 0; $tc -le $nV; $tc++) {
        # 0: 時間帯の列 / 1～: 件数の列。集計単位ごとに INDEX(列,開始行):最終セル で、表示期間の部分を参照する
        $parts = New-Object System.Collections.Generic.List[string]
        for ($j = 0; $j -lt $graphUnits.Count; $j++) {
            $u = $graphUnits[$j]
            $lastRow = $timeFirstRow + [int]$u.Buckets - 1
            $parts.Add(('INDEX({0},GraphStart{1}):{2}' -f (& $rangeRef ($u.Col + $tc) $timeFirstRow $lastRow), ($j + 1), (& $cellRef ($u.Col + $tc) $lastRow)))
        }
        $nameF = $parts[0]
        if ($graphSwitchable) { $nameF = 'CHOOSE(GraphUnitNo,' + ($parts.ToArray() -join ',') + ')' }
        $nameText = 'GraphTimeCat'
        if ($tc -gt 0) { $nameText = 'GraphTimeVal' + $tc }
        $graphNames.Add(@{ Name = $nameText; Sheet = $dataSheetName; F = $nameF })
    }
    for ($tc = 0; $tc -le $nV; $tc++) {
        # 0: サービス名の列 / 1～: 件数の列。表示期間ごとの表から選ぶ
        $refs = @(for ($p = 0; $p -lt $graphPeriods.Count; $p++) { & $rangeRef ($p * $tableStride + $tc) $svcFirstRow $svcLastRow })
        $nameText = 'GraphSvcCat'
        if ($tc -gt 0) { $nameText = 'GraphSvcVal' + $tc }
        $graphNames.Add(@{ Name = $nameText; Sheet = $dataSheetName; F = ('CHOOSE(GraphPeriodNo,{0})' -f ($refs -join ',')) })
    }

    # グラフのキャッシュ (初期表示の集計単位・表示期間の値)。Excel は開くときに名前の参照先から読み直すが、
    # 名前の参照に対応していないアプリケーション (LibreOffice など) では、キャッシュの値で初期表示のグラフを表示する
    $s0 = $unitInit.Starts[$periodInit]
    $nShow = [int]$unitInit.Buckets - $s0
    $timeCatCache = New-Object string[] $nShow
    for ($b = 0; $b -lt $nShow; $b++) { $timeCatCache[$b] = (New-Object datetime($unitInit.First + [long]($s0 + $b) * $unitInit.Ticks)).ToString($unitInit.Format) }
    $svcCatCache = [string[]]$scopeServices

    $chartWidths = New-Object double[] 24
    for ($i = 0; $i -lt 24; $i++) { $chartWidths[$i] = 9.5 }
    # 先頭 3 行 (タイトル・注記・切り替え) を固定し、開いたときに切り替えのプルダウンを選択した状態にする
    $activeCell = 'F3'
    if ($graphSwitchable) { $activeCell = 'C3' }
    $sheet = Open-XlsxSheet -Zip $xlsx -Name 'グラフ' -ColWidths $chartWidths -FreezeRow 3 -ActiveCell $activeCell
    $sheet.Def.TitleRow = 0                              # 印刷タイトルは設定しない
    Write-XlsxRow $sheet 1 @('エラー・警告 発生件数グラフ') @($S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ ログ期間: {1} ～ {2} (元データは「{3}」シート)' -f $scopeNote, $periodFirst.ToString('yyyy/MM/dd HH:mm'), $periodLast.ToString('yyyy/MM/dd HH:mm'), $dataSheetName)) @($S_NOTE)
    # 3 行目: 集計単位 (C3。選択肢が 1 つの場合は表示のみ) と表示期間 (F3:G3 を結合) のプルダウン
    $hint = ('← ▼ から選ぶとグラフが切り替わります。直近 N 日間は、ログの最終日 ({0}) を含む N 日間です' -f $lastDayText)
    $unitStyle = $S_UNIT_INPUT
    if (-not $graphSwitchable) {
        $unitStyle = $S_UNIT_LABEL
        if ($droppedUnits.Count -gt 0) { $hint += (' (ログ期間が長いため、集計単位は {0} のみ)' -f $bucketText) }
    }
    Write-XlsxRow $sheet 3 @('時間帯の集計単位', $null, $bucketText, $null, '表示期間', $periodSel.Text, $null, $null, $hint) @($S_UNIT_LABEL, -1, $unitStyle, -1, $S_UNIT_LABEL, $S_UNIT_INPUT, $S_UNIT_INPUT, -1, $S_NOTE) 24
    $dvFormat = '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{0}" error="一覧から選択してください。" promptTitle="{0}" prompt="{1}" sqref="{2}"><formula1>"{3}"</formula1></dataValidation>'
    $validations = New-Object System.Collections.Generic.List[string]
    if ($graphSwitchable) {
        $validations.Add(($dvFormat -f '時間帯の集計単位', ('{0} から選ぶと、時間帯別のグラフの集計単位が切り替わります。' -f ($unitTexts -join ' / ')), 'C3', ($unitTexts -join ',')))
    }
    $validations.Add(($dvFormat -f '表示期間', ('{0} から選ぶと、グラフに表示する期間が切り替わります。直近 N 日間は、ログの最終日 ({1}) を含む N 日間です。' -f ($periodTexts -join ' / '), $lastDayText), 'F3:G3', ($periodTexts -join ',')))
    $validationXml = ('<dataValidations count="{0}">' -f $validations.Count) + ($validations.ToArray() -join '') + '</dataValidations>'

    # 選んだ表示期間・集計単位に連動する文字列の数式の部品
    $periodExpr = { param([string[]]$Texts) ('CHOOSE(GraphPeriodNo,{0})' -f ((@($Texts | ForEach-Object { '"' + $_ + '"' })) -join ',')) }
    $unitExpr = '"' + $bucketText + '"'
    if ($graphSwitchable) { $unitExpr = 'CHOOSE(GraphUnitNo,' + $unitList + ')' }
    $periodPrefixes = @($graphPeriods | ForEach-Object { if ($_.Days -gt 0) { $_.Text + '、' } else { '' } })
    $periodSuffixes = @($graphPeriods | ForEach-Object { if ($_.Days -gt 0) { ' (' + $_.Text + ')' } else { '' } })

    $chartRows = 19
    $graphOutline = ($timeRowCount -le 60)               # 棒の輪郭線 (切り替えると区間数が最も多くなる単位で判定)
    $anchors = New-Object System.Text.StringBuilder
    $chartXmls = New-Object System.Collections.Generic.List[string]
    $sectionStyles = New-Object int[] 24
    for ($i = 0; $i -lt 24; $i++) { $sectionStyles[$i] = $S_SECTION }
    $sectionValues = New-Object object[] 24
    $titleStyles = New-Object int[] 16
    for ($i = 0; $i -lt 16; $i++) { $titleStyles[$i] = -1 }
    $titleStyles[0] = $S_NOTE
    $titleStyles[15] = $S_NOTE
    $titleValues = New-Object object[] 16
    for ($k = 0; $k -lt $kindClasses.Length; $k++) {
        $kc = $kindClasses[$k]
        $headRow = 4 + $k * ($chartRows + 2)
        # 見出し (選んだ表示期間の合計件数)
        $heads = @($graphPeriods | ForEach-Object {
                if ($_.Days -gt 0) { '■ {0}発生件数 ({1} 合計 {2:N0} 件)' -f $kc.Long, $_.Text, (Get-PeriodTotal $_ $kc.Key) }
                else { '■ {0}発生件数 (合計 {1:N0} 件)' -f $kc.Long, (Get-PeriodTotal $_ $kc.Key) }
            })
        $sectionValues[0] = @{ F = (& $periodExpr $heads); V = $heads[$periodInit] }
        Write-XlsxRow $sheet $headRow $sectionValues $sectionStyles 22

        # グラフのタイトル。選んだ表示期間・集計単位に連動する数式のセル (グラフの下に隠れる位置: A 列 / P 列) を参照する
        $timeTitle = ('{0}件数の推移 ({1}{2}ごと)' -f $kc.Word, $periodPrefixes[$periodInit], $bucketText)
        $svcTitle = ('ECS サービス別 {0}件数{1}' -f $kc.Word, $periodSuffixes[$periodInit])
        $titleValues[0] = @{ F = ('"{0}件数の推移 ("&{1}&{2}&"ごと)"' -f $kc.Word, (& $periodExpr $periodPrefixes), $unitExpr); V = $timeTitle }
        $titleValues[15] = @{ F = ('"ECS サービス別 {0}件数"&{1}' -f $kc.Word, (& $periodExpr $periodSuffixes)); V = $svcTitle }
        Write-XlsxRow $sheet ($headRow + 1) $titleValues $titleStyles

        $timeSeries = @()
        $svcSeries = @()
        for ($ci = 0; $ci -lt $nC; $ci++) {
            $m = $k * $nC + $ci
            $color = $ColorSeriesBack
            if ($scopeContainers[$ci] -eq 'front') { $color = $ColorSeriesFront }
            $timeCache = New-Object int[] $nShow
            [Array]::Copy($unitInit.Data[$m], $s0, $timeCache, 0, $nShow)
            $svcCache = New-Object int[] $nS
            for ($si = 0; $si -lt $nS; $si++) { $svcCache[$si] = [int]$periodSel.Counts[$kc.Key + '|' + $scopeContainers[$ci] + '|' + $scopeServices[$si]] }
            $timeSeries += @{ Name = $ContainerLabel[$scopeContainers[$ci]]; Color = $color; ValRef = ("'{0}'!GraphTimeVal{1}" -f $dataSheetName, ($m + 1)); Cache = $timeCache }
            $svcSeries += @{ Name = $ContainerLabel[$scopeContainers[$ci]]; Color = $color; ValRef = ("'{0}'!GraphSvcVal{1}" -f $dataSheetName, ($m + 1)); Cache = $svcCache }
        }
        $timeCat = ("'{0}'!GraphTimeCat" -f $dataSheetName)
        $svcCat = ("'{0}'!GraphSvcCat" -f $dataSheetName)

        $chartXmls.Add((Get-ChartXml -Title $timeTitle -TitleRef ("'グラフ'!`$A`${0}" -f ($headRow + 1)) -CatRef $timeCat -CatCache $timeCatCache -Series $timeSeries -Stacked $true -AxisId (1000 + $k * 10) -Outline $graphOutline))
        [void]$anchors.Append((Get-AnchorXml $chartXmls.Count 0 $headRow 15 ($headRow + $chartRows)))
        $chartXmls.Add((Get-ChartXml -Title $svcTitle -TitleRef ("'グラフ'!`$P`${0}" -f ($headRow + 1)) -CatRef $svcCat -CatCache $svcCatCache -Series $svcSeries -Stacked $false -AxisId (1005 + $k * 10)))
        [void]$anchors.Append((Get-AnchorXml $chartXmls.Count 15 $headRow 24 ($headRow + $chartRows)))
    }
    Close-XlsxSheet $sheet $null @('F3:G3') 1 -ValidationXml $validationXml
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
        $items = Get-TimeSortedRows $script:Details[$kc.Key]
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
    $items = Get-TimeSortedRows $script:SqlRows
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
        @{ H = ('パラメーター' + "`n" + '(?) の置換'); W = 13; S = $S_CENTER; I = 9 },
        @{ H = 'SQL クエリ (パラメーター ? を実値に置き換えた、そのまま実行できる形式)'; W = 150; S = $S_WRAP; I = 8 }
    )
    $bindNote = (' ／ パラメーター (?) の置換: 置換済 {0:N0} 件・未置換 {1:N0} 件' -f $script:SqlBindCounts[1], $script:SqlBindCounts[2])
    $noteAlert = $false
    if ($script:SqlTotal -gt $items.Length) {
        $note = ('{0} ／ 注意: {1:N0} 件のうち {2:N0} 件のみ出力 (上限 -MaxSqlRows。全件の傾向は SQL集計シートを参照)' -f $scopeNote, $script:SqlTotal, $items.Length) + $bindNote
        $noteAlert = $true
    }
    else {
        $note = ('{0} ／ {1:N0} 件 ／ 出力時刻順 (アプリケーションログ・ミドルウェアログの両方から抽出)' -f $scopeNote, $script:SqlTotal) + $bindNote
    }
    Write-TableSheet -Zip $xlsx -Name 'SQL一覧' -Title 'SQL クエリ一覧' -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items

    # ===== SQL集計 =====
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($g in @($script:SqlGroups.Values | Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'First' })) {
        $rows.Add(@($g.Type, $g.Count, $g.First, $g.Last, ($g.Scopes.Keys -join "`n"), ('{0} ({1}行目)' -f $g.SampleFile, $g.SampleLine), $g.SampleSql))
    }
    $cols = @(
        @{ H = 'No'; W = 7; S = $S_INT; I = -1 },
        @{ H = 'SQL 種別'; W = 10; S = $S_CENTER; I = 0 },
        @{ H = '出力回数'; W = 10; S = $S_INT; I = 1 },
        @{ H = '初回出力時刻'; W = 23; S = $S_DT; I = 2 },
        @{ H = '最終出力時刻'; W = 23; S = $S_DT; I = 3 },
        @{ H = '出力元 (コンテナ/サービス)'; W = 22; S = $S_WRAP; I = 4 },
        @{ H = '代表ログ (ファイル・行)'; W = 44; S = $S_WRAP; I = 5 },
        @{ H = ('SQL クエリ' + "`n" + '(代表ログの SQL を実際の値で表示)'); W = 130; S = $S_WRAP; I = 6 }
    )
    $note = ('{0} ／ {1:N0} 種類 (延べ {2:N0} 件) ／ リテラル値の違いを除いて同一の SQL を集約し、出力回数の多い順に表示 (パラメーター ? を実値に置き換えた SQL は、置き換える前の SQL で集約)' -f $scopeNote, $script:SqlGroups.Count, $script:SqlTotal)
    Write-TableSheet -Zip $xlsx -Name 'SQL集計' -Title 'SQL クエリ集計' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

    # ===== tracelog抽出 =====
    $items = Get-TimeSortedRows $script:TraceRows
    $cols = @(
        @{ H = 'No'; W = 8; S = $S_INT; I = -1 },
        @{ H = ('出力日時' + "`n" + '(時刻のない行は直前のログの時刻)'); W = 26; S = $S_DT; I = 0 },
        @{ H = '抽出区分'; W = 18; S = $S_ALERT_B; I = 1 },
        @{ H = 'ログ種別'; W = 16; S = $S_TEXT; I = 2 },
        @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 3 },
        @{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 4 },
        @{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 5 },
        @{ H = 'ログファイル'; W = 52; S = $S_TEXT; I = 6 },
        @{ H = '行番号'; W = 9; S = $S_INT; I = 7 },
        @{ H = '行の内容'; W = 150; S = $S_WRAP; I = 8 }
    )
    $noteAlert = $false
    if ($script:TraceTotal -gt $items.Length) {
        $note = ('{0} ／ 注意: {1:N0} 行のうち {2:N0} 行のみ出力 (上限 -MaxTraceRows)' -f $scopeNote, $script:TraceTotal, $items.Length)
        $noteAlert = $true
    }
    else {
        $note = ('{0} ／ 抽出条件: {1} ／ {2:N0} 行 ／ 出力日時順 (時刻不明の行は末尾)' -f $scopeNote, $traceCondText, $script:TraceTotal)
    }
    Write-TableSheet -Zip $xlsx -Name $TraceSheetName -Title ('tracelog 抽出結果 ({0})' -f $TraceRequired) -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items

    # ===== accesslog一覧 =====
    # XML の項目 (要素・属性) を出現順に列として並べ、1 件を 1 行で出力する
    $items = Get-TimeSortedRows $script:AccessRows
    $nAx = $script:AccessColNames.Count
    $axBase = 10                                         # 行データ内で XML の項目が始まる位置
    for ($ri = 0; $ri -lt $items.Length; $ri++) {
        $src = $items[$ri]
        $row = New-Object object[] ($axBase + $nAx)
        [Array]::Copy($src, $row, $axBase)
        $ix = $src[10]
        $vs = $src[11]
        $nu = $src[12]
        for ($k = 0; $k -lt $nu; $k++) { $row[$axBase + $ix[$k]] = $vs[$k] }
        $items[$ri] = $row
    }
    $script:AccessRows.Clear()
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add(@{ H = 'No'; W = 8; S = $S_INT; I = -1 })
    $cols.Add(@{ H = ('出力日時' + "`n" + '(時刻のない行は直前のログの時刻)'); W = 26; S = $S_DT; I = 0 })
    $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
    $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 })
    $cols.Add(@{ H = 'ログファイル'; W = 34; S = $S_TEXT; I = 3 })
    $cols.Add(@{ H = '行番号'; W = 9; S = $S_INT; I = 4 })
    $cols.Add(@{ H = ('XML の' + "`n" + 'ルート要素'); W = 18; S = $S_TEXT; I = 5 })
    for ($k = 0; $k -lt $nAx; $k++) {
        $axName = $script:AccessColNames[$k]
        $wAx = [int](($axName.Length + [System.Text.Encoding]::UTF8.GetByteCount($axName)) / 2)
        if ($script:AccessColWidth[$k] -gt $wAx) { $wAx = $script:AccessColWidth[$k] }
        $wAx = [Math]::Min(60, [Math]::Max(10, $wAx + 3))
        $cols.Add(@{ H = $axName; W = $wAx; S = $S_WRAP; I = ($axBase + $k) })
    }
    if ($script:AccessHasOver) { $cols.Add(@{ H = ('その他の項目' + "`n" + '(項目名=値)'); W = 50; S = $S_WRAP; I = 9 }) }
    $cols.Add(@{ H = ('XML 以外の出力内容' + "`n" + '(レベル・スレッドなど)'); W = 40; S = $S_TEXT; I = 6 })
    if ($script:AccessHasNote) { $cols.Add(@{ H = '備考'; W = 50; S = $S_ALERT_B; I = 8 }) }
    # XML 全文は折り返さず 1 行表示 (全文はセル選択で確認)
    $cols.Add(@{ H = ('XML 全文' + "`n" + '※全文はセルを選択して確認'); W = 80; S = $S_TEXT; I = 7 })
    $noteAlert = $false
    if ($script:AccessTotal -gt $items.Length) {
        $note = ('{0} ／ 注意: {1:N0} 行のうち {2:N0} 行のみ出力 (上限 -MaxAccessRows)' -f $scopeNote, $script:AccessTotal, $items.Length)
        $noteAlert = $true
    }
    elseif ($accessFiles.Length -eq 0) {
        $note = ('{0} ／ 出力対象のアプリケーションログに、ファイル名に {1} を含むファイルはありませんでした。' -f $scopeNote, $AccessFileWord)
    }
    else {
        $note = ('{0} ／ ファイル名に {1} を含むアプリケーションログ ({2:N0} ファイル) ／ {3:N0} 行 ／ 出力日時順 ／ 列見出しは XML の要素名 (階層は / 区切り、属性は @属性名)' -f $scopeNote, $AccessFileWord, $accessFiles.Length, $script:AccessTotal)
    }
    Write-TableSheet -Zip $xlsx -Name $AccessSheetName -Title 'accesslog 一覧 (XML の内容)' -Note $note -NoteIsAlert $noteAlert -Columns $cols.ToArray() -Rows $items

    # ===== 検索結果 =====
    if ($hasSearch) {
        $items = Get-TimeSortedRows $script:SearchRows
        $cols = @(
            @{ H = 'No'; W = 8; S = $S_INT; I = -1 },
            @{ H = ('時刻' + "`n" + '(時刻のない行は直前のログの時刻)'); W = 26; S = $S_DT; I = 0 },
            @{ H = '一致した検索文字列'; W = 28; S = $S_ALERT_B; I = 1 },
            @{ H = 'ログ種別'; W = 16; S = $S_TEXT; I = 2 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 3 },
            @{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 4 },
            @{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 5 },
            @{ H = 'ログファイル (zip 内のパス)'; W = 70; S = $S_TEXT; I = 6 },
            @{ H = '行番号'; W = 9; S = $S_INT; I = 7 },
            @{ H = '行の内容'; W = 150; S = $S_WRAP; I = 8 }
        )
        $searchScopeText = 'zip 内のすべてのログ'
        if (-not $searchAll) { $searchScopeText = $scopeNote }
        $noteAlert = $false
        if ($script:SearchTotal -gt $items.Length) {
            $note = ('検索対象: {0} ／ 注意: {1:N0} 行のうち {2:N0} 行のみ出力 (上限 -MaxSearchRows)' -f $searchScopeText, $script:SearchTotal, $items.Length)
            $noteAlert = $true
        }
        else {
            $note = ('検索対象: {0} ／ 検索文字列: {1} ／ {2:N0} 行 ／ 時刻順 (時刻不明の行は末尾)' -f $searchScopeText, ($searchWords -join '  /  '), $script:SearchTotal)
        }
        Write-TableSheet -Zip $xlsx -Name '検索結果' -Title '文字列検索結果' -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items
    }

    # ===== グラフデータ =====
    # 上段: 表示期間ごとの ECS サービス別 / 下段: 集計単位ごとの時間帯別 (それぞれ $tableStride 列おきに横に並べる)
    $nTables = [Math]::Max($graphUnits.Count, $graphPeriods.Count)
    $nCols = $nTables * $tableStride - 1
    $widths = New-Object double[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $widths[$i] = 2 }       # 表の間の列
    for ($tb = 0; $tb -lt $nTables; $tb++) {
        $widths[$tb * $tableStride] = 18
        for ($m = 1; $m -le $nV; $m++) { $widths[$tb * $tableStride + $m] = 11 }
    }
    $kindHeaders = New-Object string[] $nV                         # 件数の列の見出し (区分 + コンテナ)
    for ($k = 0; $k -lt 4; $k++) {
        for ($ci = 0; $ci -lt $nC; $ci++) { $kindHeaders[$k * $nC + $ci] = $kindClasses[$k].Short + "`n" + $scopeContainers[$ci] }
    }
    $sheet = Open-XlsxSheet -Zip $xlsx -Name $dataSheetName -ColWidths $widths
    Write-XlsxRow $sheet 1 @('グラフデータ') @($S_TITLE) 27
    Write-XlsxRow $sheet 2 @($scopeNote) @($S_NOTE)
    Write-XlsxRow $sheet 3 @(('ECS サービス別の発生件数は表示期間 ({0}) ごと、時間帯別の発生件数は集計単位 ({1}) ごとの表を横に並べています。グラフには「グラフ」シートで選んだ表示期間・集計単位の部分を表示します (直近 N 日間は、ログの最終日 {2} を含む N 日間)。' -f ($periodTexts -join ' / '), ($unitTexts -join ' / '), $lastDayText)) @($S_NOTE)

    # ECS サービス別 (表示期間ごと)
    $vals = New-Object object[] $nCols
    $secStyles = New-Object int[] $nCols
    $hdrStyles = New-Object int[] $nCols
    $rowStyles = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $secStyles[$i] = -1; $hdrStyles[$i] = -1; $rowStyles[$i] = -1 }
    for ($p = 0; $p -lt $graphPeriods.Count; $p++) {
        $c0 = $p * $tableStride
        for ($m = 0; $m -le $nV; $m++) { $secStyles[$c0 + $m] = $S_SECTION; $hdrStyles[$c0 + $m] = $S_HEADER; $rowStyles[$c0 + $m] = $S_INT }
        $rowStyles[$c0] = $S_TEXT
        $vals[$c0] = '■ ECS サービス別 発生件数 (すべて)'
        if ($graphPeriods[$p].Days -gt 0) {
            $vals[$c0] = ('■ ECS サービス別 発生件数 ({0}: {1} ～)' -f $graphPeriods[$p].Text, (New-Object datetime($graphPeriods[$p].Start)).ToString('yyyy/MM/dd HH:mm'))
        }
    }
    Write-XlsxRow $sheet ($svcHeaderRow - 1) $vals $secStyles 22
    for ($p = 0; $p -lt $graphPeriods.Count; $p++) {
        $c0 = $p * $tableStride
        $vals[$c0] = 'ECS サービス'
        for ($m = 0; $m -lt $nV; $m++) { $vals[$c0 + 1 + $m] = $kindHeaders[$m] }
    }
    Write-XlsxRow $sheet $svcHeaderRow $vals $hdrStyles 32
    for ($si = 0; $si -lt $nS; $si++) {
        for ($p = 0; $p -lt $graphPeriods.Count; $p++) {
            $c0 = $p * $tableStride
            $vals[$c0] = $scopeServices[$si]
            for ($k = 0; $k -lt 4; $k++) {
                for ($ci = 0; $ci -lt $nC; $ci++) {
                    $vals[$c0 + 1 + $k * $nC + $ci] = [int]$graphPeriods[$p].Counts[$kindClasses[$k].Key + '|' + $scopeContainers[$ci] + '|' + $scopeServices[$si]]
                }
            }
        }
        Write-XlsxRow $sheet ($svcFirstRow + $si) $vals $rowStyles
    }

    # 時間帯別 (集計単位ごと)
    $vals = New-Object object[] $nCols
    $secStyles = New-Object int[] $nCols
    $hdrStyles = New-Object int[] $nCols
    $rowStyles = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $secStyles[$i] = -1; $hdrStyles[$i] = -1 }
    foreach ($u in $graphUnits) {
        for ($m = 0; $m -le $nV; $m++) { $secStyles[$u.Col + $m] = $S_SECTION; $hdrStyles[$u.Col + $m] = $S_HEADER }
        $vals[$u.Col] = ('■ 時間帯別 発生件数 ({0}ごと)' -f $u.Text)
    }
    Write-XlsxRow $sheet ($timeHeaderRow - 1) $vals $secStyles 22
    foreach ($u in $graphUnits) {
        $vals[$u.Col] = '時間帯 (開始時刻)'
        for ($m = 0; $m -lt $nV; $m++) { $vals[$u.Col + 1 + $m] = $kindHeaders[$m] }
    }
    Write-XlsxRow $sheet $timeHeaderRow $vals $hdrStyles 32
    for ($b = 0; $b -lt $timeRowCount; $b++) {
        for ($i = 0; $i -lt $nCols; $i++) { $rowStyles[$i] = -1 }
        foreach ($u in $graphUnits) {
            if ($b -ge $u.Buckets) { continue }                    # この集計単位の表は終わり
            $vals[$u.Col] = (New-Object datetime($u.First + [long]$b * $u.Ticks)).ToString($u.Format)
            $rowStyles[$u.Col] = $S_TEXT
            for ($m = 0; $m -lt $nV; $m++) {
                $vals[$u.Col + 1 + $m] = $u.Data[$m][$b]
                $rowStyles[$u.Col + 1 + $m] = $S_INT
            }
        }
        Write-XlsxRow $sheet ($timeFirstRow + $b) $vals $rowStyles
    }
    Close-XlsxSheet $sheet $null $null

    # ===== 対象ファイル =====
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($f in $allFiles) {
        $mode = '解析対象'
        if (-not $f.Analyze) { $mode = '検索のみ' }
        $traceHits = $null
        if ($f.Trace) { $traceHits = $f.TraceHits }
        $accessRows = $null
        if ($f.Access) { $accessRows = $f.AccessRows }
        $rows.Add(@($KindLabel[$f.Kind], $f.Container, $f.Service, $f.Task, $f.ZipPath, $f.Size, $f.Lines, $f.First, $f.Last, $f.Err, $f.Warn, $f.Sql, $f.Note,
                $mode, $f.Format, $f.FormatBy, $f.Hits, $traceHits, $accessRows))
    }
    # 調査対象から除外したファイル (読み込んでいないため、パスとサイズのみ)
    foreach ($x in $excludedFiles) {
        $rows.Add(@('-', $x.Container, $x.Service, '-', $x.ZipPath, $x.Size, $null, $null, $null, $null, $null, $null, 'mid 配下の perf フォルダー内のため調査対象外',
                '除外', '-', '-', $null, $null, $null))
    }
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add(@{ H = 'No'; W = 6; S = $S_INT; I = -1 })
    $cols.Add(@{ H = '処理区分'; W = 11; S = $S_CENTER; I = 13 })
    $cols.Add(@{ H = 'ログ種別'; W = 16; S = $S_TEXT; I = 0 })
    $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
    $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 })
    $cols.Add(@{ H = 'ECS タスクID'; W = 36; S = $S_TEXT; I = 3 })
    $cols.Add(@{ H = 'zip 内のパス'; W = 90; S = $S_TEXT; I = 4 })
    $cols.Add(@{ H = 'ログ形式'; W = 58; S = $S_TEXT; I = 14 })
    $cols.Add(@{ H = 'ログ形式の判定'; W = 38; S = $S_TEXT; I = 15 })
    $cols.Add(@{ H = 'サイズ (バイト)'; W = 15; S = $S_INT; I = 5 })
    $cols.Add(@{ H = '行数'; W = 12; S = $S_INT; I = 6 })
    $cols.Add(@{ H = 'ログ開始時刻'; W = 23; S = $S_DT; I = 7 })
    $cols.Add(@{ H = 'ログ終了時刻'; W = 23; S = $S_DT; I = 8 })
    $cols.Add(@{ H = 'エラー件数'; W = 11; S = $S_INT; I = 9 })
    $cols.Add(@{ H = '警告件数'; W = 11; S = $S_INT; I = 10 })
    $cols.Add(@{ H = 'SQL 件数'; W = 11; S = $S_INT; I = 11 })
    $cols.Add(@{ H = ('tracelog' + "`n" + '抽出行数'); W = 11; S = $S_INT; I = 17 })
    $cols.Add(@{ H = ('accesslog' + "`n" + '出力行数'); W = 11; S = $S_INT; I = 18 })
    if ($hasSearch) { $cols.Add(@{ H = '検索一致行数'; W = 13; S = $S_INT; I = 16 }) }
    $cols.Add(@{ H = '備考'; W = 50; S = $S_ALERT_B; I = 12 })
    $note = ('{0} ／ 解析対象 {1:N0} ファイル ／ {2:N0} 行' -f $scopeNote, $files.Length, $totalLines)
    if ($searchFiles.Length -gt 0) { $note += (' ／ 検索のみ (出力対象外のログ) {0:N0} ファイル' -f $searchFiles.Length) }
    if ($excludedFiles.Count -gt 0) { $note += (' ／ 除外 (mid 配下の perf フォルダー内) {0:N0} ファイル' -f $excludedFiles.Count) }
    Write-TableSheet -Zip $xlsx -Name '対象ファイル' -Title '対象ファイル一覧' -Note $note -NoteIsAlert $false -Columns $cols.ToArray() -Rows $rows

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
    # グラフの集計単位の切り替えに使う名前 (Sheet を指定した名前は、そのシートだけで有効な名前)
    foreach ($gn in $graphNames) {
        $scope = ''
        if ($gn.Sheet) {
            $sd = @($script:SheetDefs | Where-Object { $_.Name -eq $gn.Sheet })[0]
            $scope = (' localSheetId="{0}"' -f ($sd.No - 1))
        }
        [void]$sb.Append(('<definedName name="{0}"{1}>{2}</definedName>' -f $gn.Name, $scope, (ConvertTo-XmlText $gn.F)))
    }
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
if (Test-Path -LiteralPath $outFull) { Remove-Item -LiteralPath $outFull -Force }
Move-Item -LiteralPath $outTmp -Destination $outFull

# レポートを出力できたので、再開用の作業フォルダーは不要
if (-not $KeepWork) { Clear-WorkFiles $workDir -RemoveDir }

#endregion

#region ---------- 5. 結果表示 ----------

Write-Host ''
Write-Host '===== 解析結果 ====='
Write-Host ('対象            : {0} ／ {1}' -f ($scopeContainers -join ', '), ($scopeServices -join ', '))
Write-Host ('ログ期間        : {0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss'))
Write-Host ('対象ファイル    : {0:N0} ファイル / {1:N0} 行' -f $files.Count, $totalLines)
Write-Host ('エラー / 警告   : AP エラー {0:N0} 件 / AP 警告 {1:N0} 件 / MW エラー {2:N0} 件 / MW 警告 {3:N0} 件' -f (Get-KindTotal 'AP|ERROR'), (Get-KindTotal 'AP|WARN'), (Get-KindTotal 'MW|ERROR'), (Get-KindTotal 'MW|WARN'))
Write-Host ('SQL クエリ      : {0:N0} 件 ({1:N0} 種類) ／ パラメーター (?) の置換: 置換済 {2:N0} 件・未置換 {3:N0} 件' -f $script:SqlTotal, $script:SqlGroups.Count, $script:SqlBindCounts[1], $script:SqlBindCounts[2])
$traceParts = New-Object System.Collections.Generic.List[string]
for ($i = 0; $i -lt $TraceKeywords.Length; $i++) { $traceParts.Add(('{0} {1:N0} 行' -f $TraceKeywords[$i], $script:TraceCounts[$i])) }
Write-Host ('tracelog 抽出   : {0:N0} 行 ({1}) ／ 対象 {2:N0} ファイル' -f $script:TraceTotal, ($traceParts.ToArray() -join ' / '), $traceFiles.Length)
Write-Host ('accesslog 一覧  : {0:N0} 行 (XML の項目 {1:N0} 列) ／ 対象 {2:N0} ファイル' -f $script:AccessTotal, $script:AccessColNames.Count, $accessFiles.Length)
if ($excludedFiles.Count -gt 0) {
    Write-Host ('除外 (mid/perf) : {0:N0} ファイル' -f $excludedFiles.Count)
}
if ($hasSearch) {
    for ($i = 0; $i -lt $nSearch; $i++) {
        Write-Host ('検索一致行数    : {0:N0} 行  "{1}"' -f $script:SearchCounts[$i], $searchWords[$i])
    }
}
if ($KeepWork) { Write-Host ('作業フォルダー  : {0}' -f $workDir) }
Write-Host ('出力ファイル    : {0}' -f $outFull)

if ($PassThru) { Get-Item -LiteralPath $outFull }

#endregion
