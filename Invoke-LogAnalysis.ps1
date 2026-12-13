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
      MW_エラー分析(マージ後) / MW_エラー一覧(マージ後) / MW_警告分析 / MW_警告一覧 /
      GC分析 / GC所見 / GC考察 / GCグラフ / GC時系列 / GC停止分析 / GC停止上位 / GC一覧 / GC原因別 / GC解説 (-GcLog 指定時) /
      タスク負荷分散 / タスク負荷グラフ / タスク負荷時間帯 / ECS突合せ (tracelog・access_log がある場合) /
      MWアクセス集計 / MWアクセス_IP別 / MWアクセス_時間帯別 / MWアクセス_詳細集計 (access_log がある場合) /
      SQL一覧 / SQL集計 / tracelog抽出 / tracelog_XML一覧 (tracelog がある場合) / accesslog一覧 /
      検索結果 (-SearchText 指定時) / グラフデータ / タスク負荷データ / 対象ファイル /
      MW_エラー分析(マージ前) / MW_エラー一覧(マージ前) (グレーアウト・参考)

    タスク負荷分散: ECS サービスの各タスクへのリクエストの分散状況を、次の 2 つのログから集計します。
      tracelog   : ファイル名に tracelog を含むログ (tracelog-10.3.193.122、日付ローテーション tracelog-10.3.193.122.2026-11-28-10 など)。
                   ファイル名の IP アドレスをタスクとし、ApiAuthInterceptor と RequestHeaders を含む行を 1 リクエストとして数えます。
      access_log : ミドルウェアログのうち、mid/<ECSタスクID>/ 配下のファイル名が access_log で始まるもの (access_log.log / access_log.YYYY-MM-DD.log)。
                   ECS タスクID をタスクとし、1 行を 1 リクエストとして数えます (ELB のヘルスチェック (ELB-HealthChecker を含む行) と、
                   パスが /healthcheck の行 (JMeter の User-Agent の行を除く) は除く。4xx・5xx も同じ)。
    タスクごとのリクエスト数・割合・偏り、1 タスクに集中した場合 (同時刻の全タスクの合計) と分散後の負荷の比較をグラフ・表・所見で示し、
    ECS メトリクス (Container Insights の CPU・メモリ) と突き合わせるために確認すべきタスクID・時間帯・リクエスト数を ECS突合せ シートに出力します。
    tracelog の IP アドレスと ECS タスクID は、access_log に記録された IP、または分ごとのリクエスト数の時系列の一致から対応付けます (推定)。

    ミドルウェアログのエラーは、JBoss の標準エラー出力 ([stderr]) などで 1 行ずつ別のログとして出力された
    スタックトレースを、Java のスタックトレースの出力形式 (at 行・Caused by: など) と出力元 (同じ時刻・ログファイル・
    連続する行番号・レベル・ロガー・スレッド) から 1 件にまとめて (1 行マージ)、MW_エラー分析(マージ後) /
    MW_エラー一覧(マージ後) シートに出力します。まとめる前の行は、グレーアウトしたマージ前のシートに出力します。

    -GcLog を指定すると、mid フォルダー配下の gc.log で始まるファイル (JVM の GC ログ) を解析し、
    GC の停止時間・回数・ヒープ使用量・割り当て速度などを JVM (ECS タスク) ごとに時系列で集計して、
    グラフ・詳細な表・状況の説明 (所見) を GC 関連のシートに出力します。

    ファイル名に tracelog を含むログからは、ApiAuthInterceptor を含み、かつ RequestHeaders または 入力情報 を含む行を
    抽出し、出力日時とともに「tracelog抽出」シートに出力します。
    また、アプリケーションログの tracelog に含まれる XML (CA Dump!! の <CA><InfraHeader>... など) を抽出し、
    「tracelog_XML一覧」シートに出力します (-TraceXmlMode で列展開または文字列のままを選択可能。XML 内の <ErrorFlag> は専用列に強調表示)。

    ファイル名に accesslog を含むアプリケーションログからは、XML で出力されている内容を出力日時とともに 1 件 1 行で
    「accesslog一覧」シートに出力します (-AccessXmlMode で列展開または文字列のままを選択可能。XML 内の <CA_ERRORFLG> は常に列として展開)。
    HTTP ステータスを識別できた件数・4xx・5xx はサマリーにも出力します。

    ミドルウェアログの access_log (mid/<ECSタスクID>/access_log*) からは、リクエストを JMeter (Apache-HttpClient 等) /
    ヘルスチェック (ELB-HealthChecker・/healthcheck) / 通常リクエスト に分類し、IP アドレス別・時間帯別・ステータスコード別・
    詳細集計 (区分×時間帯×タスクID×IP×ステータス) のシートを出力します。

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

.PARAMETER ReportConfiguration
    評価・概要の前提。LogArchive.ps1 の New-ReportConfiguration が返す辞書を編集して指定します。
    GC ログなどで確認できた値を優先し、設定のないサービスに他サービスの割り当ては適用しません。

.PARAMETER Section
    出力する Excel ブックの内容 (シート群のカテゴリ)。all / core / gc / task / mwaccess / sql / trace / access (複数指定可)。
      core     : 基本レポート (サマリー / グラフ / AP・MW エラー・警告の分析と一覧 / グラフデータ / 対象ファイル)
      gc       : GC 分析 (GC分析 / GC所見 / GCグラフ / GC時系列 / GC一覧 / GC原因別 / GC解説)
      task     : タスク負荷分散 (タスク負荷分散 / タスク負荷グラフ / タスク負荷時間帯 / ECS突合せ / タスク負荷データ)
      mwaccess : MW アクセス集計 (MWアクセス集計 / MWアクセス_IP別 / MWアクセス_時間帯別 / MWアクセス_詳細集計)
      sql      : SQL クエリ (SQL一覧 / SQL集計)
      trace    : tracelog 抽出・XML (tracelog抽出 / tracelog_XML一覧)
      access   : accesslog 一覧 (accesslog一覧 / accesslog概要。HTTP 応答状況は accesslog概要に出力し、core 選択時はサマリーにも出力)
    省略時は gc 以外の全カテゴリを出力し (-GcLog 指定時は gc も出力)、all 指定時は全 7 カテゴリを出力します。
    未選択のカテゴリは解析処理も省略します。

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
    グラフ (時間帯別の推移) の初期表示の集計単位(時間)。1 / 3 / 6 のいずれか (既定値 1)。
    出力した Excel の「グラフ」シートでは、プルダウンで 1 時間 / 30 分 / 10 分 を切り替えられます。
    3 / 6 を指定した場合は、その単位を切り替えの選択肢に加えます (以前の版との互換のため)。
    初期表示の単位が、分析シートの「最多発生時間帯」と、タスク負荷グラフ・タスク負荷データシートの集計単位
    (-TaskBucketMinutes を省略した場合) になります。

.PARAMETER BucketMinutes
    グラフの初期表示の集計単位(分)。10 / 30 / 60 は標準の選択肢です。それ以外 (1～1440) を指定した場合は、
    その単位を切り替えの選択肢に加えます (-BucketHours より優先)。0 (既定値) の場合は -BucketHours の値です。

.PARAMETER PeriodDays
    (互換のため受け付けますが、使用しません。) グラフ・グラフデータ・タスク負荷グラフ・タスク負荷データの時間軸は、
    対象期間の開始時刻 (既定はログの終了日 (最終時刻の日付) の 0:00。-AnalysisStart / 画面で変更可) から、
    ログの最終時刻を含む区間までに固定です。
    すべての分析・一覧シートとサマリーの件数も、同じ対象期間 (開始時刻 ～ 終了時刻) の記録だけを集計します。
    終了時刻 = 読み込んだ出力対象のログ (検索のみのファイルは除く) のタイムスタンプの最大値。期間外として除いた件数は
    サマリーの解析条件「対象期間外 (集計から除外)」と、対象ファイルシートの「対象期間外 (除外件数)」に出力します。

.PARAMETER AnalysisStart
    対象期間の開始時刻 (例: '2026-12-03 09:00')。省略時は、ログの終了日 (終了時刻の日付) の 0:00 です。
    終了時刻 (読み込んだ出力対象のログのタイムスタンプの最大値) は変更できません。開始時刻は分単位に切り捨てます。
    終了日より前の日付も指定できます (複数日にわたる期間になり、グラフの時間軸は MM/dd HH:mm 形式になります)。
    終了時刻以降の時刻を指定した場合はエラーにします。すべての分析・一覧シート・サマリーの件数と、各種グラフの時間軸が、
    この開始時刻に従います。グラフの集計単位の区切りは 0:00 を起点とし、最初の区間は開始時刻を含む区間
    (開始時刻より前の記録は期間外のため集計しません) から始めます。サマリーの解析条件に、指定した開始時刻と既定値を出力します。
    画面 (Invoke-LogAnalysisGui.ps1) から実行した場合は、ログを読み込んだあとに表示するダイアログで指定できます。

.PARAMETER StartTimeSelector
    (画面用) ログを読み込んで終了時刻が決まったあとに呼び出すスクリプトブロック。引数は 既定の開始時刻・終了時刻・
    ログの最初のタイムスタンプ (ない場合は $null) の 3 つで、採用する開始時刻 ([datetime]) を返します
    ($null を返した場合は解析を中止します)。-AnalysisStart を指定した場合は呼び出しません。

.PARAMETER MaxDetailRows
    エラー一覧／警告一覧の各シートに出力する最大行数 (既定値 50000)。
    超過分は一覧からは省略されますが、分析シート・グラフ・件数には全件が反映されます。

.PARAMETER MaxSqlRows
    SQL一覧シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxSearchRows
    検索結果シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxTraceRows
    tracelog抽出シートに出力する最大行数 (既定値 100000)。

.PARAMETER MaxTraceXmlRows
    tracelog_XML一覧シートに出力する最大行数。既定値 0 は全件 (Excel の上限 1,048,572 行で打ち切り)。
    tracelog_XML一覧シートには、ErrorFlag が 0 以外 (空・0・false・none・normal・ok・- 以外) の行だけを出力するため、
    この上限は、そのうち何行まで出力するかを表します (ErrorFlag が空・タグがない行は 0 と同じ扱いで出力しません)。
    上限で絞っても、条件に関係なく、tracelog_XML概要シートの ErrorFlag の時間帯別件数分布は正常な行を含む全件で集計します。
    各上限での処理時間の目安は -EstimateListTime で確認できます (出力する行数は ErrorFlag が 0 以外の行の推定数)。

.PARAMETER TraceXmlMode
    アプリケーションログの tracelog に含まれる XML (CA Dump!! 等) の出力形式。
    Expand (既定値): XML を要素・属性ごとの列に展開して出力。Raw: XML 部分は文字列のまま出力。
    いずれを選んでも <ErrorFlag> は専用列に抽出して強調表示します。

.PARAMETER MaxAccessRows
    accesslog一覧シートに出力する最大行数。既定値 0 は全件 (Excel の上限 1,048,572 行で打ち切り)。
    accesslog一覧シートには、CA_ERRORFLG が 0 以外 (空・0・false・none・normal・ok・- 以外) の行だけを出力するため、
    この上限は、そのうち何行まで出力するかを表します (CA_ERRORFLG が空・タグがない行は 0 と同じ扱いで出力しません)。
    上限で絞っても、条件に関係なく、accesslog概要シートの CA_ERRORFLG の時間帯別件数分布と HTTP 応答状況は正常な行を含む全件で集計します。

.PARAMETER EstimateListTime
    解析は行わず、tracelog_XML一覧・accesslog一覧の推定行数と、出力上限 (全件 / 1,000,000 / 500,000 / 200,000 /
    100,000 / 50,000 / 10,000 行) ごとの処理時間の目安を表示して終了します (-Section の対象のみ)。
    行数は対象ファイルの先頭を読んだ行の密度とファイルサイズから、時間は前回までの実行の実測値 (なければ既定値) から推定します。

.PARAMETER CalibrationPath
    一覧の 1 行あたりの処理時間の実測値を保存・参照するファイル。既定値は、このスクリプトと同じフォルダーの
    output\.list-time-calibration.json (GUI と共用)。1,000 行以上を出力したときに更新します。

.PARAMETER AccessXmlMode
    アプリケーションログの accesslog に含まれる XML の出力形式。
    Expand (既定値): XML を要素・属性ごとの列に展開して出力。Raw: XML 部分は文字列のまま出力。
    いずれを選んでも <CA_ERRORFLG> は必ず Excel 表の列に展開します。

.PARAMETER MaxMwAccessRows
    MWアクセス_詳細集計シートに出力する最大行数 (既定値 100000)。

.PARAMETER GcLog
    mid フォルダー配下の gc.log で始まるファイル (JVM の GC ログ。gc.log / gc.log.0 / gc.log.1.current など) を解析し、
    GC分析 / GC所見 / GCグラフ / GC時系列 / GC一覧 / GC原因別 / GC解説 シートを出力します。
    JDK 9 以降の統合ログ形式 (-Xlog:gc*) と、JDK 8 以前の形式 (-XX:+PrintGCDetails) に対応します。

.PARAMETER GcBucketMinutes
    GC時系列シート・GCグラフシートの集計単位 (分)。0 (既定値) の場合は、GC ログの期間から自動で決めます
    (1 / 2 / 5 / 10 / 15 / 30 / 60 / 120 / 180 / 360 / 720 / 1440 分のうち、1 JVM あたりの区間数が 600 以下になる最小の単位)。

.PARAMETER MaxGcRows
    GC一覧シートに出力する最大行数 (既定値 100000)。分析・時系列・グラフには全件が反映されます。

.PARAMETER GcPauseTargetMs
    GC の停止時間の目標 (ms)。GC考察・GC停止分析の「目標超過」の判定に使います。0 (既定値) の場合は自動で、
    -GcRuleFile の PauseTargetMs、GC ログの CommandLine flags の -XX:MaxGCPauseMillis、G1 の既定値 200 ms の順に使います。

.PARAMETER GcTopPauses
    GC停止上位シートに出力する、JVM ごとの停止時間の長い GC の件数 (既定値 20)。

.PARAMETER GcRuleFile
    GC考察の判定しきい値を変更する JSON ファイル (例: {"PauseTargetMs": 300, "TtspNoteMs": 50})。
    指定できる項目と既定値は README の「GC考察の判定ルール」と GC解説シートを参照してください。
    値は 0 以上の数値です (PauseTargetMs は 0 より大きい値。自動にする場合は項目を削除します)。

.PARAMETER TaskBucketMinutes
    タスク負荷グラフ・タスク負荷データシートの時系列の集計単位 (分)。0 (既定値) の場合は、グラフの初期表示の
    集計単位 (既定 1 時間。-BucketHours / -BucketMinutes で変更) と同じです。10 / 30 / 60 分を想定しています (1～1440 を指定可能)。
    時系列の期間はグラフと同じで、対象期間の開始時刻 (既定はログの終了日の 0:00) から、ログの最終時刻を含む区間までです。
    ピーク 1 分・ピーク 1 時間の集計と、タスク負荷時間帯シート (1 時間ごと) には影響しません。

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
    .\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -OutputPath .\sf-api_back.xlsx
    バックコンテナの sf-api を、グラフの初期表示を 1 時間単位・すべての期間にして出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container back -Service sf-api -BucketMinutes 10
    グラフ・タスク負荷グラフの初期表示を 10 分単位にして出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -BucketMinutes 30
    グラフ・タスク負荷グラフの初期表示を 30 分単位にして出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container front -Service inter-api -GcLog
    GC ログ (gc.log*) も解析し、GC 分析のシートとグラフを出力します。

.EXAMPLE
    .\Invoke-LogAnalysis.ps1 -Container front -Service intra-api -TaskBucketMinutes 1
    タスク負荷グラフの時系列を 1 分ごとにして出力します (CloudWatch の 1 分値と見比べる場合)。
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$ZipPath = '.\logs_today.zip',

    [string[]]$Container = @('all'),

    [string[]]$Service = @('all'),

    [string[]]$Section,

    [string[]]$SearchText,

    [switch]$SearchCaseSensitive,

    [switch]$SearchTargetOnly,

    [string]$OutputPath,

    [ValidateSet('1', '3', '6')]
    [int]$BucketHours = 1,

    [ValidateRange(0, 1440)]
    [int]$BucketMinutes = 0,

    [ValidateSet('0', '1', '3', '7', '14')]
    [int]$PeriodDays = 0,

    [datetime]$AnalysisStart,

    [scriptblock]$StartTimeSelector,

    [ValidateRange(1, 1000000)]
    [int]$MaxDetailRows = 50000,

    [ValidateRange(1, 1000000)]
    [int]$MaxSqlRows = 100000,

    [ValidateRange(1, 1000000)]
    [int]$MaxSearchRows = 100000,

    [ValidateRange(1, 1000000)]
    [int]$MaxTraceRows = 100000,

    [ValidateRange(0, 1048572)]
    [int]$MaxTraceXmlRows = 0,

    [ValidateSet('Expand', 'Raw')]
    [string]$TraceXmlMode = 'Expand',

    [ValidateRange(0, 1048572)]
    [int]$MaxAccessRows = 0,

    [ValidateSet('Expand', 'Raw')]
    [string]$AccessXmlMode = 'Expand',

    [ValidateRange(1, 1000000)]
    [int]$MaxMwAccessRows = 100000,

    [switch]$GcLog,

    [ValidateRange(0, 1440)]
    [int]$GcBucketMinutes = 0,

    [ValidateRange(1, 1000000)]
    [int]$MaxGcRows = 100000,

    [ValidateRange(0, 600000)]
    [int]$GcPauseTargetMs = 0,

    [ValidateRange(1, 1000)]
    [int]$GcTopPauses = 20,

    [string]$GcRuleFile = '',

    [ValidateRange(0, 1440)]
    [int]$TaskBucketMinutes = 0,

    [string]$LogEncoding = 'utf-8',

    [string]$WorkPath,

    [switch]$Restart,

    [switch]$KeepWork,

    [switch]$PassThru,

    [switch]$EstimateListTime,

    [string]$CalibrationPath = '',

    [System.Collections.IDictionary]$ReportConfiguration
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

. (Join-Path $PSScriptRoot 'LogArchive.ps1')
$script:ReportConfig = Resolve-ReportConfiguration $ReportConfiguration
$script:ReportServices = @{}
foreach ($serviceConfig in $ReportConfig.Services.Values) { $script:ReportServices[$serviceConfig.Name] = $serviceConfig }
# 評価の前提 (構成) の文: 表の値 (*Note) と、文章に埋め込む形 (*Sentence / DatabaseText)
$script:RoutingNote = ('ECS のタスク配置戦略: {0} ／ ALB ターゲットグループの振り分け方式: {1}' -f $ReportConfig.Placement, $ReportConfig.Algorithm)
$script:RoutingSentence = ('構成の前提: ECS のタスク配置戦略は「{0}」、ALB ターゲットグループの振り分け方式は「{1}」です。' -f $ReportConfig.Placement, $ReportConfig.Algorithm)
# 振り分け方式がラウンドロビンか (そうでない場合、均等配分との比較は参考値)。表記の揺れ (Round Robin / round_robin など) も同じに扱う
$script:IsRoundRobin = ($ReportConfig.Algorithm.Trim() -match '^(?:ラウンドロビン|round[\s_-]*robin)$')
$script:NotRoundRobinNote = '振り分け方式がラウンドロビンではないため、均等配分との比較は参考値です。その方式で想定される配分と比べてください。'
$script:DatabaseText = ('RDS Proxy: {0} ／ DB エンジン: {1} ／ グローバルデータベース: {2} ／ プライマリ: {3} ／ セカンダリ: {4}' -f
    $ReportConfig.Proxy, $ReportConfig.Engine, $ReportConfig.GlobalDatabase, $ReportConfig.Primary, $ReportConfig.Secondary)
$script:DatabaseNote = ('※ DB 構成の前提 ― ' + $script:DatabaseText)

$TraceXmlMode = Resolve-XmlModeName $TraceXmlMode
$AccessXmlMode = Resolve-XmlModeName $AccessXmlMode
$KindLabel = @{ AP = 'アプリケーション'; MW = 'ミドルウェア'; OT = 'その他' }

# レベル → 集計区分
$LevelClass = @{
    FATAL = 'ERROR'; SEVERE = 'ERROR'; ERROR = 'ERROR'; CRITICAL = 'ERROR'
    WARN = 'WARN'; WARNING = 'WARN'
}
$MonthMap = @{ jan = 1; feb = 2; mar = 3; apr = 4; may = 5; jun = 6; jul = 7; aug = 8; sep = 9; oct = 10; nov = 11; dec = 12 }

$MinuteTicks = [long]600000000
$HourTicks   = [long]36000000000
$GraphUnitMinutes = @(60, 30, 10)    # グラフ (時間帯別の推移) で切り替えられる集計単位 (分): 1 時間 / 30 分 / 10 分 (この順にプルダウンに並べる)
$MaxGraphBuckets = 5000      # グラフ 1 つあたりの最大区間数 (超える集計単位は選択肢から除外する)
$MaxContLinesEvent = 20      # エラーの継続行・警告のスタックトレースの保持行数
$MaxContLinesSql = 200       # 複数行 SQL の最大行数
$MaxCellChars = 32000        # トレース行・XML の生テキストなどを切り詰めるときの目安
$ExcelMaxCellChars = 32767   # 警告メッセージはこれを超えた分を続き列に出力する
$MaxSheetRows = 1048576       # Excel ワークシートの行数 (タイトル・ヘッダーも含む)
$FormatSampleLines = 300     # ログ形式の判定に使う先頭行数
$CkptMagic = 'LGCK18'        # 再開用ファイルの形式識別子 (保存内容を変更した場合は値を変えること)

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
$TraceXmlSheetName = 'tracelog_XML一覧'
$TraceXmlOverviewSheet = 'tracelog_XML概要'     # ErrorFlag の値ごとの時間帯別件数 (全件)
$AccessOverviewSheet = 'accesslog概要'          # CA_ERRORFLG の値ごとの時間帯別件数 (全件)
$FlagOverviewMaxCols = 20                       # 概要シートに値ごとの列として表示する最大数 (超える値は「その他」にまとめる)
$FlagNoValue = '(値なし)'                        # 概要シート: フラグの値がない行の集計キー
# <ErrorFlag> / <CA_ERRORFLG> の正常値の定義 (Test-IsFlagError。高速化の処理 (C#) にも同じ定義を渡す)。前後の空白は除いて判定し、
# 空・0 を表す十進数 ($ReFlagZero)・$FlagNormalWords の語 (大文字・小文字を区別しない) は正常、それ以外は異常。
# 値が複数ある場合 (改行区切り) は、どれか 1 つでも異常なら異常
$FlagNormalWords = @('false', 'none', 'normal', 'ok', '-')
# tracelog_XML一覧 / accesslog一覧に出力するのは、この定義で「異常」(= ErrorFlag / CA_ERRORFLG が 0 ではない) の行だけ。
# 値が空・タグなしの行は「0 (エラーなし)」と同じ扱いで、一覧には出力しない (件数・時間帯別の分布には全件を含める)
$FlagNormalText = ('空 (値なし)・0 を表す数値 (0・00・0.0・-0 など)・' + ($FlagNormalWords -join '・'))    # 正常値の説明 (シートの注記)
$FlagErrorLabel = '正常値以外'                   # 「異常」の範囲の短い表記 (見出し・件数の注記)
$FlagOverviewMaxHours = 2232                    # 概要シートの時間帯 (1 時間ごと) を連続して並べる最大の区間数 (93 日。超える場合は件数のある時間帯のみ)
$TraceXmlFlagTag = 'ErrorFlag'
$MaxTraceXmlCols = 250
$TraceCmp = [System.StringComparison]::OrdinalIgnoreCase
$script:TraceXmlExpand = ($TraceXmlMode -ceq 'Expand')
# 一覧の 1 行あたりの処理時間の実測 (Stopwatch の時間の累計と行数。Parse = 対象ファイルの読み込み・解析、Out = 一覧への登録・シート出力。$ListCalibrationFile に保存し、GUI と -EstimateListTime の目安に使う)
#   Parse: ファイルの読み込み・解析 (CalXxxParse / 行数 CalXxxParseN) + 再開用ファイルからの読み戻し (CalXxxReplay、全行)
#   Out:   一覧への登録 (CalXxxKeep。読み戻しの時間に含まれるため Parse からは除く) + 列の展開・シートへの書き込み (CalXxxSheet)
$script:CalTraceParse = [long]0; $script:CalTraceParseN = [long]0; $script:CalTraceReplay = [long]0; $script:CalTraceKeep = [long]0; $script:CalTraceSheet = [long]0
$script:CalAccessParse = [long]0; $script:CalAccessParseN = [long]0; $script:CalAccessReplay = [long]0; $script:CalAccessKeep = [long]0; $script:CalAccessSheet = [long]0
$CalMinRows = 1000      # 実測値を保存する最小の行数 (少ない行数では誤差が大きいため)
$script:CalTraceOutN = 0; $script:CalAccessOutN = 0

# accesslog 一覧: ファイル名に $AccessFileWord を含むアプリケーションログから、XML で出力されている内容を出力する
# (ファイル名の大文字・小文字は区別しない)。$AccessFlagTag は展開設定にかかわらず必ず列に展開する
$AccessFileWord = 'accesslog'
$AccessSheetName = 'accesslog一覧'
$AccessFlagTag = 'CA_ERRORFLG'
$script:AccessXmlExpand = ($AccessXmlMode -ceq 'Expand')
$MaxAccessEntryChars = 200000   # 1 件 (タイムスタンプ行 + 継続行) として読み込む最大文字数
$MaxAccessEntryLines = 3000     # 同 最大行数
$MaxAccessPairs = 300           # 1 件から取り出す項目 (要素・属性) の最大数
$MaxAccessCols = 250            # シートに列として出力する項目の最大数 (超過分は「その他の項目」列にまとめる)
$AccessTextName = '(テキスト)'

# MW エラーの 1 行マージ: JBoss の標準エラー出力 ([stderr]) などで 1 行ずつ別のログ (行ごとに時刻・レベル・ロガー付き) として
# 出力されたスタックトレースを、Java のスタックトレースの出力形式と出力元の同一性から 1 件にまとめる
$MwErrMergedAnalysis = 'MW_エラー分析(マージ後)'
$MwErrMergedList = 'MW_エラー一覧(マージ後)'
$MwErrRawAnalysis = 'MW_エラー分析(マージ前)'
$MwErrRawList = 'MW_エラー一覧(マージ前)'
$MergeGapSeconds = 10         # スレッドが同じ場合に、他のスレッドの行をはさんでいても同じスタックトレースとしてまとめる時間差の上限 (秒)
$MergeMessageMs = 1000        # 例外の先頭行に続くメッセージの行 (最初の at 行より前) を、時刻が異なってもまとめる時間差の上限 (ミリ秒)
$MergeGapTicks = [long]$MergeGapSeconds * 10000000
$MergeMessageTicks = [long]$MergeMessageMs * 10000
$MaxMergeExtraLines = 40      # 詳細の保持行数 ($MaxContLinesEvent) を超えた後も残す行数の上限 (Caused by の行とその直後の数行)
$MaxMergeDetailChars = 4000   # 1 行マージ後の一覧シートの「詳細」列の最大文字数
$GrayTabColor = 'A6A6A6'      # グレーアウトしたシート (マージ前) の見出しの色

# GC ログ: 出力対象のミドルウェアログ (mid フォルダー配下) のうち、ファイル名が gc.log で始まるもの (gc.log / gc.log.0 / gc.log.1.current など)
$GcSheetAnalysis = 'GC分析'
$GcSheetFindings = 'GC所見'
$GcSheetChart = 'GCグラフ'
$GcSheetSeries = 'GC時系列'
$GcSheetList = 'GC一覧'
$GcSheetCause = 'GC原因別'
$GcSheetGuide = 'GC解説'
$GcSheetInsight = 'GC考察'
$GcSheetPause = 'GC停止分析'
$GcSheetTop = 'GC停止上位'
$GcUnitCandidates = @(1, 2, 5, 10, 15, 30, 60, 120, 180, 360, 720, 1440)   # GC時系列の集計単位 (分) の候補
$GcMaxBuckets = 600           # GC時系列: 1 JVM あたりの区間数の目安 (自動で集計単位を決める場合)
$GcRestartUptimeMs = 5000     # JVM の稼働時間がこの値 (ミリ秒) 以上巻き戻った場合を JVM の再起動とみなす
$GcBaselineMinutes = 10       # 生存データ量・増加傾向の算出に使う区間 (分): 区間ごとの GC 後ヒープの最小値を使う
# JVM の設定の項目名: ヒープの世代の名前 (PSYoungGen / ParOldGen → Parallel、DefNew / Tenured → Serial、ParNew / CMS → CMS) から推定した GC 方式。
# ローテーションで JVM の起動時の行 (Using … / CommandLine flags) が残っていない GC ログでも GC 方式を判定するために記録する
# (GC 方式が分からないと Parallel / Serial の通常の Full GC を「通常は発生しない Full GC (重大)」と判定するため)
$GcGenInfoKey = 'GC 方式 (世代名から推定)'
# GC考察 (詳細分析) の判定しきい値 ($GcRules)・-GcRuleFile の読み取りは LogArchive.ps1 (画面と共用)
$GcRuleLoad = Read-GcRuleFile $GcRuleFile
if ($GcRuleLoad.Error.Length -gt 0) { throw ('-GcRuleFile の ' + $GcRuleLoad.Error) }
foreach ($gcRuleUnknown in $GcRuleLoad.Unknown) { Write-Warning ('-GcRuleFile: 不明な項目 {0} は無視します (指定できる項目: {1})' -f $gcRuleUnknown, (@($GcRuleLoad.Rules.Keys) -join ', ')) }
$GcRules = $GcRuleLoad.Rules
$GcRuleNotes = $GcRuleLoad.Applied     # GC解説に表示する、変更されたしきい値の説明
$GcPauseTargetFixed = $false           # 停止時間の目標をパラメーター・ルールファイルで指定したか (指定がなければ GC ログの -XX:MaxGCPauseMillis を使う)
if ($GcPauseTargetMs -gt 0) { $GcRules['PauseTargetMs'] = [double]$GcPauseTargetMs; $GcPauseTargetFixed = $true }
elseif ($GcRuleNotes.Contains('PauseTargetMs')) { $GcPauseTargetFixed = $true }
$GcHistEdges = @(10.0, 50.0, 100.0, 200.0, 500.0, 1000.0)   # 停止時間の分布の区切り (ms)
$GcHistLabels = @('10 ms 未満', '10～50', '50～100', '100～200', '200～500', '500～1,000', '1,000 ms 以上')
# GC グラフの系列の色 (分類の色。順番どおりに割り当てる。白背景で色覚多様性の判定 (隣接 ΔE 9.1 以上) を確認済み)
$GcPalette = @('2A78D6', 'EB6834', '1BAF7A', 'EDA100', 'E87BA4')
$GcRefColor = '898781'        # 基準線 (最大ヒープ) の色 (破線)

# タスク負荷分散: ECS サービスの各タスク (ECS タスク) へのリクエストの分散状況を、次のログから分ごとに集計する
#   tracelog  : 出力対象のログのうち、ファイル名に $TraceFileWord を含むもの。ファイル名の IP アドレス (tracelog-10.3.193.122 など) をタスクとする
#               (mid/<ECSタスクID>/ 配下の tracelog は ECS タスクID)。$TraceRequired と $TraceKeywords を含む行を 1 リクエストとして数える
#               ($TraceKeywords のうち、サービス内で最初に件数のあるもの。どれもない場合はタイムスタンプ付きの行数で代用)
#   access_log: 出力対象のミドルウェアログのうち、ファイル名が $TaskAccessPrefix で始まるもの (mid/<ECSタスクID>/access_log.log・
#               access_log.YYYY-MM-DD.log)。ECS タスクID をタスクとし、[日/月/年:時:分:秒 タイムゾーン] の時刻を持つ 1 行を 1 リクエストとする
#               (ELB のヘルスチェック ($TaskHealthWord を含む行) と、パスが $MwAccessHealthPath の行 (JMeter の User-Agent の行を除く) は除く)
$TaskAccessPrefix = 'access_log'
$TaskHealthWord = 'ELB-HealthChecker'
$MwAccessJmeterWord = 'Apache-HttpClient'
$MwAccessHealthPath = '/healthcheck'
$MwAccessCatLabels = @('JMeter', 'ヘルスチェック', '通常リクエスト')    # 0: JMeter / 1: ヘルスチェック / 2: 通常リクエスト
$MwAccessSheetSummary = 'MWアクセス集計'
$MwAccessSheetIp = 'MWアクセス_IP別'
$MwAccessSheetHourly = 'MWアクセス_時間帯別'
$MwAccessSheetDetail = 'MWアクセス_詳細集計'
$MaxMwAccessFileKeys = 50000    # 1 ファイルあたりの (区分×時間×IP×ステータス) 集約キー上限 (超過分の新規 IP は (その他IP) に集約)
$MaxMwAccessStatusCols = 25     # IP別・時間帯別シートに個別 HTTP ステータス列として展開する上限
$MwUnknownText = '(不明)'       # MW アクセスログ: 送信元 IP・HTTP ステータスを読み取れない行の値
$MwOtherIpText = '(その他IP)'   # MW アクセスログ: 集約キーの上限を超えた新しい送信元 IP をまとめる値
$TruncSuffix = ' …(省略)'       # 長い文字列を切り詰めたことを示す末尾
$XmlFallbackNote = 'XML として解析できないため、タグと値の組を簡易抽出: '    # XML として解析できない場合の備考の先頭
$script:Fast = $false           # 高速化の処理 (C#) を使用するか (Initialize-FastPath で設定する)
$TaskSheetAnalysis = 'タスク負荷分散'
$TaskSheetChart = 'タスク負荷グラフ'
$TaskSheetHourly = 'タスク負荷時間帯'
$TaskSheetEcs = 'ECS突合せ'
$TaskSheetData = 'タスク負荷データ'
$TaskMaxSeries = 8             # グラフにタスクごとの系列として表示する最大数 (超える場合は件数の少ないタスクを「その他」にまとめる)
$TaskMaxHourlyCols = 24        # タスク負荷時間帯シートにタスクごとの列として表示する最大数 (同上)
$TaskBalanceNote = 1.10        # 偏り: 平均との比 (リクエスト数 ÷ 均等配分 (均等に分散した場合の件数)) の最大がこの値以上 (最小が 2 - この値以下) で「やや偏り」
$TaskBalanceWarn = 1.30        # 同 この値以上 (2 - この値以下) で「偏りあり」
# 下側のしきい値 (2 - 上のしきい値)。浮動小数点の計算では 2 - 1.10 = 0.8999999999999999 となり、比がちょうど 0.90 のタスクを
# 「0.90 以下」と判定できないため、丸めた値を使う (比 (リクエスト数 ÷ 均等配分) も New-TaskGroup で丸めてから比べる)
$TaskBalanceNoteLow = [Math]::Round(2 - $TaskBalanceNote, 6)
$TaskBalanceWarnLow = [Math]::Round(2 - $TaskBalanceWarn, 6)
$TaskMinMeanCount = 100        # 1 タスクあたりの平均件数がこの値未満の場合は、偏りの判定を参考値とする (偶然のばらつきが大きいため)
$TaskShortLife = 0.90          # ログの期間がサービスの期間のこの割合未満のタスクは「ログの期間が短い」(期間の途中での起動・停止)
$TaskEligibleLife = 0.25       # 偏りの判定の対象: 均等に分散した場合の件数が、1 タスクあたりの平均件数のこの割合以上のタスク (稼働時間が短すぎるタスクは除く)
$TaskCheckLowRatio = 0.80      # ECS突合せ: 平均との比がこの値以下のタスクを「リクエストが少ない」として確認の対象にする
$TaskMatchMin = 0.30           # tracelog の IP と access_log のタスクID の対応付け: 時系列の一致度 (相関係数) の下限
$TaskIpCoverage = 0.90         # access_log の行のこの割合以上に出現する IP アドレスは、そのタスクの IP とみなす (書式に %A (ローカル IP) を含む場合)
$TaskIpSampleLines = 5000      # IP アドレスの出現数を数える access_log の行数 (ファイルごとの先頭)
$TaskCheckMinutes = 15         # ECS突合せ: ピーク時刻の前後に確認する時間 (分)
# タスクの系列の色 (GC グラフの色 + 3 色。白背景で色覚多様性の判定 (隣接 ΔE 9.1 以上) を確認済み。表示順に割り当て、9 個目以降は「その他」)
$TaskPalette = @('2A78D6', 'EB6834', '1BAF7A', 'EDA100', 'E87BA4', '008A17', '6A4CE2', 'EC4647')
$TaskOtherColor = '898781'     # 「その他」の色
$TaskColorTotal = '1A2B4C'     # 1 タスクに集中した場合 (全タスクの合計)・最大の割合・リクエスト数 の色
$TaskColorMax = 'C0504D'       # 分散後の最大のタスクの色
$TaskColorAvg = 'A6A6A6'       # 1 タスクあたり平均・均等に分散した場合 の色 (基準の値。折れ線は破線)
$TaskColorMin = '5B7DB1'       # 最小の割合の色
$TaskHeatColor = '84B9F3'      # タスク負荷時間帯シートの色 (件数が最大のセル。最小は白)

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
$fixedTimeFormats = [string[]]@('yyyy-MM-dd HH:mm:ss,fff', 'yyyy-MM-dd HH:mm:ss.fff', 'yyyy-MM-ddTHH:mm:ss.fff', 'yyyy-MM-ddTHH:mm:ss,fff')
$fixedTimeFormats19 = [string[]]@('yyyy-MM-dd HH:mm:ss', 'yyyy-MM-ddTHH:mm:ss')
$DtStyleNone = [System.Globalization.DateTimeStyles]::None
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
$ReJsonThread = New-Object regex('"(?:thread_name|thread|threadname)"\s*:\s*"(?<v>[^"]*)"', $roIC)

# ヘッダー行のレベル以降から ロガー / メッセージ を取り出す
$ReHdrJboss   = New-Object regex('^\s*\[(?<lg>[^\]]*)\]\s+\((?<th>[^)]*)\)\s?(?<msg>.*)$', $roC)
$ReHdrSpring  = New-Object regex('^\s*\d+\s+---\s+\[(?<th>[^\]]*)\]\s+(?<lg>\S+)\s*:\s?(?<msg>.*)$', $roC)
$ReHdrLogback = New-Object regex('^[\s\]:|-]*(?:\[(?<th>[^\]]*)\]\s+)?(?<lg>[A-Za-z_][\w$]*(?:\.[\w$]+)+)\s*(?:-|:)\s+(?<msg>.*)$', $roC)
$ReHdrBracket = New-Object regex('^[\s\]:|-]*\[(?<lg>[^\]]*)\]\s*(?:-|:)?\s*(?<msg>.*)$', $roC)

# 例外クラス
$ReException = New-Object regex('(?:[a-z_][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable|Failure|Fault)\b', $roC)
$ReCausedBy  = New-Object regex('^\s*Caused by:\s*(?<ex>[\w.$]+)(?::[ \t]*(?<m>.*))?$', $roM)
$ReStackLine = New-Object regex('^\s*(?:at\s|\.\.\.\s*\d+\s)', $roC)
# Java のスタックトレースの出力形式 (Throwable.printStackTrace): 1 行マージの判定に使う
#   継続行: at パッケージ.クラス.メソッド(…) / ... N more / Caused by: / Suppressed: (logback の Wrapped by: / ... N common frames omitted を含む)
#   (Java 9 以降のモジュール名 java.base/、クラスローダー名 app//、ラムダ lambda$0、<init> にも対応する)
$ReStackCont = New-Object regex('^\s*(?:at\s+[\w$.<>/@:-]+\(|\.\.\.\s*\d+\s+(?:more|common frames omitted)\b|Caused by:|Suppressed:|Wrapped by:)', $roC)
$ReStackFrame = New-Object regex('^\s*(?:at\s+[\w$.<>/@:-]+\(|\.\.\.\s*\d+\s+(?:more|common frames omitted)\b)', $roC)
#   例外の先頭行: 例外クラス名 (: メッセージ)。キャッチされなかった例外の Exception in thread "スレッド名" にも対応する
$ReExHeader = New-Object regex('^(?:Exception in thread "[^"]*"\s+)?(?:[a-z_$][\w$]*\.)+(?:[A-Z_$][\w$]*)?(?:Exception|Error|Throwable)\b(?::|\s*$)', $roC)

# メッセージ正規化 (同種メッセージの集約用)
$ReNormUuid = New-Object regex('[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}', $roC)
$ReNormHex  = New-Object regex('\b(?:0x[0-9a-fA-F]+|[0-9a-fA-F]{12,}|(?=[0-9a-fA-F]*\d)(?=[0-9a-fA-F]*[a-fA-F])[0-9a-fA-F]{4,})\b', $roC)
$ReNormNum  = New-Object regex('\d+', $roC)
$ReWs       = New-Object regex('\s+', $roC)

# SQL 抽出
$ReSqlMarker = New-Object regex('(?:Preparing:|Hibernate:|hibernate\.SQL\]?(?:\s*\([^)\n]*\))?|jdbc\.sql(?:only|timing)\]?(?:\s*\([^)\n]*\))?|\bSQL\s*(?:statement|query)?\s*[:=\[]|\b(?:statement|query)\s*[:=\[])\s*', $roIC)
$ReSqlHint = New-Object regex(('\b(?:select|insert|update|delete|merge|call)\b|jdbc\.s|' + $ReSqlMarker.ToString()), $roIC)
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
$ReSqlNormLex = New-Object regex((
        "'(?:[^']|'')*(?:'|\z)" +
        '|"(?:[^"]|"")*(?:"|\z)' +
        '|`(?:[^`]|``)*(?:`|\z)' +
        '|\[(?![0-9]+\])(?:[^\]]|\]\])*(?:\]|\z)' +
        '|/\*[\s\S]*?(?:\*/|\z)' +
        '|--[^\r\n]*'), $roC)
$ReSqlNormNum = New-Object regex('(?<![\w?])\d+(?:\.\d+)?\b', $roC)
$ReSqlNormIn  = New-Object regex('\(\s*\?(?:\s*,\s*\?)+\s*\)', $roC)

# SQL のパラメーター (?) の実値への置き換え
# 字句: 文字列リテラル / 引用符で囲んだ識別子 / コメント (これらの中の ? はプレースホルダーではない) / プレースホルダー (JPQL の ?1 は除く)
$ReSqlLex = New-Object regex((
        "'(?:[^']|'')*(?:'|\z)" +
        '|"(?:[^"]|"")*(?:"|\z)' +
        '|`(?:[^`]|``)*(?:`|\z)' +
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
$ReSqlOrderGroup = New-Object regex('\b(?:order|group)\s+by\b', $roIC)
$SqlBracketChars = [char[]]'[]'

$ReXmlInvalid = New-Object regex('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', $roC)
$ReFileDate   = New-Object regex('(?<!\d)(?<y>20\d{2})[-_.]?(?<m>0[1-9]|1[0-2])[-_.]?(?<d>0[1-9]|[12]\d|3[01])(?!\d)', $roC)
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
# 単一ルートの直下、または response の直下の HTTP ステータス (要素・属性) を認識する。
$ReAccessStatus = [regex]::new('^(?:[^/@]+(?:[/@]|/response[/@]))?(?:httpStatus(?:Code)?|status(?:Code)?)\z', 'IgnoreCase, CultureInvariant, Compiled')
$ReAccessStatusQuick = New-Object regex('(?:<(?:httpStatus(?:Code)?|status(?:Code)?)(?:\s[^<>]*)?>|\s(?:httpStatus(?:Code)?|status(?:Code)?)\s*=)', $roIC)
# tracelog の <ErrorFlag> と accesslog の <CA_ERRORFLG> を XML 文字列から取り出す (コメント・他要素 CDATA・PI は読み飛ばす)
$xmlFlagSkip = '<!--[\s\S]*?(?:-->|\z)|<!\[CDATA\[[\s\S]*?(?:\]\]>|\z)|<\?[\s\S]*?(?:\?>|\z)|'
$ReXmlErrorFlag  = New-Object regex(($xmlFlagSkip + '<(?<fp>(?:[A-Za-z_][\w.-]*:)?)(?<fn>ErrorFlag)(?:\s[^<>]*)?>(?:<!\[CDATA\[(?<cd>.*?)\]\]>|(?<v>[^<>]*))</(?-i:\k<fp>\k<fn>)\s*>'), $roIS)
$ReXmlCaErrorFlg = New-Object regex(($xmlFlagSkip + '<(?<fp>(?:[A-Za-z_][\w.-]*:)?)(?<fn>CA_ERRORFLG)(?:\s[^<>]*)?>(?:<!\[CDATA\[(?<cd>.*?)\]\]>|(?<v>[^<>]*))</(?-i:\k<fp>\k<fn>)\s*>'), $roIS)
# フラグの正常値のうち 0 を表す十進数: 符号 (+ / -) 1 文字まで、0 だけの整数部、. と 0 だけの小数部 (省略可) (0 / 00 / 0.0 / 00.00 / -0 / +0 / -0.0)
$ReFlagZero = New-Object regex('^[+-]?0+(?:\.0+)?\z', $roC)

# タスク負荷分散・MW アクセスログ集計
#   access_log の時刻 (Undertow / Tomcat の %t: [20/Aug/2026:10:00:00 +0900]) と、リクエスト行 ("GET /path HTTP/1.1") に続く HTTP ステータス
$ReTaskTs = New-Object regex('\[(?<d>\d{1,2})/(?<mon>[A-Za-z]{3})/(?<y>\d{4}):(?<h>\d{2}):(?<mi>\d{2}):(?<s>\d{2})(?:[.,](?<f>\d{1,9}))?(?:\s*(?<z>[+-]\d{2}:?\d{2}|Z))?\]', $roC)
$ReTaskStatus = New-Object regex('"[A-Z][A-Z_-]{1,15} [^"]*"\s+(?<st>[1-5]\d\d)(?!\d)', $roC)
$ReTaskStatusFallback = New-Object regex('\G\s+(?<st>[1-5]\d\d)(?!\d)', $roC)
$ReHealthPath = New-Object regex('/healthcheck(?:[/?\s"]|$)', $roIC)
#   IPv4 アドレス (tracelog のファイル名・access_log の行)。ホスト名の形式 ip-10-3-193-122 も認識する
$ReIpv4 = New-Object regex('(?<![\d.])(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d)(?:\.(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d)){3}(?!\d)', $roC)
$ReIpHost = New-Object regex('(?<![\d])ip-(?<a>\d{1,3})-(?<b>\d{1,3})-(?<c>\d{1,3})-(?<d>\d{1,3})(?!\d)', $roIC)

# ファイル名からサフィックス (圧縮拡張子・日付・タスクID・連番) を除くための正規表現
$ReNameCompress = New-Object regex('\.(?:gz|bz2|z)$', $roIC)
$ReNameDate     = New-Object regex('[-_.]?(?<!\d)20\d{2}[-_.]?(?:0[1-9]|1[0-2])[-_.]?(?:0[1-9]|[12]\d|3[01])(?:[-_.T]?\d{2}(?:[-_.:]?\d{2}){0,2})?(?!\d)', $roC)
$ReNameHexId    = New-Object regex('[-_.]?(?<![0-9a-f])[0-9a-f]{32}(?![0-9a-f])', $roIC)
$ReNameSeq      = New-Object regex('[-_.]\d{1,6}(?=$|[-_.])', $roC)

# GC ログ
$gcNum = '\d+(?:\.\d+)?'
$gcIso = '\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:[.,]\d{1,9})?'
#   JDK 9 以降の統合ログ (-Xlog:gc*): 行頭のデコレーター [時刻][稼働時間][レベル][タグ] など (time / utctime / uptime / uptimemillis / timemillis …)
#   (デコレーターに続く GC(n) もあわせて取り出す。1 行ごとの照合の回数を減らすため)
$ReGcDeco = New-Object regex(('^(?:\[(?:(?<t>' + $gcIso + ')(?:Z|[+-]\d{2}:?\d{2})?|(?<ums>\d+)ms|(?<uns>\d+)ns|(?<up>\d+(?:[.,]\d+)?)s' +
        '|(?:trace|debug|info|warning|error)|[a-z][a-z0-9_]*(?:,[a-z][a-z0-9_]*)*|\d+)\s*\])+\s*(?:GC\((?<id>\d+)\)\s*)?'), $roC)
$ReGcPauseSum = New-Object regex(('^Pause (?<body>.+?)(?:\s+(?<b>' + $gcNum + ')(?<bu>[BKMGT])->(?<a>' + $gcNum + ')(?<au>[BKMGT])\((?<c>' + $gcNum + ')(?<cu>[BKMGT])\))?\s+(?<ms>' + $gcNum + ')ms$'), $roC)
$ReGcKind     = New-Object regex('^(?<k>[A-Za-z][A-Za-z\- ]*?)\s*(?<p>(?:\((?:[^()]|\([^()]*\))*\)\s*)*)$', $roC)
$ReGcParen    = New-Object regex('\((?<v>(?:[^()]|\([^()]*\))*)\)', $roC)
$ReGcSubKind  = New-Object regex('^(?:Normal|Concurrent Start|Prepare Mixed|Mixed|Initial Mark)$', $roC)
$ReGcConcPauseKind = New-Object regex('^(?:Remark|Cleanup|Init Mark|Final Mark|Init Update Refs|Final Update Refs|Final Roots|Init Evac|Final Evac|Mark Start|Mark End|Relocate Start)$', $roC)
$ReGcRegion   = New-Object regex('^(?<r>Eden|Survivor|Old|Humongous|Archive) regions: (?<b>\d+)->(?<a>\d+)(?:\((?<c>\d+)\))?', $roC)
$ReGcGen      = New-Object regex('^(?<g>PSYoungGen|ParOldGen|PSOldGen|DefNew|Tenured|ParNew|CMS): (?<b>\d+)K(?:\(\d+K\))?->(?<a>\d+)K\((?<c>\d+)K\)(?:\s+Eden: (?<eb>\d+)K\(\d+K\)->(?<ea>\d+)K\((?<ec>\d+)K\)\s+From: (?<sb>\d+)K\(\d+K\)->(?<sa>\d+)K\((?<sc>\d+)K\))?', $roC)
$ReGcMeta     = New-Object regex('^Metaspace: (?<b>\d+)K(?:\((?<bc>\d+)K\))?->(?<a>\d+)K\((?<c>\d+)K\)', $roC)
$ReGcCpu      = New-Object regex(('^User=(?<u>' + $gcNum + ')s Sys=(?<s>' + $gcNum + ')s Real=(?<r>' + $gcNum + ')s'), $roC)
$ReGcPhase    = New-Object regex(('^(?<ph>Pre Evacuate Collection Set|Merge Heap Roots|Evacuate Collection Set|Post Evacuate Collection Set|Other): (?<v>' + $gcNum + ')ms'), $roC)
#   停止の並列ワーカー数 (Using N workers of M for evacuation / full compaction)。並行マーキングの Using N workers of M for marking は、
#   並行サイクルの GC ID (同じ GC ID の Remark・Cleanup の停止と共通) に出力される並行処理のワーカー数のため、停止のワーカー数として使わない
$ReGcWorkers  = New-Object regex('^Using (?<n>\d+) workers of (?<m>\d+) for (?!marking\b)', $roC)
$ReGcConc     = New-Object regex(('^(?<name>Concurrent (?:Mark |Undo )?Cycle|Concurrent marking)\b.*?(?<ms>' + $gcNum + ')ms$'), $roC)
$ReGcConcStart = New-Object regex('^Concurrent (?:Mark |Undo )?Cycle$', $roC)
# G1 の並行サイクル内のフェーズの終了行: Concurrent Mark 55.123ms (JDK 11 以前は Concurrent Mark (1.234s, 1.456s) 222.000ms)・
# Concurrent Rebuild Remembered Sets (and Scrub Regions) 20.000ms
$ReGcConcPhase = New-Object regex(('^Concurrent (?<ph>Mark|Rebuild Remembered Sets(?: and Scrub Regions)?)(?: \([^()]*\))? (?<ms>' + $gcNum + ')ms$'), $roC)
# Full GC のフェーズ (G1 / Serial): Phase 1: Mark live objects 100.000ms / Phase 2: Prepare compaction / Phase 3: Adjust pointers / Phase 4: Compact heap
$ReGcFullPhase = New-Object regex(('^Phase (?<n>[1-4]): .*?(?<ms>' + $gcNum + ')ms$'), $roC)
$ReGcZgc      = New-Object regex('^Garbage Collection \((?<cause>[^)]*)\) (?<b>\d+)M\(\d+%\)->(?<a>\d+)M\(\d+%\)', $roC)
$ReGcUsing    = New-Object regex('^Using (?<gc>G1|Parallel|Serial|Concurrent Mark Sweep|The Z Garbage Collector|Shenandoah|Epsilon)\b', $roC)
$ReGcInfo     = New-Object regex(('^(?<k>Version|CPUs|Memory|Large Page Support|NUMA Support|Compressed Oops|Heap Region Size|Heap region size|Heap Min Capacity|' +
        'Heap Initial Capacity|Heap Max Capacity|Pre-touch|Parallel Workers|Concurrent Workers|Concurrent Refinement Workers|Periodic GC|CardTable entry size|' +
        'Alignments|Min Capacity|Initial Capacity|Max Capacity|Soft Max Capacity|GC Workers|Mode|Heuristics|Heap address)\s*:\s*(?<v>.+)$'), $roC)
$ReGcSafepoint = New-Object regex('^Safepoint "(?<op>[^"]*)", Time since last: \d+ ns, Reaching safepoint: (?<r>\d+) ns,(?: Cleanup: \d+ ns,)? At safepoint: \d+ ns, Total: (?<t>\d+) ns', $roC)
$ReGcStopped  = New-Object regex(('Total time for which application threads were stopped: (?<s>' + $gcNum + ') seconds, Stopping threads took: (?<r>' + $gcNum + ') seconds'), $roC)
$ReGcSize     = New-Object regex(('^\s*(?<v>' + $gcNum + ')\s*(?<u>[BKMGT])'), $roC)
#   JDK 8 以前の形式 (-XX:+PrintGCDetails -XX:+PrintGCDateStamps -Xloggc): 行頭の 日時: 稼働時間(秒):
$ReGcLegacyTs = New-Object regex(('^(?:(?<t>' + $gcIso + ')(?:Z|[+-]\d{2}:?\d{2})?:\s+(?:(?<up>\d+[.,]\d+):\s+)?|(?<up>\d+[.,]\d+):\s+)'), $roC)
$ReGcLegHead  = New-Object regex('^\[(?<k>Full GC|GC)(?<dash>--)?(?<w> pause| remark| cleanup)?(?<p>(?:\s*\((?:[^()]|\([^()]*\))*\))*)', $roC)
$ReGcLegConc  = New-Object regex(('^\[GC concurrent-(?<ph>[\w-]+?)-(?<se>start|end|abort)(?:,\s*(?<s>' + $gcNum + ') secs)?\]'), $roC)
$ReGcCmsConc  = New-Object regex(('^\[CMS-concurrent-(?<ph>[\w-]+?)(?:-start\]|: (?<cpu>' + $gcNum + ')/(?<s>' + $gcNum + ') secs\])'), $roC)
$ReGcSecs     = New-Object regex((',\s*(?<s>' + $gcNum + ') secs\]'), $roC)
$ReGcTimes    = New-Object regex(('\[Times: user=(?<u>' + $gcNum + ') sys=(?<s>' + $gcNum + '), real=(?<r>' + $gcNum + ') secs\]'), $roC)
$ReGcLegTrans = New-Object regex(('(?:(?<name>[A-Za-z][\w-]*(?: \([^()]*\))?):\s*)?(?<b>' + $gcNum + ')(?<bu>[BKMG])->(?<a>' + $gcNum + ')(?<au>[BKMG])\((?<c>' + $gcNum + ')(?<cu>[BKMG])\)'), $roC)
$ReGcLegG1Heap = New-Object regex(('\[Eden: (?<eb>' + $gcNum + ')(?<ebu>[BKMG])\(' + $gcNum + '[BKMG]\)->(?<ea>' + $gcNum + ')(?<eau>[BKMG])\((?<ec>' + $gcNum + ')(?<ecu>[BKMG])\) ' +
        'Survivors: (?<sb>' + $gcNum + ')(?<sbu>[BKMG])->(?<sa>' + $gcNum + ')(?<sau>[BKMG]) ' +
        'Heap: (?<hb>' + $gcNum + ')(?<hbu>[BKMG])\(' + $gcNum + '[BKMG]\)->(?<ha>' + $gcNum + ')(?<hau>[BKMG])\((?<hc>' + $gcNum + ')(?<hcu>[BKMG])\)\]'), $roC)
$ReGcCmsMark  = New-Object regex('\[1 CMS-(?:initial-mark|remark): (?<o>\d+)K\((?<oc>\d+)K\)\] (?<h>\d+)K\((?<hc>\d+)K\)', $roC)
$ReGcGcWorkers = New-Object regex('GC Workers: (?<n>\d+)', $roC)
$ReGcLegVm    = New-Object regex('^(?<v>(?:Java HotSpot\(TM\)|OpenJDK|Eclipse OpenJ9|IBM J9) .*\bVM\b.*)$', $roC)
$ReGcLegMem   = New-Object regex('^Memory: (?<v>\d+k page, physical .*)$', $roC)
$ReGcLegFlags = New-Object regex('^CommandLine flags: (?<v>.*)$', $roC)
$ReGcYoungName = New-Object regex('^(?:PSYoungGen|ParNew|DefNew|ASParNew)\b', $roC)
$ReGcOldName  = New-Object regex('^(?:ParOldGen|PSOldGen|Tenured|CMS|ASCMS)$', $roC)
$ReGcMetaName = New-Object regex('^(?:Metaspace|PSPermGen|Perm|CMS Perm)$', $roC)
#   JVM の設定 (CommandLine flags / Heap address の行) から取り出す値
# HotSpot は 2g / 2gb / 2GB を受け付ける。単位なしと b だけはバイト。
$gcFlagSize = '(?<v>\d+)(?:(?<u>[kKmMgGtT])[bB]?|(?<u>[bB]))?(?=\s|$)'
$ReGcFlagMax  = New-Object regex(('-XX:MaxHeapSize=' + $gcFlagSize), $roC)
$ReGcFlagInit = New-Object regex(('-XX:InitialHeapSize=' + $gcFlagSize), $roC)
$ReGcFlagXmx  = New-Object regex(('-Xmx' + $gcFlagSize), $roC)
$ReGcFlagXms  = New-Object regex(('-Xms' + $gcFlagSize), $roC)
$ReGcFlagGc   = New-Object regex('-XX:\+(?<g>UseG1GC|UseParallelGC|UseParallelOldGC|UseConcMarkSweepGC|UseSerialGC|UseZGC|UseShenandoahGC)\b', $roC)
$ReGcFlagRegion = New-Object regex(('-XX:G1HeapRegionSize=' + $gcFlagSize), $roC)
$ReGcFlagMeta = New-Object regex('-XX:MaxMetaspaceSize=(?<v>\d+)', $roC)
$ReGcFlagPauseTarget = New-Object regex('-XX:MaxGCPauseMillis=(?<v>\d+)', $roC)
# GC による安全点の操作名 (それ以外は GC 以外の安全点: Cleanup・ICBufferFull・ThreadDump・FindDeadlocks・RedefineClasses など)
$ReGcSafepointGcOp = New-Object regex('^(?:G1|Collect|GenCollect|ParallelGC|CMS_|Z(?:Mark|Relocate|Verify)|Shenandoah)|GC', $roC)
$ReGcHeapAddrSize = New-Object regex('size: (?<v>\d+) MB', $roC)
$ReGcVmVersion = New-Object regex('JRE \((?<v>[^)]+)\)', $roC)
$ReGcDiagCause = New-Object regex('Heap Dump|Heap Inspection|Diagnostic Command|jcmd', $roIC)
#   GC ログの行に、エラー・警告のレベルの文字列が含まれるか (含まない行はエラー・警告の解析を省く。大文字・小文字を区別する)
$ReGcLevelWord = New-Object regex('\[error|\[warning|ERROR|WARN|FATAL|SEVERE|CRITICAL', $roC)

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

function Get-TaskIpFromName {
    # タスク負荷分散: ファイル名に含まれる IPv4 アドレス (tracelog-10.3.193.122 / tracelog-ip-10-3-193-122 など。ない場合は空文字)
    param([string]$Name)
    $m = $script:ReIpv4.Match($Name)
    if ($m.Success) { return $m.Value }
    $m = $script:ReIpHost.Match($Name)
    if ($m.Success) {
        $parts = @([int]$m.Groups['a'].Value, [int]$m.Groups['b'].Value, [int]$m.Groups['c'].Value, [int]$m.Groups['d'].Value)
        foreach ($p in $parts) { if ($p -gt 255) { return '' } }
        return ($parts -join '.')
    }
    return ''
}

function Get-MatchTime {
    # 日付・小数秒の桁数が可変の形式、英語月名、時刻だけの形式を解釈する。
    param($M, [datetime]$BaseDate)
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
            $time = [datetime]::new([int]$yg.Value, $mo, [int]$g['d'].Value, [int]$g['h'].Value, [int]$g['mi'].Value, [int]$g['s'].Value, $ms)
        }
        else {
            $time = [datetime]::new($BaseDate.Year, $BaseDate.Month, $BaseDate.Day, [int]$g['h'].Value, [int]$g['mi'].Value, [int]$g['s'].Value, $ms)
        }
    }
    catch [System.ArgumentException] { return $null }
    # 時刻のみの形式 (日付なし): ファイル内で時刻が 12 時間以上戻ったら日付をまたいだとみなす。
    #   基準日がファイル名の日付 (開始側) の場合は、またいだ後の行を +1 日ずつ進める。
    #   基準日が zip エントリの更新日 (終了側) の場合は、解析の前にファイル全体のまたぎ回数を数え (Get-TimeOnlyRolloverCount)、
    #   基準日をその回数だけ前の日に戻してから、同様にまたいだ後の行を +1 日ずつ進める (またぐ前の行が前の日になる)。
    if (-not $yg.Success -and $script:TodTrack) {
        $tod = $time.TimeOfDay.Ticks
        if ($script:TodSeen -and ($script:TodPrev - $tod) -ge $script:TodBackTicks) { $script:TodDay++ }
        $script:TodPrev = $tod
        $script:TodSeen = $true
        if ($script:TodDay -gt 0) {
            try { $time = $time.AddDays($script:TodDay) } catch [System.ArgumentOutOfRangeException] { }
        }
    }
    return $time
}

function Reset-TimeOnlyState {
    # 時刻のみのログの日付またぎの状態を、ファイルの解析の開始時に初期化する
    $script:TodTrack = $true
    $script:TodSeen = $false
    $script:TodPrev = [long]0
    $script:TodDay = 0
}

function Get-TimeOnlyRolloverCount {
    # 時刻のみのログについて、ファイル内で時刻が 12 時間以上戻った回数 (日付をまたいだ回数) を数える。
    # 行の時刻の取り出し方は解析処理と同じにする (解析対象のファイル: 汎用の処理 / access_log: access_log 専用の処理。検索のみのファイル: 汎用の処理)。
    # 読めない場合は 0 (日付をまたがないものとして扱う)
    param($File, [bool]$AccessLoop, [bool]$SearchOnly, $Encoding)
    $rolls = 0
    $prevTod = [long]-1
    $st = $null; $rd = $null
    try {
        $st = $File.Entry.Open()
        if ($File.RelPath.EndsWith('.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
            $st = New-Object System.IO.Compression.GZipStream($st, [System.IO.Compression.CompressionMode]::Decompress)
        }
        $rd = New-Object System.IO.StreamReader($st, $Encoding, $true, 1048576)
        $prevTs = ''; $prevTsLen = 0; $prevTimeOnly = $false
        while ($null -ne ($line = $rd.ReadLine())) {
            $len = $line.Length
            $timeOnly = $false
            $t = $null
            if ($AccessLoop -and -not $SearchOnly) {
                $lb = $line.IndexOf([char]'[')
                if ($lb -ge 0 -and $prevTsLen -gt 0 -and ($lb + $prevTsLen) -le $len -and [string]::CompareOrdinal($line, $lb, $prevTs, 0, $prevTsLen) -eq 0) {
                    $timeOnly = $prevTimeOnly
                }
                else {
                    $tm = $null
                    if ($lb -ge 0) { $tm = $ReTaskTs.Match($line, $lb) }
                    if ($null -eq $tm -or -not $tm.Success) { $tm = $ReTs.Match($line) }
                    if ($tm.Success -and -not [string]::Equals($tm.Value, $prevTs, [StringComparison]::Ordinal)) {
                        $prevTs = $tm.Value
                        $prevTsLen = 0
                        if ($prevTs.Length -gt 0 -and $prevTs[0] -eq '[') { $prevTsLen = $prevTs.Length }
                        $prevTimeOnly = -not $tm.Groups['y'].Success
                        $t = Get-MatchTime $tm ([datetime]::new(2000, 1, 1))
                    }
                    $timeOnly = $prevTimeOnly
                }
            }
            else {
                if ($len -ge 19 -and $line[4] -eq '-' -and $line[7] -eq '-') { continue }   # 日付付きの固定形式
                if ($len -ge 8) {
                    $ch0 = $line[0]
                    $m = $null
                    if ($ch0 -eq '{') {
                        $jt = $ReJsonTs.Match($line)
                        if ($jt.Success) { $m = $ReTs.Match($jt.Groups['v'].Value) }
                    }
                    elseif ($ch0 -ne '<' -and -not ([int]$ch0 -ge 97 -and [int]$ch0 -le 122)) {
                        $m = $ReTs.Match($line)
                    }
                    if ($null -ne $m -and $m.Success) {
                        $timeOnly = -not $m.Groups['y'].Success
                        if ($timeOnly) { $t = Get-MatchTime $m ([datetime]::new(2000, 1, 1)) }
                    }
                }
            }
            if (-not $timeOnly -or $null -eq $t) { continue }
            $tod = $t.TimeOfDay.Ticks
            if ($prevTod -ge 0 -and ($prevTod - $tod) -ge $script:TodBackTicks) { $rolls++ }
            $prevTod = $tod
        }
    }
    catch { $rolls = 0 }
    finally {
        if ($null -ne $rd) { $rd.Dispose() }
        elseif ($null -ne $st) { $st.Dispose() }
    }
    return $rolls
}

function Get-Truncated {
    param([string]$Text, [int]$Max)
    if ($null -eq $Text) { return '' }
    if ($Text.Length -le $Max) { return $Text }
    return $Text.Substring(0, $Max) + ' …(省略)'
}

function ConvertFrom-JsonEscaped {
    # JSON の文字列エスケープ (\" \\ \/ \b \f \n \r \t \uXXXX) を安全に復元する (不正なエスケープでも例外を出さない)
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $bs = $Text.IndexOf([char]'\')
    if ($bs -lt 0) { return $Text }
    $len = $Text.Length
    $sb = [System.Text.StringBuilder]::new($len)
    $i = 0
    while ($bs -ge 0) {
        if ($bs -gt $i) { [void]$sb.Append($Text, $i, $bs - $i) }
        if (($bs + 1) -ge $len) { [void]$sb.Append([char]'\'); $i = $len; break }
        $nx = $Text[$bs + 1]
        if ($nx -ceq 'n') { [void]$sb.Append("`n"); $i = $bs + 2 }
        elseif ($nx -ceq 'r') { [void]$sb.Append("`r"); $i = $bs + 2 }
        elseif ($nx -ceq 't') { [void]$sb.Append("`t"); $i = $bs + 2 }
        elseif ($nx -ceq '"' -or $nx -ceq '\' -or $nx -ceq '/') { [void]$sb.Append($nx); $i = $bs + 2 }
        elseif ($nx -ceq 'b') { [void]$sb.Append([char]8); $i = $bs + 2 }
        elseif ($nx -ceq 'f') { [void]$sb.Append([char]12); $i = $bs + 2 }
        elseif ($nx -ceq 'u' -and ($bs + 5) -lt $len) {
            $code = 0
            if ([int]::TryParse($Text.Substring($bs + 2, 4), [System.Globalization.NumberStyles]::AllowHexSpecifier, $script:Inv, [ref]$code)) {
                [void]$sb.Append([char]$code)
                $i = $bs + 6
            }
            else {
                [void]$sb.Append([char]'\')
                $i = $bs + 1
            }
        }
        else {
            [void]$sb.Append([char]'\')
            $i = $bs + 1
        }
        if ($i -ge $len) { break }
        $bs = $Text.IndexOf([char]'\', $i)
    }
    if ($i -lt $len) { [void]$sb.Append($Text, $i, $len - $i) }
    return $sb.ToString()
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
    $token = $script:ReSqlLex.Match($Text)
    for ($i = 0; $i -lt $Text.Length; $i++) {
        if ($token.Success -and $i -eq $token.Index) {
            $i += $token.Length - 1
            $token = $token.NextMatch()
            continue
        }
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
    $list = [System.Collections.Generic.List[object]]::new()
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
    $result = [System.Collections.Generic.List[string]]::new()
    if ($t.Length -gt 0) {
        $toks = Get-SqlBindTokens $t 0 $t.Length ([int]::MaxValue)
        for ($i = $toks.Count - 1; $i -ge 0; $i--) { $result.Add([string]$toks[$i][1]) }
    }
    return , $result
}

function Test-SqlBindBoundary {
    # Text の Pos より前を SQL 文、後ろを Count 個の実値とみなせるかを判定する
    # Lex: Text の字句 ($ReSqlLex の一致結果)、Ph: プレースホルダーの位置 (昇順)
    param([string]$Text, $Lex, $Ph, [int]$Pos, [int]$Count, [switch]$BareComma)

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
    $sb = [System.Text.StringBuilder]::new()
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
    # ORDER BY a, b や GROUP BY a, b の末尾は、ラベルのない実値の並びと区別できない。
    if ($BareComma -and $script:ReSqlOrderGroup.IsMatch($plain)) { return $false }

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

function Format-LogSql {
    # SQL 本体の空白を整え、引用符内の値と改行コメントの意味を保つ。
    param([string]$Text, $Tokens, [int]$End, [string[]]$Values)
    $sb = [System.Text.StringBuilder]::new()
    $at = 0
    $k = 0
    foreach ($x in $Tokens) {
        $xi = $x.Index
        if ($xi -ge $End) { break }
        if ($xi -gt $at) { [void]$sb.Append($script:ReWs.Replace($Text.Substring($at, $xi - $at), ' ')) }
        $c = $Text[$xi]
        if ($null -ne $Values -and $x.Length -eq 1 -and $c -eq '?') {
            $c0 = [Math]::Max(0, $xi - 40)
            [void]$sb.Append((ConvertTo-SqlLiteral $values[$k] $Text.Substring($c0, $xi - $c0)))
            $k++
        }
        elseif ($c -eq '-') {
            # 行コメントは、1 行にまとめても後ろの SQL を打ち消さないようブロックコメントにする
            [void]$sb.Append('/*').Append($script:ReWs.Replace($x.Value.Substring(2).Replace('/*', '/ *').Replace('*/', '* /'), ' ')).Append(' */')
        }
        elseif ($c -eq '/') {
            [void]$sb.Append($script:ReWs.Replace($x.Value, ' '))
        }
        else {
            [void]$sb.Append($x.Value)
        }
        $at = $xi + $x.Length
    }
    if ($at -lt $End) { [void]$sb.Append($script:ReWs.Replace($Text.Substring($at, $End - $at), ' ')) }
    return $sb.ToString()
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
    $ph = [System.Collections.Generic.List[int]]::new()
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
                    if ($Text.IndexOf([char]10, $sep) -lt 0 -and (Test-SqlBindBoundary $Text $lex $ph $sep $m -BareComma)) {
                        $values = [string[]]::new($m)
                        for ($j = 0; $j -lt $m; $j++) { $values[$j] = [string]$toks[$m - 1 - $j][1] }
                        $sqlEnd = $sep
                    }
                    break
                }
            }
        }
    }
    if ($null -eq $values) { return , @(2, $null, $null) }

    $bound = Format-LogSql $Text $lex $sqlEnd $values
    $template = Format-LogSql $Text $lex $sqlEnd
    return , @(1, $bound, $template)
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
    if ($e.Success) {
        $token = $script:ReSqlLex.Match($sql)
        while ($e.Success) {
            while ($token.Success -and $token.Index + $token.Length -le $e.Index) { $token = $token.NextMatch() }
            if (-not $token.Success -or $e.Index -lt $token.Index) {
                $sql = $sql.Substring(0, $e.Index)
                break
            }
            $e = $script:ReSqlEnd.Match($sql, $token.Index + $token.Length)
        }
    }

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
    if ($state -ne 1) { $sql = Format-LogSql $sql ($script:ReSqlLex.Matches($sql)) $sql.Length }
    $sql = $sql.Trim().TrimEnd(';')
    if ($script:ReSqlType.Match($sql).Length -ge $sql.Length) { return $null }
    if ($sql.Length -gt 8000) { $sql = $sql.Substring(0, 8000) + ' …(省略)' }
    if ($template.Length -gt 8000) { $template = $template.Substring(0, 8000) + ' …(省略)' }
    return , @($sql, $template, $state)
}

function ConvertTo-SqlNormKey {
    # SQL 集約キー用: 引用符付き識別子 ("..." / `...` / [...]) とコメント (/*...*/ / --...) はそのまま保持し、
    # 文字列リテラル ('...') と非引用部分の数値リテラルのみ ? に置き換えて (?, ...) をたたむ
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $ms = $script:ReSqlNormLex.Matches($Text)
    if ($ms.Count -eq 0) {
        return $script:ReSqlNormIn.Replace($script:ReSqlNormNum.Replace($Text, '?'), '(?, ...)')
    }
    $out = [System.Text.StringBuilder]::new($Text.Length)
    $plain = [System.Text.StringBuilder]::new()
    $pos = 0
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $m = $ms[$i]
        if ($m.Index -gt $pos) {
            [void]$plain.Append($script:ReSqlNormNum.Replace($Text.Substring($pos, $m.Index - $pos), '?'))
        }
        $tok = $m.Value
        if ($tok[0] -eq "'") {
            [void]$plain.Append('?')
        }
        else {
            if ($plain.Length -gt 0) {
                [void]$out.Append($script:ReSqlNormIn.Replace($plain.ToString(), '(?, ...)'))
                [void]$plain.Clear()
            }
            [void]$out.Append($tok)
        }
        $pos = $m.Index + $m.Length
    }
    if ($pos -lt $Text.Length) {
        [void]$plain.Append($script:ReSqlNormNum.Replace($Text.Substring($pos), '?'))
    }
    if ($plain.Length -gt 0) {
        [void]$out.Append($script:ReSqlNormIn.Replace($plain.ToString(), '(?, ...)'))
    }
    return $out.ToString()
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
    $norm = ConvertTo-SqlNormKey $norm
    $grp = $null
    if (-not $script:SqlGroups.TryGetValue($norm, [ref]$grp)) {
        $grp = [pscustomobject]@{
            Type = $type; Count = 0; First = $Time; Last = $Time
            Scopes = [System.Collections.Generic.SortedDictionary[string,int]]::new()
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

function Get-EventGroup {
    # エラー／警告 1 件の、同種メッセージの集約グループを返す (なければ原因を推定して作成する)。
    # 例外クラス・根本原因 (最後の Caused by) もあわせて求め、Info (@(例外クラス, 根本原因)) に設定する
    #   Dict: 集約グループの登録先 ($script:Groups / マージ前の MW エラーは $script:RawGroups)
    param($Dict, $File, [datetime]$Time, [string]$Level, [string]$Class, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText, [object[]]$Info)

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
    $Info[0] = $exClass
    $Info[1] = $root

    # 同種メッセージの集約キー (可変値をプレースホルダー化)。複数行の警告は、続きの行の内容が発生ごとに異なっても同じ種類にまとめるため、
    # 1 行目だけをキーにする (全文を本文にする前と同じまとめ方。エラーのメッセージはもともと 1 行)
    $norm = $Message
    $nl = $norm.IndexOf([char]10)
    if ($nl -ge 0) { $norm = $norm.Substring(0, $nl) }
    if ($norm.Length -gt 300) { $norm = $norm.Substring(0, 300) }
    $norm = $script:ReNormUuid.Replace($norm, '<ID>')
    $norm = $script:ReNormHex.Replace($norm, '<HEX>')
    $norm = $script:ReNormNum.Replace($norm, '<N>')
    if ($norm.Length -gt 160) { $norm = $norm.Substring(0, 160) }
    $key = $File.Kind + '|' + $Class + '|' + $File.Container + '|' + $File.Service + '|' + $Logger + '|' + $norm + '|' + $exClass + '|' + $rootClass

    $grp = $null
    if (-not $Dict.TryGetValue($key, [ref]$grp)) {
        # 原因推定: メッセージ + 例外行 (スタックフレーム行は除外)
        $sbc = [System.Text.StringBuilder]::new()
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
        if ($cat -in 'DB接続障害', 'DB接続プール枯渇', 'DB接続リーク・接続検証', 'SQL実行タイムアウト') {
            $action += (' 発生時刻の接続待ちは、RDS Proxy と実際の接続先インスタンスの両方で確認してください (DB 構成の前提 ― {0})。' -f $script:DatabaseText)
        }
        # 集約用のキーは短縮するが、警告の代表メッセージは全文を残す。
        $shownMessage = if ($Class -eq 'WARN') { $Message } else { Get-Truncated $Message 600 }
        $grp = [pscustomobject]@{
            Kind = $File.Kind; Class = $Class; Container = $File.Container; Service = $File.Service
            Level = $Level; Logger = $Logger; Message = $shownMessage
            Exception = $exClass; Root = $root
            Category = $cat; Cause = $cause; Action = $action
            Count = 0; First = $Time; Last = $Time
            Minutes = [System.Collections.Generic.Dictionary[long,int]]::new()
            SampleFile = $File.RelPath; SampleLine = $LineNo
        }
        $Dict.Add($key, $grp)
    }
    $grp.Count++
    if ($Time -lt $grp.First) { $grp.First = $Time }
    if ($Time -gt $grp.Last) { $grp.Last = $Time }

    $ticks = $Time.Ticks
    $minute = $ticks - ($ticks % $script:MinuteTicks)
    $cur = 0
    [void]$grp.Minutes.TryGetValue($minute, [ref]$cur)
    $grp.Minutes[$minute] = $cur + 1
    return $grp
}

function Add-RawEvent {
    # MW エラーの、1 行マージ前のログ 1 件を、マージ前の分析・一覧シートに登録する (件数・グラフには反映しない)
    param($File, [datetime]$Time, [string]$Level, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText)

    $File.RawErr++
    $script:RawErrTotal++
    $info = [object[]]::new(2)
    $grp = Get-EventGroup $script:RawGroups $File $Time $Level 'ERROR' $LineNo $Logger $Message $ContText $info
    if ($script:RawDetails.Count -lt $script:MaxDetailRows) {
        $msgCell = $Message
        if ($msgCell.Length -gt 1000) { $msgCell = $msgCell.Substring(0, 1000) + ' …(省略)' }
        $detailCell = $ContText
        if ($detailCell.Length -gt 2500) { $detailCell = $detailCell.Substring(0, 2500) + ' …(省略)' }
        $script:RawDetails.Add(@(
                $Time, $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Level, $Logger,
                $msgCell, $info[0], $info[1], $grp.Category, $grp.Cause, $grp.Action, $detailCell
            ))
    }
}

function Add-LogEvent {
    # エラー／警告 1 件を集計・一覧に登録する (件数・グラフ・原因分類別件数・分析シート・一覧シート)
    #   Merge: MW エラーを 1 行マージした場合の情報 @(終了行番号, マージした行数, スレッド, 最終行の時刻, 並べ替え用の番号)。それ以外は $null
    param($File, [datetime]$Time, [string]$Level, [string]$Class, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText, $Merge)

    if ($Class -eq 'ERROR') { $File.Err++ } else { $File.Warn++ }

    $info = [object[]]::new(2)
    $grp = Get-EventGroup $script:Groups $File $Time $Level $Class $LineNo $Logger $Message $ContText $info
    $exClass = $info[0]
    $root = $info[1]

    $ticks = $Time.Ticks
    $minute = $ticks - ($ticks % $script:MinuteTicks)
    $kc = $File.Kind + '|' + $Class
    $seriesKey = $kc + '|' + $File.Container + '|' + $File.Service
    $series = $null
    if (-not $script:SeriesMap.TryGetValue($seriesKey, [ref]$series)) {
        $series = [System.Collections.Generic.Dictionary[long,int]]::new()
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
        if ($Class -eq 'ERROR' -and $msgCell.Length -gt 1000) { $msgCell = $msgCell.Substring(0, 1000) + ' …(省略)' }
        $detailCell = $ContText
        if ($null -eq $Merge) {
            if ($detailCell.Length -gt 2500) { $detailCell = $detailCell.Substring(0, 2500) + ' …(省略)' }
            $list.Add(@(
                    $Time, $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Level, $Logger,
                    $msgCell, $exClass, $root, $grp.Category, $grp.Cause, $grp.Action, $detailCell
                ))
        }
        else {
            # 1 行マージした MW エラー: 15 終了行番号 / 16 マージした行数 / 17 スレッド / 18 最終行の時刻 / 19 並べ替え用の番号 (ファイル順・行番号)
            if ($detailCell.Length -gt $script:MaxMergeDetailChars) { $detailCell = $detailCell.Substring(0, $script:MaxMergeDetailChars) + ' …(省略)' }
            $list.Add(@(
                    $Time, $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Level, $Logger,
                    $msgCell, $exClass, $root, $grp.Category, $grp.Cause, $grp.Action, $detailCell,
                    $Merge[0], $Merge[1], $Merge[2], $Merge[3], $Merge[4]
                ))
        }
    }
}

#endregion

#region ---------- MW エラーの 1 行マージ ----------
# JBoss EAP は、アプリケーションが標準エラー出力に書いた内容 (e.printStackTrace() など) を 1 行ずつ別のログ
# (ERROR [stderr] (スレッド名) …) として出力するため、1 つのスタックトレースが行ごとに別のエラーとして数えられる。
# 再開用ファイルを読み戻す際に、ファイルごとに行番号順に次の条件でまとめ、1 件のエラーとして集計する。
#   まとめる先: 同じログファイル・レベル・ロガー・スレッドの直前のまとまり (グループ)
#   位置      : 行番号が続いている (間にあるのが他のまとまりのエラーの行だけの場合を含む)、
#               またはスレッドが同じで、時刻の差が $MergeGapSeconds 秒以内 (他のスレッドのログが間に出力されている場合)
#   内容      : 次のいずれか
#               - Java のスタックトレースの継続行 (at … / ... N more / Caused by: / Suppressed:)
#               - 発生時刻が同じ (ミリ秒まで一致)
#               - 例外の先頭行のあと、最初の at 行より前の行 (例外のメッセージの続き。時刻の差が $MergeMessageMs ミリ秒以内)
#   ただし、at 行のあとに現れた新しい例外の先頭行 (例外クラス名: …) は、別のスタックトレースとして分ける
# 対象期間 (ログの終了日の 0:00 ～ 終了時刻) の外の行もまとめる判定には使い、まとまりの先頭行の時刻が期間外なら、
# まとまり全体 (期間内に続く at 行なども含む) を件数・グラフ・マージ前後のシートから除き、マージ前の行数を対象期間外の件数に数える

function Reset-MergeState {
    # ファイルごとの 1 行マージの状態を初期化する
    $script:MgOpen.Clear()
    $script:MgRunStart = -1
    $script:MgLastEnd = -1
}

function Add-MergeDetail {
    # まとめたスタックトレースの詳細に 1 行追加する。保持行数を超えた行は、Caused by の行とその直後の数行 (原因の発生箇所) だけを残し、
    # 省いた行数を「…(N 行省略)」で示す
    param($G, [string]$Line)
    if ($G.DetailLines -lt $script:MaxContLinesEvent -and $G.Sb.Length -lt 16000) {
        if ($G.Sb.Length -gt 0) { [void]$G.Sb.Append("`n") }
        [void]$G.Sb.Append($Line)
        $G.DetailLines++
        return
    }
    $keep = $false
    if ($G.Extra -lt $script:MaxMergeExtraLines -and $G.Sb.Length -lt 16000) {
        if ($Line.TrimStart().StartsWith('Caused by:', [System.StringComparison]::Ordinal)) {
            $keep = $true
            $G.KeepAfter = 2
        }
        elseif ($G.KeepAfter -gt 0) {
            $keep = $true
            $G.KeepAfter--
        }
    }
    if (-not $keep) {
        $G.Omitted++
        return
    }
    if ($G.Omitted -gt 0) {
        [void]$G.Sb.Append("`n`t…(").Append($G.Omitted).Append(' 行省略)')
        $G.Omitted = 0
    }
    [void]$G.Sb.Append("`n").Append($Line)
    $G.Extra++
}

function Add-MergeRow {
    # まとまりに 1 行 (マージ前のログ 1 件) を追加する
    param($G, [string]$Indent, [string]$Message, [string]$ContText, [bool]$IsFrame, [bool]$IsHeader)
    $G.Rows++
    if ($IsFrame) { $G.HasFrames = $true }
    if ($IsHeader) { $G.HeaderSeen = $true }
    Add-MergeDetail $G ($Indent + $Message)
    if ($ContText.Length -gt 0) {
        foreach ($cl in $ContText.Split("`n")) {
            Add-MergeDetail $G $cl
            if (-not $G.HasFrames -and $script:ReStackFrame.IsMatch($cl)) { $G.HasFrames = $true }
        }
    }
}

function Complete-MergeGroup {
    # まとまりを 1 件のエラーとして集計・一覧に登録する (先頭行が対象期間外のまとまりは登録しない)
    param($File, $G)
    if ($G.OutWin) { return }
    if ($G.Omitted -gt 0) {
        [void]$G.Sb.Append("`n`t…(").Append($G.Omitted).Append(' 行省略)')
        $G.Omitted = 0
    }
    $seq = [long]$File.Seq * 4294967296 + [long]$G.Line
    Add-LogEvent $File $G.Time $G.Level 'ERROR' $G.Line $G.Logger $G.Message ($G.Sb.ToString()) @($G.LastEnd, $G.Rows, $G.Thread, $G.LastTime, $seq)
}

function Add-MergeEvent {
    # MW エラー 1 件 (マージ前のログ 1 件) を、1 行マージの判定にかける (ファイルごとに行番号順に呼ぶ)
    #   OutWin: この行の時刻が対象期間の外か。まとまりの期間の内外は先頭行で決まり、続く行はまとまりに従う
    #           (期間内のまとまりの行はマージ前の行として登録し、期間外のまとまりの行は対象期間外の件数に数える)
    param($File, [datetime]$Time, [string]$Level, [int]$LineNo, [int]$EndLine, [string]$Logger, [string]$Thread, [string]$Indent, [string]$Message, [string]$ContText, [bool]$OutWin = $false)

    if ($EndLine -lt $LineNo) { $EndLine = $LineNo }
    # 行番号の連続: エラーの行だけが続いている範囲 (ラン) の先頭
    if ($script:MgLastEnd -lt 0 -or $LineNo -gt ($script:MgLastEnd + 1)) { $script:MgRunStart = $LineNo }

    $key = $Level + '|' + $Logger + '|' + $Thread
    $g = $null
    [void]$script:MgOpen.TryGetValue($key, [ref]$g)
    $isCont = $script:ReStackCont.IsMatch($Message)
    $isFrame = $isCont -and $script:ReStackFrame.IsMatch($Message)
    $isHeader = (-not $isCont) -and $script:ReExHeader.IsMatch($Message)
    if ($isCont -and -not $isFrame) { $isHeader = $true }     # Caused by: / Suppressed: は、例外の先頭行と同じく扱う (続く行はその例外のメッセージ)

    $merge = $false
    if ($null -ne $g) {
        $adjacent = (($g.LastEnd + 1) -ge $script:MgRunStart)
        $dt = $Time.Ticks - $g.LastTicks
        if ($dt -lt 0) { $dt = -$dt }
        $near = ($Thread.Length -gt 0 -and $dt -le $script:MergeGapTicks)
        if ($adjacent -or $near) {
            if ($isCont) {
                $merge = $true
            }
            elseif (-not ($isHeader -and $g.HasFrames)) {
                if ($dt -eq 0) { $merge = $true }
                elseif ($g.HeaderSeen -and -not $g.HasFrames -and $dt -le $script:MergeMessageTicks) { $merge = $true }
            }
        }
    }

    if ($merge) {
        Add-MergeRow $g $Indent $Message $ContText $isFrame $isHeader
        $g.LastTicks = $Time.Ticks
        $g.LastTime = $Time
        if ($EndLine -gt $g.LastEnd) { $g.LastEnd = $EndLine }
    }
    else {
        if ($null -ne $g) { Complete-MergeGroup $File $g }
        $g = @{
            Time = $Time; Line = $LineNo; Level = $Level; Logger = $Logger; Thread = $Thread; Message = $Message
            LastTicks = $Time.Ticks; LastTime = $Time; LastEnd = $EndLine; Rows = 1
            Sb = [System.Text.StringBuilder]::new(); DetailLines = 0; Extra = 0; KeepAfter = 0; Omitted = 0
            HasFrames = $isFrame; HeaderSeen = $isHeader; OutWin = $OutWin
        }
        if ($ContText.Length -gt 0) {
            foreach ($cl in $ContText.Split("`n")) {
                Add-MergeDetail $g $cl
                if (-not $g.HasFrames -and $script:ReStackFrame.IsMatch($cl)) { $g.HasFrames = $true }
            }
        }
        $script:MgOpen[$key] = $g
    }
    if ($EndLine -gt $script:MgLastEnd) { $script:MgLastEnd = $EndLine }
    if ($g.OutWin) { Add-WinOut $File 'MW|ERROR' 1 }
    else { Add-RawEvent $File $Time $Level $LineNo $Logger $Message $ContText }
}

function Complete-MergeFile {
    # ファイルの終わり: まとめ途中のまとまりをすべて確定する (先頭の行番号順)
    param($File)
    if ($script:MgOpen.Count -gt 0) {
        foreach ($g in @($script:MgOpen.Values | Sort-Object { $_.Line })) { Complete-MergeGroup $File $g }
    }
    Reset-MergeState
}

#endregion

#region ---------- 解析用関数 (テキスト形式のエントリ・検索・抽出) ----------

function Complete-TextEntry {
    # テキスト形式ログの 1 エントリ (ヘッダー行 + 継続行) を確定し、再開用ファイルに記録する
    # Logger : 判定済みのログ形式で取り出したロガー名 ($null の場合は Rest から推定する)
    # EndLine: エントリの最終行の行番号 (継続行を含む。MW エラーの 1 行マージで行番号の連続の判定に使う)
    # Thread : 判定済みのログ形式で取り出したスレッド名 (Logger が $null の場合は Rest から推定する)
    param([datetime]$Time, [string]$Level, $Class, [int]$LineNo, $Logger, [string]$Rest, $Cont, [int]$EndLine, $Thread)

    if ($null -eq $Class) {
        # SQL 抽出のみが目的のエントリ (INFO / DEBUG など)
        $full = $Rest
        if ($Cont.Count -gt 0) { $full = $Rest + "`n" + [string]::Join("`n", $Cont.ToArray()) }
        $sql = Get-SqlFromText $full ([string]$Logger)
        if ($null -ne $sql) { Write-SqlRecord $Time $LineNo $sql }
        return
    }

    $msgRaw = ''
    if ($null -ne $Logger) {
        $logger = [string]$Logger
        $thread = [string]$Thread
        $msgRaw = $Rest
        $msg = $Rest.Trim()
    }
    else {
        $logger = ''
        $thread = ''
        $msg = $Rest
        $mm = $script:ReHdrJboss.Match($Rest)
        if (-not $mm.Success) { $mm = $script:ReHdrSpring.Match($Rest) }
        if (-not $mm.Success) { $mm = $script:ReHdrLogback.Match($Rest) }
        if (-not $mm.Success) { $mm = $script:ReHdrBracket.Match($Rest) }
        if ($mm.Success) {
            $logger = $mm.Groups['lg'].Value.Trim()
            $thread = $mm.Groups['th'].Value.Trim()
            $msg = $mm.Groups['msg'].Value
            $msgRaw = $msg
        }
        $msg = $msg.Trim().TrimStart(':', '-', '|', ']').Trim()
    }
    # メッセージの行頭の字下げ (スタックトレースの at 行のタブなど。1 行マージで元の形に戻すために保存する)
    $indent = ''
    $k = 0
    while ($k -lt $msgRaw.Length -and $k -lt 16 -and ($msgRaw[$k] -eq ' ' -or $msgRaw[$k] -eq "`t")) { $k++ }
    if ($k -gt 0) { $indent = $msgRaw.Substring(0, $k) }

    $contText = ''
    if ($Cont.Count -gt 0) { $contText = [string]::Join("`n", $Cont.ToArray()) }

    $evMsg = $msg
    $detail = $contText
    if ($Class -eq 'WARN' -and $Cont.Count -gt 0) {
        # テキストログではスタックトレースが始まるまでを本文に含める。
        $n = 0
        while ($n -lt $Cont.Count -and -not $script:ReStackCont.IsMatch($Cont[$n])) { $n++ }
        if ($n -gt 0) {
            $parts = $Cont.ToArray()
            # 末尾の空行・空白は本文に含めない (次のログとの間の空行の有無で、同じ警告の本文や集約が変わらないように)
            $body = [string]::Join("`n", $parts, 0, $n).TrimEnd()
            if ($evMsg.Length -gt 0) { if ($body.Length -gt 0) { $evMsg += "`n" + $body } }
            else { $evMsg = $body.Trim() }
            $detail = [string]::Join("`n", $parts, $n, ($parts.Length - $n))
        }
    }
    if ($evMsg.Length -eq 0) {
        foreach ($cl in $Cont) {
            if ($cl.Trim().Length -gt 0) { $evMsg = $cl.Trim(); break }
        }
    }
    Write-EventRecord $Time $Level $Class $LineNo $logger $evMsg $detail $EndLine $thread $indent

    # エラー／警告メッセージ内に含まれる SQL (例: "could not execute statement [insert ...]")
    if ($script:optSql) {
        $full = $msg
        if ($contText.Length -gt 0) { $full = $msg + "`n" + $contText }
        if ($script:ReSqlHint.IsMatch($full)) {
            $sql = Get-SqlFromText $full $logger
            if ($null -ne $sql) { Write-SqlRecord $Time $LineNo $sql }
        }
    }
}

function Get-HitIndexEntry {
    # 一致した文字列の番号 ("0,1" など) → @(番号の配列 (int[]), 表示名 ("A / B")) を返す (同じ組み合わせは使い回す。行ごとの分割・結合を省くため)
    param($Cache, [string]$Indexes, [string[]]$Words)
    $ent = $Cache[$Indexes]
    if ($null -ne $ent) { return , $ent }
    $parts = $Indexes.Split(',')
    $ix = [int[]]::new($parts.Length)
    $nm = [string[]]::new($parts.Length)
    for ($k = 0; $k -lt $parts.Length; $k++) {
        $ix[$k] = [int]$parts[$k]
        $nm[$k] = $Words[$ix[$k]]
    }
    $ent = @($ix, [string]::Join(' / ', $nm))
    $Cache[$Indexes] = $ent
    return , $ent
}

function Add-SearchHit {
    # 検索文字列を含む行 1 件を集計・一覧に登録する (Ticks = 0 は時刻不明)
    param($File, [long]$Ticks, [int]$LineNo, [string]$WordIndexes, [string]$Text)

    $File.Hits++
    $script:SearchTotal++
    $ent = $script:SearchIdxCache[$WordIndexes]
    if ($null -eq $ent) { $ent = Get-HitIndexEntry $script:SearchIdxCache $WordIndexes $script:searchWords }
    foreach ($i in $ent[0]) { $script:SearchCounts[$i]++ }
    if ($script:SearchRows.Count -lt $script:MaxSearchRows) {
        $time = $null
        if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
        $script:SearchRows.Add(@($time, $ent[1], $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.ZipPath, $LineNo, $Text))
    }
}

function Add-TraceHit {
    # tracelog から抽出した行 1 件を集計・一覧に登録する (Ticks = 0 は時刻不明)
    param($File, [long]$Ticks, [int]$LineNo, [string]$KeywordIndexes, [string]$Text)

    if ($script:optTrace) {
        $File.TraceHits++
        $script:TraceTotal++
    }
    # タスク負荷分散: 抽出区分 (RequestHeaders / 入力情報) ごとの、分ごとの行数 (時刻不明の行は数えない)
    $taskMin = $null
    if ($Ticks -gt 0 -and $File.TaskSrc -eq 'TRACE') {
        $tl = $File.TaskLoad
        if ($null -eq $tl) { $tl = Get-TaskLoad $File }
        $minute = $Ticks - ($Ticks % $script:MinuteTicks)
        if (-not $tl.Min.TryGetValue($minute, [ref]$taskMin)) {
            $taskMin = [int[]]::new($tl.Width)
            $tl.Min.Add($minute, $taskMin)
        }
    }
    $ent = $script:TraceIdxCache[$KeywordIndexes]
    if ($null -eq $ent) { $ent = Get-HitIndexEntry $script:TraceIdxCache $KeywordIndexes $script:TraceKeywords }
    foreach ($i in $ent[0]) {
        if ($script:optTrace) { $script:TraceCounts[$i]++ }
        if ($null -ne $taskMin) {
            $taskMin[$i]++
            $File.TaskCounts[$i]++
        }
    }
    if ($script:optTrace -and $script:TraceRows.Count -lt $script:MaxTraceRows) {
        $time = $null
        if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
        $script:TraceRows.Add(@($time, $ent[1], $script:KindLabel[$File.Kind], $File.Container, $File.Service, $File.Task, $File.RelPath, $LineNo, $Text))
    }
}

function Test-IsFlagError {
    # <ErrorFlag> / <CA_ERRORFLG> の値がエラー (異常) を示すかを判定する。
    # 空・0 を表す十進数 ($ReFlagZero: 0 / 00 / 0.0 / -0 など)・$FlagNormalWords の語 (false / none / normal / ok / -。-ieq で比較) は正常、
    # それ以外の値は異常とみなす。改行区切りの複数の値は、どれか 1 つでも異常なら異常
    # (高速化の処理 (C#) を使用する場合は、同じ定義を渡した FlagRule.IsError で同じ判定を行う)
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
    foreach ($part in $Value.Split([char]10)) {
        $p = $part.Trim()
        if ($p.Length -eq 0) { continue }
        if ($script:ReFlagZero.IsMatch($p)) { continue }
        if ($script:FlagNormalWords -icontains $p) { continue }
        return $true
    }
    return $false
}

function Get-XmlFlagValue {
    # XML 文字列から指定タグ (<ErrorFlag> / <CA_ERRORFLG>) の値を取り出す (コメント・他要素 CDATA・PI は飛ばす。複数回現れる場合は改行区切り)
    param([string]$Xml, [regex]$Regex, [string]$TagNeedle)
    if ($TagNeedle.Length -eq 0 -or $Xml.IndexOf($TagNeedle, $script:TraceCmp) -lt 0) { return '' }
    $found = $Regex.Matches($Xml)      # (自動変数 $Matches と同じ名前にしない)
    if ($found.Count -eq 0) { return '' }
    $count = 0; $first = ''; $sb = $null
    for ($i = 0; $i -lt $found.Count; $i++) {
        $m = $found[$i]
        if (-not $m.Groups['fn'].Success) { continue }
        if ($m.Groups['cd'].Success) { $v = $m.Groups['cd'].Value.Trim() }
        else { $v = [System.Net.WebUtility]::HtmlDecode($m.Groups['v'].Value).Trim() }
        if ($count -eq 0) { $first = $v }
        else {
            if ($null -eq $sb) { $sb = [System.Text.StringBuilder]::new($first) }
            [void]$sb.Append("`n").Append($v)
        }
        $count++
    }
    if ($count -eq 0) { return '' }
    if ($count -eq 1) { return $first }
    return $sb.ToString()
}

function Get-XmlFlagFast {
    # Raw モード高速経路: <! / <? / " / ' を含まず、一致した実タグの開始・終了数 (2 * K) と
    # FlagNeedle の総出現数が一致し、値に '&' を含まない場合のみ XmlTextReader を省略する (不一致時は $null)
    param([string]$Xml, [regex]$Regex, [string]$TagNeedle)
    $ord = [System.StringComparison]::Ordinal
    if ($Xml.IndexOf('<!', $ord) -ge 0 -or $Xml.IndexOf('<?', $ord) -ge 0 -or $Xml.IndexOf([char]'"') -ge 0 -or $Xml.IndexOf([char]"'") -ge 0) {
        return $null
    }
    $found = $Regex.Matches($Xml)
    $count = 0; $first = ''; $sb = $null
    for ($i = 0; $i -lt $found.Count; $i++) {
        $m = $found[$i]
        if (-not $m.Groups['fn'].Success) { return $null }
        $rawV = $m.Groups['v'].Value
        if ($rawV.IndexOf([char]'&') -ge 0) { return $null }
        $v = $rawV.Trim()
        if ($count -eq 0) { $first = $v }
        else {
            if ($null -eq $sb) { $sb = [System.Text.StringBuilder]::new($first) }
            [void]$sb.Append("`n").Append($v)
        }
        $count++
    }
    if ($count -eq 0) { return $null }
    $occ = 0; $pos = 0; $nLen = $TagNeedle.Length
    while (($idx = $Xml.IndexOf($TagNeedle, $pos, $script:TraceCmp)) -ge 0) {
        $occ++
        $pos = $idx + $nLen
        if ($occ -gt ($count * 2)) { return $null }
    }
    if ($occ -ne ($count * 2)) { return $null }
    if ($count -eq 1) { return $first }
    return $sb.ToString()
}

function Register-XmlRowColumns {
    # XML 展開項目をシート列の辞書に登録し、行ごとの疎配列 (列位置・値・使用数・上限超過分) を返す
    # (高速化の処理 (C#) を使用する場合は XmlRows.RegisterColumns で同じ処理を行う)
    param([string[]]$Names, [string[]]$Values, $ColIndex, $ColNames, $ColWidth, [int]$MaxCols)
    $n = $Names.Length
    $idx = [int[]]::new($n)
    $vals = [string[]]::new($n)
    $used = 0
    $overSb = $null
    $utf8 = [System.Text.Encoding]::UTF8
    for ($i = 0; $i -lt $n; $i++) {
        $nm = $Names[$i]
        $v = $Values[$i]
        $ci = 0
        if (-not $ColIndex.TryGetValue($nm, [ref]$ci)) {
            if ($ColNames.Count -ge $MaxCols) {
                # 列数の上限を超えた項目は「その他の項目」列にまとめる
                if ($null -eq $overSb) { $overSb = [System.Text.StringBuilder]::new() }
                if ($overSb.Length -lt 8000) {
                    if ($overSb.Length -gt 0) { [void]$overSb.Append("`n") }
                    [void]$overSb.Append($nm).Append('=').Append($v)
                }
                continue
            }
            $ci = $ColNames.Count
            $ColIndex.Add($nm, $ci)
            $ColNames.Add($nm)
            $ColWidth.Add(0)
        }
        $idx[$used] = $ci
        $vals[$used] = $v
        $used++
        # 列幅の目安 (全角文字は 2 文字分として数える)
        if ($ColWidth[$ci] -lt 60) {
            $wv = 40
            if ($v.Length -gt 60) { $wv = 60 }
            elseif ($v.IndexOf([char]10) -lt 0) { $wv = [int](($v.Length + $utf8.GetByteCount($v)) / 2) }
            if ($wv -gt $ColWidth[$ci]) { $ColWidth[$ci] = $wv }
        }
    }
    $over = ''
    if ($null -ne $overSb -and $overSb.Length -gt 0) { $over = $overSb.ToString() }
    return , @($idx, $vals, $used, $over)
}

function Get-FlagValueKey {
    # <ErrorFlag> / <CA_ERRORFLG> の値の内部集計キー (表示文字列と衝突しない形式: N=値なし / S:<単一値> / M:<値1>\n<値2>...)
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return 'N' }
    if ($Value.IndexOf([char]10) -lt 0) { return ('S:' + $Value.Trim()) }       # 値が 1 つの場合 (ほとんどの行)
    $parts = [System.Collections.Generic.List[string]]::new()
    foreach ($p in $Value.Split([char]10)) { $t = $p.Trim(); if ($t.Length -gt 0) { $parts.Add($t) } }
    if ($parts.Count -eq 0) { return 'N' }
    if ($parts.Count -eq 1) { return ('S:' + $parts[0]) }
    return ('M:' + ($parts.ToArray() -join "`n"))
}

function Add-FlagHourCount {
    # 一覧の概要シート用: 1 時間ごと (Ticks = 0 は時刻不明) × フラグの値ごとの件数を数える (一覧の出力上限に関係なく全件)
    param($Hours, $Values, [long]$Ticks, [string]$FlagVal)
    $key = Get-FlagValueKey $FlagVal
    $hk = [long]0
    if ($Ticks -gt 0) { $hk = $Ticks - ($Ticks % $script:HourTicks) }
    $m = $null
    if (-not $Hours.TryGetValue($hk, [ref]$m)) {
        $m = [System.Collections.Generic.Dictionary[string,long]]::new([System.StringComparer]::Ordinal)
        $Hours.Add($hk, $m)
    }
    $c = [long]0
    [void]$m.TryGetValue($key, [ref]$c)
    $m[$key] = $c + 1
    $c = [long]0
    [void]$Values.TryGetValue($key, [ref]$c)
    $Values[$key] = $c + 1
}

function Add-AccessRow {
    # accesslog の 1 件 (CA_ERRORFLG + XML を展開した「項目名 → 値」) を集計・一覧に登録する (Ticks = 0 は時刻不明)
    # 項目名は初めて出現した順にシートの列として割り当てる
    param($File, [long]$Ticks, [int]$LineNo, [string]$Root, [string]$Note, [string]$Other, [string]$Raw, [string]$FlagVal, [string[]]$Names, [string[]]$Values, [int]$HttpStatus)

    $File.AccessRows++
    $script:AccessTotal++
    $fast = $script:Fast
    if ($fast) { $isFlagErr = $script:FastFlagRule.IsError($FlagVal) } else { $isFlagErr = Test-IsFlagError $FlagVal }
    if ($isFlagErr) {
        $File.AccessFlagErr++
        $script:AccessFlagErr++
    }
    if ($HttpStatus -gt 0) {
        $File.HttpKnown++
        if ($HttpStatus -ge 500) { $File.Http5xx++ }
        elseif ($HttpStatus -ge 400) { $File.Http4xx++ }
    }
    if ($fast) { $script:FastXmlRows::AddFlagHourCount($script:AccessFlagHours, $script:AccessFlagValues, $Ticks, $FlagVal, $script:HourTicks, $script:FlagNoValue) }
    else { Add-FlagHourCount $script:AccessFlagHours $script:AccessFlagValues $Ticks $FlagVal }
    # 一覧シートには CA_ERRORFLG が正常値以外 (異常) の行だけを出力する (件数・時間帯別の分布・HTTP 応答は上で全件を数えている)
    if (-not $isFlagErr) { return }
    if ($script:AccessRows.Count -ge $script:MaxAccessRows) { return }
    $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()

    if ($fast) { $packed = $script:FastXmlRows::RegisterColumns($Names, $Values, $script:AccessColIndex, $script:AccessColNames, $script:AccessColWidth, $script:MaxAccessCols) }
    else { $packed = Register-XmlRowColumns $Names $Values $script:AccessColIndex $script:AccessColNames $script:AccessColWidth $script:MaxAccessCols }
    $over = [string]$packed[3]
    if ($over.Length -gt 0) { $script:AccessHasOver = $true }
    if ($Note.Length -gt 0) { $script:AccessHasNote = $true }
    $flagStyle = $script:S_CENTER
    if ($isFlagErr) { $flagStyle = $script:S_FLAG_ALERT }
    elseif ($FlagVal.Length -gt 0) { $flagStyle = $script:S_FLAG_NORM }

    $time = $null
    if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
    # 0 時刻 / 1 コンテナ / 2 サービス / 3 ファイル / 4 行番号 / 5 ルート要素 / 6 XML 以外 / 7 XML 全文 / 8 備考 / 9 その他の項目 /
    # 10 CA_ERRORFLG / 11 CA_ERRORFLG のスタイル / 12 列位置 (int[]) / 13 値 (string[]) / 14 項目数
    $script:AccessRows.Add(@($time, $File.Container, $File.Service, $File.RelPath, $LineNo, $Root, $Other, $Raw, $Note, $over, $FlagVal, $flagStyle, $packed[0], $packed[1], $packed[2]))
    $script:CalAccessKeep += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
}

function Add-TraceXmlRow {
    # アプリケーションログの tracelog に含まれる XML (CA Dump!! 等) の 1 件を集計・一覧に登録する (Ticks = 0 は時刻不明)
    param($File, [long]$Ticks, [int]$LineNo, [string]$Root, [string]$Note, [string]$Other, [string]$Raw, [string]$FlagVal, [string[]]$Names, [string[]]$Values)

    $File.TraceXmlRows++
    $script:TraceXmlTotal++
    $fast = $script:Fast
    if ($fast) { $isFlagErr = $script:FastFlagRule.IsError($FlagVal) } else { $isFlagErr = Test-IsFlagError $FlagVal }
    if ($isFlagErr) {
        $File.TraceXmlFlagErr++
        $script:TraceXmlFlagErr++
    }
    if ($fast) { $script:FastXmlRows::AddFlagHourCount($script:TraceXmlFlagHours, $script:TraceXmlFlagValues, $Ticks, $FlagVal, $script:HourTicks, $script:FlagNoValue) }
    else { Add-FlagHourCount $script:TraceXmlFlagHours $script:TraceXmlFlagValues $Ticks $FlagVal }
    # 一覧シートには ErrorFlag が正常値以外 (異常) の行だけを出力する (件数・時間帯別の分布は上で全件を数えている)
    if (-not $isFlagErr) { return }
    if ($script:TraceXmlRows.Count -ge $script:MaxTraceXmlRows) { return }
    $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()

    if ($fast) { $packed = $script:FastXmlRows::RegisterColumns($Names, $Values, $script:TraceXmlColIndex, $script:TraceXmlColNames, $script:TraceXmlColWidth, $script:MaxTraceXmlCols) }
    else { $packed = Register-XmlRowColumns $Names $Values $script:TraceXmlColIndex $script:TraceXmlColNames $script:TraceXmlColWidth $script:MaxTraceXmlCols }
    $over = [string]$packed[3]
    if ($over.Length -gt 0) { $script:TraceXmlHasOver = $true }
    if ($Note.Length -gt 0) { $script:TraceXmlHasNote = $true }
    $flagStyle = $script:S_FLAG_NORM
    if ($isFlagErr) { $flagStyle = $script:S_FLAG_ALERT }
    $ipText = '-'
    if ($File.TaskIp.Length -gt 0) { $ipText = $File.TaskIp }

    $time = $null
    if ($Ticks -gt 0) { $time = [datetime]::new($Ticks) }
    # 0 時刻 / 1 コンテナ / 2 サービス / 3 IP アドレス / 4 ファイル / 5 行番号 / 6 ルート要素 / 7 XML 以外 / 8 XML 全文 / 9 備考 / 10 その他の項目 /
    # 11 ErrorFlag / 12 ErrorFlag のスタイル / 13 列位置 (int[]) / 14 値 (string[]) / 15 項目数
    $script:TraceXmlRows.Add(@($time, $File.Container, $File.Service, $ipText, $File.RelPath, $LineNo, $Root, $Other, $Raw, $Note, $over, $FlagVal, $flagStyle, $packed[0], $packed[1], $packed[2]))
    $script:CalTraceKeep += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
}

function Add-MwAccessAgg {
    # MW アクセスログ (access_log) の集約レコード (区分 × 時間帯 × コンテナ × サービス × タスク × 送信元IP × ステータス) を集計に登録する
    param($File, [int]$Cat, [long]$HourTicks, [string]$Ip, [string]$Status, [int]$Count, [long]$FirstTicks, [long]$LastTicks, [int]$ElbCount = 0)
    $script:MwAccessTotal += $Count
    $script:MwAccessCatTotals[$Cat] += $Count
    $File.MwAccessCounts[$Cat] += $Count
    $key = $File.Container + "`n" + $File.Service + "`n" + $File.TaskKey + "`n" + $Cat + "`n" + $HourTicks + "`n" + $Ip + "`n" + $Status
    $rec = $null
    if ($script:MwAccessAgg.TryGetValue($key, [ref]$rec)) {
        $rec.Count += $Count
        $rec.ElbCount += $ElbCount
        if ($FirstTicks -gt 0 -and ($rec.First -le 0 -or $FirstTicks -lt $rec.First)) { $rec.First = $FirstTicks }
        if ($LastTicks -gt $rec.Last) { $rec.Last = $LastTicks }
    }
    else {
        $script:MwAccessAgg.Add($key, [pscustomobject]@{
                Container = $File.Container; Service = $File.Service; Task = $File.TaskKey
                Cat = $Cat; Hour = $HourTicks; Ip = $Ip; Status = $Status
                Count = [long]$Count; ElbCount = [long]$ElbCount; First = $FirstTicks; Last = $LastTicks
            })
    }
}

function Get-HttpSummaryValues {
    param($Files)
    $total = 0L; $known = 0L; $clientErrors = 0L; $serverErrors = 0L
    foreach ($f in $Files) {
        $total += $f.AccessRows; $known += $f.HttpKnown
        $clientErrors += $f.Http4xx; $serverErrors += $f.Http5xx
    }
    $rate = $null
    if ($known -gt 0) { $rate = 100.0 * ($clientErrors + $serverErrors) / $known }
    return , @($total, $known, $clientErrors, $serverErrors, ($total - $known), $rate)
}

function Write-HttpStatusTable {
    # アプリケーションの accesslog (XML) の HTTP 応答状況の表 (コンテナ × ECS サービスごとと合計。A～H 列) を Row 行目から書き、最後に書いた行を返す。
    # サマリー (基本レポート) と accesslog概要シートで共用する (どちらも Get-HttpSummaryValues の値のため、両方に出しても数値は一致する)
    param($Sheet, [int]$Row, [object[]]$Files, $Merges)
    $r = $Row
    Write-XlsxRow $Sheet $r @('■ アプリケーションの accesslog (XML) の HTTP 応答状況', $null, $null, $null, $null, $null, $null, $null) (@($script:S_SECTION) * 8) 22
    $r++
    Write-XlsxRow $Sheet $r @('コンテナ', 'ECS サービス', 'XML 件数', 'HTTP 判定数', '4xx 件数', '5xx 件数', '判定不能', '4xx + 5xx (%)') (@($script:S_HEADER) * 8) 24
    foreach ($group in ($Files | Group-Object Container, Service)) {
        $values = @($group.Group[0].Container, $group.Group[0].Service) + (Get-HttpSummaryValues $group.Group)
        $r++
        Write-XlsxRow $Sheet $r $values @($script:S_TEXT, $script:S_TEXT, $script:S_INT, $script:S_INT, $script:S_INT, $script:S_INT, $script:S_INT, $script:S_DEC2)
    }
    $r++
    $values = @('HTTP 合計', $null) + (Get-HttpSummaryValues $Files)
    Write-XlsxRow $Sheet $r $values @($script:S_LABEL, $script:S_LABEL, $script:S_INT_LABEL, $script:S_INT_LABEL, $script:S_INT_LABEL, $script:S_INT_LABEL, $script:S_INT_LABEL, $script:S_DEC2)
    $Merges.Add(('A{0}:B{0}' -f $r))
    $r++
    Write-XlsxRow $Sheet $r @('4xx + 5xx (%) は HTTP 判定数を分母とします。判定数が 0 の場合は空欄です。明細の出力上限を超えた XML も集計します。') @($script:S_NOTE)
    return $r
}

function Get-TimeSortedRows {
    # 行データ (先頭要素が DateTime、時刻不明は $null) を時刻順に並べ替える。
    # 同時刻の行は登録順 (ファイル順・行番号順) を保ち、時刻不明の行は末尾に置く
    # TieIndex: 同時刻の行の並び順に使う番号 (long) の位置。指定時は登録順ではなくこの番号順にする (-1 は登録順)
    param($List, [int]$TieIndex = -1)
    $n = $List.Count
    if ($n -lt 2) {
        $single = [object[]]::new($n)
        if ($n -eq 1) { $single[0] = $List[0] }
        return , $single
    }
    if ($script:Fast) {
        # (高速化の処理 (C#)。結果は以下の処理と同じ。想定外の値がある場合は $null が返るため、以下の処理で並べ替える)
        $fastSorted = $script:FastRows::TimeSorted($List, $TieIndex)
        if ($null -ne $fastSorted) { return , $fastSorted }
    }
    $items = $List.ToArray()
    $keys = [long[]]::new($n)
    $order = [int[]]::new($n)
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
        if (($j - $i) -gt 1) {
            if ($TieIndex -ge 0) {
                # 同時刻の行を、指定の番号順 (1 行マージ後の一覧: ファイル順 × 2^32 + 先頭の行番号。重複しない) に並べる
                $m = $j - $i
                $tie = [long[]]::new($m)
                $sub = [int[]]::new($m)
                for ($x = 0; $x -lt $m; $x++) {
                    $sub[$x] = $order[$i + $x]
                    $tie[$x] = [long]$items[$sub[$x]][$TieIndex]
                }
                [Array]::Sort($tie, $sub)
                [Array]::Copy($sub, 0, $order, $i, $m)
            }
            else {
                [Array]::Sort($order, $i, $j - $i)
            }
        }
        $i = $j
    }
    $sorted = [object[]]::new($n)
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
    if ($null -eq $Format.Regex) { return $false }  # 汎用 / JSON に固有のヘッダーはない。形式が変わったら新しい判定を採用する。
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
#   レコード: 1 = エラー/警告 (… 終了行番号, スレッド, 字下げ), 2 = SQL (SQL 文, 実値を埋め込む前の SQL 文, パラメーターの置換の状態),
#             3 = 検索一致行, 4 = tracelog 抽出行, 5 = accesslog (XML を展開した 1 件),
#             6 = GC イベント, 7 = JVM の設定 (GC ログ), 8 = 安全点の停止 (GC ログ), 10 = 稼働時間だけの GC ログの時刻の基準,
#             11 = tracelog の分ごとのタイムスタンプ付きの行数 (タスク負荷分散),
#             12 = access_log の分ごとのリクエスト数・4xx・5xx・ヘルスチェックと、行に出現する IP アドレス (タスク負荷分散),
#             13 = tracelog の XML 1 件 (ErrorFlag + 展開した項目),
#             14 = MW アクセスログ (access_log) の集約レコード (区分 × 時間帯 × 送信元IP × ステータス),
#             9 = 終端 (行数, 開始時刻, 終了時刻, 備考)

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

function Get-CheckpointSpanPath {
    # 再開用ファイル (000001.ckpt) のタイムスタンプの範囲を保存するファイル (000001.span)
    param([string]$Path)
    return ([IO.Path]::ChangeExtension($Path, '.span'))
}

function Write-CheckpointSpan {
    # 再開用ファイルのタイムスタンプの最初・最後 (Ticks) を保存する (対象期間を集計の前に決めるため)
    param([string]$Path, [long]$First, [long]$Last)
    [IO.File]::WriteAllText((Get-CheckpointSpanPath $Path), ('{0} {1}' -f $First, $Last), $script:Utf8NoBom)
}

function Read-CheckpointSpan {
    # 保存したタイムスタンプの範囲 @(最初, 最後) (ない・読めない場合は $null)
    param([string]$Path)
    $p = Get-CheckpointSpanPath $Path
    if (-not [IO.File]::Exists($p)) { return $null }
    try {
        $parts = [IO.File]::ReadAllText($p, $script:Utf8NoBom).Trim().Split(' ')
        return @([long]$parts[0], [long]$parts[1])
    }
    catch { return $null }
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
    # EndLine: エントリの最終行の行番号 / Thread: スレッド名 / Indent: メッセージの行頭の字下げ (いずれも MW エラーの 1 行マージに使う)
    param([datetime]$Time, [string]$Level, [string]$Class, [int]$LineNo, [string]$Logger, [string]$Message, [string]$ContText, [int]$EndLine, [string]$Thread, [string]$Indent)
    if ($Class -eq 'ERROR') {
        if ($Message.Length -gt 8000) { $Message = $Message.Substring(0, 8000) + ' …(省略)' }
    }
    if ($ContText.Length -gt 16000) { $ContText = $ContText.Substring(0, 16000) + "`n" + '…(省略)' }
    if ($Thread.Length -gt 200) { $Thread = $Thread.Substring(0, 200) }
    $w = $script:Ckpt
    $w.Write([byte]1)
    $w.Write([long]$Time.Ticks)
    $w.Write([string]$Level)
    $w.Write([string]$Class)
    $w.Write([int]$LineNo)
    $w.Write([string]$Logger)
    $w.Write([string]$Message)
    $w.Write([string]$ContText)
    $w.Write([int]$EndLine)
    $w.Write([string]$Thread)
    $w.Write([string]$Indent)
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

function Write-TraceRecord {
    # tracelog の抽出対象行 ($TraceRequired を含む行) のうち、$TraceKeywords のいずれかを含む行を記録する
    param([string]$Line, [int]$LineNo, [long]$Ticks, [bool]$KeepText = $true)

    # 含む文字列の番号をカンマ区切りで並べる ("0" / "1" / "0,1")
    $idx = $null
    $kws = $script:TraceKeywords
    for ($k = 0; $k -lt $kws.Length; $k++) {
        if ($Line.IndexOf($kws[$k], $script:TraceCmp) -ge 0) {
            if ($null -eq $idx) { $idx = [string]$k } else { $idx = $idx + ',' + $k }
        }
    }
    if ($null -eq $idx) { return }

    $storeLine = ''
    if ($KeepText) {
        $storeLine = $Line
        if ($storeLine.Length -gt $script:MaxCellChars) { $storeLine = $storeLine.Substring(0, $script:MaxCellChars) + ' …(省略)' }
    }
    $w = $script:Ckpt
    $w.Write([byte]4)
    $w.Write([long]$Ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$idx)
    $w.Write([string]$storeLine)
    $script:CkTrace++
}

# accesslog の XML 解析用の作業領域 (1 件ごとに使い回す)
$script:AxIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
$script:AxNames = New-Object System.Collections.Generic.List[string]
$script:AxValues = New-Object System.Collections.Generic.List[string]
$script:AxLvPath = New-Object System.Collections.Generic.List[string]        # 階層ごと: 要素のパス
$script:AxLvChild = New-Object System.Collections.Generic.List[bool]         # 階層ごと: 子要素を持つか
$script:AxLvText = New-Object System.Collections.Generic.List[string]        # 階層ごと: 要素のテキスト
$script:AxLvFlag = New-Object System.Collections.Generic.List[bool]          # 階層ごと: フラグ要素か
$script:XnElement = [System.Xml.XmlNodeType]::Element
$script:XnEndElement = [System.Xml.XmlNodeType]::EndElement
$script:XnText = [System.Xml.XmlNodeType]::Text
$script:XnCData = [System.Xml.XmlNodeType]::CDATA
$script:XnEntityRef = [System.Xml.XmlNodeType]::EntityReference

function Add-AxPair {
    # XML の簡易抽出時に 1 件へ「項目名 → 値」を追加する (同じ項目名が複数回現れた場合は改行でつなぐ)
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

function Convert-LogXmlRecord {
    # ログの 1 件 (タイムスタンプ行 + 継続行) から XML を取り出す共通処理。
    # Expand = $true の場合は要素・属性を「項目名 → 値」($script:AxNames / $script:AxValues) に展開する。
    # Expand = $false の場合は XML の展開を省き、指定タグ (ErrorFlag / CA_ERRORFLG) のみ抽出する。
    # XML を含まない場合は $null を返す。
    param([string]$Text, [bool]$Expand, [bool]$CheckHttpStatus, [regex]$FlagRegex, [string]$FlagNeedle)

    $lt = $Text.IndexOf([char]'<')
    if ($lt -lt 0) { return $null }
    $sm = $script:ReXmlTagStart.Match($Text, $lt)
    if (-not $sm.Success) { return $null }
    $end = $Text.LastIndexOf([char]'>')
    if ($end -le $sm.Index) { return $null }
    $xml = $Text.Substring($sm.Index, $end - $sm.Index + 1)
    if (-not $script:ReXmlHasClose.IsMatch($xml)) { return $null }

    $ord = [System.StringComparison]::Ordinal
    $ordIc = [System.StringComparison]::OrdinalIgnoreCase
    # XML 以外の部分 (先頭のタイムスタンプは除く。タイムスタンプ直後のカンマ区切りも整形する)
    $head = $Text.Substring(0, $sm.Index)
    $hm = $script:ReTs.Match($head)
    if ($hm.Success) {
        if ($hm.Groups['plv'].Success) { $head = $hm.Groups['plv'].Value + ' ' + $head.Substring($hm.Length) }
        else { $head = $head.Substring($hm.Length) }
    }
    if ($head.IndexOf([char]10) -ge 0 -or $head.IndexOf([char]13) -ge 0 -or $head.IndexOf([char]9) -ge 0 -or $head.IndexOf('  ', $ord) -ge 0) {
        $other = $script:ReWs.Replace($head, ' ').Trim()
    }
    else { $other = $head.Trim() }
    if ($other.Length -gt 0 -and ($other[0] -eq ',' -or $other[$other.Length - 1] -eq ',')) {
        $other = $other.Trim([char]',').Trim()
    }
    if (($end + 1) -lt $Text.Length) {
        $tailRaw = $Text.Substring($end + 1)
        if ($tailRaw.IndexOf([char]10) -ge 0 -or $tailRaw.IndexOf([char]13) -ge 0 -or $tailRaw.IndexOf([char]9) -ge 0 -or $tailRaw.IndexOf('  ', $ord) -ge 0) {
            $tail = $script:ReWs.Replace($tailRaw, ' ').Trim()
        }
        else { $tail = $tailRaw.Trim() }
        if ($tail.Length -gt 0) { $other = ($other + ' [XML] ' + $tail).Trim() }
    }
    if ($other.Length -gt 2000) { $other = $other.Substring(0, 2000) + ' …(省略)' }

    $hasFlagNeedle = ($FlagNeedle.Length -gt 0 -and $xml.IndexOf($FlagNeedle, $ordIc) -ge 0)
    $flagVal = ''
    $axIndex = $script:AxIndex; $axNames = $script:AxNames; $axValues = $script:AxValues
    $axIndex.Clear(); $axNames.Clear(); $axValues.Clear()
    $axHttpStatus = 0
    $note = ''
    $topName = ''
    $topCount = 0

    $needParse = $Expand -or ($CheckHttpStatus -and $xml.IndexOf('status', $ordIc) -ge 0 -and $script:ReAccessStatusQuick.IsMatch($xml))
    if (-not $needParse -and $hasFlagNeedle) {
        $fastFlag = Get-XmlFlagFast $xml $FlagRegex $FlagNeedle
        if ($null -ne $fastFlag) { $flagVal = $fastFlag }
        else { $needParse = $true }
    }
    if ($needParse) {
        $maxPairs = $script:MaxAccessPairs
        $reStatus = $script:ReAccessStatus
        $xnEl = $script:XnElement; $xnEnd = $script:XnEndElement; $xnTxt = $script:XnText; $xnCd = $script:XnCData; $xnEnt = $script:XnEntityRef
        $flagCount = 0; $flagFirst = ''; $flagSb = $null
        # XML 宣言・DOCTYPE を除き、仮のルート要素で囲んで解析する (最上位に複数の要素が並んでいても解析できるようにするため)
        $body = $xml
        if ($body.IndexOf('<?', $ord) -ge 0 -or $body.IndexOf('<!', $ord) -ge 0) { $body = $script:ReXmlProlog.Replace($body, '') }
        if ($body.IndexOf([char]'&') -ge 0) { $body = $script:ReXmlBareAmp.Replace($body, '&amp;') }
        $rd = $null
        try {
            $rd = [System.Xml.XmlTextReader]::new([System.IO.TextReader][System.IO.StringReader]::new(('<r>' + $body + '</r>')))
            $rd.Namespaces = $false                                        # 名前空間接頭辞が未定義でも解析する
            $rd.DtdProcessing = [System.Xml.DtdProcessing]::Ignore
            $rd.XmlResolver = $null
            $lvPath = $script:AxLvPath; $lvChild = $script:AxLvChild; $lvText = $script:AxLvText; $lvFlag = $script:AxLvFlag
            $level = -2                                                    # -1 = 仮のルート要素、0 = 最上位の要素
            while ($rd.Read()) {
                $nt = $rd.NodeType
                if ($nt -eq $xnEl) {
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
                    $isFlagEl = $false
                    if ($hasFlagNeedle) {
                        $colon = $name.LastIndexOf([char]':')
                        $local = if ($colon -ge 0) { $name.Substring($colon + 1) } else { $name }
                        $isFlagEl = [string]::Equals($local, $FlagNeedle, $ordIc)
                    }
                    if ($lvPath.Count -le $level) {
                        $lvPath.Add($path); $lvChild.Add($false); $lvText.Add(''); $lvFlag.Add($isFlagEl)
                    }
                    else {
                        $lvPath[$level] = $path; $lvChild[$level] = $false; $lvText[$level] = ''; $lvFlag[$level] = $isFlagEl
                    }
                    $isEmpty = $rd.IsEmptyElement
                    $hasAttr = $false
                    if ($rd.HasAttributes) {
                        while ($rd.MoveToNextAttribute()) {
                            $an = $rd.Name
                            if ($an -ceq 'xmlns' -or $an.StartsWith('xmlns:', $ord)) { continue }
                            $hasAttr = $true
                            $pn = $path + '@' + $an
                            $pv = $rd.Value
                            if ($CheckHttpStatus -and $axHttpStatus -ge 0 -and $pn.IndexOf('status', $ordIc) -ge 0 -and $reStatus.IsMatch($pn)) {
                                $code = $pv.Trim()
                                if ($code.Length -eq 3 -and $code[0] -ge '1' -and $code[0] -le '5' -and $code[1] -ge '0' -and $code[1] -le '9' -and $code[2] -ge '0' -and $code[2] -le '9') {
                                    $num = ([int]$code[0] - 48) * 100 + ([int]$code[1] - 48) * 10 + ([int]$code[2] - 48)
                                    if ($axHttpStatus -gt 0 -and $axHttpStatus -ne $num) { $axHttpStatus = -1 } else { $axHttpStatus = $num }
                                }
                                else { $axHttpStatus = -1 }
                            }
                            if ($Expand) {
                                if ($pv.Length -gt 8000) { $pv = $pv.Substring(0, 8000) + ' …(省略)' }
                                $pi = 0
                                if ($axIndex.TryGetValue($pn, [ref]$pi)) {
                                    if ($axValues[$pi].Length -lt 16000) { $axValues[$pi] = $axValues[$pi] + "`n" + $pv }
                                }
                                elseif ($axNames.Count -lt $maxPairs) {
                                    $axIndex.Add($pn, $axNames.Count); $axNames.Add($pn); $axValues.Add($pv)
                                }
                            }
                        }
                        [void]$rd.MoveToElement()
                    }
                    if ($isEmpty) {
                        # 空要素 (<a/>): 属性がなければ空の値として記録する
                        if (-not $hasAttr) {
                            if ($CheckHttpStatus -and $axHttpStatus -ge 0 -and $path.IndexOf('status', $ordIc) -ge 0 -and $reStatus.IsMatch($path)) { $axHttpStatus = -1 }
                            if ($Expand) {
                                $pi = 0
                                if ($axIndex.TryGetValue($path, [ref]$pi)) {
                                    if ($axValues[$pi].Length -lt 16000) { $axValues[$pi] = $axValues[$pi] + "`n" }
                                }
                                elseif ($axNames.Count -lt $maxPairs) {
                                    $axIndex.Add($path, $axNames.Count); $axNames.Add($path); $axValues.Add('')
                                }
                            }
                        }
                        $level--
                    }
                }
                elseif ($nt -eq $xnTxt -or $nt -eq $xnCd) {
                    if ($level -ge 0) {
                        if ($lvText[$level].Length -eq 0) { $lvText[$level] = $rd.Value }
                        else { $lvText[$level] = $lvText[$level] + $rd.Value }
                    }
                }
                elseif ($nt -eq $xnEnt) {
                    if ($level -ge 0 -and $lvFlag[$level]) {
                        $dec = [System.Net.WebUtility]::HtmlDecode('&' + $rd.Name + ';')
                        if ($lvText[$level].Length -eq 0) { $lvText[$level] = $dec }
                        else { $lvText[$level] = $lvText[$level] + $dec }
                    }
                }
                elseif ($nt -eq $xnEnd) {
                    if ($level -ge 0) {
                        $tx = $lvText[$level]
                        if ($tx.Length -gt 0) { $tx = $tx.Trim() }
                        # 子要素を持たない要素は値として記録する。子要素を持つ要素は、テキストがある場合のみ記録する
                        if (-not $lvChild[$level] -or $tx.Length -gt 0) {
                            if ($lvFlag[$level]) {
                                if ($flagCount -eq 0) { $flagFirst = $tx }
                                else {
                                    if ($null -eq $flagSb) { $flagSb = [System.Text.StringBuilder]::new($flagFirst) }
                                    [void]$flagSb.Append("`n").Append($tx)
                                }
                                $flagCount++
                            }
                            $pn = $lvPath[$level]
                            if ($CheckHttpStatus -and $axHttpStatus -ge 0 -and $pn.IndexOf('status', $ordIc) -ge 0 -and $reStatus.IsMatch($pn)) {
                                if ($tx.Length -eq 3 -and $tx[0] -ge '1' -and $tx[0] -le '5' -and $tx[1] -ge '0' -and $tx[1] -le '9' -and $tx[2] -ge '0' -and $tx[2] -le '9') {
                                    $num = ([int]$tx[0] - 48) * 100 + ([int]$tx[1] - 48) * 10 + ([int]$tx[2] - 48)
                                    if ($axHttpStatus -gt 0 -and $axHttpStatus -ne $num) { $axHttpStatus = -1 } else { $axHttpStatus = $num }
                                }
                                else { $axHttpStatus = -1 }
                            }
                            if ($Expand) {
                                if ($tx.Length -gt 8000) { $tx = $tx.Substring(0, 8000) + ' …(省略)' }
                                $pi = 0
                                if ($axIndex.TryGetValue($pn, [ref]$pi)) {
                                    if ($axValues[$pi].Length -lt 16000) { $axValues[$pi] = $axValues[$pi] + "`n" + $tx }
                                }
                                elseif ($axNames.Count -lt $maxPairs) {
                                    $axIndex.Add($pn, $axNames.Count); $axNames.Add($pn); $axValues.Add($tx)
                                }
                            }
                        }
                    }
                    $level--
                }
            }
            if ($flagCount -eq 1) { $flagVal = $flagFirst }
            elseif ($flagCount -gt 1) { $flagVal = $flagSb.ToString() }
        }
        catch {
            # XML として解析できない場合 (閉じタグの不足・途中で切れた XML など) は、コメント・CDATA・PI を除いて簡易抽出する
            $axIndex.Clear(); $axNames.Clear(); $axValues.Clear()
            $axHttpStatus = -1
            $topName = ''
            $topCount = 0
            $flagVal = ''
            if ($hasFlagNeedle) { $flagVal = Get-XmlFlagValue $xml $FlagRegex $FlagNeedle }
            if ($Expand) {
                $note = $script:XmlFallbackNote + (Get-Truncated $_.Exception.GetBaseException().Message 200)
                foreach ($lm in $script:ReXmlLeaf.Matches($xml)) {
                    Add-AxPair $lm.Groups['n'].Value ([System.Net.WebUtility]::HtmlDecode($lm.Groups['v'].Value).Trim())
                }
            }
        }
        finally {
            if ($null -ne $rd) { $rd.Close() }
        }
    }

    # 最上位の要素が 1 つで子要素を持つ場合は、その要素名をルート要素とし、項目名から省く
    $root = ''
    if ($Expand -and $topCount -eq 1) {
        $p1 = $topName + '/'
        $p2 = $topName + '@'
        $hasChild = $false
        foreach ($nm in $axNames) {
            if ($nm.StartsWith($p1, $ord)) { $hasChild = $true; break }
        }
        if ($hasChild) {
            $root = $topName
            for ($i = 0; $i -lt $axNames.Count; $i++) {
                $nm = $axNames[$i]
                if ($nm.StartsWith($p1, $ord)) { $axNames[$i] = $nm.Substring($p1.Length) }
                elseif ($nm.StartsWith($p2, $ord)) { $axNames[$i] = $nm.Substring($topName.Length) }
                elseif ($nm -ceq $topName) { $axNames[$i] = $script:AccessTextName }
            }
        }
    }

    # 専用列 ($FlagNeedle: ErrorFlag / CA_ERRORFLG) と完全に同名の列は重複させない (階層付きはそのまま残し強調する)
    if ($Expand -and $FlagNeedle.Length -gt 0 -and $axNames.Count -gt 0) {
        for ($i = $axNames.Count - 1; $i -ge 0; $i--) {
            if ($axNames[$i] -ieq $FlagNeedle) {
                $axNames.RemoveAt($i)
                $axValues.RemoveAt($i)
            }
        }
    }

    $raw = $xml
    if ($raw.IndexOf([char]10) -ge 0 -or $raw.IndexOf([char]13) -ge 0 -or $raw.IndexOf([char]9) -ge 0 -or $raw.IndexOf('  ', $ord) -ge 0) {
        $raw = $script:ReWs.Replace($raw, ' ')
    }
    if ($raw.Length -gt $script:MaxCellChars) { $raw = $raw.Substring(0, $script:MaxCellChars) + ' …(省略)' }

    $status = 0
    if ($CheckHttpStatus -and $topCount -eq 1 -and $axHttpStatus -gt 0) { $status = $axHttpStatus }
    return [pscustomobject]@{
        Root = $root; Note = $note; Other = $other; Raw = $raw; Flag = $flagVal; HttpStatus = $status
    }
}

function Write-AccessRecord {
    # accesslog の 1 件 (タイムスタンプ行 + 継続行) から XML を取り出して記録する (CA_ERRORFLG は常に抽出)
    # (高速化の処理 (C#) を使用する場合は、解析ループから XmlEntryReader が同じ取り出し・展開と、同じ形式の記録を行う)
    param([string]$Text, [int]$LineNo, [long]$Ticks)

    $rec = Convert-LogXmlRecord $Text $script:AccessXmlExpand $true $script:ReXmlCaErrorFlg $script:AccessFlagTag
    if ($null -eq $rec) { return }
    $axNames = $script:AxNames; $axValues = $script:AxValues
    $w = $script:Ckpt
    $w.Write([byte]5)
    $w.Write([long]$Ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$rec.Root)
    $w.Write([string]$rec.Note)
    $w.Write([string]$rec.Other)
    $w.Write([string]$rec.Raw)
    $w.Write([string]$rec.Flag)
    $w.Write([int]$axNames.Count)
    for ($i = 0; $i -lt $axNames.Count; $i++) {
        $w.Write([string]$axNames[$i])
        $w.Write([string]$axValues[$i])
    }
    $w.Write([uint16]$rec.HttpStatus)
    $script:CkAccess++
}

function Write-TraceXmlRecord {
    # アプリケーションログの tracelog の 1 件 (CA Dump!! 等) から XML を取り出して記録する (ErrorFlag は常に抽出)
    # (高速化の処理 (C#) を使用する場合は、解析ループから XmlEntryReader が同じ取り出し・展開と、同じ形式の記録を行う)
    param([string]$Text, [int]$LineNo, [long]$Ticks)

    $rec = Convert-LogXmlRecord $Text $script:TraceXmlExpand $false $script:ReXmlErrorFlag $script:TraceXmlFlagTag
    if ($null -eq $rec) { return }
    $axNames = $script:AxNames; $axValues = $script:AxValues
    $w = $script:Ckpt
    $w.Write([byte]13)
    $w.Write([long]$Ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$rec.Root)
    $w.Write([string]$rec.Note)
    $w.Write([string]$rec.Other)
    $w.Write([string]$rec.Raw)
    $w.Write([string]$rec.Flag)
    $w.Write([int]$axNames.Count)
    for ($i = 0; $i -lt $axNames.Count; $i++) {
        $w.Write([string]$axNames[$i])
        $w.Write([string]$axValues[$i])
    }
    $script:CkTraceXml++
}

function Update-MwAccessFileAgg {
    # 1 行を (区分 × 1 時間 × 送信元IP × ステータス) に足す。同じ時間帯の分ごとの件数も残す。
    # 対象期間はファイルを読み終えたあとで決まるため、時間帯の合計だけだと開始時刻より前の分を外せない。
    # 配列: [0]件数 [1]初回 [2]最終 [3]ELB件数 [4]分数、以降 5 個ずつ [分番号, 件数, ELB件数, 初回, 最終]
    param($Agg, [string]$Key, [string]$OtherKey, [int]$MaxKeys, [long]$Ticks, [int]$MinIdx, [long]$ElbAdd)
    $arr = $null
    if (-not $Agg.TryGetValue($Key, [ref]$arr)) {
        if ($Agg.Count -ge $MaxKeys) {
            $Key = $OtherKey
            [void]$Agg.TryGetValue($Key, [ref]$arr)
        }
    }
    if ($null -eq $arr) {
        $arr = [long[]]::new(10)
        $arr[0] = 1; $arr[1] = $Ticks; $arr[2] = $Ticks; $arr[3] = $ElbAdd; $arr[4] = 1
        $arr[5] = $MinIdx; $arr[6] = 1; $arr[7] = $ElbAdd; $arr[8] = $Ticks; $arr[9] = $Ticks
        $Agg.Add($Key, $arr)
        return
    }
    $arr[0]++
    if ($Ticks -lt $arr[1]) { $arr[1] = $Ticks }
    if ($Ticks -gt $arr[2]) { $arr[2] = $Ticks }
    $arr[3] += $ElbAdd
    $nMin = [int]$arr[4]
    for ($si = 0; $si -lt $nMin; $si++) {
        $b = 5 + $si * 5
        if ($arr[$b] -ne $MinIdx) { continue }
        $arr[$b + 1]++
        $arr[$b + 2] += $ElbAdd
        if ($Ticks -lt $arr[$b + 3]) { $arr[$b + 3] = $Ticks }
        if ($Ticks -gt $arr[$b + 4]) { $arr[$b + 4] = $Ticks }
        return
    }
    $b = 5 + $nMin * 5
    if ($arr.Length -lt ($b + 5)) {
        $grown = [long[]]::new($b + 5)
        [Array]::Copy($arr, $grown, $arr.Length)
        $arr = $grown
        $Agg[$Key] = $arr
    }
    $arr[$b] = $MinIdx
    $arr[$b + 1] = 1
    $arr[$b + 2] = $ElbAdd
    $arr[$b + 3] = $Ticks
    $arr[$b + 4] = $Ticks
    $arr[4] = $nMin + 1
}

function Write-MwAccessRecord {
    # MW アクセスログ (access_log): 1 ファイル分の (区分 × 時間帯 × 送信元IP × ステータス) 集約を記録する。
    # 時間帯の合計に加え、その時間帯の分ごとの件数を書く (対象期間の開始時刻より前の分を集計時に外すため)
    param($Agg)
    if ($null -eq $Agg -or $Agg.Count -eq 0) { return }
    $w = $script:Ckpt
    $w.Write([byte]14)
    $w.Write([int]$Agg.Count)
    foreach ($p in $Agg.GetEnumerator()) {
        $kp = $p.Key.Split([char]10)
        $v = $p.Value
        $cat = [int]$kp[0]
        $w.Write([byte]$cat)
        $w.Write([long]$kp[1])
        $w.Write([string]$kp[2])
        $w.Write([string]$kp[3])
        $w.Write([int]$v[0])
        $w.Write([long]$v[1])
        $w.Write([long]$v[2])
        if ($cat -eq 1) { $w.Write([int]$v[3]) }
        $nMin = [int]$v[4]
        $w.Write([byte]$nMin)
        for ($si = 0; $si -lt $nMin; $si++) {
            $b = 5 + $si * 5
            $w.Write([byte]$v[$b])
            $w.Write([int]$v[$b + 1])
            if ($cat -eq 1) { $w.Write([int]$v[$b + 2]) }
            $w.Write([long]$v[$b + 3])
            $w.Write([long]$v[$b + 4])
        }
    }
}

function Write-HitRecord {
    # 同じ行に複数の検索語がある場合も、行は一度だけ記録する。
    param([string]$Line, [int]$LineNo, [long]$Ticks)

    $idx = $null
    $words = $script:searchWords
    for ($k = 0; $k -lt $words.Length; $k++) {
        if ($Line.IndexOf($words[$k], $script:searchCmp) -lt 0) { continue }
        if ($null -eq $idx) { $idx = [string]$k } else { $idx = $idx + ',' + $k }
    }
    if ($null -eq $idx) { return }
    if ($Line.Length -gt 8000) { $Line = $Line.Substring(0, 8000) + ' …(省略)' }
    $w = $script:Ckpt
    $w.Write([byte]3)
    $w.Write([long]$Ticks)
    $w.Write([int]$LineNo)
    $w.Write([string]$idx)
    $w.Write([string]$Line)
    $script:CkHit++
}

function Write-TaskLoadRecord {
    # タスク負荷分散: 1 ファイル分の分ごとの件数を記録する
    #   access_log (IsAccess): タイムゾーン, 時刻を認識できない行数, HTTP ステータスを認識できない行数, IP を数えた行数, IP アドレスと出現行数 (多い順に 32 件),
    #                          分ごとの (リクエスト, 4xx, 5xx, ヘルスチェック)
    #   tracelog            : 分ごとのタイムスタンプ付きの行数
    param([bool]$IsAccess, $Minutes, $Ips, $Zones, [int]$Unparsed, [int]$NoStatus, [int]$Sampled)
    $w = $script:Ckpt
    if ($IsAccess) {
        $w.Write([byte]12)
        $zArr = @()
        if ($null -ne $Zones) { $zArr = @($Zones | Where-Object { -not [string]::IsNullOrEmpty($_) }) }
        $w.Write([int]$zArr.Length)
        foreach ($zv in $zArr) { $w.Write([string]$zv) }
        $w.Write([int]$Unparsed)
        $w.Write([int]$NoStatus)
        $w.Write([int]$Sampled)
        $top = @($Ips.GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 32)
        $w.Write([int]$top.Length)
        foreach ($p in $top) {
            $w.Write([string]$p.Key)
            $w.Write([int]$p.Value)
        }
        $w.Write([int]$Minutes.Count)
        foreach ($p in $Minutes.GetEnumerator()) {
            $c = $p.Value
            $w.Write([long]$p.Key)
            $w.Write([int]$c[0]); $w.Write([int]$c[1]); $w.Write([int]$c[2]); $w.Write([int]$c[3])
        }
    }
    else {
        $w.Write([byte]11)
        $w.Write([int]$Minutes.Count)
        foreach ($p in $Minutes.GetEnumerator()) {
            $w.Write([long]$p.Key)
            $w.Write([int]$p.Value[0])
        }
    }
}

function Add-WinOut {
    # 対象期間 (開始時刻 ～ 終了時刻) の外として集計から除いた件数を数える (種類ごと・ファイルごと)
    param($File, [string]$Key, [long]$Count)
    $script:WinOut[$Key] = [long]$script:WinOut[$Key] + $Count
    $File.WinOut += $Count
}

function Read-Checkpoint {
    # 再開用ファイルを読み戻し、集計に反映する
    param($File, [string]$Path)
    $br = Open-CheckpointReader $Path
    $isMw = ($File.Kind -eq 'MW')
    $script:GcFileFirst = -1
    $script:GcFileSpFirst = -1
    # 対象期間 (ログの終了日の 0:00 ～ 終了時刻) の外の記録は集計しない (時刻不明 = Ticks 0 以下の記録は残す)。
    # MW エラーは 1 行マージでまとめたまとまりの先頭行の時刻で判定する (Add-MergeEvent)
    $wOn = $script:WinOn
    $wS = $script:WinStart
    $wE = $script:WinEnd
    $fastXml = $script:Fast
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
        if ($isMw) { Reset-MergeState }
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
                $el = $br.ReadInt32()
                $th = $br.ReadString()
                $ind = $br.ReadString()
                $outWin = ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE))
                if ($isMw -and $cls -eq 'ERROR') {
                    # MW エラー: 1 行マージの判定にかける (期間外の行も判定に使う)。期間内のまとまりの行はマージ前の行として登録し、
                    # まとめた結果を件数・グラフ・マージ後のシートに反映する。先頭行が期間外のまとまりは、行ごとに対象期間外の件数に数える
                    Add-MergeEvent $File ([datetime]::new($ticks)) $lv $ln $el $lg $th $ind $msg $ct $outWin
                    continue
                }
                if ($outWin) {
                    $wk = 'AP|' + $cls
                    if ($isMw) { $wk = 'MW|' + $cls }
                    Add-WinOut $File $wk 1
                    continue
                }
                Add-LogEvent $File ([datetime]::new($ticks)) $lv $cls $ln $lg $msg $ct $null
            }
            elseif ($tag -eq 2) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $sql = $br.ReadString()
                $tpl = $br.ReadString()
                $bind = $br.ReadByte()
                if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'SQL' 1; continue }
                Add-SqlRecord $File ([datetime]::new($ticks)) $ln $sql $tpl $bind
            }
            elseif ($tag -eq 3) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $wi = $br.ReadString()
                $text = $br.ReadString()
                if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'SEARCH' 1; continue }
                Add-SearchHit $File $ticks $ln $wi $text
            }
            elseif ($tag -eq 4) {
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $wi = $br.ReadString()
                $text = $br.ReadString()
                if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'TRACE' 1; continue }
                Add-TraceHit $File $ticks $ln $wi $text
            }
            elseif ($tag -eq 5) {
                $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()
                if ($fastXml) {
                    # 高速化の処理 (C#): 下と同じ形式を読み戻す
                    $xr = $script:FastXml::Read($br, $true)
                    $ticks = $xr.Ticks
                    if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'ACCESS' 1; continue }
                    Add-AccessRow $File $ticks $xr.LineNo $xr.Root $xr.Note $xr.Other $xr.Raw $xr.Flag $xr.Names $xr.Values $xr.HttpStatus
                    $script:CalAccessReplay += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
                    continue
                }
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $axRoot = $br.ReadString()
                $axNote = $br.ReadString()
                $axOther = $br.ReadString()
                $axRaw = $br.ReadString()
                $axFlag = $br.ReadString()
                $axN = $br.ReadInt32()
                $axNames = [string[]]::new($axN)
                $axValues = [string[]]::new($axN)
                for ($ai = 0; $ai -lt $axN; $ai++) {
                    $axNames[$ai] = $br.ReadString()
                    $axValues[$ai] = $br.ReadString()
                }
                $httpStatus = $br.ReadUInt16()
                if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'ACCESS' 1; continue }
                Add-AccessRow $File $ticks $ln $axRoot $axNote $axOther $axRaw $axFlag $axNames $axValues $httpStatus
                $script:CalAccessReplay += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
            }
            elseif ($tag -eq 6) {
                # GC イベント
                $ticks = $br.ReadInt64()
                $up = $br.ReadDouble()
                $ln = $br.ReadInt32()
                $gid = $br.ReadInt32()
                $gcat = [int]$br.ReadByte()
                $gtype = $br.ReadString()
                $gcause = $br.ReadString()
                $gflags = $br.ReadInt32()
                $gnote = $br.ReadString()
                $graw = $br.ReadString()
                $nn = [int]$br.ReadByte()
                $nb = $br.ReadBytes($nn * 8)
                $nums = $script:GcNaN.Clone()
                [System.Buffer]::BlockCopy($nb, 0, $nums, 0, [Math]::Min($nb.Length, $nums.Length * 8))
                Add-GcEvent $File $ticks $up $ln $gid $gcat $gtype $gcause $gflags $gnote $graw $nums
            }
            elseif ($tag -eq 7) {
                # JVM の設定 (GC ログの先頭の情報)
                $ticks = $br.ReadInt64()
                $gk = $br.ReadString()
                $gv = $br.ReadString()
                Add-GcInfo $File $ticks $gk $gv
            }
            elseif ($tag -eq 8) {
                # 安全点の停止 (GC 以外を含む JVM の停止)
                $ticks = $br.ReadInt64()
                $up = $br.ReadDouble()
                $spTotal = $br.ReadDouble()
                $spReach = $br.ReadDouble()
                $spOp = $br.ReadString()
                Add-GcSafepoint $File $ticks $up $spTotal $spReach $spOp
            }
            elseif ($tag -eq 10) {
                # 稼働時間だけが出力されている GC ログの時刻の基準 (zip エントリの更新日時 = 最後の行の稼働時間)
                $anchor = $br.ReadInt64()
                $maxUp = $br.ReadDouble()
                Resolve-GcUptime $File $anchor $maxUp
            }
            elseif ($tag -eq 11) {
                # タスク負荷分散: tracelog の分ごとのタイムスタンプ付きの行数
                $tl = Get-TaskLoad $File
                $li = $tl.Width - 1
                $n = $br.ReadInt32()
                for ($ti = 0; $ti -lt $n; $ti++) {
                    $mk = $br.ReadInt64()
                    $mc = $br.ReadInt32()
                    if ($wOn -and ($mk -lt ($wS - ($wS % $script:MinuteTicks)) -or $mk -gt $wE)) { Add-WinOut $File 'TASK' $mc; continue }
                    $arr = $null
                    if (-not $tl.Min.TryGetValue($mk, [ref]$arr)) { $arr = [int[]]::new($tl.Width); $tl.Min.Add($mk, $arr) }
                    $arr[$li] += $mc
                    $File.TaskCounts[$li] += $mc
                }
            }
            elseif ($tag -eq 12) {
                # タスク負荷分散: access_log の分ごとのリクエスト数・4xx・5xx・ヘルスチェックと、行に出現する IP アドレス
                $zn = $br.ReadInt32()
                $fZones = New-Object System.Collections.Generic.List[string]
                for ($zi = 0; $zi -lt $zn; $zi++) {
                    $zone = $br.ReadString()
                    if ($zone.Length -gt 0) { $fZones.Add($zone) }
                }
                $fUnparsed = $br.ReadInt32()
                $fNoStatus = $br.ReadInt32()
                $fSampled = $br.ReadInt32()
                $nIp = $br.ReadInt32()
                $fIps = New-Object 'System.Collections.Generic.List[object[]]' $nIp
                for ($ti = 0; $ti -lt $nIp; $ti++) {
                    $fIps.Add(@($br.ReadString(), $br.ReadInt32()))
                }
                $nMin = $br.ReadInt32()
                $tl = $null
                $keptMin = 0
                for ($ti = 0; $ti -lt $nMin; $ti++) {
                    $mk = $br.ReadInt64()
                    if ($wOn -and ($mk -lt ($wS - ($wS % $script:MinuteTicks)) -or $mk -gt $wE)) {
                        # 期間外の分: 値は読み捨てる (リクエスト数を除外件数に数える)
                        $mv = $br.ReadInt32()
                        for ($q = 1; $q -lt 4; $q++) { [void]$br.ReadInt32() }
                        Add-WinOut $File 'TASK' $mv
                        continue
                    }
                    if ($null -eq $tl) { $tl = Get-TaskLoad $File }
                    $keptMin++
                    $arr = $null
                    if (-not $tl.Min.TryGetValue($mk, [ref]$arr)) { $arr = [int[]]::new($tl.Width); $tl.Min.Add($mk, $arr) }
                    for ($q = 0; $q -lt 4; $q++) {
                        $v = $br.ReadInt32()
                        $arr[$q] += $v
                        $File.TaskCounts[$q] += $v
                    }
                }
                # すべての分が対象期間外として除外されたファイル (ローテーション済みの過去ファイル等) のメタデータは混ぜない
                if ($keptMin -gt 0 -or $nMin -eq 0) {
                    if ($null -eq $tl) { $tl = Get-TaskLoad $File }
                    foreach ($zone in $fZones) { if (-not $tl.Zones.Contains($zone)) { $tl.Zones.Add($zone) } }
                    $tl.Unparsed += $fUnparsed
                    $tl.NoStatus += $fNoStatus
                    $tl.Sampled += $fSampled
                    foreach ($ipPair in $fIps) {
                        $ip = [string]$ipPair[0]
                        $ic = [int]$ipPair[1]
                        $prev = 0
                        [void]$tl.IpCounts.TryGetValue($ip, [ref]$prev)
                        $tl.IpCounts[$ip] = $prev + $ic
                    }
                }
            }
            elseif ($tag -eq 13) {
                # tracelog の XML 1 件 (ErrorFlag + 展開した項目)
                $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()
                if ($fastXml) {
                    # 高速化の処理 (C#): 下と同じ形式を読み戻す
                    $xr = $script:FastXml::Read($br, $false)
                    $ticks = $xr.Ticks
                    if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'TRACEXML' 1; continue }
                    Add-TraceXmlRow $File $ticks $xr.LineNo $xr.Root $xr.Note $xr.Other $xr.Raw $xr.Flag $xr.Names $xr.Values
                    $script:CalTraceReplay += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
                    continue
                }
                $ticks = $br.ReadInt64()
                $ln = $br.ReadInt32()
                $txRoot = $br.ReadString()
                $txNote = $br.ReadString()
                $txOther = $br.ReadString()
                $txRaw = $br.ReadString()
                $txFlag = $br.ReadString()
                $txN = $br.ReadInt32()
                $txNames = [string[]]::new($txN)
                $txValues = [string[]]::new($txN)
                for ($ti = 0; $ti -lt $txN; $ti++) {
                    $txNames[$ti] = $br.ReadString()
                    $txValues[$ti] = $br.ReadString()
                }
                if ($wOn -and $ticks -gt 0 -and ($ticks -lt $wS -or $ticks -gt $wE)) { Add-WinOut $File 'TRACEXML' 1; continue }
                Add-TraceXmlRow $File $ticks $ln $txRoot $txNote $txOther $txRaw $txFlag $txNames $txValues
                $script:CalTraceReplay += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
            }
            elseif ($tag -eq 14) {
                # MW アクセスログ (access_log) の集約レコード (区分 × 時間帯 × 送信元IP × ステータス)
                $n = $br.ReadInt32()
                for ($ti = 0; $ti -lt $n; $ti++) {
                    $mCat = [int]$br.ReadByte()
                    $mHour = $br.ReadInt64()
                    $mIp = $br.ReadString()
                    $mSt = $br.ReadString()
                    $mCnt = $br.ReadInt32()
                    $mFirst = $br.ReadInt64()
                    $mLast = $br.ReadInt64()
                    $mElb = 0
                    if ($mCat -eq 1) { $mElb = $br.ReadInt32() }
                    # 分ごとの件数。開始時刻は分単位なので、同じ 1 時間の中でも開始より前の分だけを外す
                    $nMin = [int]$br.ReadByte()
                    $kept = 0
                    $keptElb = 0
                    $keptFirst = [long]::MaxValue
                    $keptLast = [long]0
                    $excluded = 0
                    for ($mi = 0; $mi -lt $nMin; $mi++) {
                        $minIdx = [int]$br.ReadByte()
                        $minCnt = $br.ReadInt32()
                        $minElb = 0
                        if ($mCat -eq 1) { $minElb = $br.ReadInt32() }
                        $minFirst = $br.ReadInt64()
                        $minLast = $br.ReadInt64()
                        $minTicks = $mHour + ([long]$minIdx * $script:MinuteTicks)
                        if ($wOn -and $minTicks -gt 0 -and ($minTicks -lt $wS -or $minTicks -gt $wE)) { $excluded += $minCnt; continue }
                        $kept += $minCnt
                        $keptElb += $minElb
                        if ($minFirst -gt 0 -and $minFirst -lt $keptFirst) { $keptFirst = $minFirst }
                        if ($minLast -gt $keptLast) { $keptLast = $minLast }
                    }
                    if ($nMin -le 0) {
                        # 分の内訳がない記録は、時間帯全体を従来の境界で判定する
                        if ($wOn -and $mHour -gt 0 -and ($mHour -gt $wE -or ($mLast -gt 0 -and $mLast -lt $wS) -or ($mLast -le 0 -and $mHour -lt $wS))) { $excluded = $mCnt; $kept = 0 }
                        else { $kept = $mCnt; $keptElb = $mElb; $keptFirst = $mFirst; $keptLast = $mLast }
                    }
                    if ($excluded -gt 0) { Add-WinOut $File 'MWACCESS' $excluded }
                    if ($kept -le 0) { continue }
                    Add-MwAccessAgg $File $mCat $mHour $mIp $mSt $kept $keptFirst $keptLast $keptElb
                }
            }
            elseif ($tag -eq 9) {
                $File.Lines = $br.ReadInt32()
                $t1 = $br.ReadInt64()
                $t2 = $br.ReadInt64()
                $File.Note = $br.ReadString()
                if ($File.Gc) {
                    # 稼働時間だけのログでは、更新日時を基準に復元したイベント・安全点もファイルの期間に含める。
                    foreach ($part in @(@('Events', $script:GcFileFirst), @('Safepoints', $script:GcFileSpFirst))) {
                        if ($part[1] -lt 0) { continue }
                        $records = $script:GcCur[$part[0]]
                        for ($i = $part[1]; $i -lt $records.Count; $i++) {
                            $ticks = [long]$records[$i][0]
                            if ($ticks -le 0) { continue }
                            if ($t1 -le 0 -or $ticks -lt $t1) { $t1 = $ticks }
                            if ($ticks -gt $t2) { $t2 = $ticks }
                        }
                    }
                }
                if ($File.Gc -and $t1 -gt 0 -and $File.FormatBy -eq $script:FormatByLabel['none']) {
                    $File.Format = 'JVM GC ログ'
                    $File.FormatBy = 'GC の記録から判定'
                    if ($File.Note -eq 'タイムスタンプ付きの行なし (解析対象外の形式)') { $File.Note = '' }
                }
                if (($File.TaskSrc -eq 'ACCESS' -or $File.MwAccess) -and $t1 -gt 0) {
                    $File.Format = 'アクセスログ (access_log: [日/月/年:時:分:秒 タイムゾーン] の時刻、1 行 = 1 リクエスト)'
                    $File.FormatBy = 'access_log の行の時刻から判定'
                }
                if ($t1 -gt 0) { $File.First = [datetime]::new($t1) }
                if ($t2 -gt 0) { $File.Last = [datetime]::new($t2) }
                if ($isMw) { Complete-MergeFile $File }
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

$script:HasVbFileSystem = $false
function Move-CompletedFile {
    # 同じフォルダー内で書き終えたファイルを公開する。5.1 の File.Move には上書き用の引数がない。
    # Linux / macOS では rename(2) が共有ロックを無視して上書きするため、既存の出力先が使用中でないことを確認する。
    param([string]$Source, [string]$Destination)
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        if (-not $IsWindows -and [IO.File]::Exists($Destination)) {
            try {
                $probe = [IO.File]::Open($Destination, [IO.FileMode]::Open, [IO.FileAccess]::Write, [IO.FileShare]::None)
                $probe.Dispose()
            }
            catch [IO.FileNotFoundException] { }
        }
        [IO.File]::Move($Source, $Destination, $true)
    }
    else {
        if (-not $script:HasVbFileSystem) {
            Add-Type -AssemblyName Microsoft.VisualBasic
            $script:HasVbFileSystem = $true
        }
        [Microsoft.VisualBasic.FileIO.FileSystem]::MoveFile($Source, $Destination, $true)
    }
}

#endregion

#region ---------- GC ログの解析 ----------
# gc.log で始まるファイル (JVM の GC ログ) を 1 行ずつ解析し、GC 1 回 (停止 1 回・並行サイクル 1 回) ごとの情報を再開用ファイルに記録する。
#   JDK 9 以降の統合ログ (-Xlog:gc*): 行頭のデコレーター ([時刻][稼働時間] など) + GC(n) + 内容。
#       同じ GC(n) の行 (開始・リージョン/世代別の使用量・メタスペース・フェーズ・停止の要約・CPU 時間) を 1 件にまとめる
#   JDK 8 以前 (-XX:+PrintGCDetails -XX:+PrintGCDateStamps): 日時: 稼働時間: [GC (原因) [世代: 前->後(容量)] 前->後(容量), 秒 secs] [Times: …]
#       (G1 の詳細形式など、1 回の GC が複数行にわたる場合は [Times: …] の行までを 1 件にまとめる)
# 区分: Young GC / Mixed GC / Full GC / 並行サイクルの停止 (Remark・Cleanup・Initial Mark 等) / その他の停止 / 並行サイクル / JVM 起動 / JVM 停止

$GcCatYoung = 0; $GcCatMixed = 1; $GcCatFull = 2; $GcCatConcPause = 3; $GcCatOther = 4; $GcCatConc = 5; $GcCatStart = 6; $GcCatExit = 7
$GcCatNames = @('Young GC', 'Mixed GC', 'Full GC', '並行サイクルの停止', 'その他の停止', '並行サイクル', 'JVM 起動', 'JVM 停止')
# GC の数値項目 (再開用ファイルには double の配列で保存する。値がない項目は NaN)。単位: 時間は ms (CPU 時間は秒)、容量は MB
$GN_PAUSE = 0                                # 停止時間 (ms)
$GN_DUR = 1                                  # 並行処理の時間 (ms)
$GN_HB = 2; $GN_HA = 3; $GN_HC = 4           # ヒープ全体: GC 前 / GC 後 / 容量 (確保済み)
$GN_YB = 5; $GN_YA = 6; $GN_YC = 7           # Young 世代
$GN_OB = 8; $GN_OA = 9; $GN_OC = 10          # Old 世代
$GN_HUB = 11; $GN_HUA = 12                   # Humongous (G1)
$GN_EB = 13; $GN_EA = 14; $GN_EC = 15        # Eden
$GN_SB = 16; $GN_SA = 17                     # Survivor
$GN_MB = 18; $GN_MA = 19; $GN_MC = 20        # メタスペース: GC 前 / GC 後 / コミット
$GN_USER = 21; $GN_SYS = 22; $GN_REAL = 23   # CPU 時間 (秒)
$GN_WORK = 24                                # 並列ワーカー数
$GN_PPRE = 25; $GN_PEVAC = 26; $GN_PPOST = 27; $GN_POTHER = 28   # G1 のフェーズ別の時間 (ms): 前処理 / 退避 / 後処理 / その他
$GN_CMARK = 29; $GN_CREBUILD = 30            # 並行サイクル (G1): Concurrent Mark の時間 / Rebuild Remembered Sets の時間 (ms)
$GN_FP1 = 31; $GN_FP2 = 32; $GN_FP3 = 33; $GN_FP4 = 34   # Full GC のフェーズ別の時間 (ms): 1 マーク / 2 コンパクションの準備 / 3 参照の更新 / 4 コンパクション
$GcNumCount = 35
$GcNaN = New-Object double[] $GcNumCount
for ($i = 0; $i -lt $GcNumCount; $i++) { $GcNaN[$i] = [double]::NaN }
$GcNumBytes = New-Object byte[] ($GcNumCount * 8)   # 数値項目を再開用ファイルに書き込む作業領域
$GcRegNaN = New-Object double[] 10          # G1 のリージョン数: 0 Eden 前 / 1 後 / 2 容量 / 3 Survivor 前 / 4 後 / 5 容量 / 6 Old 前 / 7 後 / 8 Humongous 前 / 9 後
for ($i = 0; $i -lt 10; $i++) { $GcRegNaN[$i] = [double]::NaN }
# GC のフラグ
$GF_EVACFAIL = 1      # 退避失敗 (to-space exhausted / Evacuation Failure)
$GF_PROMOFAIL = 2     # 昇格失敗 (promotion failed)
$GF_CMFAIL = 4        # concurrent mode failure (CMS)
$GF_CONCSTART = 8     # 並行マーキングの開始 (Concurrent Start / initial-mark)
$GF_MARKABORT = 16    # 並行マーキングの中止 (Concurrent Mark Abort)
$GF_CONCEND = 32      # 並行サイクルの記録時刻が終了時刻 (開始行なし)
$EpochTicks = ([datetime]::new(1970, 1, 1)).Ticks
function Convert-GcEpochTicks {
    # timemillis / timenanos (1970/01/01 からの UTC の経過時間) を、実行環境のローカル時刻の Ticks に変換する
    # (time デコレーターは表示された時刻をそのまま使うため、それに合わせる)
    param([long]$UtcTicks)
    try { return ([datetime]::new($UtcTicks, [System.DateTimeKind]::Utc)).ToLocalTime().Ticks } catch [System.ArgumentException] { return $UtcTicks }
}
$TodBackTicks = [TimeSpan]::TicksPerHour * 12    # 時刻のみのログで日付をまたいだとみなす、時刻の戻り幅
$script:TodTrack = $false

# 解析中のファイルの状態
$script:GcPend = New-Object 'System.Collections.Generic.SortedDictionary[int,object]'   # GC ID → 要約行・CPU 時間の待ちの停止
$script:GcCycleStart = New-Object 'System.Collections.Generic.Dictionary[int,object]'    # GC ID → 並行サイクルの開始 (時刻, 稼働時間, 行番号)
$script:GcCycleMark = New-Object 'System.Collections.Generic.Dictionary[int,double[]]'  # GC ID → 並行サイクル内のフェーズの時間 (0 Concurrent Mark / 1 Rebuild Remembered Sets)
$script:GcInfoSeen = New-Object 'System.Collections.Generic.HashSet[string]'
$script:GcLeg = $null

function Reset-GcParser {
    # ファイルごとの GC ログの解析の状態を初期化する
    $script:GcPend.Clear()
    $script:GcCycleStart.Clear()
    $script:GcCycleMark.Clear()
    $script:GcInfoSeen.Clear()
    $script:GcLeg = $null
    $script:GcRegionMb = 0.0
    $script:GcLastTicks = [long]0
    $script:GcLastUptime = [double]-1
    $script:GcNeedAnchor = $false
    $script:GcTsT = $null                 # 直前に変換した時刻・稼働時間の文字列 (同じ時刻の行が続くため変換を省く)
    $script:GcTsMs = ''
    $script:GcTsNs = ''
    $script:GcTsUp = ''
    $script:GcTsVal = [long]0
    $script:GcUpVal = [double]-1
    $script:GcLineUnified = $false
    $script:GcLineTicks = [long]0
    $script:GcGenKind = ''                # ヒープの世代の名前から推定した GC 方式 (ファイルごとに 1 回だけ記録する)
}

# GC イベント 1 件の作業領域のひな形 (New-GcRecord で複製する。項目の多いハッシュテーブルを毎回作るより速いため)
$GcRecTemplate = @{
    Ticks = [long]0; Uptime = [double]-1; Line = 0; Id = -1; Cat = $GcCatOther; Type = ''; Cause = ''; Flags = 0
    Note = ''; Raw = ''; N = $null; Sum = $false; Reg = $null; Text = $null; Depth = 0; Body = ''
}

function New-GcRecord {
    param([long]$Ticks, [double]$Uptime, [int]$LineNo, [int]$Id)
    $r = $script:GcRecTemplate.Clone()
    $r.Ticks = $Ticks; $r.Uptime = $Uptime; $r.Line = $LineNo; $r.Id = $Id
    $r.N = $script:GcNaN.Clone()           # (配列は複製で共有されるため、別に複製する)
    return $r
}

# 容量の単位 (B / K / M / G / T) → MB への倍率 (関数を呼ばずに換算するため辞書で引く)
$GcUnitMb = New-Object 'System.Collections.Generic.Dictionary[string,double]'
$GcUnitMb['B'] = 1.0 / 1048576; $GcUnitMb['K'] = 1.0 / 1024; $GcUnitMb['M'] = 1.0; $GcUnitMb['G'] = 1024.0; $GcUnitMb['T'] = 1048576.0

function Get-GcSizeMb {
    # 「984M」「1G」などの容量の文字列を MB に換算する (読み取れない場合は NaN)
    param([string]$Text)
    $m = $script:ReGcSize.Match($Text)
    if (-not $m.Success) { return [double]::NaN }
    return (([double]::Parse($m.Groups['v'].Value, $script:Inv) * $script:GcUnitMb[$m.Groups['u'].Value]))
}

function Get-GcFlagSizeMb {
    # CommandLine flags の単位なしの整数と b だけはバイト。k/m/g/t とその後ろの b (2gb など) はログの容量と同じ倍率で換算する。
    param([string]$Flags, [regex]$Pattern)
    if ([string]::IsNullOrEmpty($Flags) -or $null -eq $Pattern) { return [double]::NaN }
    $m = $Pattern.Match($Flags)
    if (-not $m.Success) { return [double]::NaN }
    $unit = $m.Groups['u'].Value.ToUpperInvariant()
    if ($unit.Length -eq 0) { $unit = 'B' }
    return ([double]::Parse($m.Groups['v'].Value, $script:Inv) * $script:GcUnitMb[$unit])
}

function Set-GcRegionFromFlags {
    # 同じファイルの CommandLine flags に -XX:G1HeapRegionSize があるとき、リージョン数を MB に換算する大きさにする。
    # Heap Region Size の行が先に出ていれば、そちらを優先する (実行時の値)。
    param([string]$Flags)
    if ($script:GcRegionMb -gt 0) { return }
    $rs = Get-GcFlagSizeMb $Flags $script:ReGcFlagRegion
    if (-not [double]::IsNaN($rs) -and $rs -gt 0) { $script:GcRegionMb = $rs }
}

function Convert-GcRegions {
    # G1 のリージョン数 (Eden / Survivor / Old / Humongous regions: 前->後(容量)) を MB に換算する。
    # リージョンサイズは GC ログの Heap Region Size、出力されていない場合 (ローテーションされたファイルなど) は、
    # GC 後のヒープ使用量とリージョン数から推定する (2 のべき乗 MB に丸める)
    param($E)
    $r = $E.Reg
    $n = $E.N
    $rs = $script:GcRegionMb
    if ($rs -le 0) {
        $cnt = 0.0
        foreach ($k in 1, 4, 7, 9) { if (-not [double]::IsNaN($r[$k])) { $cnt += $r[$k] } }
        $ha = $n[$script:GN_HA]
        if ($cnt -ge 4 -and -not [double]::IsNaN($ha) -and $ha -gt 0) {
            $rs = [Math]::Pow(2, [Math]::Round([Math]::Log($ha / $cnt, 2)))
            if ($rs -lt 1) { $rs = 1 } elseif ($rs -gt 512) { $rs = 512 }
            if ($cnt -ge 16) { $script:GcRegionMb = $rs }
        }
    }
    if ($rs -le 0) { return }
    if (-not [double]::IsNaN($r[0])) { $n[$script:GN_EB] = $r[0] * $rs }
    if (-not [double]::IsNaN($r[1])) { $n[$script:GN_EA] = $r[1] * $rs }
    if (-not [double]::IsNaN($r[2])) { $n[$script:GN_EC] = $r[2] * $rs }
    if (-not [double]::IsNaN($r[3])) { $n[$script:GN_SB] = $r[3] * $rs }
    if (-not [double]::IsNaN($r[4])) { $n[$script:GN_SA] = $r[4] * $rs }
    if (-not [double]::IsNaN($r[0]) -and -not [double]::IsNaN($r[3])) { $n[$script:GN_YB] = ($r[0] + $r[3]) * $rs }
    if (-not [double]::IsNaN($r[1]) -and -not [double]::IsNaN($r[4])) { $n[$script:GN_YA] = ($r[1] + $r[4]) * $rs }
    if (-not [double]::IsNaN($r[2]) -and -not [double]::IsNaN($r[5])) { $n[$script:GN_YC] = ($r[2] + $r[5]) * $rs }
    if (-not [double]::IsNaN($r[6])) { $n[$script:GN_OB] = $r[6] * $rs }
    if (-not [double]::IsNaN($r[7])) { $n[$script:GN_OA] = $r[7] * $rs }
    if (-not [double]::IsNaN($r[8])) { $n[$script:GN_HUB] = $r[8] * $rs }
    if (-not [double]::IsNaN($r[9])) { $n[$script:GN_HUA] = $r[9] * $rs }
    if ($E.Note.Length -eq 0) { $E.Note = ('リージョンサイズ {0} MB' -f $rs) }
}

function Write-GcRecord {
    # GC イベント 1 件を再開用ファイルに記録する
    param($E)
    if ($null -ne $E.Reg) { Convert-GcRegions $E }
    $raw = [string]$E.Raw
    if ($raw.Length -gt 500) { $raw = $raw.Substring(0, 500) + ' …(省略)' }
    $n = $E.N
    $w = $script:Ckpt
    $w.Write([byte]6)
    $w.Write([long]$E.Ticks)
    $w.Write([double]$E.Uptime)
    $w.Write([int]$E.Line)
    $w.Write([int]$E.Id)
    $w.Write([byte]$E.Cat)
    $w.Write([string]$E.Type)
    $w.Write([string]$E.Cause)
    $w.Write([int]$E.Flags)
    $w.Write([string]$E.Note)
    $w.Write([string]$raw)
    $w.Write([byte]$n.Length)
    [System.Buffer]::BlockCopy($n, 0, $script:GcNumBytes, 0, $script:GcNumBytes.Length)     # (1 つずつ書くより速い。書き込む内容は同じ)
    $w.Write($script:GcNumBytes, 0, $script:GcNumBytes.Length)
    if ($E.Ticks -le 0 -and $E.Uptime -ge 0) { $script:GcNeedAnchor = $true }
    if ($E.Cat -le $script:GcCatConc) { $script:CkGc++ }
}

function Write-GcInfoRecord {
    # JVM の設定 (GC ログの先頭に出力される GC 方式・バージョン・ヒープサイズなど) を記録する (同じ内容はファイルごとに 1 回)
    param([long]$Ticks, [string]$Key, [string]$Value)
    if ($Value.Length -gt 4000) { $Value = $Value.Substring(0, 4000) + ' …(省略)' }
    if (-not $script:GcInfoSeen.Add($Key + "`n" + $Value)) { return }
    $w = $script:Ckpt
    $w.Write([byte]7)
    $w.Write([long]$Ticks)
    $w.Write([string]$Key)
    $w.Write([string]$Value)
}

function Get-GcGenKind {
    # ヒープの世代の名前から GC 方式を推定する (高速化の処理 (C#) の GcUnifiedParser.GenKind と同じ。該当しない場合は空文字)
    param([string]$Name)
    $ord = [System.StringComparison]::Ordinal
    if ($Name.StartsWith('PSYoungGen', $ord) -or $Name.StartsWith('ParOldGen', $ord) -or $Name.StartsWith('PSOldGen', $ord)) { return 'Parallel' }
    if ($Name.StartsWith('DefNew', $ord) -or $Name.StartsWith('Tenured', $ord)) { return 'Serial' }
    if ($Name.StartsWith('ParNew', $ord) -or $Name.StartsWith('CMS', $ord) -or $Name.StartsWith('ASParNew', $ord) -or $Name.StartsWith('ASCMS', $ord)) { return 'Concurrent Mark Sweep' }
    return ''
}

function Set-GcGenKind {
    # ヒープの世代の名前から推定した GC 方式を、JVM の設定として記録する (ファイルごとに最初の 1 回だけ。呼び出し側で $script:GcGenKind が空の場合だけ呼ぶ)
    param([string]$Name, [long]$Ticks)
    if ($script:GcGenKind.Length -gt 0) { return }
    $k = Get-GcGenKind $Name
    if ($k.Length -eq 0) { return }
    $script:GcGenKind = $k
    Write-GcInfoRecord $Ticks $script:GcGenInfoKey $k
}

function Write-GcSafepointRecord {
    # 安全点の停止 (GC 以外を含むアプリケーションのスレッドの停止) を記録する
    param([long]$Ticks, [double]$Uptime, [double]$TotalMs, [double]$ReachMs, [string]$Op)
    $w = $script:Ckpt
    $w.Write([byte]8)
    $w.Write([long]$Ticks)
    $w.Write([double]$Uptime)
    $w.Write([double]$TotalMs)
    $w.Write([double]$ReachMs)
    $w.Write([string]$Op)
    if ($Ticks -le 0 -and $Uptime -ge 0) { $script:GcNeedAnchor = $true }
}

function Write-GcConcRecord {
    # 並行サイクル (停止を伴わない GC の処理) 1 件を記録する
    param([long]$Ticks, [double]$Uptime, [int]$LineNo, [int]$Id, [string]$Type, [double]$DurMs, [int]$Flags, [string]$Raw)
    $e = New-GcRecord $Ticks $Uptime $LineNo $Id
    $e.Cat = $script:GcCatConc
    $e.Type = $Type
    $e.Flags = $Flags
    $e.Raw = $Raw
    $e.N[$script:GN_DUR] = $DurMs
    # 同じ GC ID の並行サイクル内のフェーズ (Concurrent Mark・Rebuild Remembered Sets) の時間を、サイクルの記録に含める
    $ph = $null
    if ($script:GcCycleMark.TryGetValue($Id, [ref]$ph)) {
        $e.N[$script:GN_CMARK] = $ph[0]
        $e.N[$script:GN_CREBUILD] = $ph[1]
        [void]$script:GcCycleMark.Remove($Id)
    }
    Write-GcRecord $e
}

function Get-GcPending {
    # GC ID の停止 (要約行の待ち) を返す。なければ作成する (開始行 (gc,start) を出力していない設定の場合)
    param([int]$Id, [long]$Ticks, [double]$Uptime, [int]$LineNo)
    $p = $null
    if ($script:GcPend.TryGetValue($Id, [ref]$p)) { return $p }
    $p = New-GcRecord $Ticks $Uptime $LineNo $Id
    $script:GcPend[$Id] = $p
    return $p
}

function Complete-GcPending {
    # 要約行まで出力済みの停止を確定する。Drop: 要約行のない停止 (ファイルの終わりで途切れたものなど) は破棄する
    param([switch]$Drop)
    if ($script:GcPend.Count -eq 0) { return }
    $done = [System.Collections.Generic.List[object]]::new()
    foreach ($kv in $script:GcPend.GetEnumerator()) {       # (辞書は foreach で列挙されないため GetEnumerator を使う)
        if ($kv.Value.Sum) { $done.Add($kv.Value) }
    }
    if ($done.Count -gt 1) {
        $items = @($done.ToArray() | Sort-Object { $_.Line })
        foreach ($ev in $items) { Write-GcRecord $ev }
    }
    elseif ($done.Count -eq 1) {
        Write-GcRecord $done[0]
    }
    if ($Drop) { $script:GcPend.Clear() }
    else { foreach ($ev in $done) { [void]$script:GcPend.Remove($ev.Id) } }
}

function Set-GcPauseKind {
    # 停止の種別 (Pause のあとの部分) から区分・種別・原因を設定する。
    # 例: Young (Normal) (G1 Evacuation Pause) / Young (Concurrent Start) (G1 Humongous Allocation) / Full (System.gc()) / Remark
    param($E, [string]$Body)
    $kind = $Body.Trim()
    $parens = $null
    $km = $script:ReGcKind.Match($kind)
    if ($km.Success) {
        $kind = $km.Groups['k'].Value.Trim()
        $parens = $script:ReGcParen.Matches($km.Groups['p'].Value)
    }
    $sub = ''
    $causes = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $parens) {
        foreach ($pm in $parens) {
            $v = $pm.Groups['v'].Value.Trim()
            if ($sub.Length -eq 0 -and $script:ReGcSubKind.IsMatch($v)) { $sub = $v }
            elseif ($v.IndexOf('Evacuation Failure', [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or $v.StartsWith('To-space', [System.StringComparison]::OrdinalIgnoreCase)) {
                $E.Flags = $E.Flags -bor $script:GF_EVACFAIL
            }
            elseif ($v.Length -gt 0) { $causes.Add($v) }
        }
    }
    $cat = $script:GcCatOther
    if ($kind -ceq 'Young') {
        if ($sub -ceq 'Mixed') { $cat = $script:GcCatMixed } else { $cat = $script:GcCatYoung }
        if ($sub -ceq 'Concurrent Start' -or $sub -ceq 'Initial Mark') { $E.Flags = $E.Flags -bor $script:GF_CONCSTART }
    }
    elseif ($kind -ceq 'Mixed') { $cat = $script:GcCatMixed }
    elseif ($kind -ceq 'Initial Mark') {
        $cat = $script:GcCatYoung
        $E.Flags = $E.Flags -bor $script:GF_CONCSTART
    }
    elseif ($kind -ceq 'Full' -or $kind -ceq 'Degenerated GC') { $cat = $script:GcCatFull }
    elseif ($script:ReGcConcPauseKind.IsMatch($kind)) { $cat = $script:GcCatConcPause }
    $E.Cat = $cat
    $t = 'Pause ' + $kind
    if ($sub.Length -gt 0) { $t += ' (' + $sub + ')' }
    $E.Type = $t
    if ($causes.Count -gt 0) { $E.Cause = [string]::Join(' / ', $causes.ToArray()) }
}

function Read-GcLine {
    # GC ログの 1 行を解析する (JDK 9 以降の統合ログか、JDK 8 以前の形式かを行ごとに判定する)。
    # 1 行ごとに呼ぶため、よく出現する行 (停止の詳細行・JDK 8 の詳細行) は関数を呼ばずにこの中で処理する
    # (Windows PowerShell では関数の呼び出しが正規表現の照合よりはるかに重いため)
    param([string]$Line, [int]$LineNo)
    $script:GcLineUnified = $false
    $script:GcLineTicks = [long]0
    if ($Line.Length -eq 0) { return }
    $ord = [System.StringComparison]::Ordinal
    if ($Line[0] -eq '[') {
        $dm = $script:ReGcDeco.Match($Line)
        if ($dm.Success) {
            $g = $dm.Groups
            $gt = $g['t']; $gms = $g['ums']; $gns = $g['uns']; $gup = $g['up']
            if ($gt.Success -or $gup.Success -or $gms.Success -or $gns.Success) {
                # ----- JDK 9 以降の統合ログ -----
                # 時刻・稼働時間 (同じ GC の行は同じ時刻・稼働時間のことが多いため、直前と完全一致なら変換を省く)
                $tVal = $gt.Value; $msVal = $gms.Value; $nsVal = $gns.Value; $upVal = $gup.Value
                # timemillis と uptimemillis (timenanos と uptimenanos) を両方出力するログでは、同じグループに 2 つ取り出される
                # (JVM はデコレーターを timemillis → uptimemillis の順に出力するため、最後の 1 つ (Value) だけでは時刻が分からない)。すべての値で比べる
                if ($gms.Captures.Count -gt 1) { $msVal = (@($gms.Captures | ForEach-Object { $_.Value }) -join '|') }
                if ($gns.Captures.Count -gt 1) { $nsVal = (@($gns.Captures | ForEach-Object { $_.Value }) -join '|') }
                $inv = $script:Inv
                if ($tVal -ceq $script:GcTsT -and $upVal -ceq $script:GcTsUp -and $msVal -ceq $script:GcTsMs -and $nsVal -ceq $script:GcTsNs) {
                    $ticks = $script:GcTsVal
                    $up = $script:GcUpVal
                }
                else {
                    $ticks = [long]0
                    if ($gt.Success) {
                        try {
                            $ms = 0
                            if ($tVal.Length -gt 20) { $ms = [int]$tVal.Substring(20).PadRight(3, '0').Substring(0, 3) }
                            $ticks = ([datetime]::new([int]$tVal.Substring(0, 4), [int]$tVal.Substring(5, 2), [int]$tVal.Substring(8, 2),
                                    [int]$tVal.Substring(11, 2), [int]$tVal.Substring(14, 2), [int]$tVal.Substring(17, 2), $ms)).Ticks
                        }
                        catch { $ticks = [long]0 }
                    }
                    $up = [double]-1
                    if ($gms.Success) {
                        foreach ($cap in $gms.Captures) {
                            $lv = [long]0
                            if ([long]::TryParse($cap.Value, [System.Globalization.NumberStyles]::Integer, $inv, [ref]$lv)) {
                                if ($lv -ge 100000000000L) {
                                    # timemillis (1970/01/01 からのミリ秒。UTC。ローカル時刻に変換する)
                                    if ($ticks -le 0 -and $lv -le 253402300799999L) { $ticks = Convert-GcEpochTicks ($script:EpochTicks + $lv * 10000L) }
                                }
                                elseif ($up -lt 0) { $up = [double]$lv }      # uptimemillis
                            }
                            else {
                                $v = [double]::Parse($cap.Value, $inv)
                                if ($v -ge 100000000000) {
                                    if ($ticks -le 0) { $ticks = Convert-GcEpochTicks ($script:EpochTicks + [long]$v * 10000L) }
                                }
                                elseif ($up -lt 0) { $up = $v }
                            }
                        }
                    }
                    if ($gns.Success) {
                        foreach ($cap in $gns.Captures) {
                            $lv = [long]0
                            if ([long]::TryParse($cap.Value, [System.Globalization.NumberStyles]::Integer, $inv, [ref]$lv)) {
                                if ($lv -ge 100000000000000000L) {
                                    # timenanos (1 tick = 100 ns。浮動小数点を経由すると 64 bit 精度が落ちるため整数除算で変換する)
                                    if ($ticks -le 0) {
                                        $rem = [long]0
                                        $ticks = Convert-GcEpochTicks ($script:EpochTicks + [Math]::DivRem($lv, 100L, [ref]$rem))
                                    }
                                }
                                elseif ($up -lt 0) { $up = $lv / 1000000.0 }      # uptimenanos
                            }
                            else {
                                $v = [double]::Parse($cap.Value, $inv)
                                if ($v -ge 1e17) {
                                    if ($ticks -le 0) { $ticks = Convert-GcEpochTicks ($script:EpochTicks + [long]($v / 100)) }
                                }
                                elseif ($up -lt 0) { $up = $v / 1000000 }
                            }
                        }
                    }
                    if ($gup.Success -and $up -lt 0) { $up = [double]::Parse($upVal.Replace(',', '.'), $inv) * 1000 }
                    $script:GcTsT = $tVal
                    $script:GcTsMs = $msVal
                    $script:GcTsNs = $nsVal
                    $script:GcTsUp = $upVal
                    $script:GcTsVal = $ticks
                    $script:GcUpVal = $up
                    if ($ticks -gt 0) { $script:GcLastTicks = $ticks }
                    if ($up -ge 0) { $script:GcLastUptime = $up }
                }
                $script:GcLineUnified = $true
                $script:GcLineTicks = $ticks

                $gid = $g['id']
                if (-not $gid.Success) {
                    # GC ID のない行: JVM の起動 (Using G1 など)・JVM の設定・安全点・終了時のヒープの状態
                    $msg = $Line.Substring($dm.Length).Trim()
                    if ($msg.Length -gt 0) { Read-GcUnifiedInfo $msg $ticks $up $LineNo }
                    return
                }
                $m = $Line.Substring($dm.Length).Trim()
                if ($m.Length -eq 0) { return }
                $id = [int]$gid.Value
                $ch0 = $m[0]
                $pend = $script:GcPend
                $p = $null

                if ($ch0 -ceq 'P') {
                    if ($m.StartsWith('Pause ', $ord)) {
                        Read-GcUnifiedPause $id $m $ticks $up $LineNo
                        return
                    }
                    if ($m.StartsWith('Pre Evacuate ', $ord) -or $m.StartsWith('Post Evacuate ', $ord)) {
                        $x = $script:ReGcPhase.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $v = [double]::Parse($x.Groups['v'].Value, $inv)
                            $k = $script:GN_PPOST
                            if ($m[1] -ceq 'r') { $k = $script:GN_PPRE }
                            if ([double]::IsNaN($p.N[$k])) { $p.N[$k] = $v } else { $p.N[$k] += $v }
                        }
                        return
                    }
                    if ($m.StartsWith('Phase ', $ord)) {
                        # Full GC のフェーズ (Phase 1: Mark live objects 100.000ms など)。開始行 (時間なし) は対象外
                        $x = $script:ReGcFullPhase.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $k = $script:GN_FP1 + [int]$x.Groups['n'].Value - 1
                            $v = [double]::Parse($x.Groups['ms'].Value, $inv)
                            if ([double]::IsNaN($p.N[$k])) { $p.N[$k] = $v } else { $p.N[$k] += $v }
                        }
                        return
                    }
                    if ($m.StartsWith('PS', $ord) -or $m.StartsWith('Par', $ord)) {
                        $x = $script:ReGcGen.Match($m)
                        if ($x.Success) {
                            if ($script:GcGenKind.Length -eq 0) { Set-GcGenKind $x.Groups['g'].Value $ticks }
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $n = $p.N
                            $b = [double]::Parse($x.Groups['b'].Value, $inv) / 1024
                            $a = [double]::Parse($x.Groups['a'].Value, $inv) / 1024
                            $c = [double]::Parse($x.Groups['c'].Value, $inv) / 1024
                            if ($script:ReGcYoungName.IsMatch($x.Groups['g'].Value)) {
                                $n[$script:GN_YB] = $b; $n[$script:GN_YA] = $a; $n[$script:GN_YC] = $c
                                if ($x.Groups['eb'].Success) {
                                    $n[$script:GN_EB] = [double]::Parse($x.Groups['eb'].Value, $inv) / 1024
                                    $n[$script:GN_EA] = [double]::Parse($x.Groups['ea'].Value, $inv) / 1024
                                    $n[$script:GN_EC] = [double]::Parse($x.Groups['ec'].Value, $inv) / 1024
                                    $n[$script:GN_SB] = [double]::Parse($x.Groups['sb'].Value, $inv) / 1024
                                    $n[$script:GN_SA] = [double]::Parse($x.Groups['sa'].Value, $inv) / 1024
                                }
                            }
                            else { $n[$script:GN_OB] = $b; $n[$script:GN_OA] = $a; $n[$script:GN_OC] = $c }
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'U') {
                    if ($m.StartsWith('User=', $ord)) {
                        # CPU 時間: 停止の最後の行 (要約行の直後に出力される)
                        $x = $script:ReGcCpu.Match($m)
                        if ($x.Success -and $pend.TryGetValue($id, [ref]$p)) {
                            $p.N[$script:GN_USER] = [double]::Parse($x.Groups['u'].Value, $inv)
                            $p.N[$script:GN_SYS] = [double]::Parse($x.Groups['s'].Value, $inv)
                            $p.N[$script:GN_REAL] = [double]::Parse($x.Groups['r'].Value, $inv)
                            if ($p.Sum) {
                                Write-GcRecord $p
                                [void]$pend.Remove($id)
                            }
                        }
                        return
                    }
                    if ($m.StartsWith('Using ', $ord)) {
                        $x = $script:ReGcWorkers.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $p.N[$script:GN_WORK] = [double]::Parse($x.Groups['n'].Value, $inv)
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'E') {
                    if ($m.StartsWith('Eden regions:', $ord)) {
                        $x = $script:ReGcRegion.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            if ($null -eq $p.Reg) { $p.Reg = $script:GcRegNaN.Clone() }
                            $reg = $p.Reg
                            $reg[0] = [double]::Parse($x.Groups['b'].Value, $inv)
                            $reg[1] = [double]::Parse($x.Groups['a'].Value, $inv)
                            if ($x.Groups['c'].Success) { $reg[2] = [double]::Parse($x.Groups['c'].Value, $inv) } else { $reg[2] = [double]::NaN }
                        }
                        return
                    }
                    if ($m.StartsWith('Evacuate Collection Set:', $ord)) {
                        $x = $script:ReGcPhase.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $v = [double]::Parse($x.Groups['v'].Value, $inv)
                            if ([double]::IsNaN($p.N[$script:GN_PEVAC])) { $p.N[$script:GN_PEVAC] = $v } else { $p.N[$script:GN_PEVAC] += $v }
                        }
                        return
                    }
                    if ($m.StartsWith('Evacuation Failure', $ord)) {
                        if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                        $p.Flags = $p.Flags -bor $script:GF_EVACFAIL
                    }
                    return
                }
                if ($ch0 -ceq 'O') {
                    if ($m.StartsWith('Old regions:', $ord)) {
                        $x = $script:ReGcRegion.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            if ($null -eq $p.Reg) { $p.Reg = $script:GcRegNaN.Clone() }
                            $reg = $p.Reg
                            $b = [double]::Parse($x.Groups['b'].Value, $inv)
                            $a = [double]::Parse($x.Groups['a'].Value, $inv)
                            if ([double]::IsNaN($reg[6])) { $reg[6] = $b; $reg[7] = $a } else { $reg[6] += $b; $reg[7] += $a }
                        }
                        return
                    }
                    if ($m.StartsWith('Other:', $ord)) {
                        $x = $script:ReGcPhase.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $v = [double]::Parse($x.Groups['v'].Value, $inv)
                            if ([double]::IsNaN($p.N[$script:GN_POTHER])) { $p.N[$script:GN_POTHER] = $v } else { $p.N[$script:GN_POTHER] += $v }
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'M') {
                    if ($m.StartsWith('Metaspace: ', $ord)) {
                        $x = $script:ReGcMeta.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $p.N[$script:GN_MB] = [double]::Parse($x.Groups['b'].Value, $inv) / 1024
                            $p.N[$script:GN_MA] = [double]::Parse($x.Groups['a'].Value, $inv) / 1024
                            # JDK 17 以降は 使用量(コミット)->使用量(コミット)。JDK 11 以前の括弧内の値は予約済みのサイズのため使わない
                            if ($x.Groups['bc'].Success) { $p.N[$script:GN_MC] = [double]::Parse($x.Groups['c'].Value, $inv) / 1024 }
                        }
                        return
                    }
                    if ($m.StartsWith('Merge Heap Roots:', $ord)) {
                        $x = $script:ReGcPhase.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $v = [double]::Parse($x.Groups['v'].Value, $inv)
                            if ([double]::IsNaN($p.N[$script:GN_PPRE])) { $p.N[$script:GN_PPRE] = $v } else { $p.N[$script:GN_PPRE] += $v }
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'S') {
                    if ($m.StartsWith('Survivor regions:', $ord)) {
                        $x = $script:ReGcRegion.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            if ($null -eq $p.Reg) { $p.Reg = $script:GcRegNaN.Clone() }
                            $reg = $p.Reg
                            $reg[3] = [double]::Parse($x.Groups['b'].Value, $inv)
                            $reg[4] = [double]::Parse($x.Groups['a'].Value, $inv)
                            if ($x.Groups['c'].Success) { $reg[5] = [double]::Parse($x.Groups['c'].Value, $inv) } else { $reg[5] = [double]::NaN }
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'H') {
                    if ($m.StartsWith('Humongous regions:', $ord)) {
                        $x = $script:ReGcRegion.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            if ($null -eq $p.Reg) { $p.Reg = $script:GcRegNaN.Clone() }
                            $reg = $p.Reg
                            $reg[8] = [double]::Parse($x.Groups['b'].Value, $inv)
                            $reg[9] = [double]::Parse($x.Groups['a'].Value, $inv)
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'A') {
                    if ($m.StartsWith('Archive regions:', $ord)) {
                        $x = $script:ReGcRegion.Match($m)
                        if ($x.Success) {
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            if ($null -eq $p.Reg) { $p.Reg = $script:GcRegNaN.Clone() }
                            $reg = $p.Reg
                            $b = [double]::Parse($x.Groups['b'].Value, $inv)
                            $a = [double]::Parse($x.Groups['a'].Value, $inv)
                            if ([double]::IsNaN($reg[6])) { $reg[6] = $b; $reg[7] = $a } else { $reg[6] += $b; $reg[7] += $a }
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'C') {
                    if ($m.StartsWith('Concurrent', $ord)) {
                        Read-GcUnifiedConcurrent $id $m $ticks $up $LineNo
                        return
                    }
                    if ($m.StartsWith('CMS:', $ord)) {
                        $x = $script:ReGcGen.Match($m)
                        if ($x.Success) {
                            if ($script:GcGenKind.Length -eq 0) { Set-GcGenKind 'CMS' $ticks }
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $p.N[$script:GN_OB] = [double]::Parse($x.Groups['b'].Value, $inv) / 1024
                            $p.N[$script:GN_OA] = [double]::Parse($x.Groups['a'].Value, $inv) / 1024
                            $p.N[$script:GN_OC] = [double]::Parse($x.Groups['c'].Value, $inv) / 1024
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'G') {
                    if ($m.StartsWith('Garbage Collection', $ord)) {
                        Read-GcUnifiedConcurrent $id $m $ticks $up $LineNo
                    }
                    return
                }
                if ($ch0 -ceq 'T') {
                    if ($m.StartsWith('To-space exhausted', $ord)) {
                        if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                        $p.Flags = $p.Flags -bor $script:GF_EVACFAIL
                        return
                    }
                    if ($m.StartsWith('Tenured:', $ord)) {
                        $x = $script:ReGcGen.Match($m)
                        if ($x.Success) {
                            if ($script:GcGenKind.Length -eq 0) { Set-GcGenKind 'Tenured' $ticks }
                            if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                            $p.N[$script:GN_OB] = [double]::Parse($x.Groups['b'].Value, $inv) / 1024
                            $p.N[$script:GN_OA] = [double]::Parse($x.Groups['a'].Value, $inv) / 1024
                            $p.N[$script:GN_OC] = [double]::Parse($x.Groups['c'].Value, $inv) / 1024
                        }
                    }
                    return
                }
                if ($ch0 -ceq 'D' -and $m.StartsWith('DefNew:', $ord)) {
                    $x = $script:ReGcGen.Match($m)
                    if ($x.Success) {
                        if ($script:GcGenKind.Length -eq 0) { Set-GcGenKind 'DefNew' $ticks }
                        if (-not $pend.TryGetValue($id, [ref]$p)) { $p = Get-GcPending $id $ticks $up $LineNo }
                        $n = $p.N
                        $n[$script:GN_YB] = [double]::Parse($x.Groups['b'].Value, $inv) / 1024
                        $n[$script:GN_YA] = [double]::Parse($x.Groups['a'].Value, $inv) / 1024
                        $n[$script:GN_YC] = [double]::Parse($x.Groups['c'].Value, $inv) / 1024
                        if ($x.Groups['eb'].Success) {
                            $n[$script:GN_EB] = [double]::Parse($x.Groups['eb'].Value, $inv) / 1024
                            $n[$script:GN_EA] = [double]::Parse($x.Groups['ea'].Value, $inv) / 1024
                            $n[$script:GN_EC] = [double]::Parse($x.Groups['ec'].Value, $inv) / 1024
                            $n[$script:GN_SB] = [double]::Parse($x.Groups['sb'].Value, $inv) / 1024
                            $n[$script:GN_SA] = [double]::Parse($x.Groups['sa'].Value, $inv) / 1024
                        }
                    }
                }
                return
            }
        }
    }

    # ----- JDK 8 以前の形式 -----
    $tm = $script:ReGcLegacyTs.Match($Line)
    if ($null -ne $script:GcLeg -and -not $tm.Success) {
        # 複数行にわたるイベント (G1 の詳細形式など) の続きの行: 使用量・停止時間・CPU 時間を含む行だけを残す。
        # [Times: …] の行で、イベントの括弧がすべて閉じていれば (CMS の並行処理の行が途中に割り込んでいない場合) イベントを確定する
        $t = $Line.Trim()
        $e = $script:GcLeg
        if ($t.IndexOf('[Times:', $ord) -ge 0) {
            $e.Depth += ($t.Split('[').Length - $t.Split(']').Length)
            if ($e.Text.Length -lt 8000) { [void]$e.Text.Append("`n").Append($t) }
            if ($e.Depth -le 0) { Complete-GcLegacy }
        }
        elseif ($t.IndexOf('->', $ord) -ge 0 -or $t.IndexOf('secs]', $ord) -ge 0 -or $t.StartsWith(':', $ord) -or $t.StartsWith('(', $ord) -or
            $t.StartsWith('[Parallel Time:', $ord) -or $t.StartsWith('[Evacuation Failure', $ord)) {
            $e.Depth += ($t.Split('[').Length - $t.Split(']').Length)
            if ($e.Text.Length -lt 8000) { [void]$e.Text.Append("`n").Append($t) }
        }
        return
    }
    Read-GcLegacyLine $Line $LineNo $tm
}

function Read-GcUnifiedInfo {
    # 統合ログの GC ID のない行: JVM の起動 (Using G1 など)・JVM の設定・安全点・終了時のヒープの状態
    param([string]$Msg, [long]$Ticks, [double]$Uptime, [int]$LineNo)
    $x = $script:ReGcUsing.Match($Msg)
    if ($x.Success) {
        Complete-GcPending -Drop
        $script:GcCycleStart.Clear()
        $script:GcCycleMark.Clear()
        $script:GcRegionMb = 0.0
        Write-GcInfoRecord $Ticks 'GC' $x.Groups['gc'].Value
        $e = New-GcRecord $Ticks $Uptime $LineNo -1
        $e.Cat = $script:GcCatStart
        $e.Type = 'JVM 起動'
        $e.Raw = $Msg
        Write-GcRecord $e
        return
    }
    $x = $script:ReGcLegFlags.Match($Msg)
    if ($x.Success) {
        Write-GcInfoRecord $Ticks 'CommandLine flags' $x.Groups['v'].Value
        Set-GcRegionFromFlags $x.Groups['v'].Value
        return
    }
    $x = $script:ReGcInfo.Match($Msg)
    if ($x.Success) {
        $k = $x.Groups['k'].Value
        $v = $x.Groups['v'].Value.Trim()
        Write-GcInfoRecord $Ticks $k $v
        if ($k -ceq 'Heap Region Size' -or $k -ceq 'Heap region size') {
            $rs = Get-GcSizeMb $v
            if (-not [double]::IsNaN($rs) -and $rs -gt 0) { $script:GcRegionMb = $rs }
        }
        return
    }
    $x = $script:ReGcSafepoint.Match($Msg)
    if ($x.Success) {
        Write-GcSafepointRecord $Ticks $Uptime ([double]::Parse($x.Groups['t'].Value, $script:Inv) / 1000000) ([double]::Parse($x.Groups['r'].Value, $script:Inv) / 1000000) $x.Groups['op'].Value
        return
    }
    $x = $script:ReGcStopped.Match($Msg)
    if ($x.Success) {
        Write-GcSafepointRecord $Ticks $Uptime ([double]::Parse($x.Groups['s'].Value, $script:Inv) * 1000) ([double]::Parse($x.Groups['r'].Value, $script:Inv) * 1000) ''
        return
    }
    if ($Msg -ceq 'Heap') {
        # JVM の終了時に出力されるヒープの状態 (gc+heap+exit)
        Complete-GcPending -Drop
        $e = New-GcRecord $Ticks $Uptime $LineNo -1
        $e.Cat = $script:GcCatExit
        $e.Type = 'JVM 停止'
        $e.Raw = 'Heap (JVM の終了時のヒープの状態)'
        Write-GcRecord $e
    }
}

function Read-GcUnifiedPause {
    # 統合ログの停止の行: 開始行 (Pause Young (Normal) (G1 Evacuation Pause)) と、要約行 (… 36M->17M(64M) 4.364ms)
    param([int]$Id, [string]$M, [long]$Ticks, [double]$Uptime, [int]$LineNo)
    $sm = $script:ReGcPauseSum.Match($M)
    if ($sm.Success) {
        # 直前までの要約行が確定待ち (CPU 時間の行がない形式など) なら先に出力して、メモリ増大と再起動時の GC ID 衝突を防ぐ
        if ($script:GcPend.Count -gt 0) { Complete-GcPending }
        $p = $null
        [void]$script:GcPend.TryGetValue($Id, [ref]$p)
        if ($null -eq $p) {
            $p = New-GcRecord $Ticks $Uptime $LineNo $Id
            $script:GcPend[$Id] = $p
        }
        # 種別は開始行で設定済みの場合が多い (同じ内容なら設定し直さない)
        $body = $sm.Groups['body'].Value
        if ($p.Body -cne $body) {
            Set-GcPauseKind $p $body
            $p.Body = $body
        }
        $p.N[$script:GN_PAUSE] = [double]::Parse($sm.Groups['ms'].Value, $script:Inv)
        if ($sm.Groups['b'].Success) {
            $p.N[$script:GN_HB] = ([double]::Parse($sm.Groups['b'].Value, $script:Inv) * $script:GcUnitMb[$sm.Groups['bu'].Value])
            $p.N[$script:GN_HA] = ([double]::Parse($sm.Groups['a'].Value, $script:Inv) * $script:GcUnitMb[$sm.Groups['au'].Value])
            $p.N[$script:GN_HC] = ([double]::Parse($sm.Groups['c'].Value, $script:Inv) * $script:GcUnitMb[$sm.Groups['cu'].Value])
        }
        if ($p.Ticks -le 0) { $p.Ticks = $Ticks }
        if ($p.Uptime -lt 0) { $p.Uptime = $Uptime }
        $p.Sum = $true
        $p.Raw = $M
        return
    }
    # 開始行 (gc,start): 新しい停止の開始。要約行まで出力済みの停止 (CPU 時間の行の待ち) は確定する
    if ($script:GcPend.Count -gt 0) { Complete-GcPending }
    $p = $null
    if ($script:GcPend.TryGetValue($Id, [ref]$p)) {
        # 先に詳細行が出力されていた場合も、開始時刻・開始行にそろえる
        $p.Ticks = $Ticks; $p.Uptime = $Uptime; $p.Line = $LineNo
    }
    else {
        $p = New-GcRecord $Ticks $Uptime $LineNo $Id
        $script:GcPend[$Id] = $p
    }
    $p.Body = $M.Substring(6)
    Set-GcPauseKind $p $p.Body
}

function Read-GcUnifiedConcurrent {
    # 統合ログの並行処理の行: 並行サイクルの開始・終了 (Concurrent Cycle / Concurrent Mark Cycle 123.456ms)・中止、ZGC のサイクル
    param([int]$Id, [string]$M, [long]$Ticks, [double]$Uptime, [int]$LineNo)
    $ord = [System.StringComparison]::Ordinal
    if ($script:ReGcConcStart.IsMatch($M)) {
        $script:GcCycleStart[$Id] = @($Ticks, $Uptime, $LineNo)
        return
    }
    if ($M.Length -gt 0 -and $M[$M.Length - 1] -ceq 's' -and ($M.StartsWith('Concurrent Mark', $ord) -or $M.StartsWith('Concurrent Rebuild', $ord))) {
        $x = $script:ReGcConcPhase.Match($M)
        if ($x.Success) {
            $ph = $null
            if (-not $script:GcCycleMark.TryGetValue($Id, [ref]$ph)) {
                $ph = [double[]]@([double]::NaN, [double]::NaN)
                $script:GcCycleMark[$Id] = $ph
            }
            $k = 1
            if ($x.Groups['ph'].Value -ceq 'Mark') { $k = 0 }
            $ph[$k] = [double]::Parse($x.Groups['ms'].Value, $script:Inv)
            return
        }
    }
    $x = $script:ReGcConc.Match($M)
    if ($x.Success) {
        $st = $null
        $t0 = $Ticks; $u0 = $Uptime; $l0 = $LineNo; $flags = $script:GF_CONCEND
        if ($script:GcCycleStart.TryGetValue($Id, [ref]$st)) {
            $flags = 0
            $t0 = [long]$st[0]; $u0 = [double]$st[1]; $l0 = [int]$st[2]
            [void]$script:GcCycleStart.Remove($Id)
        }
        Write-GcConcRecord $t0 $u0 $l0 $Id $x.Groups['name'].Value ([double]::Parse($x.Groups['ms'].Value, $script:Inv)) $flags $M
        return
    }
    if ($M.StartsWith('Concurrent Mark Abort', $ord)) {
        Write-GcConcRecord $Ticks $Uptime $LineNo $Id 'Concurrent Mark Abort' ([double]::NaN) $script:GF_MARKABORT $M
        return
    }
    $x = $script:ReGcZgc.Match($M)
    if ($x.Success) {
        $e = New-GcRecord $Ticks $Uptime $LineNo $Id
        $e.Cat = $script:GcCatConc
        $e.Type = 'Garbage Collection'
        $e.Cause = $x.Groups['cause'].Value
        $e.N[$script:GN_HB] = [double]::Parse($x.Groups['b'].Value, $script:Inv)
        $e.N[$script:GN_HA] = [double]::Parse($x.Groups['a'].Value, $script:Inv)
        $e.Raw = $M
        Write-GcRecord $e
    }
}

function Read-GcLegacyLine {
    # JDK 8 以前の形式の 1 行を解析する (Tm: 行頭のタイムスタンプ ($ReGcLegacyTs) の照合結果)
    param([string]$Line, [int]$LineNo, $Tm)
    $ord = [System.StringComparison]::Ordinal
    $tm = $Tm
    if ($tm.Success) {
        $ticks = [long]0
        $up = [double]-1
        $gt = $tm.Groups['t']
        if ($gt.Success) {
            # 日時 (yyyy-MM-ddTHH:mm:ss.fff) を Ticks にする (ログに出力された時刻のまま。タイムゾーンの変換はしない)
            $ts = $gt.Value
            try {
                $ms = 0
                if ($ts.Length -gt 20) { $ms = [int]$ts.Substring(20).PadRight(3, '0').Substring(0, 3) }
                $ticks = ([datetime]::new([int]$ts.Substring(0, 4), [int]$ts.Substring(5, 2), [int]$ts.Substring(8, 2),
                        [int]$ts.Substring(11, 2), [int]$ts.Substring(14, 2), [int]$ts.Substring(17, 2), $ms)).Ticks
            }
            catch { $ticks = [long]0 }
        }
        $gu = $tm.Groups['up']
        if ($gu.Success) { $up = [double]::Parse($gu.Value.Replace(',', '.'), $script:Inv) * 1000 }
        $rest = $Line.Substring($tm.Length)
        if ($null -ne $script:GcLeg) {
            if ($script:GcLeg.Depth -gt 0 -and ($rest.StartsWith('[CMS-concurrent-', $ord) -or $rest.StartsWith('[GC concurrent-', $ord))) {
                # 括弧が閉じていないイベントの途中に割り込んだ並行処理の行 (CMS): 並行処理として記録し、イベントの続きを待つ
                if ($ticks -gt 0) { $script:GcLastTicks = $ticks }; if ($up -ge 0) { $script:GcLastUptime = $up }
                if ($rest.StartsWith('[CMS-concurrent-', $ord)) {
                    $x = $script:ReGcCmsConc.Match($rest)
                    if ($x.Success -and $x.Groups['s'].Success -and $x.Groups['ph'].Value -ceq 'mark') {
                        Write-GcConcRecord $ticks $up $LineNo -1 'CMS-concurrent-mark' ([double]::Parse($x.Groups['s'].Value, $script:Inv) * 1000) 0 $rest
                    }
                }
                return
            }
            # 複数行にわたるイベント (G1 の詳細形式など) の途中で、次のタイムスタンプ付きの行が来た場合は、待っていたイベントを確定する
            Complete-GcLegacy
        }
        if ($ticks -gt 0) { $script:GcLastTicks = $ticks }; if ($up -ge 0) { $script:GcLastUptime = $up }
        if ($rest.StartsWith('[GC', $ord) -or $rest.StartsWith('[Full GC', $ord)) {
            Start-GcLegacy $rest $ticks $up $LineNo
        }
        elseif ($rest.StartsWith('[CMS-concurrent-', $ord)) {
            $x = $script:ReGcCmsConc.Match($rest)
            if ($x.Success -and $x.Groups['s'].Success -and $x.Groups['ph'].Value -ceq 'mark') {
                Write-GcConcRecord $ticks $up $LineNo -1 'CMS-concurrent-mark' ([double]::Parse($x.Groups['s'].Value, $script:Inv) * 1000) 0 $rest
            }
        }
        else {
            $x = $script:ReGcStopped.Match($rest)
            if ($x.Success) {
                Write-GcSafepointRecord $ticks $up ([double]::Parse($x.Groups['s'].Value, $script:Inv) * 1000) ([double]::Parse($x.Groups['r'].Value, $script:Inv) * 1000) ''
            }
        }
        return
    }
    # (タイムスタンプのない、複数行にわたるイベントの続きの行は Read-GcLine で処理する)
    $t = $Line.Trim()
    # JDK 8 の GC ログの先頭 (VM のバージョン・メモリ・コマンドラインのフラグ) と、JVM の終了時のヒープの状態
    $x = $script:ReGcLegVm.Match($t)
    if ($x.Success) { Write-GcInfoRecord $script:GcLastTicks 'VM' $x.Groups['v'].Value; return }
    $x = $script:ReGcLegMem.Match($t)
    if ($x.Success) { Write-GcInfoRecord $script:GcLastTicks 'Memory (OS)' $x.Groups['v'].Value; return }
    $x = $script:ReGcLegFlags.Match($t)
    if ($x.Success) {
        Write-GcInfoRecord $script:GcLastTicks 'CommandLine flags' $x.Groups['v'].Value
        Set-GcRegionFromFlags $x.Groups['v'].Value
        return
    }
    if ($t -ceq 'Heap' -and ($script:GcLastTicks -gt 0 -or $script:GcLastUptime -ge 0)) {
        $e = New-GcRecord $script:GcLastTicks $script:GcLastUptime $LineNo -1
        $e.Cat = $script:GcCatExit
        $e.Type = 'JVM 停止'
        $e.Raw = 'Heap (JVM の終了時のヒープの状態)'
        Write-GcRecord $e
    }
}

function Start-GcLegacy {
    # JDK 8 以前の形式の GC の開始行 ([GC (原因) … / [Full GC (原因) … / [GC pause (原因) (young) … / [GC remark … / [GC cleanup …)
    param([string]$Rest, [long]$Ticks, [double]$Uptime, [int]$LineNo)
    $cm = $script:ReGcLegConc.Match($Rest)
    if ($cm.Success) {
        # G1 の並行処理: [GC concurrent-mark-end, 0.1234567 secs] / [GC concurrent-mark-abort]
        $se = $cm.Groups['se'].Value
        if ($se -ceq 'abort') {
            Write-GcConcRecord $Ticks $Uptime $LineNo -1 'concurrent-mark-abort' ([double]::NaN) $script:GF_MARKABORT $Rest
        }
        elseif ($se -ceq 'end' -and $cm.Groups['ph'].Value -ceq 'mark' -and $cm.Groups['s'].Success) {
            Write-GcConcRecord $Ticks $Uptime $LineNo -1 'concurrent-mark' ([double]::Parse($cm.Groups['s'].Value, $script:Inv) * 1000) 0 $Rest
        }
        return
    }
    # G1 のその他の並行処理の行 ([GC concurrent-string-deduplication, 24.0B->0.0B(24.0B), avg 99.9%, 0.0000243 secs]・
    # [GC concurrent-mark-reset-for-overflow] など) は停止ではない (Young GC として数えると、文字列の重複排除の量を GC 後のヒープ・停止時間と取り違える)
    if ($Rest.StartsWith('[GC concurrent-', [System.StringComparison]::Ordinal)) { return }
    $hm = $script:ReGcLegHead.Match($Rest)
    if (-not $hm.Success) { return }
    $e = New-GcRecord $Ticks $Uptime $LineNo -1
    $k = $hm.Groups['k'].Value
    $w = $hm.Groups['w'].Value.Trim()
    $causes = [System.Collections.Generic.List[string]]::new()
    $subs = [System.Collections.Generic.List[string]]::new()
    foreach ($pm in $script:ReGcParen.Matches($hm.Groups['p'].Value)) {
        $v = $pm.Groups['v'].Value.Trim()
        if ($v -ceq 'young' -or $v -ceq 'mixed' -or $v -ceq 'initial-mark') { $subs.Add($v) }
        elseif ($v.StartsWith('to-space', [System.StringComparison]::Ordinal)) {
            $e.Flags = $e.Flags -bor $script:GF_EVACFAIL
            $subs.Add($v)
        }
        elseif ($v.Length -gt 0) { $causes.Add($v) }
    }
    if ($k -ceq 'Full GC') {
        $e.Cat = $script:GcCatFull
        $e.Type = 'Full GC'
    }
    elseif ($w -ceq 'pause') {
        if ($subs.Contains('mixed')) { $e.Cat = $script:GcCatMixed } else { $e.Cat = $script:GcCatYoung }
        if ($subs.Contains('initial-mark')) { $e.Flags = $e.Flags -bor $script:GF_CONCSTART }
        $e.Type = 'GC pause'
        if ($subs.Count -gt 0) { $e.Type = 'GC pause (' + [string]::Join(') (', $subs.ToArray()) + ')' }
    }
    elseif ($w -ceq 'remark') { $e.Cat = $script:GcCatConcPause; $e.Type = 'GC remark' }
    elseif ($w -ceq 'cleanup') { $e.Cat = $script:GcCatConcPause; $e.Type = 'GC cleanup' }
    elseif ($causes.Contains('CMS Initial Mark')) {
        $e.Cat = $script:GcCatConcPause; $e.Type = 'CMS Initial Mark'
        [void]$causes.Remove('CMS Initial Mark')
    }
    elseif ($causes.Contains('CMS Final Remark')) {
        $e.Cat = $script:GcCatConcPause; $e.Type = 'CMS Final Remark'
        [void]$causes.Remove('CMS Final Remark')
    }
    else {
        $e.Cat = $script:GcCatYoung
        $e.Type = 'GC'
        if ($hm.Groups['dash'].Success) {
            # Parallel GC の昇格失敗 ([GC-- …)
            $e.Type = 'GC--'
            $e.Flags = $e.Flags -bor $script:GF_PROMOFAIL
        }
    }
    if ($causes.Count -gt 0) { $e.Cause = [string]::Join(' / ', $causes.ToArray()) }
    $e.Raw = $Rest
    $e.Text = [System.Text.StringBuilder]::new($Rest)
    $e.Depth = ($Rest.Split('[').Length - $Rest.Split(']').Length)     # [ の数 - ] の数 (括弧が閉じたところで 1 回の GC の終わり)
    $script:GcLeg = $e
    # 1 行で完結する形式 (括弧がすべて閉じて [Times: …] で終わる) はその場で確定する
    if ($e.Depth -le 0 -and $Rest.IndexOf('[Times:', [System.StringComparison]::Ordinal) -ge 0) { Complete-GcLegacy }
}

function Complete-GcLegacy {
    # JDK 8 以前の形式の GC 1 件 (開始行と続きの行) から、停止時間・使用量・CPU 時間を取り出して記録する
    $e = $script:GcLeg
    $script:GcLeg = $null
    if ($null -eq $e) { return }
    $ord = [System.StringComparison]::Ordinal
    $text = $e.Text.ToString()
    $n = $e.N
    $body = $text
    # GC 全体の CPU 時間は最後の [Times: …] (CMS では途中に並行処理の [Times: …] が割り込むことがある)
    $ti = $text.LastIndexOf('[Times:', $ord)
    if ($ti -ge 0) {
        $body = $text.Substring(0, $ti)
        $x = $script:ReGcTimes.Match($text, $ti)
        if ($x.Success) {
            $n[$script:GN_USER] = [double]::Parse($x.Groups['u'].Value, $script:Inv)
            $n[$script:GN_SYS] = [double]::Parse($x.Groups['s'].Value, $script:Inv)
            $n[$script:GN_REAL] = [double]::Parse($x.Groups['r'].Value, $script:Inv)
        }
    }
    # 停止時間: [Times: より前の最後の ", N secs]" (入れ子になった世代ごとの時間ではなく、GC 全体の時間)
    $sm = $script:ReGcSecs.Matches($body)
    if ($sm.Count -gt 0) { $n[$script:GN_PAUSE] = [double]::Parse($sm[$sm.Count - 1].Groups['s'].Value, $script:Inv) * 1000 }
    # G1 の詳細形式: [Eden: 前(容量)->後(容量) Survivors: 前->後 Heap: 前(容量)->後(容量)]
    $g1 = $null
    if ($body.IndexOf('[Eden:', $ord) -ge 0) { $g1 = $script:ReGcLegG1Heap.Match($body) }
    if ($null -ne $g1 -and $g1.Success) {
        $gg = $g1.Groups
        $n[$script:GN_EB] = ([double]::Parse($gg['eb'].Value, $script:Inv) * $script:GcUnitMb[$gg['ebu'].Value])
        $n[$script:GN_EA] = ([double]::Parse($gg['ea'].Value, $script:Inv) * $script:GcUnitMb[$gg['eau'].Value])
        $n[$script:GN_EC] = ([double]::Parse($gg['ec'].Value, $script:Inv) * $script:GcUnitMb[$gg['ecu'].Value])
        $n[$script:GN_SB] = ([double]::Parse($gg['sb'].Value, $script:Inv) * $script:GcUnitMb[$gg['sbu'].Value])
        $n[$script:GN_SA] = ([double]::Parse($gg['sa'].Value, $script:Inv) * $script:GcUnitMb[$gg['sau'].Value])
        $n[$script:GN_HB] = ([double]::Parse($gg['hb'].Value, $script:Inv) * $script:GcUnitMb[$gg['hbu'].Value])
        $n[$script:GN_HA] = ([double]::Parse($gg['ha'].Value, $script:Inv) * $script:GcUnitMb[$gg['hau'].Value])
        $n[$script:GN_HC] = ([double]::Parse($gg['hc'].Value, $script:Inv) * $script:GcUnitMb[$gg['hcu'].Value])
        $n[$script:GN_YB] = $n[$script:GN_EB] + $n[$script:GN_SB]
        $n[$script:GN_YA] = $n[$script:GN_EA] + $n[$script:GN_SA]
        $n[$script:GN_OB] = [Math]::Max(0.0, $n[$script:GN_HB] - $n[$script:GN_YB])
        $n[$script:GN_OA] = [Math]::Max(0.0, $n[$script:GN_HA] - $n[$script:GN_YA])
    }
    # CMS の Initial Mark / Remark: [1 CMS-initial-mark: Old の使用量(容量)] ヒープの使用量(容量)
    $cmk = $null
    if ($body.IndexOf('CMS-', $ord) -ge 0) { $cmk = $script:ReGcCmsMark.Match($body) }
    if ($null -ne $cmk -and $cmk.Success) {
        if ($script:GcGenKind.Length -eq 0) { Set-GcGenKind 'CMS' $e.Ticks }
        $o = [double]::Parse($cmk.Groups['o'].Value, $script:Inv) / 1024
        $h = [double]::Parse($cmk.Groups['h'].Value, $script:Inv) / 1024
        $n[$script:GN_OB] = $o; $n[$script:GN_OA] = $o; $n[$script:GN_OC] = [double]::Parse($cmk.Groups['oc'].Value, $script:Inv) / 1024
        $n[$script:GN_HB] = $h; $n[$script:GN_HA] = $h; $n[$script:GN_HC] = [double]::Parse($cmk.Groups['hc'].Value, $script:Inv) / 1024
    }
    # 世代ごと (名前: 前->後(容量)) と、ヒープ全体 (名前のない 前->後(容量) のうち最後のもの) の使用量
    $total = $null
    foreach ($x in $script:ReGcLegTrans.Matches($body)) {
        $name = $x.Groups['name'].Value
        if ($name.Length -gt 0 -and $script:GcGenKind.Length -eq 0) { Set-GcGenKind $name $e.Ticks }
        $b = ([double]::Parse($x.Groups['b'].Value, $script:Inv) * $script:GcUnitMb[$x.Groups['bu'].Value])
        $a = ([double]::Parse($x.Groups['a'].Value, $script:Inv) * $script:GcUnitMb[$x.Groups['au'].Value])
        $c = ([double]::Parse($x.Groups['c'].Value, $script:Inv) * $script:GcUnitMb[$x.Groups['cu'].Value])
        if ($name.Length -eq 0) {
            $total = @($b, $a, $c)
        }
        elseif ($script:ReGcYoungName.IsMatch($name)) {
            if ([double]::IsNaN($n[$script:GN_YB])) { $n[$script:GN_YB] = $b; $n[$script:GN_YA] = $a; $n[$script:GN_YC] = $c }
            if ($name.IndexOf('promotion failed', $ord) -ge 0) { $e.Flags = $e.Flags -bor $script:GF_PROMOFAIL }
        }
        elseif ($script:ReGcOldName.IsMatch($name)) {
            $n[$script:GN_OB] = $b; $n[$script:GN_OA] = $a; $n[$script:GN_OC] = $c
        }
        elseif ($script:ReGcMetaName.IsMatch($name)) {
            # JDK 8 の Metaspace の括弧内の値は予約済みのサイズのため、コミットの値には使わない
            $n[$script:GN_MB] = $b; $n[$script:GN_MA] = $a
        }
    }
    if ($null -ne $total -and [double]::IsNaN($n[$script:GN_HB])) {
        $n[$script:GN_HB] = $total[0]; $n[$script:GN_HA] = $total[1]; $n[$script:GN_HC] = $total[2]
    }
    # Old の値がなく、ヒープ全体と Young の値がある場合は差から求める (Parallel / Serial / CMS の Young GC)
    if ([double]::IsNaN($n[$script:GN_OB]) -and -not [double]::IsNaN($n[$script:GN_HB]) -and -not [double]::IsNaN($n[$script:GN_YB])) {
        $n[$script:GN_OB] = [Math]::Max(0.0, $n[$script:GN_HB] - $n[$script:GN_YB])
        $n[$script:GN_OA] = [Math]::Max(0.0, $n[$script:GN_HA] - $n[$script:GN_YA])
    }
    if ($body.IndexOf('promotion failed', $ord) -ge 0) { $e.Flags = $e.Flags -bor $script:GF_PROMOFAIL }
    if ($body.IndexOf('concurrent mode failure', $ord) -ge 0) {
        $e.Flags = $e.Flags -bor $script:GF_CMFAIL
        # CMS の concurrent mode failure: Young GC の途中で Old 領域全体を停止して回収する (実質的な Full GC)
        if ($e.Cat -eq $script:GcCatYoung) {
            $e.Cat = $script:GcCatFull
            $e.Type = 'GC (concurrent mode failure)'
        }
    }
    if ($body.IndexOf('to-space exhausted', $ord) -ge 0 -or $body.IndexOf('to-space overflow', $ord) -ge 0 -or $body.IndexOf('[Evacuation Failure', $ord) -ge 0) {
        $e.Flags = $e.Flags -bor $script:GF_EVACFAIL
    }
    if ($body.IndexOf('GC Workers:', $ord) -ge 0) {
        $wm = $script:ReGcGcWorkers.Match($body)
        if ($wm.Success) { $n[$script:GN_WORK] = [double]::Parse($wm.Groups['n'].Value, $script:Inv) }
    }
    Write-GcRecord $e
}

function Complete-GcFile {
    # GC ログのファイルの終わり: 待っていたイベントを確定し、稼働時間だけが出力されているログの時刻の基準を記録する
    param($File, $Fast)
    if ($null -ne $script:GcLeg) { Complete-GcLegacy }
    Complete-GcPending -Drop
    if ($null -ne $Fast) {
        # C# で解析した統合ログの行の状態を合わせる (1 つのファイルに統合ログと JDK 8 以前の形式が混在することはほぼないため、統合ログの側を優先する)
        $Fast.Finish()
        $script:CkGc += $Fast.GcCount
        if ($Fast.NeedAnchor) { $script:GcNeedAnchor = $true }
        if ($Fast.Lines -gt 0) {
            if ($Fast.LastUptime -ge 0) { $script:GcLastUptime = $Fast.LastUptime }
            if ($Fast.LastTicks -gt 0) { $script:GcLastTicks = $Fast.LastTicks }
        }
    }
    if ($script:GcNeedAnchor -and $script:GcLastUptime -ge 0) {
        # 最後の行の稼働時間 = zip エントリの更新日時 とみなす
        $w = $script:Ckpt
        $w.Write([byte]10)
        $w.Write([long]$File.Entry.LastWriteTime.DateTime.Ticks)
        $w.Write([double]$script:GcLastUptime)
        $script:GcAnchorTicks = [long]$File.Entry.LastWriteTime.DateTime.Ticks
    }
}

#endregion

#region ---------- GC ログの集計 ----------
# JVM (コンテナ / ECS サービス / ECS タスクID のフォルダー) ごとに GC イベントを集め、時刻順に並べて、
# 割り当て量・昇格量・前回の GC からの間隔・JVM の再起動を求め、1 分ごとの集計・統計値・GC一覧の行・所見 (状況の説明) を作成する。
# 同じ JVM の gc.log* は対象ファイルの並び順 (コンテナ・サービス・タスクID 順) で連続しているため、
# 次の JVM のファイルに移った時点で前の JVM を確定し、イベントを解放する (メモリの使用量を抑えるため)。

# 1 分ごとの集計の項目 (GA_*。合計・最大・最小・最新の値)
$GA_CNT = 0; $GA_YOUNG = 1; $GA_MIXED = 2; $GA_FULL = 3; $GA_CONCP = 4; $GA_OTHER = 5; $GA_CONC = 6
$GA_PSUM = 7; $GA_PMAX = 8
$GA_HBMAX = 9; $GA_HAMIN = 10; $GA_HAMAX = 11; $GA_HASUM = 12; $GA_HACNT = 13; $GA_HCMAX = 14
$GA_YALAST = 15; $GA_OALAST = 16; $GA_HUMLAST = 17; $GA_METALAST = 18; $GA_METACLAST = 19
$GA_ALLOC = 20; $GA_PROMO = 21; $GA_USER = 22; $GA_SYS = 23; $GA_REAL = 24
$GA_EVAC = 25; $GA_HUMGC = 26; $GA_SYSGC = 27; $GA_SPSUM = 28; $GA_SPMAX = 29; $GA_SPCNT = 30; $GA_HCLAST = 31
$GA_ALLOCMS = 32          # 割り当て量を測定した間隔 (ミリ秒)。速度は割り当て量 ÷ この間隔であり、60 秒では割らない
$GA_TGTX = 33             # 停止時間の目標 (GcRules.PauseTargetMs) を超えた停止の回数
$GA_TTSPMAX = 34          # 安全点に到達するまでの時間 (TTSP) の最大 (ms)
$GA_PROMOMS = 35; $GA_PROMOMEASURED = 36  # 割り当てと昇格の両方を測定できた間隔と昇格量
$GA_RESTART = 37          # 時系列の最終値は最後の再起動以後の値だけを引き継ぐ
$GaCount = 38
$GaTemplate = New-Object double[] $GaCount
foreach ($i in @($GA_PMAX, $GA_HBMAX, $GA_HAMIN, $GA_HAMAX, $GA_HCMAX, $GA_YALAST, $GA_OALAST, $GA_HUMLAST, $GA_METALAST, $GA_METACLAST, $GA_SPMAX, $GA_HCLAST, $GA_TTSPMAX)) {
    $GaTemplate[$i] = [double]::NaN
}
$GaMaxFields = @($GA_PMAX, $GA_HBMAX, $GA_HAMAX, $GA_HCMAX, $GA_SPMAX, $GA_RESTART, $GA_TTSPMAX)
$GaLastFields = @($GA_HCLAST, $GA_YALAST, $GA_OALAST, $GA_HUMLAST, $GA_METALAST, $GA_METACLAST)
$GaSumFields = @($GA_CNT, $GA_YOUNG, $GA_MIXED, $GA_FULL, $GA_CONCP, $GA_OTHER, $GA_CONC, $GA_PSUM, $GA_HASUM, $GA_HACNT,
    $GA_ALLOC, $GA_ALLOCMS, $GA_PROMO, $GA_PROMOMS, $GA_PROMOMEASURED, $GA_USER, $GA_SYS, $GA_REAL, $GA_EVAC, $GA_HUMGC, $GA_SYSGC, $GA_SPSUM, $GA_SPCNT, $GA_TGTX)

# 所見の重要度
$SevInfo = 0; $SevNote = 1; $SevWarn = 2; $SevCrit = 3
$SevLabels = @('情報', '注意', '警告', '重大')
$SevAssess = @('良好', '注意', '警告', '重大')       # JVM ごとの総合評価 (所見の最も高い重要度)

function Get-GcLevelText {
    # 評価レベル (-1 = 評価不可 / 0 = 良好 / 1 = 注意 / 2 = 警告 / 3 = 重大) を表示文字列へ変換する (PS の負添字 [-1] を避ける)
    param([int]$Level)
    if ($Level -lt 0) { return '評価不可' }
    if ($Level -ge $script:SevAssess.Length) { return $script:SevAssess[$script:SevAssess.Length - 1] }
    return $script:SevAssess[$Level]
}

function Get-GcLevelStyle {
    param([int]$Level)
    if ($Level -lt 0) { return $script:S_SEV_INFO }
    if ($Level -ge $script:SevStyles.Length) { return $script:SevStyles[$script:SevStyles.Length - 1] }
    return $script:SevStyles[$Level]
}

function Get-GcAssessText {
    # Severity = -1 (対象期間内に測定記録なし・指摘なし) を安全に「評価不可」へ写す (PS の負添字 [-1] を避ける)
    param($Jvm)
    return (Get-GcLevelText ([int]$Jvm.Severity))
}

function Get-GcAssessStyle {
    param($Jvm)
    return (Get-GcLevelStyle ([int]$Jvm.Severity))
}

# GC一覧の列 (行データ内の位置): GN_* の値をそのまま出力する列
$GcListMap = @(
    @(11, $GN_PAUSE), @(12, $GN_DUR), @(13, $GN_HB), @(14, $GN_HA), @(16, $GN_HC), @(18, $GN_YB), @(19, $GN_YA), @(20, $GN_OB), @(21, $GN_OA),
    @(22, $GN_HUB), @(23, $GN_HUA), @(24, $GN_EB), @(25, $GN_EA), @(26, $GN_EC), @(27, $GN_SB), @(28, $GN_SA), @(29, $GN_MB), @(30, $GN_MA), @(31, $GN_MC),
    @(32, $GN_USER), @(33, $GN_SYS), @(34, $GN_REAL), @(35, $GN_WORK), @(36, $GN_PPRE), @(37, $GN_PEVAC), @(38, $GN_PPOST), @(39, $GN_POTHER)
)
$GcListWidth = 48
$GcListMapDst = [int[]]@($GcListMap | ForEach-Object { $_[0] })      # (高速化の処理 (C#) の Rows.CopyGcNums に渡す、GcListMap の列と項目の位置)
$GcListMapSrc = [int[]]@($GcListMap | ForEach-Object { $_[1] })

function Get-GcJvm {
    # GC イベントの登録先の JVM (ファイルのコンテナ / サービス / タスクID) を返す。JVM が変わった場合は前の JVM を確定する
    param($File)
    $key = $File.Container + '|' + $File.Service + '|' + $File.Task
    $cur = $script:GcCur
    if ($null -ne $cur -and $cur.BaseKey -eq $key -and -not $cur.Done) {
        if ($cur.LastFile -ne $File.RelPath) { $cur.Files.Add($File.RelPath); $cur.LastFile = $File.RelPath }
        return $cur
    }
    if ($null -ne $cur -and -not $cur.Done) { Complete-GcJvm $cur }
    $seg = 1
    $uniq = $key
    while ($script:GcJvmMap.ContainsKey($uniq)) {
        # 同じ JVM のファイルが連続していない場合 (通常は発生しない) は、別の区切りとして扱う
        $seg++
        $uniq = $key + '#' + $seg
    }
    $label = $File.Container + ' / ' + $File.Service + ' / ' + $File.Task
    if ($seg -gt 1) { $label += (' ({0})' -f $seg) }
    $jvm = @{
        Key = $uniq; BaseKey = $key; No = $script:GcJvms.Count + 1; Label = $label
        Container = $File.Container; Service = $File.Service; Task = $File.Task
        Files = (New-Object System.Collections.Generic.List[string]); LastFile = $File.RelPath
        Events = (New-Object System.Collections.Generic.List[object])
        Safepoints = (New-Object System.Collections.Generic.List[object])
        Infos = [ordered]@{}
        Minutes = (New-Object 'System.Collections.Generic.SortedDictionary[long,double[]]')
        Done = $false; UptimeOnly = $false
        Deep = $null; Insights = $null      # GC の詳細分析 (Complete-GcDeep) と GC考察 (Get-GcInsights)
    }
    $jvm.Files.Add($File.RelPath)
    $script:GcJvmMap[$uniq] = $jvm
    $script:GcJvms.Add($jvm)
    $script:GcCur = $jvm
    return $jvm
}

function Add-GcEvent {
    # 再開用ファイルから読み戻した GC イベント 1 件を、JVM に登録する
    param($File, [long]$Ticks, [double]$Uptime, [int]$LineNo, [int]$Id, [int]$Cat, [string]$Type, [string]$Cause, [int]$Flags, [string]$Note, [string]$Raw, [double[]]$N)
    $jvm = Get-GcJvm $File
    if ($script:GcFileFirst -lt 0) { $script:GcFileFirst = $jvm.Events.Count }
    $jvm.Events.Add(@($Ticks, $Uptime, $Cat, $Type, $Cause, $Id, $File.RelPath, $LineNo, $Flags, $Note, $Raw, $N, $File))
    if ($Cat -le $script:GcCatConc) {
        $File.GcEvents++
        $script:GcEventTotal++
    }
}

function Add-GcInfo {
    # JVM の設定 (GC 方式・バージョン・ヒープサイズなど) を登録する (同じ項目は後の値で上書きする)
    param($File, [long]$Ticks, [string]$Key, [string]$Value)
    $jvm = Get-GcJvm $File
    $jvm.Infos[$Key] = $Value
}

function Add-GcSafepoint {
    param($File, [long]$Ticks, [double]$Uptime, [double]$TotalMs, [double]$ReachMs, [string]$Op)
    $jvm = Get-GcJvm $File
    if ($script:GcFileSpFirst -lt 0) { $script:GcFileSpFirst = $jvm.Safepoints.Count }
    $jvm.Safepoints.Add(@($Ticks, $Uptime, $TotalMs, $ReachMs, $Op))
}

function Resolve-GcUptime {
    # 稼働時間だけが出力されている GC ログ: 時刻 = 基準の時刻 (zip エントリの更新日時) - (最後の行の稼働時間 - その行の稼働時間)
    param($File, [long]$Anchor, [double]$LastUptime)
    $jvm = $script:GcCur
    if ($null -eq $jvm -or $jvm.Done) { return }
    if ($script:GcFileFirst -ge 0) {
        for ($i = $script:GcFileFirst; $i -lt $jvm.Events.Count; $i++) {
            $ev = $jvm.Events[$i]
            if ([long]$ev[0] -le 0 -and [double]$ev[1] -ge 0) {
                $t = $Anchor - [long](($LastUptime - [double]$ev[1]) * 10000)
                if ($t -gt 0) { $ev[0] = $t }
            }
        }
    }
    if ($script:GcFileSpFirst -ge 0) {
        for ($i = $script:GcFileSpFirst; $i -lt $jvm.Safepoints.Count; $i++) {
            $sp = $jvm.Safepoints[$i]
            if ([long]$sp[0] -le 0 -and [double]$sp[1] -ge 0) {
                $t = $Anchor - [long](($LastUptime - [double]$sp[1]) * 10000)
                if ($t -gt 0) { $sp[0] = $t }
            }
        }
    }
    $jvm.UptimeOnly = $true
}

function Resolve-GcJvmInfo {
    # GC ログの先頭の情報 (Using … / Version / Heap Max Capacity / CommandLine flags など) から、JVM の設定を求める
    param($Jvm)
    $info = $Jvm.Infos
    $flags = ''
    if ($info.Contains('CommandLine flags')) { $flags = [string]$info['CommandLine flags'] }
    # GC 方式
    $gc = ''
    if ($info.Contains('GC')) { $gc = [string]$info['GC'] }
    if ($gc.Length -eq 0 -and $flags.Length -gt 0) {
        $m = $script:ReGcFlagGc.Match($flags)
        if ($m.Success) {
            $gc = @{ UseG1GC = 'G1'; UseParallelGC = 'Parallel'; UseParallelOldGC = 'Parallel'; UseConcMarkSweepGC = 'Concurrent Mark Sweep'
                UseSerialGC = 'Serial'; UseZGC = 'The Z Garbage Collector'; UseShenandoahGC = 'Shenandoah' }[$m.Groups['g'].Value]
        }
    }
    # JVM の起動時の行 (Using …) と CommandLine flags の GC の指定がない場合 (ローテーションで GC ログの先頭が残っていない場合など) は、
    # ヒープの世代の名前 (PSYoungGen / DefNew / ParNew など) から推定する
    if ($gc.Length -eq 0 -and $info.Contains($script:GcGenInfoKey)) { $gc = [string]$info[$script:GcGenInfoKey] }
    if ($gc.Length -eq 0 -and $flags.Length -gt 0) { $gc = 'Parallel' }        # CommandLine flags に GC の指定がない JDK 8 の既定 (サーバークラスのマシン)
    if ($gc.Length -eq 0) {
        # GC の種別の書式から推定する
        foreach ($ev in $Jvm.Events) {
            $t = [string]$ev[3]
            if ($t.StartsWith('GC pause', [System.StringComparison]::Ordinal) -or $t -match '^Pause Young \((?:Normal|Mixed|Concurrent Start|Prepare Mixed)\)' -or $t -ceq 'Pause Remark') { $gc = 'G1'; break }
            if ($t.StartsWith('CMS', [System.StringComparison]::Ordinal)) { $gc = 'Concurrent Mark Sweep'; break }
        }
    }
    $gcName = $gc
    if ($gc -ceq 'G1') { $gcName = 'G1 GC' }
    elseif ($gc -ceq 'Parallel') { $gcName = 'Parallel GC' }
    elseif ($gc -ceq 'Serial') { $gcName = 'Serial GC' }
    elseif ($gc -ceq 'Concurrent Mark Sweep') { $gcName = 'CMS (Concurrent Mark Sweep)' }
    elseif ($gc -ceq 'The Z Garbage Collector') { $gcName = 'ZGC' }
    elseif ($gc.Length -eq 0) { $gcName = '不明' }
    $Jvm.Gc = $gcName
    $Jvm.IsG1 = ($gc -ceq 'G1')
    # Full GC が通常の動作の一部である GC 方式か (Parallel / Serial は Old 領域を Full GC で回収する)
    $Jvm.FullIsNormal = ($gc -ceq 'Parallel' -or $gc -ceq 'Serial')
    # 最大ヒープ (MB)
    $max = [double]::NaN
    if ($info.Contains('Heap Max Capacity')) { $max = Get-GcSizeMb ([string]$info['Heap Max Capacity']) }
    if ([double]::IsNaN($max) -and $info.Contains('Max Capacity')) { $max = Get-GcSizeMb ([string]$info['Max Capacity']) }
    if ([double]::IsNaN($max) -and $info.Contains('Heap address')) {
        $m = $script:ReGcHeapAddrSize.Match([string]$info['Heap address'])
        if ($m.Success) { $max = [double]::Parse($m.Groups['v'].Value, $script:Inv) }
    }
    if ([double]::IsNaN($max) -and $flags.Length -gt 0) {
        $max = Get-GcFlagSizeMb $flags $script:ReGcFlagMax
        if ([double]::IsNaN($max)) { $max = Get-GcFlagSizeMb $flags $script:ReGcFlagXmx }
    }
    if ($max -le 0) { $max = [double]::NaN }
    $Jvm.HeapMax = $max
    $Jvm.HeapMaxEstimated = $false
    $Jvm.HeapMaxConfigured = $false
    $Jvm.HeapInitConfigured = $false
    $init = [double]::NaN
    if ($info.Contains('Heap Initial Capacity')) { $init = Get-GcSizeMb ([string]$info['Heap Initial Capacity']) }
    if ([double]::IsNaN($init) -and $info.Contains('Initial Capacity')) { $init = Get-GcSizeMb ([string]$info['Initial Capacity']) }
    if ([double]::IsNaN($init) -and $flags.Length -gt 0) {
        $init = Get-GcFlagSizeMb $flags $script:ReGcFlagInit
        if ([double]::IsNaN($init)) { $init = Get-GcFlagSizeMb $flags $script:ReGcFlagXms }
    }
    if ($init -le 0) { $init = [double]::NaN }
    $Jvm.HeapInit = $init
    $serviceConfig = $script:ReportServices[$Jvm.Service]
    $Jvm.Allocation = $null
    if ($null -ne $serviceConfig) { $Jvm.Allocation = $serviceConfig[$Jvm.Container] }
    # バージョン・CPU・メモリ・リージョンサイズ
    $ver = ''
    if ($info.Contains('Version')) { $ver = [string]$info['Version'] }
    elseif ($info.Contains('VM')) {
        $m = $script:ReGcVmVersion.Match([string]$info['VM'])
        if ($m.Success) { $ver = $m.Groups['v'].Value } else { $ver = [string]$info['VM'] }
    }
    $Jvm.Version = $ver
    $Jvm.Cpus = ''
    if ($info.Contains('CPUs')) { $Jvm.Cpus = [string]$info['CPUs'] }
    $Jvm.MemoryMiB = [double]::NaN
    $Jvm.MemorySource = 'GC ログ'
    if ($info.Contains('Memory')) { $Jvm.MemoryMiB = Get-GcSizeMb ([string]$info['Memory']) }
    if ($null -ne $Jvm.Allocation) {
        if (-not $ver) { $Jvm.Version = $script:ReportConfig.Java + ' (構成前提)' }
        if (-not $Jvm.Cpus) { $Jvm.Cpus = ('{0} vCPU (割り当ての前提)' -f $Jvm.Allocation.VCpu) }
        if ([double]::IsNaN($Jvm.MemoryMiB) -or $Jvm.MemoryMiB -le 0) {
            $Jvm.MemoryMiB = $Jvm.Allocation.MemoryGiB * 1024
            $Jvm.MemorySource = 'コンテナの構成前提'
        }
    }
    $region = ''
    if ($info.Contains('Heap Region Size')) { $region = [string]$info['Heap Region Size'] }
    elseif ($info.Contains('Heap region size')) { $region = [string]$info['Heap region size'] }
    elseif ($flags.Length -gt 0) {
        $regionMb = Get-GcFlagSizeMb $flags $script:ReGcFlagRegion
        if (-not [double]::IsNaN($regionMb)) { $region = ($regionMb.ToString('0.###', $script:Inv) + 'M') }
    }
    $Jvm.Region = $region
    # 設定の一覧 (GC分析シートに表示する)
    $sb = New-Object System.Text.StringBuilder
    foreach ($k in $info.Keys) {
        if ($sb.Length -gt 0) { [void]$sb.Append("`n") }
        [void]$sb.Append($k).Append(': ').Append([string]$info[$k])
    }
    $Jvm.ConfigText = $sb.ToString()
}

function Format-GcNum {
    param([double]$Value, [int]$Decimals = 1)
    if ([double]::IsNaN($Value)) { return '-' }
    return $Value.ToString(('N{0}' -f $Decimals), $script:Inv)
}

function Format-GcPreciseNum {
    # 判定に使ったしきい値や停止時間を、丸めによって異なる数値 (例: 0.5 ms → 0 ms) で表示しない。
    param([double]$Value, [int]$Decimals = 0)
    if ([double]::IsNaN($Value)) { return '-' }
    if ([Math]::Round($Value, $Decimals) -ne $Value) { return $Value.ToString('G', $script:Inv) }
    return Format-GcNum $Value $Decimals
}

function Format-GcTime {
    param([long]$Ticks)
    if ($Ticks -le 0) { return '-' }
    return ([datetime]::new($Ticks)).ToString('yyyy/MM/dd HH:mm:ss')
}

function Get-GcCellValue {
    param([double]$Value)
    if ([double]::IsNaN($Value)) { return $null }
    return $Value
}

function Get-GcCauseText {
    # GC の原因・種別の説明 (GC原因別シートに表示する)
    param([int]$Cat, [string]$Type, [string]$Cause)
    $c = $Cause
    if ($c.Length -eq 0) { $c = $Type }
    if ($Cat -eq $script:GcCatConc) {
        if ($Type -match 'Abort|abort') { return '並行マーキングが完了する前にヒープが満杯になり、中止されました。直後に Full GC が発生します (ヒープ不足)。' }
        if ($Type -ceq 'Garbage Collection') { return 'ZGC の GC サイクル (アプリケーションと並行して実行。停止は Pause Mark Start などの短い停止のみ)。' }
        return 'Old 領域の使用率がしきい値 (G1 の IHOP など) を超えたため、アプリケーションと並行して生存オブジェクトをマーキングした処理です (停止しません)。'
    }
    if ($c -match 'G1 Evacuation Pause') { return 'Eden 領域が満杯になったため、生き残ったオブジェクトを Survivor / Old 領域へ移動 (退避) した通常の GC です。' }
    if ($c -match 'Humongous') { return 'リージョンサイズの半分以上の巨大オブジェクト (Humongous) の割り当て時に実行された GC です。大きな配列・文字列を生成している処理があります。' }
    if ($c -match 'Metadata GC Threshold') { return 'メタスペースの使用量がしきい値 (MetaspaceSize) に達したため実行された GC です。起動直後の発生は正常で、継続的に発生する場合はクラスの増加 (再デプロイ・動的プロキシ) に注意が必要です。' }
    if ($c -match 'Last ditch') { return 'メタスペースが不足し、OutOfMemoryError を避けるために最後に実行された GC です (重大)。' }
    if ($c -match 'System\.gc') { return 'アプリケーション・ライブラリ (RMI の分散 GC など) から System.gc() が呼ばれたため実行された GC です。' }
    if ($c -match 'GCLocker') { return 'JNI のクリティカル領域の実行中に保留されていた GC です。' }
    if ($c -match 'Heap Dump|Heap Inspection|Diagnostic Command|jcmd') { return 'ヒープダンプ・jmap・jcmd などの診断操作によって実行された GC です。' }
    if ($c -match 'G1 Compaction Pause') { return 'G1 の Full GC (ヒープ全体の圧縮) です。退避失敗などで空き領域を確保できなかった場合に実行されます。' }
    if ($c -match 'G1 Preventive Collection') { return '退避失敗を防ぐために早めに実行された G1 の GC です (JDK 17 以降)。' }
    if ($c -match 'G1 Periodic Collection') { return '一定時間 GC がない場合に実行される定期的な GC です (G1PeriodicGCInterval)。' }
    if ($c -match 'Ergonomics') { return 'Parallel GC の自動調整により、Old 領域の回収が必要と判断されたため実行された Full GC です。' }
    if ($c -match 'Allocation Failure') {
        if ($Cat -eq $script:GcCatFull) { return 'ヒープ全体に新しいオブジェクトを割り当てる空きがなくなったため実行された Full GC です。ヒープ不足・メモリリークの可能性があります。' }
        return 'Young 領域 (Eden) が満杯になり、新しいオブジェクトを割り当てられなかったため実行された通常の GC です。'
    }
    if ($c -match 'Allocation Rate|Proactive|Warmup|High Usage|Timer|Allocation Stall') { return 'ZGC / Shenandoah の GC の開始条件 (割り当て速度・使用率・時間) によって開始された GC です。' }
    if ($Type -match 'Remark|remark') { return '並行マーキングの最終段階 (参照の処理・クラスのアンロードなど) の短い停止です。' }
    if ($Type -match 'Cleanup|cleanup') { return '並行マーキングのあとに、空になった領域を解放する短い停止です。' }
    if ($Type -match 'Initial Mark') { return '並行マーキングの開始時の短い停止です。' }
    if ($Cat -eq $script:GcCatMixed) { return 'Young 領域と、ゴミの多い Old 領域の一部をあわせて回収する G1 の停止です (並行マーキングのあとに数回続く)。' }
    if ($Cat -eq $script:GcCatFull) { return 'ヒープ全体を回収・圧縮する長い停止です。' }
    if ($Cat -eq $script:GcCatYoung) { return 'Young 領域を回収する通常の GC です。' }
    return ''
}

function Add-GcCause {
    # GC原因別の集計 (区分 × 種別 × 原因)
    param($Dict, [int]$Cat, [string]$Type, [string]$Cause, [double]$Pause, [long]$Ticks)
    $key = [string]$Cat + '|' + $Type + '|' + $Cause
    $c = $null
    if (-not $Dict.TryGetValue($key, [ref]$c)) {
        # (回数のキーを Count にすると Hashtable の Count プロパティと紛らわしいため Num とする)
        $c = @{ Cat = $Cat; Type = $Type; Cause = $Cause; Num = 0; Sum = 0.0; Max = [double]::NaN; PauseCnt = 0; First = $Ticks; Last = $Ticks }
        $Dict.Add($key, $c)
    }
    $c.Num++
    if ($Ticks -lt $c.First) { $c.First = $Ticks }
    if ($Ticks -gt $c.Last) { $c.Last = $Ticks }
    if (-not [double]::IsNaN($Pause)) {
        $c.Sum += $Pause
        $c.PauseCnt++
        if ([double]::IsNaN($c.Max) -or $Pause -gt $c.Max) { $c.Max = $Pause }
    }
}

function Merge-GcAgg {
    # 1 分ごとの集計を、より大きな区間の集計に加える
    param([double[]]$Dst, [double[]]$Src)
    foreach ($i in $script:GaSumFields) { $Dst[$i] += $Src[$i] }
    foreach ($i in $script:GaMaxFields) {
        $v = $Src[$i]
        if (-not [double]::IsNaN($v) -and ([double]::IsNaN($Dst[$i]) -or $v -gt $Dst[$i])) { $Dst[$i] = $v }
    }
    $v = $Src[$script:GA_HAMIN]
    if (-not [double]::IsNaN($v) -and ([double]::IsNaN($Dst[$script:GA_HAMIN]) -or $v -lt $Dst[$script:GA_HAMIN])) { $Dst[$script:GA_HAMIN] = $v }
    foreach ($i in $script:GaLastFields) {
        if ($Src[$script:GA_RESTART] -gt 0 -or -not [double]::IsNaN($Src[$i])) { $Dst[$i] = $Src[$i] }      # 時刻順に加えるため、後の値で上書きする
    }
}

function Get-GcPercentile {
    # 並べ替え済みの配列のパーセンタイル (nearest-rank)
    param([double[]]$Sorted, [double]$P)
    $n = $Sorted.Length
    if ($n -eq 0) { return [double]::NaN }
    $k = [int][Math]::Ceiling($P * $n / 100) - 1
    if ($k -lt 0) { $k = 0 } elseif ($k -ge $n) { $k = $n - 1 }
    return $Sorted[$k]
}

# ----- GC の詳細分析 (GC考察・GC停止分析・GC停止上位シート・GC時系列の追加列) -----
# Complete-GcJvm がイベントを時刻順に走査する間に、種別ごとの停止時間・停止時間の長い GC・G1 のフェーズ・並行サイクル・
# Mixed GC の終了時点のヒープ・Full GC 後のヒープ・安全点に到達するまでの時間 (TTSP) を集め、Complete-GcDeep で統計値にする。

function New-GcDeep {
    param($Jvm)
    $target = [double]$script:GcRules['PauseTargetMs']
    $targetSrc = 'ツールの既定値 (G1 の -XX:MaxGCPauseMillis の既定値に準拠)'
    if ($script:GcPauseTargetFixed) { $targetSrc = '指定値 (-GcPauseTargetMs / -GcRuleFile)' }
    else {
        $flags = ''
        if ($Jvm.Infos.Contains('CommandLine flags')) { $flags = [string]$Jvm.Infos['CommandLine flags'] }
        $m = $script:ReGcFlagPauseTarget.Match($flags)
        if ($m.Success) {
            $tv = [double]::Parse($m.Groups['v'].Value, $script:Inv)
            if ($tv -gt 0) { $target = $tv; $targetSrc = 'GC ログの -XX:MaxGCPauseMillis' }
        }
    }
    $topN = [int]$script:GcTopPauses
    if ($topN -le 0) { $topN = 20 }
    return @{
        Target = $target; TargetSrc = $targetSrc; TopN = $topN
        Types = (New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[double]]')
        TypeCat = (New-Object 'System.Collections.Generic.Dictionary[string,int]')
        EvacP = (New-Object 'System.Collections.Generic.List[double]')
        HumP = (New-Object 'System.Collections.Generic.List[double]')
        PauseMin = (New-Object 'System.Collections.Generic.Dictionary[long,System.Collections.Generic.List[double]]')
        Top = (New-Object 'System.Collections.Generic.List[object]')
        PhCnt = 0; PhPre = 0.0; PhEvac = 0.0; PhPost = 0.0; PhOther = 0.0; PhPauseSum = 0.0
        FpCnt = 0; Fp = (New-Object double[] 4); FpPauseSum = 0.0
        ConcDur = (New-Object 'System.Collections.Generic.List[double]')
        ConcMark = (New-Object 'System.Collections.Generic.List[double]')
        ConcRebuild = (New-Object 'System.Collections.Generic.List[double]')
        ConcUndo = 0; ConcMaxTicks = [long]0; ConcMax = [double]::NaN
        MarkingEnds = [System.Collections.Generic.SortedDictionary[long,long]]::new()
        MixedRun = 0; MixedLastHa = [double]::NaN; MixedLastTicks = [long]0
        MixedPhases = 0; MixedInPhases = 0; MixedReclaim = 0.0; MixedReclaimCnt = 0
        PostMixed = (New-Object 'System.Collections.Generic.List[object[]]')
        PostFullCnt = 0; PostFullFirst = [double]::NaN; PostFullLast = [double]::NaN
        PostFullMax = [double]::NaN; PostFullMaxTicks = [long]0
        FullPrevHa = [double]::NaN; FullRising = 0; FullLongestRise = 0
        FullPairCnt = 0; FullBeforeSum = 0.0; FullReclaimSum = 0.0; FullNoReductionCnt = 0
        IhopHb = (New-Object 'System.Collections.Generic.List[double]')
        HcPrev = [double]::NaN; HcChanges = 0; HcMin = [double]::NaN; HcMax = [double]::NaN
        ParCnt = 0; ParSum = 0.0; ParEffCnt = 0; ParEffSum = 0.0
        Starved = 0; StarvedFirst = [long]0
        Ttsp = (New-Object 'System.Collections.Generic.List[double]')
        TtspMax = [double]::NaN; TtspMaxTicks = [long]0; TtspMaxOp = ''; TtspGe = 0
        NonGcCnt = 0; NonGcSum = 0.0; NonGcMax = [double]::NaN; NonGcMaxTicks = [long]0; NonGcMaxOp = ''
        Ops = (New-Object 'System.Collections.Generic.Dictionary[string,object[]]')
    }
}

function Complete-GcMixedPhase {
    # Mixed GC の連続 (1 回の並行サイクル後の Mixed GC 群) が終わった時点のヒープ (最後の Mixed GC の GC 後) を記録する
    param($D, [switch]$Drop)
    if ($D.MixedRun -gt 0) {
        $D.MixedPhases++
        if (-not $Drop -and -not [double]::IsNaN($D.MixedLastHa)) { $D.PostMixed.Add([object[]]@([long]$D.MixedLastTicks, [double]$D.MixedLastHa)) }
    }
    $D.MixedRun = 0
    $D.MixedLastHa = [double]::NaN
}

function Reset-GcDeepRun {
    # JVM の起動・再起動: 直前の JVM の Mixed GC の連続・ヒープ容量の比較を引き継がない
    param($D)
    Complete-GcMixedPhase $D -Drop
    $D.HcPrev = [double]::NaN
    $D.FullPrevHa = [double]::NaN
    $D.FullRising = 0
}

function Add-GcDeepPause {
    param($D, [long]$Ticks, [double]$Up, [int]$Cat, [string]$Type, [string]$Cause, [int]$Flags, [double[]]$N, $Ev, [long]$Minute, [double[]]$Agg)
    $p = $N[$script:GN_PAUSE]
    $ha = $N[$script:GN_HA]
    if (-not [double]::IsNaN($p)) {
        $lst = $null
        if (-not $D.Types.TryGetValue($Type, [ref]$lst)) {
            $lst = New-Object 'System.Collections.Generic.List[double]'
            $D.Types.Add($Type, $lst)
            $D.TypeCat[$Type] = $Cat
        }
        $lst.Add($p)
        if (($Flags -band $script:GF_EVACFAIL) -ne 0) { $D.EvacP.Add($p) }
        if ($Cause.IndexOf('Humongous', [System.StringComparison]::Ordinal) -ge 0) { $D.HumP.Add($p) }
        $pm = $null
        if (-not $D.PauseMin.TryGetValue($Minute, [ref]$pm)) {
            $pm = New-Object 'System.Collections.Generic.List[double]'
            $D.PauseMin.Add($Minute, $pm)
        }
        $pm.Add($p)
        if ($p -gt $D.Target) { $Agg[$script:GA_TGTX]++ }
        # 停止時間の長い GC (上位 N 件を停止時間の降順に保持する)
        $top = $D.Top
        if ($top.Count -lt $D.TopN -or $p -gt [double]$top[$top.Count - 1][0]) {
            $item = @($p, $Ticks, $Up, $Cat, $Type, $Cause, $Flags, $N, [string]$Ev[6], [int]$Ev[7])
            $i = $top.Count
            while ($i -gt 0 -and [double]$top[$i - 1][0] -lt $p) { $i-- }
            $top.Insert($i, $item)
            if ($top.Count -gt $D.TopN) { $top.RemoveAt($top.Count - 1) }
        }
        # 50 ms の判定には停止の要約行を使う。秒表示で丸められた Real は並列度の分母にのみ使う。
        $rr = $N[$script:GN_REAL]; $ru = $N[$script:GN_USER]; $rs = $N[$script:GN_SYS]
        if ($p -ge 50 -and $rr -gt 0 -and -not [double]::IsNaN($ru) -and -not [double]::IsNaN($rs)) {
            $parallelism = ($ru + $rs) / $rr
            $D.ParCnt++; $D.ParSum += $parallelism
            # 0.09 秒 / 0.10 秒など、ちょうど 90% の値を浮動小数点の誤差で「未満」にしない。
            if ([Math]::Round($parallelism, 12) -lt 0.9) {
                $D.Starved++
                if ($D.StarvedFirst -eq 0) { $D.StarvedFirst = $Ticks }
            }
            $workers = $N[$script:GN_WORK]
            if ($workers -gt 0) { $D.ParEffCnt++; $D.ParEffSum += $parallelism / $workers * 100 }
        }
    }
    # G1 のフェーズ別の時間 (Young / Mixed GC)
    if (($Cat -eq $script:GcCatYoung -or $Cat -eq $script:GcCatMixed) -and -not [double]::IsNaN($N[$script:GN_PEVAC]) -and -not [double]::IsNaN($p)) {
        $D.PhCnt++
        $D.PhPauseSum += $p
        $D.PhEvac += $N[$script:GN_PEVAC]
        if (-not [double]::IsNaN($N[$script:GN_PPRE])) { $D.PhPre += $N[$script:GN_PPRE] }
        if (-not [double]::IsNaN($N[$script:GN_PPOST])) { $D.PhPost += $N[$script:GN_PPOST] }
        if (-not [double]::IsNaN($N[$script:GN_POTHER])) { $D.PhOther += $N[$script:GN_POTHER] }
    }
    if ($Cat -eq $script:GcCatFull) {
        $anyFp = $false
        for ($k = 0; $k -lt 4; $k++) {
            $v = $N[$script:GN_FP1 + $k]
            if (-not [double]::IsNaN($v)) { $D.Fp[$k] += $v; $anyFp = $true }
        }
        if ($anyFp) {
            $D.FpCnt++
            if (-not [double]::IsNaN($p)) { $D.FpPauseSum += $p }
        }
        if ([double]::IsNaN($ha)) { $D.FullRising = 0 }
        else {
            $D.PostFullCnt++
            if ($D.PostFullCnt -eq 1) { $D.PostFullFirst = $ha }
            $D.PostFullLast = $ha
            if ([double]::IsNaN($D.PostFullMax) -or $ha -gt $D.PostFullMax) { $D.PostFullMax = $ha; $D.PostFullMaxTicks = $Ticks }
            if ($ha -gt $D.FullPrevHa) { $D.FullRising++ } else { $D.FullRising = 1 }
            if ($D.FullRising -gt $D.FullLongestRise) { $D.FullLongestRise = $D.FullRising }
            $hb = $N[$script:GN_HB]
            if (-not [double]::IsNaN($hb)) {
                $D.FullPairCnt++; $D.FullBeforeSum += $hb; $D.FullReclaimSum += $hb - $ha
                if ($ha -ge $hb) { $D.FullNoReductionCnt++ }
            }
        }
        $D.FullPrevHa = $ha
        Complete-GcMixedPhase $D -Drop          # Full GC で Old 領域が回収されるため、Mixed GC の連続は打ち切る
    }
    elseif ($Cat -eq $script:GcCatMixed) {
        $D.MixedRun++
        $D.MixedInPhases++
        $ob = $N[$script:GN_OB]; $oa = $N[$script:GN_OA]
        if (-not [double]::IsNaN($ob) -and -not [double]::IsNaN($oa)) { $D.MixedReclaim += [Math]::Max(0.0, $ob - $oa); $D.MixedReclaimCnt++ }
        $D.MixedLastHa = $ha; $D.MixedLastTicks = $Ticks
    }
    elseif ($Cat -eq $script:GcCatYoung -and $D.MixedRun -gt 0) {
        Complete-GcMixedPhase $D
    }
    # Concurrent Start の GC 前の全ヒープ使用量。Old 領域を基準とする IHOP のしきい値とは別の観測値。
    if (($Flags -band $script:GF_CONCSTART) -ne 0 -and -not [double]::IsNaN($N[$script:GN_HB])) { $D.IhopHb.Add($N[$script:GN_HB]) }
    # ヒープ容量 (確保済み) の変化 (初期ヒープ < 最大ヒープの場合の拡張・縮小)
    $hc = $N[$script:GN_HC]
    if (-not [double]::IsNaN($hc)) {
        if (-not [double]::IsNaN($D.HcPrev) -and [Math]::Abs($hc - $D.HcPrev) -ge 0.5) { $D.HcChanges++ }
        $D.HcPrev = $hc
        if ([double]::IsNaN($D.HcMin) -or $hc -lt $D.HcMin) { $D.HcMin = $hc }
        if ([double]::IsNaN($D.HcMax) -or $hc -gt $D.HcMax) { $D.HcMax = $hc }
    }
}

function Add-GcDeepConc {
    param($D, [long]$Ticks, [string]$Type, [int]$Flags, [double[]]$N)
    $dur = $N[$script:GN_DUR]       # (変数名は大文字・小文字を区別しないため、$D と別の名前にする)
    if (-not [double]::IsNaN($dur)) {
        $D.ConcDur.Add($dur)
        if ($dur -gt 0 -and $Type -cin @('Concurrent Mark Cycle', 'Concurrent Cycle', 'concurrent-mark')) {
            $durationTicks = [long]($dur * 10000)
            $from = $Ticks; $until = $Ticks + $durationTicks
            if (($Flags -band $script:GF_CONCEND) -ne 0 -or $Type -ceq 'concurrent-mark') {
                $from = $Ticks - $durationTicks; $until = $Ticks
            }
            $storedEnd = 0L
            if (-not $D.MarkingEnds.TryGetValue($from, [ref]$storedEnd) -or $until -gt $storedEnd) { $D.MarkingEnds[$from] = $until }
        }
        if ([double]::IsNaN($D.ConcMax) -or $dur -gt $D.ConcMax) { $D.ConcMax = $dur; $D.ConcMaxTicks = $Ticks }
    }
    if (-not [double]::IsNaN($N[$script:GN_CMARK])) { $D.ConcMark.Add($N[$script:GN_CMARK]) }
    if (-not [double]::IsNaN($N[$script:GN_CREBUILD])) { $D.ConcRebuild.Add($N[$script:GN_CREBUILD]) }
    if ($Type.IndexOf('Undo', [System.StringComparison]::Ordinal) -ge 0) { $D.ConcUndo++ }
}

function Add-GcDeepSafepoint {
    param($D, [long]$Ticks, [double]$TotalMs, [double]$ReachMs, [string]$Op, [double[]]$Agg)
    if (-not [double]::IsNaN($ReachMs)) {
        $D.Ttsp.Add($ReachMs)
        if ([double]::IsNaN($D.TtspMax) -or $ReachMs -gt $D.TtspMax) { $D.TtspMax = $ReachMs; $D.TtspMaxTicks = $Ticks; $D.TtspMaxOp = $Op }
        if ($ReachMs -ge [double]$script:GcRules['TtspNoteMs']) { $D.TtspGe++ }
        if ([double]::IsNaN($Agg[$script:GA_TTSPMAX]) -or $ReachMs -gt $Agg[$script:GA_TTSPMAX]) { $Agg[$script:GA_TTSPMAX] = $ReachMs }
    }
    if ($Op.Length -eq 0) { return }       # (JDK 8 の形式は安全点の操作名がない)
    $o = $null
    if (-not $D.Ops.TryGetValue($Op, [ref]$o)) { $o = [object[]]@([int]0, [double]0.0, [double]::NaN, [long]0); $D.Ops.Add($Op, $o) }
    $o[0] = [int]$o[0] + 1; $o[1] = [double]$o[1] + $TotalMs
    if ([double]::IsNaN([double]$o[2]) -or $TotalMs -gt [double]$o[2]) { $o[2] = $TotalMs; $o[3] = $Ticks }
    if (-not $script:ReGcSafepointGcOp.IsMatch($Op)) {
        $D.NonGcCnt++; $D.NonGcSum += $TotalMs
        if ([double]::IsNaN($D.NonGcMax) -or $TotalMs -gt $D.NonGcMax) { $D.NonGcMax = $TotalMs; $D.NonGcMaxTicks = $Ticks; $D.NonGcMaxOp = $Op }
    }
}

function Get-GcHistBin {
    # 停止時間の分布の区分 (0: 10 ms 未満 … 6: 1,000 ms 以上)
    param([double]$P)
    $edges = $script:GcHistEdges
    for ($i = 0; $i -lt $edges.Length; $i++) { if ($P -lt $edges[$i]) { return $i } }
    return $edges.Length
}

function Get-GcPauseStats {
    # 停止時間の一覧の統計値 (回数・合計・平均・P50/P90/P99・最大・目標超過・分布)
    param([string]$Name, [int]$Cat, $List, [double]$Target)
    $a = $List.ToArray()
    [Array]::Sort($a)
    $sum = 0.0; $over = 0; $overSum = 0.0
    $edges = $script:GcHistEdges
    $ne = $edges.Length
    $hist = New-Object int[] ($ne + 1)
    $bin = 0
    foreach ($v in $a) {
        # (並べ替え済みのため、分布の区分は前の値の区分から進めるだけでよい。1 件ごとに関数を呼ばない)
        $sum += $v
        if ($v -gt $Target) { $over++; $overSum += $v }
        while ($bin -lt $ne -and $v -ge $edges[$bin]) { $bin++ }
        $hist[$bin]++
    }
    $n = $a.Length
    $avg = [double]::NaN; $max = [double]::NaN
    if ($n -gt 0) { $avg = $sum / $n; $max = $a[$n - 1] }
    return @{
        Name = $Name; Cat = $Cat; Cnt = $n; Sum = $sum; Avg = $avg
        P50 = (Get-GcPercentile $a 50); P90 = (Get-GcPercentile $a 90); P95 = (Get-GcPercentile $a 95); P99 = (Get-GcPercentile $a 99); Max = $max
        Over = $over; OverSum = $overSum; Hist = $hist
    }
}

function Get-GcRegression {
    # 点列 (x = 時間 (時), y = MB) の回帰直線: 傾き (MB/時)・決定係数・始点と終点の推定値
    param($Xs, $Ys)
    $r = @{ Slope = [double]::NaN; R2 = [double]::NaN; From = [double]::NaN; To = [double]::NaN; Span = 0.0; N = $Xs.Count }
    $n = $Xs.Count
    if ($n -lt 2) { return $r }
    $mx = 0.0; $my = 0.0
    for ($i = 0; $i -lt $n; $i++) { $mx += $Xs[$i]; $my += $Ys[$i] }
    $mx /= $n; $my /= $n
    $sxy = 0.0; $sxx = 0.0; $syy = 0.0
    for ($i = 0; $i -lt $n; $i++) {
        $dx = $Xs[$i] - $mx; $dy = $Ys[$i] - $my
        $sxy += $dx * $dy; $sxx += $dx * $dx; $syy += $dy * $dy
    }
    $r.Span = $Xs[$n - 1] - $Xs[0]
    if ($sxx -le 0) { return $r }
    $r.Slope = $sxy / $sxx
    if ($syy -gt 0) { $r.R2 = [Math]::Min(1.0, ($sxy * $sxy) / ($sxx * $syy)) } else { $r.R2 = 0.0 }
    $r.From = $my + $r.Slope * ($Xs[0] - $mx)
    $r.To = $my + $r.Slope * ($Xs[$n - 1] - $mx)
    return $r
}

function Complete-GcDeep {
    # 詳細分析の統計値を求める (Complete-GcJvm の最後に呼ぶ。HeapMax・RunStart・Full GC の一覧が確定した後)
    param($D, $Jvm, $St, $Overall)
    # ログ末尾・対象期間末尾では Mixed GC の連続が終わったか確認できない。
    Complete-GcMixedPhase $D -Drop
    $target = $D.Target
    # 種別ごとの停止時間 (区分の順、同じ区分は回数の多い順) と、全体・退避失敗・Humongous の停止
    $names = New-Object 'System.Collections.Generic.List[string]'
    foreach ($k in $D.Types.Keys) { $names.Add($k) }
    $keys = New-Object 'string[]' $names.Count
    for ($i = 0; $i -lt $names.Count; $i++) { $keys[$i] = ('{0}|{1:D9}|{2}' -f $D.TypeCat[$names[$i]], (999999999 - $D.Types[$names[$i]].Count), $names[$i]) }
    $arr = $names.ToArray()
    [Array]::Sort($keys, $arr, [StringComparer]::Ordinal)
    $stats = New-Object 'System.Collections.Generic.List[object]'
    $stats.Add($Overall)
    foreach ($nm in $arr) { $stats.Add((Get-GcPauseStats $nm $D.TypeCat[$nm] $D.Types[$nm] $target)) }
    if ($D.EvacP.Count -gt 0) { $stats.Add((Get-GcPauseStats '(再掲) 退避失敗 (to-space exhausted) を伴う停止' -2 $D.EvacP $target)) }
    if ($D.HumP.Count -gt 0) { $stats.Add((Get-GcPauseStats '(再掲) Humongous 割り当てによる停止' -2 $D.HumP $target)) }
    $D.Stats = $stats.ToArray()
    $D.Types = $null; $D.EvacP = $null; $D.HumP = $null

    # 並行サイクル
    $D.ConcDurStats = Get-GcPauseStats '並行サイクル' $script:GcCatConc $D.ConcDur ([double]::MaxValue)
    $D.ConcMarkStats = Get-GcPauseStats 'Concurrent Mark' $script:GcCatConc $D.ConcMark ([double]::MaxValue)
    $D.ConcRebuildStats = Get-GcPauseStats 'Rebuild Remembered Sets' $script:GcCatConc $D.ConcRebuild ([double]::MaxValue)
    # Full GC と G1 の並行マーキングサイクルを、それぞれの時刻順に一度ずつ走査する。
    $D.FullInCycle = 0; $D.FullInCycleFirst = [long]0
    if ($Jvm.IsG1 -and $St.Fulls.Count -gt 0 -and $D.MarkingEnds.Count -gt 0) {
        $cycles = $D.MarkingEnds.GetEnumerator()
        $hasCycle = $cycles.MoveNext()
        $furthestEnd = 0L
        foreach ($f in $St.Fulls) {
            $ft = [long]$f[0]
            while ($hasCycle -and $cycles.Current.Key -le $ft) {
                $furthestEnd = [Math]::Max($furthestEnd, $cycles.Current.Value)
                $hasCycle = $cycles.MoveNext()
            }
            if ($ft -lt $furthestEnd) {
                $D.FullInCycle++
                if ($D.FullInCycleFirst -eq 0) { $D.FullInCycleFirst = $ft }
            }
        }
    }
    $D.MarkingEnds = $null

    # 並行マーキング開始時のヒープ使用率 (最大ヒープに対する割合)
    $D.IhopAvgPct = [double]::NaN; $D.IhopMaxPct = [double]::NaN
    $hm = $Jvm.HeapMax
    if ($D.IhopHb.Count -gt 0 -and -not [double]::IsNaN($hm) -and $hm -gt 0) {
        $s = 0.0; $mx = 0.0
        foreach ($v in $D.IhopHb) { $s += $v; if ($v -gt $mx) { $mx = $v } }
        $D.IhopAvgPct = $s / $D.IhopHb.Count / $hm * 100
        $D.IhopMaxPct = $mx / $hm * 100
    }
    $D.IhopCnt = $D.IhopHb.Count
    $D.IhopHb = $null

    # Mixed GC の終了時点のヒープの増加傾向 (最後の JVM の起動以降)
    $xs = New-Object 'System.Collections.Generic.List[double]'
    $ys = New-Object 'System.Collections.Generic.List[double]'
    foreach ($pt in $D.PostMixed) {
        if ([long]$pt[0] -lt $St.RunStart) { continue }
        $xs.Add(([long]$pt[0] - $St.RunStart) / 36000000000.0)
        $ys.Add([double]$pt[1])
    }
    $D.MixedTrend = Get-GcRegression $xs $ys
    $D.MixedTrend.First = [double]::NaN; $D.MixedTrend.Last = [double]::NaN
    if ($ys.Count -gt 0) { $D.MixedTrend.First = $ys[0]; $D.MixedTrend.Last = $ys[$ys.Count - 1] }

    # 安全点に到達するまでの時間 (TTSP)
    $ta = $D.Ttsp.ToArray()
    [Array]::Sort($ta)
    $D.TtspCnt = $ta.Length
    $D.TtspP50 = Get-GcPercentile $ta 50
    $D.TtspP99 = Get-GcPercentile $ta 99
    $D.Ttsp = $null
    $D.ParEff = [double]::NaN
    if ($D.ParEffCnt -gt 0) { $D.ParEff = [Math]::Round($D.ParEffSum / $D.ParEffCnt, 12) }
    if ($D.ParCnt -gt 0) { $D.ParAvg = $D.ParSum / $D.ParCnt } else { $D.ParAvg = [double]::NaN }

    # JVM の設定 (gc,init / CommandLine flags) のヒープの構成
    $info = $Jvm.Infos
    $D.HeapInit = $Jvm.HeapInit; $D.HeapMin = [double]::NaN
    if ($info.Contains('Heap Min Capacity')) { $D.HeapMin = Get-GcSizeMb ([string]$info['Heap Min Capacity']) }
    $D.Workers = 0
    $w = ''
    if ($info.Contains('Parallel Workers')) { $w = [string]$info['Parallel Workers'] } elseif ($info.Contains('GC Workers')) { $w = [string]$info['GC Workers'] }
    $m = [regex]::Match($w, '\d+')
    if ($m.Success) { $D.Workers = [int]$m.Value }
    $D.CpuAvail = 0
    $m = [regex]::Match([string]$Jvm.Cpus, '(?<t>\d+) total, (?<a>\d+) available')
    if ($m.Success) { $D.CpuAvail = [int]$m.Groups['a'].Value }
}

function Complete-GcJvm {
    # JVM の GC イベントを時刻順に集計し、1 分ごとの集計・統計値・GC原因別・GC一覧の行・所見を作成する (イベントは解放する)
    param($Jvm)
    $Jvm.Done = $true
    Resolve-GcJvmInfo $Jvm
    $outWinGc = 0; $outWinSp = 0; $outWinGcBefore = 0
    if ($script:WinOn) {
        # 対象期間 (ログの終了日の 0:00 ～ 終了時刻) の外の GC イベント・安全点の停止は集計しない
        # (稼働時間だけのログは、更新日時から復元した時刻で判定する。時刻不明のものは従来どおり集計しない)
        $kept = New-Object System.Collections.Generic.List[object]
        foreach ($ev in $Jvm.Events) {
            $t = [long]$ev[0]
            if ($t -gt 0 -and ($t -lt $script:WinStart -or $t -gt $script:WinEnd)) {
                if ([int]$ev[2] -le $script:GcCatConc) {
                    $outWinGc++
                    if ($t -lt $script:WinStart) { $outWinGcBefore++ }     # (開始時刻より前。メモリリークの判定の期間が足りない場合の案内に使う)
                    $script:GcEventTotal--
                    $gf = $ev[12]
                    if ($null -ne $gf) { $gf.GcEvents--; Add-WinOut $gf 'GC' 1 }
                    else { $script:WinOut['GC'] = [long]$script:WinOut['GC'] + 1 }
                }
                continue
            }
            $kept.Add($ev)
        }
        $Jvm.Events = $kept
        $keptSp = New-Object System.Collections.Generic.List[object]
        foreach ($sp in $Jvm.Safepoints) {
            $t = [long]$sp[0]
            if ($t -gt 0 -and ($t -lt $script:WinStart -or $t -gt $script:WinEnd)) { $outWinSp++; continue }
            $keptSp.Add($sp)
        }
        $Jvm.Safepoints = $keptSp
    }
    $Jvm.OutWinGc = $outWinGc
    $Jvm.OutWinGcBefore = $outWinGcBefore
    $Jvm.OutWinSp = $outWinSp
    $evs = $Jvm.Events
    $n = $evs.Count

    # 時刻順に並べる (同時刻は記録順。時刻が不明なイベントは集計しない)
    $keys = New-Object long[] $n
    $order = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $t = [long]$evs[$i][0]
        if ($t -le 0) { $t = [long]::MaxValue }
        $keys[$i] = $t
        $order[$i] = $i
    }
    if ($n -gt 1) {
        [Array]::Sort($keys, $order)
        $i = 0
        while ($i -lt $n) {
            $j = $i + 1
            while ($j -lt $n -and $keys[$j] -eq $keys[$i]) { $j++ }
            if (($j - $i) -gt 1) { [Array]::Sort($order, $i, $j - $i) }
            $i = $j
        }
    }

    $mins = $Jvm.Minutes
    $mt = $script:MinuteTicks
    $cnt = New-Object int[] 8
    $pauses = New-Object System.Collections.Generic.List[double]
    $pauseSum = 0.0
    $pauseGe200 = 0; $pauseGe500 = 0; $pauseGe1000 = 0
    $maxP = [double]::NaN; $maxPTicks = [long]0; $maxPType = ''; $maxPCause = ''
    $maxNF = [double]::NaN; $maxNFTicks = [long]0; $maxNFType = ''; $maxNFCause = ''
    $haMin = [double]::NaN; $haMax = [double]::NaN; $haSum = 0.0; $haCnt = 0
    $hbMax = [double]::NaN; $hcMax = [double]::NaN; $humMax = [double]::NaN
    $fulls = New-Object System.Collections.Generic.List[object]
    $metaFirst = [double]::NaN; $metaLast = [double]::NaN; $metaMax = [double]::NaN; $metaCMax = [double]::NaN
    $allocSum = 0.0; $allocMs = 0.0; $allocCnt = 0
    $promoSum = 0.0; $promoAllocSum = 0.0; $promoMs = 0.0; $promoCnt = 0
    $youngIntSum = 0.0; $youngIntCnt = 0; $lastYoungTicks = [long]0
    $evac = 0; $promoFail = 0; $cmFail = 0; $markAbort = 0; $humGc = 0; $sysGc = 0; $metaGc = 0; $lastDitch = 0; $diagGc = 0
    $evacFirst = [long]0; $sysTimes = New-Object System.Collections.Generic.List[long]
    $userSum = 0.0; $sysSum = 0.0; $realSum = 0.0; $hasCpu = $false
    $concCnt = 0; $concDurSum = 0.0; $concDurMax = [double]::NaN
    $noTime = 0
    $first = [long]0; $last = [long]0
    $prevHa = [double]::NaN; $prevPauseTicks = [long]0; $prevTicks = [long]0; $prevUp = [double]-1
    $starts = New-Object System.Collections.Generic.List[long]
    $restarts = New-Object System.Collections.Generic.List[long]
    $exits = New-Object System.Collections.Generic.List[long]
    $winTicks = [long]$script:GcBaselineMinutes * $mt
    $heapMins = [System.Collections.Generic.SortedDictionary[long,double]]::new()
    # 最後の JVM の起動以降、最初の GC 後のヒープ使用量の記録より後に、Old 領域を回収する GC (Full GC・Mixed GC・並行サイクル) があった回数。
    # 0 の場合、GC 後のヒープの増加は、回収前の不要なオブジェクトが Old 領域に残っているだけの可能性がある (Get-GcLeakAssessment)
    $oldReclaim = 0
    $causes = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $hasAlloc = $false; $hasPromo = $false; $hasMeta = $false; $hasGen = $false; $hasHum = $false
    $listRows = $script:GcListRows
    $firstJvmRow = $listRows.Count
    $used = $script:GcListUsed
    $fastRows = [bool]$script:Fast        # GC一覧の数値列の書き込みに高速化の処理 (C#) を使う
    $label = $Jvm.Label
    $deep = New-GcDeep $Jvm

    foreach ($idx in $order) {
        $ev = $evs[$idx]
        $ticks = [long]$ev[0]
        if ($ticks -le 0) { $noTime++; continue }
        $up = [double]$ev[1]
        $cat = [int]$ev[2]
        $flags = [int]$ev[8]
        $nn = [double[]]$ev[11]
        if ($first -eq 0) { $first = $ticks }
        $last = $ticks

        # JVM の起動・再起動 (Using … の行 / 稼働時間の巻き戻り) と停止
        $mark = ''
        $isStart = ($cat -eq $script:GcCatStart)
        $rewound = ($up -ge 0 -and $prevUp -ge 0 -and $up -le ($prevUp - $script:GcRestartUptimeMs))
        $restarted = ($prevTicks -gt 0 -and ($isStart -or $rewound))
        if ($isStart -or $rewound) {
            $mark = 'JVM 起動'
            if ($restarted) {
                $restarts.Add($ticks)
                $mark = 'JVM 再起動'
                if (-not $isStart) { $mark += ' (稼働時間の巻き戻り)' }
            }
            $starts.Add($ticks)
            $prevUp = -1.0
            $prevHa = [double]::NaN; $prevPauseTicks = 0; $lastYoungTicks = 0
            $heapMins.Clear(); $oldReclaim = 0
            Reset-GcDeepRun $deep
        }
        elseif ($prevTicks -eq 0 -and $up -ge 0 -and $up -lt 120000) {
            $starts.Add($ticks - [long]($up * 10000))       # ログの期間内に起動した JVM (起動時刻は稼働時間から推定)
        }
        if ($up -ge 0) { $prevUp = $up }
        $prevTicks = $ticks
        if ($cat -eq $script:GcCatExit) { $exits.Add($ticks); $mark = 'JVM 停止' }

        $type = [string]$ev[3]
        $cause = [string]$ev[4]
        $row = $null
        $script:GcListTotal++
        if ($listRows.Count -lt $script:MaxGcRows) {
            $row = [object[]]::new($script:GcListWidth)
            $row[0] = [datetime]::new($ticks)
            if ($up -ge 0) { $row[1] = $up / 1000; $used[1] = $true }
            $row[2] = $Jvm.Container; $row[3] = $Jvm.Service; $row[4] = $Jvm.Task; $row[5] = [string]$ev[6]; $row[6] = [int]$ev[7]
            if ([int]$ev[5] -ge 0) { $row[7] = [int]$ev[5]; $used[7] = $true }
            $row[8] = $script:GcCatNames[$cat]; $row[9] = $type
            if ($cause.Length -gt 0) { $row[10] = $cause; $used[10] = $true }
            if ($fastRows) { $script:FastRows::CopyGcNums($row, $used, $nn, $script:GcListMapDst, $script:GcListMapSrc) }
            else {
                foreach ($mp in $script:GcListMap) {
                    $v = $nn[$mp[1]]
                    if (-not [double]::IsNaN($v)) { $row[$mp[0]] = $v; $used[$mp[0]] = $true }
                }
            }
            $noteText = [string]$ev[9]
            if ($mark.Length -gt 0) { if ($noteText.Length -gt 0) { $noteText = $mark + ' / ' + $noteText } else { $noteText = $mark } }
            if ($noteText.Length -gt 0) { $row[45] = $noteText; $used[45] = $true }
            $row[46] = [string]$ev[10]
            $script:GcListSeq++
            $row[47] = [long]$script:GcListSeq
            $listRows.Add($row)
        }
        if ($cat -ge $script:GcCatStart -and -not $restarted) { continue }

        $minute = $ticks - ($ticks % $mt)
        $agg = $null
        if (-not $mins.TryGetValue($minute, [ref]$agg)) {
            $agg = $script:GaTemplate.Clone()
            $mins.Add($minute, $agg)
        }
        if ($restarted) {
            # 同じ分に再起動前の GC があれば、回数・合計を残し、状態の引き継ぎだけを切る。
            $agg[$script:GA_RESTART] = 1
            foreach ($i in $script:GaLastFields) { $agg[$i] = [double]::NaN }
            if ($cat -ge $script:GcCatStart) { continue }
        }

        if ($cat -eq $script:GcCatConc) {
            # 並行サイクル (停止しない)
            $concCnt++
            $agg[$script:GA_CONC]++
            $d = $nn[$script:GN_DUR]
            if (-not [double]::IsNaN($d)) {
                $concDurSum += $d
                if ([double]::IsNaN($concDurMax) -or $d -gt $concDurMax) { $concDurMax = $d }
            }
            if (($flags -band $script:GF_MARKABORT) -ne 0) {
                $markAbort++
                if ($evacFirst -eq 0) { $evacFirst = $ticks }
            }
            elseif ($heapMins.Count -gt 0 -and $type.IndexOf('Undo', [System.StringComparison]::Ordinal) -lt 0) { $oldReclaim++ }
            Add-GcDeepConc $deep $ticks $type $flags $nn
            if ($null -ne $row) {
                if (($flags -band $script:GF_MARKABORT) -ne 0) { $row[44] = '並行マーキング中止'; $used[44] = $true }
            }
            Add-GcCause $causes $cat $type $cause ([double]::NaN) $ticks
            continue
        }

        # ----- 停止 (Young / Mixed / Full / 並行サイクルの停止 / その他) -----
        $cnt[$cat]++
        if (($cat -eq $script:GcCatFull -or $cat -eq $script:GcCatMixed) -and $heapMins.Count -gt 0) { $oldReclaim++ }
        $agg[$script:GA_CNT]++
        $agg[$script:GA_YOUNG + $cat]++
        $p = $nn[$script:GN_PAUSE]
        if (-not [double]::IsNaN($p)) {
            $pauses.Add($p)
            $pauseSum += $p
            if ($p -ge 200.0) { $pauseGe200++ }
            if ($p -ge 500.0) { $pauseGe500++ }
            if ($p -ge 1000.0) { $pauseGe1000++ }
            $agg[$script:GA_PSUM] += $p
            if ([double]::IsNaN($agg[$script:GA_PMAX]) -or $p -gt $agg[$script:GA_PMAX]) { $agg[$script:GA_PMAX] = $p }
            if ([double]::IsNaN($maxP) -or $p -gt $maxP) { $maxP = $p; $maxPTicks = $ticks; $maxPType = $type; $maxPCause = $cause }
            if ($cat -ne $script:GcCatFull -and ([double]::IsNaN($maxNF) -or $p -gt $maxNF)) { $maxNF = $p; $maxNFTicks = $ticks; $maxNFType = $type; $maxNFCause = $cause }
        }
        # ヒープ全体
        $hb = $nn[$script:GN_HB]; $ha = $nn[$script:GN_HA]; $hc = $nn[$script:GN_HC]
        if (-not [double]::IsNaN($hb)) {
            if ([double]::IsNaN($hbMax) -or $hb -gt $hbMax) { $hbMax = $hb }
            if ([double]::IsNaN($agg[$script:GA_HBMAX]) -or $hb -gt $agg[$script:GA_HBMAX]) { $agg[$script:GA_HBMAX] = $hb }
        }
        if (-not [double]::IsNaN($ha)) {
            if ([double]::IsNaN($haMin) -or $ha -lt $haMin) { $haMin = $ha }
            if ([double]::IsNaN($haMax) -or $ha -gt $haMax) { $haMax = $ha }
            $haSum += $ha; $haCnt++
            if ([double]::IsNaN($agg[$script:GA_HAMIN]) -or $ha -lt $agg[$script:GA_HAMIN]) { $agg[$script:GA_HAMIN] = $ha }
            if ([double]::IsNaN($agg[$script:GA_HAMAX]) -or $ha -gt $agg[$script:GA_HAMAX]) { $agg[$script:GA_HAMAX] = $ha }
            $agg[$script:GA_HASUM] += $ha; $agg[$script:GA_HACNT]++
            # 同じ 10 分区間内で再起動しても、直前の JVM のヒープを混ぜない。
            $window = $ticks - ($ticks % $winTicks)
            $minimum = 0.0
            if (-not $heapMins.TryGetValue($window, [ref]$minimum) -or $ha -lt $minimum) { $heapMins[$window] = $ha }
        }
        if (-not [double]::IsNaN($hc)) {
            if ([double]::IsNaN($hcMax) -or $hc -gt $hcMax) { $hcMax = $hc }
            if ([double]::IsNaN($agg[$script:GA_HCMAX]) -or $hc -gt $agg[$script:GA_HCMAX]) { $agg[$script:GA_HCMAX] = $hc }
            $agg[$script:GA_HCLAST] = $hc
        }
        # 世代・領域 (GC 後)
        $v = $nn[$script:GN_YA]
        if (-not [double]::IsNaN($v)) { $agg[$script:GA_YALAST] = $v; $hasGen = $true }
        $v = $nn[$script:GN_OA]
        if (-not [double]::IsNaN($v)) { $agg[$script:GA_OALAST] = $v; $hasGen = $true }
        $v = $nn[$script:GN_HUA]
        if (-not [double]::IsNaN($v)) {
            $agg[$script:GA_HUMLAST] = $v; $hasHum = $true
            if ([double]::IsNaN($humMax) -or $v -gt $humMax) { $humMax = $v }
        }
        # メタスペース
        $v = $nn[$script:GN_MA]
        if (-not [double]::IsNaN($v)) {
            if ([double]::IsNaN($metaFirst)) { $metaFirst = $v }
            $metaLast = $v
            if ([double]::IsNaN($metaMax) -or $v -gt $metaMax) { $metaMax = $v }
            $agg[$script:GA_METALAST] = $v; $hasMeta = $true
        }
        $v = $nn[$script:GN_MC]
        if (-not [double]::IsNaN($v)) {
            if ([double]::IsNaN($metaCMax) -or $v -gt $metaCMax) { $metaCMax = $v }
            $agg[$script:GA_METACLAST] = $v
        }
        # 割り当て量: 前回の GC 後のヒープ → 今回の GC 前のヒープ の増加分
        $alloc = [double]::NaN
        $interval = [double]::NaN
        if ($prevPauseTicks -gt 0) { $interval = ($ticks - $prevPauseTicks) / 10000000.0 }
        if (-not [double]::IsNaN($hb) -and -not [double]::IsNaN($prevHa) -and $interval -gt 0) {
            $alloc = $hb - $prevHa
            if ($alloc -lt 0) { $alloc = 0 }
            $allocSum += $alloc
            $deltaMs = ($ticks - $prevPauseTicks) / 10000.0
            $allocMs += $deltaMs
            $allocCnt++
            # 測定した間隔を、その間隔が終わった分に載せる。速度は後で間隔の実長で割る。
            $agg[$script:GA_ALLOC] += $alloc
            $agg[$script:GA_ALLOCMS] += $deltaMs
            $hasAlloc = $true
        }
        # 昇格量: Young GC で Old 世代へ移動した量 (Old 世代の増加分。Old の値がない場合は Young の減少分 - ヒープ全体の減少分)
        $promo = [double]::NaN
        if ($cat -eq $script:GcCatYoung) {
            $ob = $nn[$script:GN_OB]; $oa = $nn[$script:GN_OA]
            $yb = $nn[$script:GN_YB]; $ya = $nn[$script:GN_YA]
            if (-not [double]::IsNaN($ob) -and -not [double]::IsNaN($oa)) { $promo = [Math]::Max(0.0, $oa - $ob) }
            elseif (-not [double]::IsNaN($yb) -and -not [double]::IsNaN($ya) -and -not [double]::IsNaN($hb) -and -not [double]::IsNaN($ha)) {
                $promo = [Math]::Max(0.0, ($yb - $ya) - ($hb - $ha))
            }
            if (-not [double]::IsNaN($promo)) {
                $agg[$script:GA_PROMO] += $promo
                $hasPromo = $true
                if (-not [double]::IsNaN($alloc)) {
                    $promoSum += $promo; $promoAllocSum += $alloc; $promoMs += $deltaMs; $promoCnt++
                    $agg[$script:GA_PROMOMS] += $deltaMs
                    $agg[$script:GA_PROMOMEASURED] += $promo
                }
            }
        }
        if ($cat -eq $script:GcCatYoung -or $cat -eq $script:GcCatMixed) {
            if ($lastYoungTicks -gt 0) { $youngIntSum += ($ticks - $lastYoungTicks) / 10000000.0; $youngIntCnt++ }
            $lastYoungTicks = $ticks
        }
        # CPU 時間
        $ru = $nn[$script:GN_USER]; $rs = $nn[$script:GN_SYS]; $rr = $nn[$script:GN_REAL]
        if (-not [double]::IsNaN($rr)) {
            $hasCpu = $true
            if (-not [double]::IsNaN($ru)) { $userSum += $ru; $agg[$script:GA_USER] += $ru }
            if (-not [double]::IsNaN($rs)) { $sysSum += $rs; $agg[$script:GA_SYS] += $rs }
            $realSum += $rr; $agg[$script:GA_REAL] += $rr
        }
        # フラグ・原因
        $flagText = $null
        if ($flags -ne 0) {
            $flagText = [System.Collections.Generic.List[string]]::new()
            if (($flags -band $script:GF_EVACFAIL) -ne 0) {
                $evac++; $agg[$script:GA_EVAC]++
                if ($evacFirst -eq 0) { $evacFirst = $ticks }
                $flagText.Add('退避失敗')
            }
            if (($flags -band $script:GF_PROMOFAIL) -ne 0) {
                $promoFail++
                if ($evacFirst -eq 0) { $evacFirst = $ticks }
                $flagText.Add('昇格失敗')
            }
            if (($flags -band $script:GF_CMFAIL) -ne 0) {
                $cmFail++
                if ($evacFirst -eq 0) { $evacFirst = $ticks }
                $flagText.Add('concurrent mode failure')
            }
            if (($flags -band $script:GF_CONCSTART) -ne 0) { $flagText.Add('並行マーキング開始') }
        }
        if ($cause.Length -gt 0) {
            if ($cause.IndexOf('Humongous', [System.StringComparison]::Ordinal) -ge 0) { $humGc++; $agg[$script:GA_HUMGC]++ }
            if ($cause.IndexOf('System.gc()', [System.StringComparison]::Ordinal) -ge 0) { $sysGc++; $agg[$script:GA_SYSGC]++; $sysTimes.Add($ticks) }
            if ($cause.IndexOf('Metadata GC Threshold', [System.StringComparison]::Ordinal) -ge 0) { $metaGc++ }
            if ($cause.IndexOf('Last ditch', [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $lastDitch++ }
            if ($script:ReGcDiagCause.IsMatch($cause)) { $diagGc++ }
        }
        if ($cat -eq $script:GcCatFull) { $fulls.Add(@($ticks, $p, $cause, $type, $ha)) }
        # ヒープ値のない停止をまたぐと、前回値と経過時間の起点がずれる。
        $prevHa = $ha
        $prevPauseTicks = $ticks
        Add-GcCause $causes $cat $type $cause $p $ticks
        Add-GcDeepPause $deep $ticks $up $cat $type $cause $flags $nn $ev $minute $agg

        if ($null -ne $row) {
            if (-not [double]::IsNaN($hb) -and -not [double]::IsNaN($ha)) { $row[15] = $hb - $ha; $used[15] = $true }
            if (-not [double]::IsNaN($hb) -and -not [double]::IsNaN($Jvm.HeapMax) -and $Jvm.HeapMax -gt 0) { $row[17] = $hb / $Jvm.HeapMax * 100; $used[17] = $true }
            if (-not [double]::IsNaN($interval)) { $row[40] = $interval; $used[40] = $true }
            if (-not [double]::IsNaN($alloc)) {
                $row[41] = $alloc; $used[41] = $true
                if ($interval -gt 0) { $row[42] = $alloc / $interval; $used[42] = $true }
            }
            if (-not [double]::IsNaN($promo)) { $row[43] = $promo; $used[43] = $true }
            if ($null -ne $flagText -and $flagText.Count -gt 0) { $row[44] = [string]::Join(' / ', $flagText.ToArray()); $used[44] = $true }
        }
    }

    # ----- 安全点の停止 -----
    $spCnt = 0; $spSum = 0.0; $spMax = [double]::NaN; $spMaxTicks = [long]0
    foreach ($sp in $Jvm.Safepoints) {
        $t = [long]$sp[0]
        if ($t -le 0) { continue }
        $tot = [double]$sp[2]
        $spCnt++; $spSum += $tot
        if ([double]::IsNaN($spMax) -or $tot -gt $spMax) { $spMax = $tot; $spMaxTicks = $t }
        if ($first -eq 0 -or $t -lt $first) { $first = $t }
        if ($t -gt $last) { $last = $t }
        $minute = $t - ($t % $mt)
        $agg = $null
        if (-not $mins.TryGetValue($minute, [ref]$agg)) { $agg = $script:GaTemplate.Clone(); $mins.Add($minute, $agg) }
        $agg[$script:GA_SPSUM] += $tot; $agg[$script:GA_SPCNT]++
        if ([double]::IsNaN($agg[$script:GA_SPMAX]) -or $tot -gt $agg[$script:GA_SPMAX]) { $agg[$script:GA_SPMAX] = $tot }
        Add-GcDeepSafepoint $deep $t $tot ([double]$sp[3]) ([string]$sp[4]) $agg
    }

    # ----- 統計値 -----
    $Jvm.First = $first; $Jvm.Last = $last
    $Jvm.Starts = $starts; $Jvm.Restarts = $restarts; $Jvm.Exits = $exits
    # 確保済み容量は上限とは別の指標。ログの設定がなく、観測値と矛盾しない場合だけ構成で補う。
    $needHeapPctBackfill = [double]::IsNaN($Jvm.HeapMax)
    $allocation = $Jvm.Allocation
    if ($null -ne $allocation) {
        if ([double]::IsNaN($Jvm.HeapMax) -and -not ($hcMax -gt $allocation.MaxMiB -or $hbMax -gt $allocation.MaxMiB -or $Jvm.HeapInit -gt $allocation.MaxMiB)) {
            $Jvm.HeapMax = [double]$allocation.MaxMiB
            $Jvm.HeapMaxConfigured = $true
        }
        if ([double]::IsNaN($Jvm.HeapInit) -and $Jvm.HeapMax -ge $allocation.InitMiB) {
            $Jvm.HeapInit = [double]$allocation.InitMiB
            $Jvm.HeapInitConfigured = $true
        }
    }
    if ([double]::IsNaN($Jvm.HeapMax) -and -not [double]::IsNaN($hcMax) -and $hcMax -gt 0) {
        # 最大ヒープを確認できない場合は、確保済みのヒープ容量の最大値で代用する
        $Jvm.HeapMax = $hcMax
        $Jvm.HeapMaxEstimated = $true
    }
    if ($needHeapPctBackfill -and -not [double]::IsNaN($Jvm.HeapMax) -and $Jvm.HeapMax -gt 0) {
        # GC一覧に保存したこの JVM の停止行だけを、確定した分母 (構成前提または確保済み容量からの推定) で補う。
        $concLabel = $script:GcCatNames[$script:GcCatConc]
        for ($i = $firstJvmRow; $i -lt $listRows.Count; $i++) {
            $row = $listRows[$i]
            if ($null -ne $row[13] -and $row[8] -cne $concLabel) { $row[17] = $row[13] / $Jvm.HeapMax * 100; $used[17] = $true }
        }
    }
    $elapsedMs = 0.0
    if ($last -gt $first) { $elapsedMs = ($last - $first) / 10000.0 }
    $overall = Get-GcPauseStats '全体 (すべての停止)' -1 $pauses $deep.Target
    $tp = [double]::NaN
    if ($elapsedMs -gt 0) { $tp = [Math]::Max(0.0, 100 * (1 - $pauseSum / $elapsedMs)) }

    # 停止時間は全期間の値、生存データ量・傾向は最後の起動以降の値を使う。
    $pauseWindows = [System.Collections.Generic.SortedDictionary[long,double]]::new()
    foreach ($kv in $mins.GetEnumerator()) {
        $w = $kv.Key - ($kv.Key % $winTicks)
        $sum = 0.0
        [void]$pauseWindows.TryGetValue($w, [ref]$sum)
        $pauseWindows[$w] = $sum + $kv.Value[$script:GA_PSUM]
    }
    $worstTp = [double]::NaN; $worstTpTicks = [long]0
    $runStart = $first
    if ($restarts.Count -gt 0) { $runStart = $restarts[$restarts.Count - 1] }
    $liveMax = [double]::NaN; $liveMaxTicks = [long]0
    $bx = New-Object System.Collections.Generic.List[double]
    $by = New-Object System.Collections.Generic.List[double]
    foreach ($kv in $pauseWindows.GetEnumerator()) {
        $w = $kv.Key
        $ws = [Math]::Max($w, $first); $we = [Math]::Min($w + $winTicks, $last)
        $alive = ($we - $ws) / 10000.0
        if ($alive -ge 300000) {
            $wt = [Math]::Max(0.0, 100 * (1 - $kv.Value / $alive))
            if ([double]::IsNaN($worstTp) -or $wt -lt $worstTp) { $worstTp = $wt; $worstTpTicks = $w }
        }
    }
    foreach ($kv in $heapMins.GetEnumerator()) {
        $w = $kv.Key
        if ([double]::IsNaN($liveMax) -or $kv.Value -gt $liveMax) { $liveMax = $kv.Value; $liveMaxTicks = $w }
        # 最初の区間を原点にして整数の Ticks 同士を引く。起動時刻により 2 時間が 1.999… 時間になるのを防ぐ。
        if ($bx.Count -eq 0) { $firstWindow = $w }
        $bx.Add(($w - $firstWindow) / [double][TimeSpan]::TicksPerHour)
        $by.Add($kv.Value)
    }
    # 増加傾向: 10 分ごとの GC 後ヒープの最小値の回帰直線の傾き (MB/時) と決定係数。メモリリークの判定に使うのは 8 区間以上・2 時間以上の場合だけ。
    # 区間・期間が足りない場合も、増加の兆候を示すため、4 区間以上あれば暫定の回帰直線 (Prov*) を求める (判定には使わない。Get-GcLeakAssessment)
    $slope = [double]::NaN; $r2 = [double]::NaN; $trendFrom = [double]::NaN; $trendTo = [double]::NaN; $trendSpan = 0.0
    $provSlope = [double]::NaN; $provR2 = [double]::NaN; $provFrom = [double]::NaN; $provTo = [double]::NaN
    $trendFirstY = [double]::NaN; $trendLastY = [double]::NaN
    if ($bx.Count -ge 1) { $trendFirstY = $by[0]; $trendLastY = $by[$by.Count - 1] }
    if ($bx.Count -ge 2) { $trendSpan = $bx[$bx.Count - 1] }
    if ($bx.Count -ge 8 -and $trendSpan -ge 2) {
        $reg = Get-GcRegression $bx $by
        $slope = $reg.Slope; $r2 = $reg.R2; $trendFrom = $reg.From; $trendTo = $reg.To
    }
    elseif ($bx.Count -ge 4) {
        $reg = Get-GcRegression $bx $by
        $provSlope = $reg.Slope; $provR2 = $reg.R2; $provFrom = $reg.From; $provTo = $reg.To
    }
    # 1 分ごとの割り当て速度の最大値。その分に終わった測定間隔の割り当て量 ÷ 測定した秒数。
    # 間隔が 60 秒でないときに割り当て量を 60 で割ると、10 秒で 100 MB 増えた場合を 1.7 MB/秒と過小に、10 分の増加を 1 分に詰めて過大にする。
    $allocPeak = [double]::NaN; $allocPeakTicks = [long]0
    foreach ($kv in $mins.GetEnumerator()) {
        $measuredMs = $kv.Value[$script:GA_ALLOCMS]
        if ($measuredMs -gt 0) {
            $r = $kv.Value[$script:GA_ALLOC] / ($measuredMs / 1000.0)
            if ([double]::IsNaN($allocPeak) -or $r -gt $allocPeak) { $allocPeak = $r; $allocPeakTicks = $kv.Key }
        }
    }

    $st = @{
        Cnt = $cnt; PauseCount = $pauses.Count; PauseSum = $pauseSum; ElapsedMs = $elapsedMs
        PauseGe200 = $pauseGe200; PauseGe500 = $pauseGe500; PauseGe1000 = $pauseGe1000
        PauseAvg = $(if ($pauses.Count -gt 0) { $pauseSum / $pauses.Count } else { [double]::NaN })
        P50 = $overall.P50; P95 = $overall.P95; P99 = $overall.P99
        MaxP = $maxP; MaxPTicks = $maxPTicks; MaxPType = $maxPType; MaxPCause = $maxPCause
        MaxNF = $maxNF; MaxNFTicks = $maxNFTicks; MaxNFType = $maxNFType; MaxNFCause = $maxNFCause
        Throughput = $tp; WorstTp = $worstTp; WorstTpTicks = $worstTpTicks
        HaMin = $haMin; HaMax = $haMax; HaAvg = $(if ($haCnt -gt 0) { $haSum / $haCnt } else { [double]::NaN })
        HbMax = $hbMax; HcMax = $hcMax; HumMax = $humMax
        LiveMax = $liveMax; LiveMaxTicks = $liveMaxTicks; RunStart = $runStart
        Slope = $slope; R2 = $r2; TrendFrom = $trendFrom; TrendTo = $trendTo; TrendSpan = $trendSpan; TrendPoints = $bx.Count
        ProvSlope = $provSlope; ProvR2 = $provR2; ProvFrom = $provFrom; ProvTo = $provTo; TrendFirstY = $trendFirstY; TrendLastY = $trendLastY
        OldReclaim = $oldReclaim
        MetaFirst = $metaFirst; MetaLast = $metaLast; MetaMax = $metaMax; MetaCMax = $metaCMax
        AllocRate = $(if ($allocMs -gt 0) { $allocSum / ($allocMs / 1000) } else { [double]::NaN }); AllocPeak = $allocPeak; AllocPeakTicks = $allocPeakTicks
        AllocSum = $allocSum; AllocCnt = $allocCnt; AllocMs = $allocMs
        # 昇格速度・割合は、同じ間隔で割り当て量と昇格量の両方を測定できた標本に限る。
        PromoRate = $(if ($promoMs -gt 0) { $promoSum / ($promoMs / 1000) } else { [double]::NaN }); PromoSum = $promoSum
        PromoAllocRate = $(if ($promoMs -gt 0) { $promoAllocSum / ($promoMs / 1000) } else { [double]::NaN }); PromoAllocSum = $promoAllocSum; PromoCnt = $promoCnt
        YoungInterval = $(if ($youngIntCnt -gt 0) { $youngIntSum / $youngIntCnt } else { [double]::NaN })
        Evac = $evac; EvacFirst = $evacFirst; PromoFail = $promoFail; CmFail = $cmFail; MarkAbort = $markAbort
        HumGc = $humGc; SysGc = $sysGc; SysTimes = $sysTimes; MetaGc = $metaGc; LastDitch = $lastDitch; DiagGc = $diagGc
        UserSum = $userSum; SysSum = $sysSum; RealSum = $realSum; HasCpu = $hasCpu; LongPauses = $deep.ParCnt; Starved = $deep.Starved; StarvedFirst = $deep.StarvedFirst
        ConcCnt = $concCnt; ConcDurSum = $concDurSum; ConcDurMax = $concDurMax
        SpCnt = $spCnt; SpSum = $spSum; SpMax = $spMax; SpMaxTicks = $spMaxTicks
        NoTime = $noTime; Fulls = $fulls
    }
    $Jvm.Stats = $st
    Complete-GcDeep $deep $Jvm $st $overall
    $Jvm.Deep = $deep
    $Jvm.HasAlloc = $hasAlloc; $Jvm.HasPromo = $hasPromo; $Jvm.HasMeta = $hasMeta; $Jvm.HasGen = $hasGen; $Jvm.HasHum = $hasHum
    $Jvm.HasCpu = $hasCpu; $Jvm.HasSp = ($spCnt -gt 0)
    $gcTotalInWin = $cnt[$script:GcCatYoung] + $cnt[$script:GcCatMixed] + $cnt[$script:GcCatFull] + $cnt[$script:GcCatConcPause] + $cnt[$script:GcCatOther] + $concCnt
    $Jvm.HasMeasure = ($gcTotalInWin -gt 0 -or $pauses.Count -gt 0 -or $haCnt -gt 0 -or $spCnt -gt 0)
    $Jvm.Causes = @($causes.Values | Sort-Object @{ Expression = { $_.Cat } }, @{ Expression = { $_.Num }; Descending = $true })
    # メモリリークの判定 (GC所見・GCグラフ・GC考察・サマリーで共通に使う。判定できない場合の理由・増加の兆候も含む)
    $Jvm.Leak = Get-GcLeakAssessment $Jvm
    $Jvm.Findings = Get-GcFindings $Jvm
    $sev = $script:SevInfo
    foreach ($fd in $Jvm.Findings) { if ($fd[0] -gt $sev) { $sev = $fd[0] } }
    $Jvm.Evaluated = ($sev -ge $script:SevNote -or $Jvm.HasMeasure)
    if ($Jvm.Evaluated) { $Jvm.Severity = $sev } else { $Jvm.Severity = -1 }

    # イベントは解放する (以降は 1 分ごとの集計・統計値を使う)
    $Jvm.Events = $null
    $Jvm.Safepoints = $null
}

function Get-GcFullGcSummary {
    # Full GC の停止時間・原因内訳・直後ヒープ最大・重要度を算出する (GC所見・GCグラフ評価で共通利用)
    param($Jvm)
    $st = $Jvm.Stats
    $fs = $st.Fulls
    $nFull = $st.Cnt[$script:GcCatFull]
    $isConc = -not $Jvm.FullIsNormal
    $fSum = 0.0; $fMax = [double]::NaN; $fMaxTicks = [long]0
    $byCause = [ordered]@{}
    $liveAfter = [double]::NaN
    $explicitOnly = $true
    foreach ($f in $fs) {
        $fp = [double]$f[1]
        if (-not [double]::IsNaN($fp)) {
            $fSum += $fp
            if ([double]::IsNaN($fMax) -or $fp -gt $fMax) { $fMax = $fp; $fMaxTicks = [long]$f[0] }
        }
        $fc = [string]$f[2]
        if ($fc.Length -eq 0) { $fc = '(原因の出力なし)' }
        if ($byCause.Contains($fc)) { $byCause[$fc]++ } else { $byCause[$fc] = 1 }
        if ($fc -notmatch 'System\.gc|Heap Dump|Heap Inspection|Diagnostic Command|jcmd') { $explicitOnly = $false }
        $fha = [double]$f[4]
        if (-not [double]::IsNaN($fha) -and ([double]::IsNaN($liveAfter) -or $fha -gt $liveAfter)) { $liveAfter = $fha }
    }
    $sev = $script:SevNote
    # Parallel / Serial: 1 秒以上の停止、または 10 分に 1 回以上の頻度 (ログの期間 ÷ 回数 が 10 分以下) で警告
    # (1 回だけの場合も、期間 ÷ 1 回 = 期間そのもので判定する。以前は 2 回以上でないと頻度を判定せず、短い期間の単発を見逃していた)
    $minutesPerFull = [double]::NaN
    if ($nFull -ge 1 -and $st.ElapsedMs -gt 0) { $minutesPerFull = $st.ElapsedMs / 60000.0 / $nFull }
    if ($explicitOnly) { $sev = $script:SevNote }
    elseif ($isConc) { $sev = $script:SevCrit }
    elseif ((-not [double]::IsNaN($fMax) -and $fMax -ge 1000) -or (-not [double]::IsNaN($minutesPerFull) -and [Math]::Round($minutesPerFull, 9) -le 10)) { $sev = $script:SevWarn }
    return @{
        Count = $nFull; Sum = $fSum; Max = $fMax; MaxTicks = $fMaxTicks
        ByCause = $byCause; LiveAfter = $liveAfter; ExplicitOnly = $explicitOnly; Severity = $sev
    }
}

function Format-GcRate {
    # 符号のある値 (傾きなど) の表示。丸めて 0 になる負の値を -0.0 と表示しない (値がない場合は -)
    param([double]$Value, [int]$Decimals = 1)
    if ([double]::IsNaN($Value)) { return '-' }
    $v = [Math]::Round($Value, $Decimals, [MidpointRounding]::AwayFromZero)
    if ($v -eq 0) { $v = 0.0 }
    return $v.ToString(('N{0}' -f $Decimals), $script:Inv)
}

function Get-GcLeakAssessment {
    # メモリリーク (GC 直後のヒープ使用量の増加傾向) の判定と、その説明 (GC所見・GCグラフ・GC考察・GC分析・サマリーで共通。判定の基準はこの関数にまとめる)。
    #   対象: 最後の JVM の起動以降の、10 分ごとの GC 後ヒープの最小値 (Complete-GcJvm の TrendPoints 区間)
    #   Status:
    #     Leak         増加傾向あり: 8 区間以上・2 時間以上の回帰直線の決定係数 R² 0.6 以上・増加量が最大ヒープの 5% (最低 20 MB) 以上で警告、
    #                  24 時間以内に最大ヒープの 90% に達するペースで重大 (従来の基準)
    #     Sign         緩やかな増加の兆候があるが、判定に必要な情報が不足しているため判定できない (注意)。
    #                  兆候 = 回帰直線の傾きが正・R² 0.6 以上・増加量が 5 MB (しきい値の 10% のほうが大きければその値) 以上で、
    #                  このペースでは 24 時間以内の記録で増加量がしきい値に達するもの。
    #                  8 区間未満・2 時間未満の場合は、4 区間以上の暫定の回帰直線で見る (暫定の回帰直線はメモリリークの判定 (警告・重大) には使わない)
    #     Insufficient 判定に必要な区間数・期間が不足し、増加の兆候も確認できないため判定できない (情報。GC考察は評価不可)
    #     NoData       GC 後のヒープ使用量の記録がないため判定できない (情報。GC考察は評価不可)
    #     None         判定できて、メモリリークを疑う増加傾向はない
    #   Severity: GC所見の重要度 (-1 は所見なし) / Level: GC考察・GCグラフの判定 (-1 は評価不可) / Short: GC分析の「メモリリークの判定」
    #   Title / Situation / Cause / Action: GC所見の項目・状況・考えられる原因・推奨対応 / Brief: GCグラフの評価の文 / Evidence: GC考察の根拠
    param($Jvm)
    $st = $Jvm.Stats
    $heapMax = [double]$Jvm.HeapMax
    $hasHeapMax = (-not [double]::IsNaN($heapMax) -and $heapMax -gt 0)
    $minInc = 20.0
    if ($hasHeapMax) { $minInc = [Math]::Max(20.0, $heapMax * 0.05) }
    $signFloor = [Math]::Max(5.0, $minInc * 0.1)
    $estNote = ''
    if ($hasHeapMax -and $Jvm.HeapMaxEstimated) { $estNote = '推定の' }
    elseif ($Jvm.HeapMaxConfigured) { $estNote = '構成前提の' }
    $minIncText = ('{0} MB ({1}最大ヒープの 5%、最低 20 MB)' -f (Format-GcNum $minInc 1), $estNote)
    if (-not $hasHeapMax) { $minIncText = '20 MB (最大ヒープが不明なため最低値)' }
    $winH = $script:GcBaselineMinutes / 60.0
    $a = @{
        Status = 'None'; Severity = -1; Level = 0; Short = ''; Judgeable = $false; Provisional = $false; NoReclaim = $false
        Slope = [double]::NaN; R2 = [double]::NaN; From = [double]::NaN; To = [double]::NaN; Inc = [double]::NaN
        Points = [int]$st.TrendPoints; Span = [double]$st.TrendSpan; MinInc = $minInc; SignFloor = $signFloor; HasHeapMax = $hasHeapMax
        HoursToThreshold = [double]::NaN; Remain = [double]::NaN; NeedHours = [double]::NaN
        Reason = ''; Title = ''; Situation = ''; Cause = ''; Action = ''; Brief = ''; Evidence = ''; Related = ''
    }
    $judgeText = 'この JVM の総合評価には、メモリリークの判定は含まれていません (総合評価が良好でも、メモリリークがないとは言えません)。'
    if ([double]::IsNaN([double]$st.HaMax)) {
        $a.Status = 'NoData'; $a.Severity = $script:SevInfo; $a.Level = -1; $a.Short = '判定不可 (記録なし)'
        $a.Reason = 'GC 後のヒープ使用量の記録がない'
        $a.Title = 'メモリリークの判定 (判定不可)'
        $a.Situation = ('メモリリーク (GC 直後のヒープ使用量の増加傾向) は、対象期間内の GC の記録に GC 後のヒープ使用量がないため判定できません。' + $judgeText)
        if ($Jvm.Gc -ceq 'ZGC') {
            $a.Cause = 'ZGC のログでは、GC 後のヒープ使用量は GC のサイクルの行 (Garbage Collection (…) 前->後) にだけ出力されます。このツールのメモリリークの判定は、停止を伴う GC の GC 後のヒープ使用量を使うため、ZGC は対象外です。'
            $a.Action = 'ZGC の GC のサイクルの行 (GC後のヒープ使用量) の推移、または時間をおいて 2 回取得したクラスヒストグラム (jcmd <pid> GC.class_histogram) で確認してください。'
        }
        else {
            $a.Cause = 'GC の停止の要約行 (Pause … 前->後(容量)) や -XX:+PrintGCDetails のヒープ使用量が出力されていない、またはヒープ使用量を読み取れない形式です。'
            $a.Action = 'JVM の起動オプションで -Xlog:gc* (JDK 9 以降) または -XX:+PrintGCDetails (JDK 8) を指定し、GC 後のヒープ使用量が出力されているか確認してください。'
        }
        $a.Brief = 'メモリリークの判定: 判定不可 (GC 後のヒープ使用量の記録がないため)。'
        $a.Evidence = 'GC 後のヒープ使用量の記録なし'
        return $a
    }

    # 判定の対象の期間 (最後の JVM の起動以降) の説明
    $spanText = Format-GcNum $a.Span 1
    $runText = Format-GcTime ([long]$st.RunStart)
    if ($Jvm.Restarts.Count -gt 0) { $sinceLong = ('最後に JVM が再起動してから ({0} 以降、{1} 時間)' -f $runText, $spanText); $sinceShort = ('再起動 {0} 以降' -f $runText) }
    elseif ($Jvm.Starts.Count -gt 0) {
        $startText = Format-GcTime ([long]$Jvm.Starts[$Jvm.Starts.Count - 1])
        $sinceLong = ('JVM が起動してから ({0} 以降、{1} 時間)' -f $startText, $spanText); $sinceShort = ('起動 {0} 以降' -f $startText)
    }
    else { $sinceLong = ('対象期間の GC の記録の最初から ({0} 以降、{1} 時間)' -f $runText, $spanText); $sinceShort = ('{0} 以降' -f $runText) }
    $a.Related = $runText
    # 判定に必要な情報が不足している理由 (8 区間以上・2 時間以上が必要)
    $reasons = New-Object System.Collections.Generic.List[string]
    if ($a.Points -eq 0) {
        # (GC 後のヒープ使用量の記録はあるが、すべて最後の再起動より前)
        $reasons.Add(('最後の JVM の再起動 ({0}) 以降に GC 後のヒープ使用量の記録がない' -f $runText))
    }
    else {
        if ($a.Points -lt 8) { $reasons.Add(('GC 後のヒープ使用量を記録した 10 分の区間が {0} 区間 (8 区間以上が必要)' -f $a.Points)) }
        if ($a.Span -lt 2) { $reasons.Add(('最初と最後の区間の間が約 {0} 時間 (2 時間以上が必要)' -f $spanText)) }
        if ($Jvm.Restarts.Count -gt 0) { $reasons.Add(('最後の JVM の再起動 ({0}) 以降の記録だけを使うため' -f $runText)) }
    }
    # 期間を長くするための確認事項 (対象期間の開始時刻より前に、同じ JVM の稼働中の GC の記録がある場合は開始時刻の変更を案内する)
    $hints = ''
    if ($script:WinOn -and [int]$Jvm.OutWinGcBefore -gt 0 -and $Jvm.Starts.Count -eq 0) {
        $hints = ('対象期間の開始時刻 ({0}) より前の GC の記録 {1:N0} 件は集計していません。開始時刻を前にすると (-AnalysisStart、画面では開始時刻のダイアログで変更)、より長い期間で判定できる場合があります。' -f ([datetime]::new($script:WinStart)).ToString('yyyy/MM/dd HH:mm'), [int]$Jvm.OutWinGcBefore)
    }
    $hints += 'ローテーションされた GC ログ (gc.log.0 など) も ZIP に含めると、期間が長くなる場合があります。'
    # 起動直後の記録か (起動直後はキャッシュの読み込みなどで GC 後のヒープが増えやすい)
    $warmText = ''
    if ($Jvm.Starts.Count -gt 0 -and $Jvm.Last -gt 0) {
        $sinceStartH = ($Jvm.Last - [long]$Jvm.Starts[$Jvm.Starts.Count - 1]) / 36000000000.0
        if ($sinceStartH -ge 0 -and $sinceStartH -lt 6) { $warmText = (' JVM の起動から約 {0} 時間の記録のため、起動直後の増加 (キャッシュ・クラスの読み込みなど) の可能性もあります。' -f (Format-GcNum $sinceStartH 1)) }
    }
    # Old 領域を回収する GC がない期間の増加は、回収前の不要なオブジェクトか、生存し続けるオブジェクトかを区別できない
    $a.NoReclaim = ($a.Points -gt 0 -and [int]$st.OldReclaim -eq 0)
    $reclaimText = ''
    if ($a.NoReclaim) { $reclaimText = ' この期間に Old 領域を回収する GC (Full GC・Mixed GC・並行サイクル) の記録がないため、増えているのが回収前の不要なオブジェクト (Old 領域に移ったまま、まだ回収されていないもの) か、生存し続けるオブジェクト (メモリリーク) かは、GC ログからは区別できません。' }

    # 回帰直線 (判定に使うもの、または区間・期間が足りない場合の暫定のもの)
    if (-not [double]::IsNaN([double]$st.Slope)) {
        $a.Judgeable = $true
        $a.Slope = [double]$st.Slope; $a.R2 = [double]$st.R2; $a.From = [double]$st.TrendFrom; $a.To = [double]$st.TrendTo
    }
    elseif (-not [double]::IsNaN([double]$st.ProvSlope)) {
        $a.Provisional = $true
        $a.Slope = [double]$st.ProvSlope; $a.R2 = [double]$st.ProvR2; $a.From = [double]$st.ProvFrom; $a.To = [double]$st.ProvTo
    }
    $hasLine = -not [double]::IsNaN($a.Slope)
    if ($hasLine) { $a.Inc = $a.To - $a.From }
    $r2Cmp = if ([double]::IsNaN($a.R2)) { [double]::NaN } else { [Math]::Round($a.R2, 12) }
    $incCmp = if ([double]::IsNaN($a.Inc)) { [double]::NaN } else { [Math]::Round($a.Inc, 9) }
    $rising = ($hasLine -and $a.Slope -gt 0 -and -not [double]::IsNaN($r2Cmp) -and $r2Cmp -ge 0.6)
    if ($rising) { $a.HoursToThreshold = $minInc / $a.Slope }
    $slopeText = Format-GcRate $a.Slope 1
    $r2Text = Format-GcNum $a.R2 2
    $yRange = ''
    if ($a.Points -ge 2) { $yRange = ('{0} MB → {1} MB' -f (Format-GcNum ([double]$st.TrendFirstY) 1), (Format-GcNum ([double]$st.TrendLastY) 1)) }
    elseif ($a.Points -eq 1) { $yRange = ('{0} MB' -f (Format-GcNum ([double]$st.TrendFirstY) 1)) }

    # 根拠 (GC考察)
    if ($a.Points -eq 0) { $ev = ('最後の JVM の再起動 ({0}) 以降の GC 後のヒープ使用量の記録なし' -f $runText) }
    else { $ev = ('{0} 区間・{1} 時間 ({2}) ／ GC 直後のヒープ (10 分ごとの最小値) {3}' -f $a.Points, $spanText, $sinceShort, $yRange) }
    if ($a.Judgeable) { $ev += (' ／ 回帰直線: 傾き {0} MB/時・決定係数 {1}・{2} MB → {3} MB (増加量 {4} MB) ／ 増加量のしきい値 {5}' -f $slopeText, $r2Text, (Format-GcNum $a.From 1), (Format-GcNum $a.To 1), (Format-GcRate $a.Inc 1), $minIncText) }
    elseif ($a.Provisional) { $ev += (' ／ 暫定の回帰直線: 傾き {0} MB/時・決定係数 {1}・増加量 {2} MB (判定には 8 区間以上・2 時間以上が必要)' -f $slopeText, $r2Text, (Format-GcRate $a.Inc 1)) }
    elseif ($a.Points -gt 0) { $ev += ' ／ 回帰直線なし (4 区間未満。判定には 8 区間以上・2 時間以上が必要)' }

    # 増加の兆候としない理由 (傾き・決定係数・増加量・ペース)
    $notSign = ''
    if ($hasLine) {
        if ($a.Slope -le 0) { $notSign = '増加していません' }
        elseif ([double]::IsNaN($r2Cmp) -or $r2Cmp -lt 0.6) { $notSign = '上下の変動が大きく (決定係数 R² が 0.6 未満)、一定の増加とはいえません' }
        elseif ($incCmp -lt [Math]::Round($signFloor, 9)) { $notSign = ('増加量 {0} MB が小さく ({1} MB 未満)、測定の誤差と区別できません' -f (Format-GcRate $a.Inc 1), (Format-GcNum $signFloor 1)) }
        else { $notSign = ('このペースでは 24 時間の記録でも増加量がしきい値 ({0} MB) に達しません' -f (Format-GcNum $minInc 1)) }
    }

    $isSign = ($rising -and $incCmp -ge [Math]::Round($signFloor, 9) -and [Math]::Round($a.HoursToThreshold, 9) -le 24)
    if ($a.Judgeable -and $rising -and $incCmp -ge [Math]::Round($minInc, 9)) {
        # ----- 増加傾向あり (警告 / 重大) -----
        $a.Status = 'Leak'; $a.Severity = $script:SevWarn
        $sit = ('{0}、GC 直後のヒープ使用量 (10 分ごとの最小値) が約 {1} MB/時 で増加し続けています (決定係数 R² = {2}、{3} MB → {4} MB)。' -f $sinceLong, $slopeText, $r2Text, (Format-GcNum $a.From 1), (Format-GcNum $a.To 1))
        $brief = ('GC 後ヒープが約 {0} MB/時で増加しており、メモリリークの可能性があります。' -f $slopeText)
        if ($hasHeapMax) {
            $a.Remain = ($heapMax * 0.9 - $a.To) / $a.Slope
            if ([Math]::Round($a.Remain, 9) -le 24) { $a.Severity = $script:SevCrit }
            if ($a.Remain -gt 0) {
                $sit += (' このペースが続くと、約 {0} 時間後に最大ヒープの 90% ({1} MB) に達します。' -f (Format-GcNum $a.Remain 1), (Format-GcNum ($heapMax * 0.9) 0))
                $brief += ('(継続すると約 {0} 時間後に最大ヒープの 90% に到達見込み)' -f (Format-GcNum $a.Remain 1))
                $ev += (' ／ 最大ヒープの 90% ({0} MB) まで約 {1} 時間' -f (Format-GcNum ($heapMax * 0.9) 0), (Format-GcNum $a.Remain 1))
            }
            else {
                $sit += (' 回帰直線の終点は、すでに最大ヒープの 90% ({0} MB) 以上です。' -f (Format-GcNum ($heapMax * 0.9) 0))
                $brief += '(すでに最大ヒープの 90% に到達しています)'
                $ev += (' ／ すでに最大ヒープの 90% ({0} MB) 以上' -f (Format-GcNum ($heapMax * 0.9) 0))
            }
            if ($Jvm.HeapMaxEstimated) { $sit += ' (最大ヒープは推定値: 確保済みのヒープ容量の最大値)' }
            elseif ($Jvm.HeapMaxConfigured) { $sit += ' (最大ヒープは構成前提)' }
        }
        else { $sit += ' 最大ヒープが不明なため、増加量のしきい値は 20 MB とし、最大ヒープの 90% に達する見込み (重大の判定) は求めていません。' }
        $sit += $reclaimText
        if ($a.NoReclaim) {
            $brief += ' (この期間に Old 領域を回収する GC がないため、回収前の不要なオブジェクトの可能性もあります)'
            $ev += ' ／ この期間の Old 領域を回収する GC なし'
        }
        $a.Level = $a.Severity
        $a.Short = ('{0} (増加傾向あり)' -f $script:SevLabels[$a.Severity])
        $a.Title = 'ヒープ使用量の増加傾向 (メモリリークの可能性)'
        $a.Situation = $sit
        $a.Cause = '回収されないオブジェクトが増え続けている (メモリリーク) 可能性があります。上限のないキャッシュ、static なコレクションへの追加、セッション・ThreadLocal の解放漏れ、接続・ストリームのクローズ漏れなどが代表的な原因です。負荷の増加に伴う一時的な増加の場合もあります。'
        $a.Action = '時間をおいて 2 回ヒープダンプ (またはクラスごとのインスタンス数: jcmd <pid> GC.class_histogram) を取得し、増えているオブジェクトを比較してください。'
        if ($a.NoReclaim) { $a.Action += ' Full GC 後・Mixed GC 後のヒープ使用量が下がるかどうかでも確認できます。' }
        $a.Brief = $brief
    }
    elseif ($isSign) {
        # ----- 緩やかな増加の兆候があるが、判定に必要な情報が不足しているため判定できない (注意) -----
        $a.Status = 'Sign'; $a.Severity = $script:SevNote; $a.Level = 1; $a.Short = '注意 (増加の兆候あり・情報不足で判定不可)'
        $a.NeedHours = [Math]::Ceiling(([Math]::Max(2.0, $a.HoursToThreshold) + $winH) * 10) / 10
        $hText = Format-GcNum $a.HoursToThreshold 1
        $needText = Format-GcNum $a.NeedHours 1
        if ($a.Judgeable) {
            $a.Reason = ('約 {0} 時間の記録では、期間中の増加量 {1} MB がしきい値 {2} MB に達していない' -f $spanText, (Format-GcRate $a.Inc 1), (Format-GcNum $minInc 1))
            $sit = ('メモリリークかどうかは、判定に必要な期間が不足しているため判定できません ({0})。ただし、{1}、GC 直後のヒープ使用量 (10 分ごとの最小値) が約 {2} MB/時 で緩やかに増加しています (決定係数 R² = {3}、回帰直線 {4} MB → {5} MB、{6} 区間)。' -f
                $a.Reason, $sinceLong, $slopeText, $r2Text, (Format-GcNum $a.From 1), (Format-GcNum $a.To 1), $a.Points)
        }
        else {
            $a.Reason = ($reasons.ToArray() -join '、')
            $sit = ('メモリリークかどうかは、判定に必要な情報が不足しているため判定できません ({0})。ただし、{1}、GC 直後のヒープ使用量 (10 分ごとの最小値) は {2} と推移し、暫定の回帰直線では約 {3} MB/時 で増加しています (決定係数 R² = {4}、{5} 区間)。' -f
                $a.Reason, $sinceLong, $yRange, $slopeText, $r2Text, $a.Points)
        }
        $sit += (' このペースが続くと、約 {0} 時間の記録で増加量がメモリリークの判定のしきい値 {1} に達するため、メモリリークの兆候の可能性があります。' -f $hText, $minIncText)
        $sit += $reclaimText
        $ev += (' ／ このペースでは約 {0} 時間の記録でしきい値に達する' -f $hText)
        if ($a.NoReclaim) { $ev += ' ／ この期間の Old 領域を回収する GC なし' }
        $a.Title = 'ヒープ使用量の緩やかな増加 (メモリリークの判定に必要な情報が不足)'
        $a.Situation = $sit
        $cause = 'メモリリーク (回収されないオブジェクトの蓄積) の初期段階のほか、起動後のキャッシュ・セッションの増加や、負荷の増加に伴う一時的な増加が考えられます。'
        if ($a.NoReclaim) { $cause += ' Old 領域を回収する GC がまだ発生していないため、回収前の不要なオブジェクトが Old 領域に溜まっているだけの可能性もあります。' }
        $a.Cause = $cause + ' この期間の GC ログだけでは区別できません。' + $warmText
        $a.Action = ('判定には、最後の JVM の起動以降に少なくとも約 {0} 時間 (GC 後のヒープ使用量を記録した 10 分の区間が 8 区間以上) の GC ログが必要です。{1} 時間をおいて 2 回クラスヒストグラム (jcmd <pid> GC.class_histogram) またはヒープダンプを取得し、増えているオブジェクトを比較すると、ログの期間が短くても確認できます。' -f $needText, $hints)
        $brief = ('メモリリークの判定: 判定に必要な情報が不足しているため判定できません ({0})。ただし、GC 後ヒープが約 {1} MB/時で緩やかに増加しており (約 {2} 時間の記録でしきい値 {3} MB に達するペース)、メモリリークの兆候の可能性があります。約 {4} 時間以上のログで確認してください。' -f
            $a.Reason, $slopeText, $hText, (Format-GcNum $minInc 1), $needText)
        if ($a.NoReclaim) { $brief += ' (この期間に Old 領域を回収する GC がないため、回収前の不要なオブジェクトの可能性もあります)' }
        $a.Brief = $brief
    }
    elseif (-not $a.Judgeable) {
        # ----- 判定に必要な区間・期間が不足し、増加の兆候も確認できないため判定できない -----
        $a.Status = 'Insufficient'; $a.Severity = $script:SevInfo; $a.Level = -1; $a.Short = '判定不可 (情報不足)'
        $a.Reason = ($reasons.ToArray() -join '、')
        $ref = ''
        if ($a.Provisional) {
            $ref = (' 参考: GC 直後のヒープ使用量 (10 分ごとの最小値) は {0} で、暫定の回帰直線の傾きは約 {1} MB/時 (決定係数 R² = {2}) です ({3}。増加の兆候とはしていません)。' -f $yRange, $slopeText, $r2Text, $notSign)
        }
        elseif ($a.Points -ge 2) { $ref = (' 参考: GC 直後のヒープ使用量 (10 分ごとの最小値) は {0} です ({1} 区間。増加の兆候を見るには 4 区間以上が必要)。' -f $yRange, $a.Points) }
        elseif ($a.Points -eq 1) { $ref = (' 参考: GC 直後のヒープ使用量 (10 分ごとの最小値) は {0} です (1 区間)。' -f $yRange) }
        $a.Title = 'メモリリークの判定 (判定不可)'
        $a.Situation = ('メモリリーク (GC 直後のヒープ使用量の増加傾向) は、判定に必要な情報が不足しているため判定できません ({0})。{1} {2}' -f $a.Reason, $ref, $judgeText)
        $cause = 'メモリリークの判定には、最後の JVM の起動以降に、GC 後のヒープ使用量を記録した 10 分の区間が 8 区間以上あり、最初と最後の区間の間が 2 時間以上であることが必要です。'
        $cp = New-Object System.Collections.Generic.List[string]
        if ($a.Points -eq 0) { $cp.Add('最後の JVM の再起動以降に、GC 後のヒープ使用量を記録した GC がない') }
        else {
            if ($a.Span -lt 2) { $cp.Add('対象期間内におけるこの JVM の GC ログ期間が短い') }
            if ($a.Points -lt 8 -and $a.Span -ge 2) { $cp.Add('GC の間隔が長く、GC 後のヒープ使用量を記録した区間が少ない') }
            if ($Jvm.Restarts.Count -gt 0) { $cp.Add('期間の途中で JVM が再起動した (再起動より前の記録は使わない)') }
        }
        if ($cp.Count -gt 0) { $cause += (' この JVM は、' + ($cp.ToArray() -join '、') + 'ため、これを満たしていません。') }
        $a.Cause = $cause
        $a.Action = ('最後の JVM の起動以降に約 {0} 時間以上 (GC 後のヒープ使用量を記録した 10 分の区間が 8 区間以上) の GC ログで確認してください。{1} ログの期間が短い場合は、時間をおいて 2 回クラスヒストグラム (jcmd <pid> GC.class_histogram) を取得し、増えているオブジェクトを比較してください。' -f (Format-GcNum (2 + $winH) 1), $hints)
        $a.Brief = ('メモリリークの判定: 判定不可 ({0})。' -f $a.Reason)
    }
    else {
        # ----- 判定できて、メモリリークを疑う増加傾向はない -----
        $a.Status = 'None'; $a.Severity = -1; $a.Level = 0; $a.Short = '増加傾向なし'
        if ($a.Slope -le 0) { $a.Brief = ('メモリリークを疑う増加傾向は見られません (GC 直後のヒープ使用量の回帰直線の傾き {0} MB/時・{1} 時間)。' -f $slopeText, $spanText) }
        else { $a.Brief = ('GC 直後のヒープ使用量の回帰直線の傾きは約 {0} MB/時 (決定係数 R² = {1}・{2} 時間) ですが、{3}。メモリリークを疑う増加傾向とは判定していません。' -f $slopeText, $r2Text, $spanText, $notSign) }
    }
    $a.Evidence = $ev
    return $a
}

function Get-GcFindings {
    # JVM の GC の状況を判定し、所見 (重要度, 項目, 状況, 考えられる原因, 推奨対応, 関連する時刻) の一覧を返す
    param($Jvm)
    $st = $Jvm.Stats
    $list = New-Object System.Collections.Generic.List[object]
    $heapMax = $Jvm.HeapMax
    $gc = $Jvm.Gc
    $isConc = -not $Jvm.FullIsNormal
    $c = $st.Cnt
    $nYoung = $c[$script:GcCatYoung]
    $nFull = $c[$script:GcCatFull]
    $hours = $st.ElapsedMs / 3600000
    $estText = ''
    if ($Jvm.HeapMaxEstimated) { $estText = ' (最大ヒープは推定値: 確保済みのヒープ容量の最大値)' }
    elseif ($Jvm.HeapMaxConfigured) { $estText = ' (最大ヒープは構成前提)' }

    # --- Full GC ---
    if ($nFull -gt 0) {
        $fs = $st.Fulls
        $fi = Get-GcFullGcSummary $Jvm
        $fSum = $fi.Sum; $fMax = $fi.Max; $fMaxTicks = $fi.MaxTicks
        $byCause = $fi.ByCause; $liveAfter = $fi.LiveAfter; $explicitOnly = $fi.ExplicitOnly
        $causeParts = @($byCause.Keys | ForEach-Object { '{0} {1} 回' -f $_, $byCause[$_] })
        $sev = $fi.Severity
        $sit = ('Full GC が {0:N0} 回発生しています (停止時間の合計 {1} 秒、最大 {2} ms: {3})。原因の内訳: {4}。' -f $nFull, (Format-GcNum ($fSum / 1000) 2), (Format-GcNum $fMax 1), (Format-GcTime $fMaxTicks), ($causeParts -join '、'))
        if ($isConc -and -not $explicitOnly) {
            $sit += (' {0} では通常、Full GC は発生しません。Full GC の間はアプリケーションのすべてのスレッドが停止するため、その間のリクエストの応答時間が大きく悪化します。' -f $gc)
        }
        elseif ($Jvm.FullIsNormal) {
            $sit += (' {0} では Old 領域の回収として Full GC が発生しますが、停止時間が長く、その間のリクエストの応答時間が悪化します。' -f $gc)
        }
        if (-not [double]::IsNaN($liveAfter)) {
            $sit += (' Full GC 後のヒープ使用量は最大 {0} MB' -f (Format-GcNum $liveAfter 1))
            if (-not [double]::IsNaN($heapMax) -and $heapMax -gt 0) { $sit += (' (最大ヒープ {0} MB の {1}%)' -f (Format-GcNum $heapMax 0), (Format-GcNum ($liveAfter / $heapMax * 100) 1)) }
            $sit += ' で、回収できないデータ (生存オブジェクト) の量の目安です。'
        }
        $causeText = New-Object System.Collections.Generic.List[string]
        $actionText = New-Object System.Collections.Generic.List[string]
        $keysText = (@($byCause.Keys | ForEach-Object { [string]$_ }) -join ' ')
        if ($keysText -match 'Allocation Failure|G1 Compaction Pause|Ergonomics|原因の出力なし' -or $st.Evac -gt 0 -or $st.MarkAbort -gt 0) {
            $causeText.Add('ヒープ (Old 領域) の空きが不足しています。ヒープサイズの不足、メモリリーク、一時的に大量のデータを保持する処理 (大きな検索結果・ファイルの一括読み込み等) が考えられます。')
            $actionText.Add('GCグラフの GC 後のヒープ使用量で、生存オブジェクトが増え続けていないか (メモリリーク) を確認してください。増え続けていない場合は、ECS タスクのメモリと最大ヒープ (-Xmx) を増やすことを検討してください。')
            if ($Jvm.IsG1) { $actionText.Add('G1 の場合は -XX:InitiatingHeapOccupancyPercent を下げて並行マーキングを早めに開始する、-XX:G1ReservePercent を増やすことも有効です。') }
        }
        if ($keysText -match 'Metadata GC Threshold|Last ditch') {
            $causeText.Add('メタスペースが不足しています (読み込むクラスが多い、再デプロイの繰り返しによるクラスローダーのリーク)。')
            $actionText.Add('-XX:MaxMetaspaceSize / -XX:MetaspaceSize の設定値と、再デプロイの回数・動的に生成されるクラス (プロキシ等) を確認してください。')
        }
        if ($keysText -match 'System\.gc') {
            $causeText.Add('System.gc() による明示的な GC の要求です (アプリケーション・ライブラリ・RMI の分散 GC)。')
            $actionText.Add('-XX:+ExplicitGCInvokesConcurrent (並行サイクルで実行する) または -XX:+DisableExplicitGC の指定を検討してください。')
        }
        if ($keysText -match 'Heap Dump|Heap Inspection|Diagnostic Command|jcmd') {
            $causeText.Add('ヒープダンプ・jcmd などの診断操作によるものです。')
            $actionText.Add('診断操作の実施時刻と一致するか確認してください (業務処理の問題ではありません)。')
        }
        if ($causeText.Count -eq 0) { $causeText.Add('ヒープの空きが不足した可能性があります。'); $actionText.Add('GC一覧で Full GC の前後のヒープ使用量を確認してください。') }
        $fullTime = Format-GcTime ([long]$fs[0][0])
        if ($fs.Count -gt 1) { $fullTime = ('{0} ～ {1}' -f $fullTime, (Format-GcTime ([long]$fs[$fs.Count - 1][0]))) }
        $list.Add(@($sev, 'Full GC の発生', $sit, [string]::Join(' ', $causeText.ToArray()), [string]::Join(' ', $actionText.ToArray()), $fullTime))
    }

    # --- 退避失敗・昇格失敗・concurrent mode failure・並行マーキングの中止 ---
    $failTotal = $st.Evac + $st.PromoFail + $st.CmFail + $st.MarkAbort
    if ($failTotal -gt 0) {
        $parts = New-Object System.Collections.Generic.List[string]
        if ($st.Evac -gt 0) { $parts.Add(('退避失敗 (to-space exhausted / Evacuation Failure) が {0} 回' -f $st.Evac)) }
        if ($st.PromoFail -gt 0) { $parts.Add(('昇格失敗 (promotion failed) が {0} 回' -f $st.PromoFail)) }
        if ($st.CmFail -gt 0) { $parts.Add(('concurrent mode failure が {0} 回' -f $st.CmFail)) }
        if ($st.MarkAbort -gt 0) { $parts.Add(('並行マーキングの中止 (Concurrent Mark Abort) が {0} 回' -f $st.MarkAbort)) }
        $sit = ('{0}発生しています (初回: {1})。GC で生き残ったオブジェクトを移す先の空き領域がなくなった、または並行マーキングが間に合わずにヒープが満杯になった状態で、停止時間が大幅に延び、Full GC につながります。' -f ($parts.ToArray() -join '、'), (Format-GcTime $st.EvacFirst))
        if ($st.EvacFirst -eq 0) { $sit = $sit.Replace(' (初回: -)', '') }
        $list.Add(@($script:SevCrit, '退避失敗・昇格失敗', $sit,
                'ヒープの空きが少ない、巨大オブジェクト (Humongous) による断片化、並行マーキングの開始が遅い (Old 領域の使用率のしきい値が高い) ことが考えられます。',
                'ヒープサイズの拡大を検討してください。G1 の場合は -XX:G1ReservePercent の増加、-XX:InitiatingHeapOccupancyPercent の引き下げも有効です。CMS の場合は -XX:CMSInitiatingOccupancyFraction の引き下げを検討してください。',
                (Format-GcTime $st.EvacFirst)))
    }

    # --- 停止時間 (Full GC 以外) ---
    if (-not [double]::IsNaN($st.MaxNF) -and $st.MaxNF -ge 200) {
        $sev = $script:SevNote
        if ($st.MaxNF -ge 1000) { $sev = $script:SevCrit } elseif ($st.MaxNF -ge 500) { $sev = $script:SevWarn }
        $sit = ('Full GC 以外の停止 (Young / Mixed GC など) の最大が {0} ms です ({1}、{2}' -f (Format-GcNum $st.MaxNF 1), (Format-GcTime $st.MaxNFTicks), $st.MaxNFType)
        if ($st.MaxNFCause.Length -gt 0) { $sit += (' / ' + $st.MaxNFCause) }
        $sit += (')。停止時間の 95 パーセンタイルは {0} ms、99 パーセンタイルは {1} ms です。' -f (Format-GcNum $st.P95 1), (Format-GcNum $st.P99 1))
        # 停止時間の目標は GC考察と同じ値 (-GcPauseTargetMs・-GcRuleFile・GC ログの -XX:MaxGCPauseMillis・既定値 200 ms)。目標を超えた場合だけ書く
        # (既定値 200 ms 以外の目標の JVM で「既定値 200 ms を超えている」と書くと、GC考察の目標との比較と食い違うため)
        if ($Jvm.IsG1 -and $null -ne $Jvm.Deep -and $st.MaxNF -gt [double]$Jvm.Deep.Target) {
            $sit += (' G1 の停止時間の目標 ({0} ms。{1}) を超えています。' -f (Format-GcPreciseNum $Jvm.Deep.Target), $Jvm.Deep.TargetSrc)
        }
        $cause = '退避するデータ (生き残るオブジェクト) が多い、Young 領域が大きすぎる、GC スレッドが CPU を十分に使えない (ECS の CPU 制限・他の処理との競合)、スワップ・I/O の遅延などが考えられます。'
        if ($st.Starved -gt 0) { $cause += (' 50 ms 以上の停止のうち、GC の CPU 時間 (User + Sys) が経過時間 (Real) の 90% に届かない停止が {0} 回あり、CPU 不足の可能性があります。' -f $st.Starved) }
        $list.Add(@($sev, '停止時間が長い (Young / Mixed GC など)', $sit, $cause,
                '停止が長かった時刻の CPU 使用率・CPU のスロットリング (ECS のタスク定義の CPU) と、GC一覧の停止時間・CPU 時間 (User / Sys / Real)・フェーズ別の時間を確認してください。G1 の場合は -XX:MaxGCPauseMillis の設定値と Young 領域のサイズの見直しを検討してください。',
                (Format-GcTime $st.MaxNFTicks)))
    }

    # --- GC スループット ---
    $tpCmp = if ([double]::IsNaN($st.Throughput)) { [double]::NaN } else { [Math]::Round($st.Throughput, 12) }
    $worstTpCmp = if ([double]::IsNaN($st.WorstTp)) { [double]::NaN } else { [Math]::Round($st.WorstTp, 12) }
    if (-not [double]::IsNaN($tpCmp) -and $tpCmp -lt 95) {
        $sev = $script:SevWarn
        if ($tpCmp -lt 90) { $sev = $script:SevCrit }
        $sit = ('ログの期間 ({0} 時間) のうち、GC の停止時間の合計は {1} 秒で、GC スループット (GC で停止していない時間の割合) は {2}% です。' -f (Format-GcNum $hours 1), (Format-GcNum ($st.PauseSum / 1000) 1), (Format-GcNum $st.Throughput 2))
        if (-not [double]::IsNaN($st.WorstTp)) { $sit += (' 最も低い 10 分間は {0}% ({1} から) です。' -f (Format-GcNum $st.WorstTp 2), (Format-GcTime $st.WorstTpTicks)) }
        $list.Add(@($sev, 'GC スループットが低い', $sit,
                'GC の回数が多い (割り当て速度が高い・Young 領域が小さい) か、1 回の停止が長い (Full GC・Mixed GC) ことが考えられます。アプリケーションの処理時間の多くが GC に使われています。',
                'GCグラフの GC 回数・停止時間の推移から時間帯を特定し、ヒープ (Young 領域) のサイズの見直し、オブジェクトの生成量の削減を検討してください。',
                (Format-GcTime $st.WorstTpTicks)))
    }
    elseif (-not [double]::IsNaN($worstTpCmp) -and $worstTpCmp -lt 90) {
        $sev = $script:SevNote
        if ($worstTpCmp -lt 80) { $sev = $script:SevWarn }
        $list.Add(@($sev, 'GC による停止が集中した時間帯',
                ('{0} からの 10 分間の GC スループットが {1}% まで低下しています (全体では {2}%)。この時間帯は GC による停止が集中しています。' -f (Format-GcTime $st.WorstTpTicks), (Format-GcNum $st.WorstTp 2), (Format-GcNum $st.Throughput 2)),
                '一時的な負荷の増加 (リクエストの集中・バッチ処理・大量データの処理) によるオブジェクトの大量生成が考えられます。',
                '同じ時間帯のアクセス数・エラー・SQL の実行状況と照らし合わせて、原因の処理を特定してください。',
                (Format-GcTime $st.WorstTpTicks)))
    }

    # --- 生存データ量 (GC 後ヒープの最小値) ---
    if (-not [double]::IsNaN($st.LiveMax) -and -not [double]::IsNaN($heapMax) -and $heapMax -gt 0) {
        $ratio = $st.LiveMax / $heapMax * 100
        $ratioCmp = [Math]::Round($ratio, 12)
        if ($ratioCmp -ge 70) {
            $sev = $script:SevWarn
            if ($ratioCmp -ge 85) { $sev = $script:SevCrit }
            $list.Add(@($sev, 'ヒープの空きが少ない (生存データが多い)',
                    ('GC 直後のヒープ使用量 (10 分ごとの最小値) が最大 {0} MB で、最大ヒープ {1} MB の {2}% を占めています ({3} 頃){4}。GC で回収できないデータ (生存オブジェクト) がヒープの大半を占めており、空きが少ない状態です。' -f (Format-GcNum $st.LiveMax 1), (Format-GcNum $heapMax 0), (Format-GcNum $ratio 1), (Format-GcTime $st.LiveMaxTicks), $estText),
                    'ヒープサイズに対してアプリケーションが保持するデータが多い (キャッシュ・セッション・大量の検索結果)、またはメモリリークが考えられます。この状態が続くと GC の頻発・Full GC・OutOfMemoryError につながります。',
                    'ヒープダンプ (jcmd <pid> GC.heap_dump) で保持しているオブジェクトを確認し、リークがないか調べてください。リークがない場合は、ECS タスクのメモリと最大ヒープ (-Xmx) を増やすことを検討してください。',
                    (Format-GcTime $st.LiveMaxTicks)))
        }
    }

    # --- 増加傾向 (メモリリーク)。判定の基準と説明は Get-GcLeakAssessment ($Jvm.Leak)。
    #     増加傾向あり (警告 / 重大) のほか、緩やかな増加の兆候があるが判定に必要な情報が不足している場合 (注意)、
    #     判定に必要な情報が不足している場合 (情報: メモリリークの判定 (判定不可)) も、その旨を所見にする
    #     (対象期間内に測定記録のない JVM は「GC の状況 (評価不可)」に含めるため除く) ---
    $lk = $Jvm.Leak
    if ($null -ne $lk -and $lk.Severity -ge 0 -and $Jvm.HasMeasure) {
        $list.Add(@($lk.Severity, $lk.Title, $lk.Situation, $lk.Cause, $lk.Action, $lk.Related))
    }

    # --- 巨大オブジェクト (Humongous) ---
    $humRatio = [double]::NaN
    if (-not [double]::IsNaN($st.HumMax) -and -not [double]::IsNaN($heapMax) -and $heapMax -gt 0) { $humRatio = $st.HumMax / $heapMax * 100 }
    $humRatioCmp = if ([double]::IsNaN($humRatio)) { [double]::NaN } else { [Math]::Round($humRatio, 12) }
    if (($st.HumGc -gt 0 -and ($st.HumGc -ge 10 -or ([long]$st.HumGc * 20L -ge [long]$nYoung))) -or (-not [double]::IsNaN($humRatioCmp) -and $humRatioCmp -ge 10)) {
        $sev = $script:SevNote
        if (-not [double]::IsNaN($humRatioCmp) -and $humRatioCmp -ge 25) { $sev = $script:SevWarn }
        $rsText = 'リージョンサイズの半分以上のオブジェクト'
        if ($Jvm.Region.Length -gt 0) { $rsText = ('リージョンサイズ {0} の半分以上のオブジェクト' -f $Jvm.Region) }
        $sit = ('巨大オブジェクト (Humongous: {0}) の割り当てによる GC が {1:N0} 回発生しています。' -f $rsText, $st.HumGc)
        if (-not [double]::IsNaN($st.HumMax)) { $sit += (' GC 後の Humongous 領域の使用量は最大 {0} MB です' -f (Format-GcNum $st.HumMax 1)); if (-not [double]::IsNaN($humRatio)) { $sit += (' (最大ヒープの {0}%)' -f (Format-GcNum $humRatio 1)) }; $sit += '。' }
        $list.Add(@($sev, '巨大オブジェクト (Humongous) の割り当て', $sit,
                '大きな配列・文字列 (大量の検索結果、大きな JSON / XML・ファイルの一括読み込み、大きなバッファ) を生成している処理が考えられます。Humongous オブジェクトは Old 領域に直接割り当てられ、断片化や Full GC の原因になります。',
                '-XX:G1HeapRegionSize を大きくする (Humongous と判定されるサイズを上げる) か、大きなデータを分割して処理することを検討してください。', ''))
    }

    # --- System.gc() ---
    if ($st.SysGc -gt 0) {
        $times = @($st.SysTimes | Select-Object -First 5 | ForEach-Object { Format-GcTime $_ })
        $more = ''
        if ($st.SysGc -gt 5) { $more = ' ほか' }
        $list.Add(@($script:SevNote, '明示的な GC (System.gc())',
                ('System.gc() による GC が {0:N0} 回発生しています ({1}{2})。' -f $st.SysGc, ($times -join '、'), $more),
                'アプリケーション・ライブラリのコード、または RMI の分散 GC (既定で 1 時間ごと) による明示的な GC の要求です。System.gc() は (-XX:+ExplicitGCInvokesConcurrent を指定しない場合) Full GC として実行されるため、停止時間が長くなります。',
                '-XX:+ExplicitGCInvokesConcurrent (並行サイクルで実行する) または -XX:+DisableExplicitGC の指定を検討してください。RMI の場合は -Dsun.rmi.dgc.server.gcInterval で間隔を調整できます。',
                (Format-GcTime $st.SysTimes[0])))
    }

    # --- メタスペース ---
    if ($st.LastDitch -gt 0) {
        $list.Add(@($script:SevCrit, 'メタスペースの不足',
                ('メタスペースの不足による最後の GC (Last ditch collection) が {0} 回発生しています。OutOfMemoryError: Metaspace の直前の状態です。' -f $st.LastDitch),
                '読み込むクラスが多すぎる、または再デプロイの繰り返しなどによるクラスローダーのリークが考えられます。',
                '-XX:MaxMetaspaceSize の設定値と、メタスペースの使用量の推移 (GCグラフ) を確認してください。', ''))
    }
    elseif ($st.MetaGc -ge 3) {
        $list.Add(@($script:SevNote, 'メタスペースのしきい値による GC',
                ('メタスペースの使用量がしきい値に達したことによる GC (Metadata GC Threshold) が {0:N0} 回発生しています。' -f $st.MetaGc),
                '起動直後は正常ですが、継続して発生する場合はクラスの読み込みが増え続けています (再デプロイ・動的プロキシ・スクリプトエンジンなど)。',
                '-XX:MetaspaceSize を実際の使用量より大きくすると、起動直後の GC を減らせます。GCグラフのメタスペースの推移も確認してください。', ''))
    }
    if (-not [double]::IsNaN($st.MetaFirst) -and -not [double]::IsNaN($st.MetaLast) -and $st.MetaFirst -gt 0 -and [Math]::Round($st.MetaLast - $st.MetaFirst, 9) -ge 32 -and [Math]::Round($st.MetaLast / $st.MetaFirst, 12) -ge 1.2 -and $Jvm.Restarts.Count -eq 0) {
        $list.Add(@($script:SevNote, 'メタスペースの増加',
                ('メタスペースの使用量が {0} MB から {1} MB に増加しています (最大 {2} MB)。' -f (Format-GcNum $st.MetaFirst 1), (Format-GcNum $st.MetaLast 1), (Format-GcNum $st.MetaMax 1)),
                'クラスの読み込みが増え続けている可能性があります (再デプロイ・動的に生成されるクラス)。起動後しばらくの増加は正常です。',
                '増加が続く場合は、クラスローダーのリークを確認してください (jcmd <pid> VM.classloader_stats)。', ''))
    }

    # --- CPU ---
    if ($st.HasCpu -and $st.Starved -ge 3 -and $st.LongPauses -gt 0 -and ([long]$st.Starved * 10L -ge [long]$st.LongPauses)) {
        $list.Add(@($script:SevWarn, 'GC スレッドの CPU 不足の可能性',
                ('50 ms 以上の停止 {0:N0} 回のうち {1:N0} 回で、GC の CPU 時間 (User + Sys) が経過時間 (Real) の 90% に届いていません (初回: {2})。複数のスレッドで並列に動く GC としては CPU をほとんど使えておらず、GC スレッドが CPU 割り当て待ちになっていた可能性があります。' -f $st.LongPauses, $st.Starved, (Format-GcTime $st.StarvedFirst)),
                'ECS タスクの CPU の制限 (スロットリング)、同じホスト上の他のコンテナとの競合、スワップ・I/O 待ちが考えられます。',
                'ECS (CloudWatch) の CPU 使用率・スロットリングを確認し、タスク定義の CPU の割り当てを見直してください。GC のスレッド数 (-XX:ParallelGCThreads) が割り当てた CPU 数より多くないかも確認してください。',
                (Format-GcTime $st.StarvedFirst)))
    }
    if ($st.HasCpu -and [Math]::Round($st.UserSum + $st.SysSum, 9) -ge 1 -and $st.UserSum -gt 0 -and [Math]::Round($st.SysSum / $st.UserSum, 12) -ge 0.3) {
        $list.Add(@($script:SevNote, 'GC のカーネル時間 (Sys) が大きい',
                ('GC の CPU 時間のうち、カーネル時間 (Sys) が {0} 秒で、ユーザー時間 (User) {1} 秒の {2}% を占めています。' -f (Format-GcNum $st.SysSum 2), (Format-GcNum $st.UserSum 2), (Format-GcNum ($st.SysSum / $st.UserSum * 100) 0)),
                'メモリの確保・解放 (ページフォルト)、Transparent Huge Pages、スワップなど、OS 側の処理に時間がかかっている可能性があります。',
                'ホスト・コンテナのメモリの空きとスワップの有無を確認してください。-XX:+AlwaysPreTouch でヒープを起動時に確保すると改善する場合があります。', ''))
    }

    # --- 割り当て速度・GC の頻度・昇格 ---
    if (-not [double]::IsNaN($st.AllocRate) -and $st.AllocRate -ge 1000) {
        $peakText = ''
        if (-not [double]::IsNaN($st.AllocPeak)) { $peakText = ('その間隔が終わった 1 分のうち最大は {0} MB/秒です (その 1 分を 60 秒として割った値ではありません)。' -f (Format-GcNum $st.AllocPeak 0)) }
        $list.Add(@($script:SevNote, '割り当て速度が高い',
                ('オブジェクトの割り当て速度は、ヒープの前後を測定できた GC の間隔の平均で {0} MB/秒です。{1}' -f (Format-GcNum $st.AllocRate 0), $peakText),
                '一時オブジェクトを大量に生成する処理 (文字列の連結・大きなコレクションのコピー・ログ出力・JSON / XML の変換など) が考えられます。GC の回数が増える原因になります。',
                'プロファイラー (JFR など) で割り当ての多い処理を特定し、オブジェクトの生成を減らすことを検討してください。', (Format-GcTime $st.AllocPeakTicks)))
    }
    $nYoungMixed = $nYoung + $c[$script:GcCatMixed]
    if (-not [double]::IsNaN($st.YoungInterval) -and $st.YoungInterval -lt 1 -and $nYoungMixed -ge 100) {
        $list.Add(@($script:SevNote, 'Young GC の頻度が高い',
                ('Young / Mixed GC が平均 {0} 秒ごとに発生しています ({1:N0} 回)。' -f (Format-GcNum $st.YoungInterval 2), $nYoungMixed),
                'Young 領域 (Eden) が割り当て速度に対して小さい可能性があります。',
                'ヒープサイズ (Young 領域のサイズ) を大きくすると、GC の回数を減らせます。', ''))
    }
    $promoShare = [double]::NaN
    if ($st.PromoAllocSum -gt 0) { $promoShare = $st.PromoSum / $st.PromoAllocSum * 100 }
    if (-not [double]::IsNaN($st.PromoRate) -and -not [double]::IsNaN($st.PromoAllocRate) -and [Math]::Round($st.PromoAllocRate, 9) -ge 1 -and [Math]::Round($st.PromoSum, 9) -ge 100 -and -not [double]::IsNaN($promoShare) -and [Math]::Round($promoShare, 12) -ge 20) {
        $list.Add(@($script:SevNote, 'Old 領域への昇格が多い',
                ('ヒープの前後を測定できた GC の間隔で、割り当て量は {0} MB、そのうち Young GC で Old 領域へ昇格した量は {1} MB ({2}%) です。同じ間隔の平均は、割り当て速度 {3} MB/秒、昇格速度 {4} MB/秒です。割合は経過時間ではなく割り当て量に対する値です。' -f (Format-GcNum $st.PromoAllocSum 0), (Format-GcNum $st.PromoSum 0), (Format-GcNum $promoShare 0), (Format-GcNum $st.PromoAllocRate 1), (Format-GcNum $st.PromoRate 2)),
                '短時間で不要になるオブジェクトが Old 領域に移動している (Survivor 領域が小さい、または一定時間保持されるデータが多い) 可能性があります。Old 領域が早く埋まり、Mixed / Full GC が増える原因になります。',
                'Young 領域・Survivor 領域のサイズ (-XX:SurvivorRatio、-XX:MaxTenuringThreshold) の見直しを検討してください。', ''))
    }

    # --- JVM の再起動・停止 ---
    if ($Jvm.Restarts.Count -gt 0) {
        $times = @($Jvm.Restarts | Select-Object -First 5 | ForEach-Object { Format-GcTime $_ })
        $list.Add(@($script:SevWarn, 'JVM の再起動',
                ('JVM の再起動を {0} 回検出しました ({1})。' -f $Jvm.Restarts.Count, ($times -join '、')),
                'OutOfMemoryError などによる JVM の異常終了、ECS タスクのコンテナの再起動 (ヘルスチェックの失敗・メモリ上限の超過 (OOM Kill))、デプロイが考えられます。',
                '再起動の直前の GC の状況 (Full GC・ヒープ使用量) と、ミドルウェアログのエラー、ECS のタスクの停止理由 (StoppedReason) を確認してください。',
                (Format-GcTime $Jvm.Restarts[0])))
    }
    if ($Jvm.Exits.Count -gt 0) {
        $times = @($Jvm.Exits | Select-Object -First 5 | ForEach-Object { Format-GcTime $_ })
        $list.Add(@($script:SevInfo, 'JVM の停止',
                ('JVM の停止 (終了時のヒープの状態の出力) を {0} 回検出しました ({1})。' -f $Jvm.Exits.Count, ($times -join '、')),
                'JVM が正常に終了しています (デプロイ・ECS タスクの停止など)。', '停止の時刻が、計画したデプロイ・停止の時刻と一致するか確認してください。',
                (Format-GcTime $Jvm.Exits[0])))
    }

    # --- 安全点の停止 ---
    if ($Jvm.HasSp -and -not [double]::IsNaN($st.SpMax) -and $st.SpMax -ge 1000) {
        $list.Add(@($script:SevWarn, '安全点での長い停止',
                ('安全点 (safepoint) での停止が最大 {0} ms です ({1})。安全点の停止は GC 以外 (クラスの再定義・バイアスロックの解除・スレッドダンプなど) でも発生します。' -f (Format-GcNum $st.SpMax 1), (Format-GcTime $st.SpMaxTicks)),
                '安全点に到達するまでに時間がかかる処理 (長いループ・大きな配列のコピー) や、GC の停止が考えられます。',
                '-Xlog:safepoint の出力で、停止の種類と安全点への到達時間を確認してください。', (Format-GcTime $st.SpMaxTicks)))
    }

    # --- 問題が見られない場合・補足 ---
    $hasIssue = $false
    foreach ($fd in $list) { if ($fd[0] -ge $script:SevNote) { $hasIssue = $true; break } }
    # (メモリリークを判定できなかった場合は「大きな問題は見られません」にその旨を添える。問題がないと読み違えないため)
    $leakNote = ''
    if ($null -ne $lk -and $lk.Status -ceq 'Insufficient') {
        $leakNote = ' ただし、メモリリーク (GC 直後のヒープ使用量の増加傾向) は、判定に必要な情報が不足しているため判定していません (「メモリリークの判定 (判定不可)」の所見を参照)。'
    }
    elseif ($null -ne $lk -and $lk.Status -ceq 'NoData') {
        $leakNote = ' ただし、メモリリーク (GC 直後のヒープ使用量の増加傾向) は、GC 後のヒープ使用量の記録がないため判定していません (「メモリリークの判定 (判定不可)」の所見を参照)。'
    }
    if (-not $hasIssue) {
        if (-not $Jvm.HasMeasure) {
            $reason = 'GC ログに対象期間内の時系列の測定記録 (停止・並行サイクル・ヒープ使用量・安全点) が含まれていません。'
            $action = '対象期間内の GC ログファイル (ローテーション後を含む) が揃っているか確認してください。'
            if ($Jvm.OutWinGc -gt 0 -or $Jvm.OutWinSp -gt 0) {
                $sit = ('対象期間の測定なし (評価不可)。対象期間外として除外された GC が {0:N0} 件' -f $Jvm.OutWinGc)
                if ($Jvm.OutWinSp -gt 0) { $sit += ('、安全点停止が {0:N0} 件' -f $Jvm.OutWinSp) }
                $sit += 'ありますが、対象期間内に GC・安全点の測定記録がありません。'
                $reason = 'ログに含まれる GC の記録がすべて対象期間 (開始時刻 ～ 終了時刻) の外です。'
            }
            elseif ($st.NoTime -gt 0) {
                $sit = ('対象期間の測定なし (評価不可)。時刻・稼働時間のない GC の行が {0:N0} 件ありますが、時刻を特定できる測定記録がありません。' -f $st.NoTime)
            }
            else {
                $sit = '対象期間の測定なし (評価不可)。対象期間内に GC・ヒープ使用量・安全点の測定記録がありません (JVM の起動設定・終了情報のみ等)。'
            }
            $list.Add(@($script:SevInfo, 'GC の状況 (評価不可)', $sit, $reason, $action, ''))
        }
        elseif ($st.PauseCount -eq 0) {
            $mParts = New-Object System.Collections.Generic.List[string]
            if ($st.ConcCnt -gt 0) { $mParts.Add(('並行サイクル {0:N0} 回' -f $st.ConcCnt)) }
            if ($st.SpCnt -gt 0) { $mParts.Add(('安全点停止 {0:N0} 回 (最大 {1} ms)' -f $st.SpCnt, (Format-GcNum $st.SpMax 1))) }
            if (-not [double]::IsNaN($st.HaMax)) {
                $hPart = ('GC 後ヒープ使用量 最大 {0} MB' -f (Format-GcNum $st.HaMax 1))
                if (-not [double]::IsNaN($heapMax)) { $hPart += (' / 最大ヒープ {0} MB{1}' -f (Format-GcNum $heapMax 0), $estText) }
                $mParts.Add($hPart)
            }
            $sit = 'GC の状況に大きな問題は見られません。対象期間内に GC による停止 (STW) の記録はありません'
            if ($mParts.Count -gt 0) { $sit += (' (' + ($mParts.ToArray() -join '、') + ')') }
            $sit += '。'
            $list.Add(@($script:SevInfo, 'GC の状況', ($sit + $leakNote), '-', '引き続き、負荷の高い時間帯の GC の停止時間とヒープ使用量の推移を確認してください。', ''))
        }
        else {
            # (値のない項目は書かない。GC が 1 回だけでスループットがない場合・停止の行にヒープ使用量がない場合 (Shenandoah など) に「-%」「- MB」と書かないため)
            $parts = New-Object System.Collections.Generic.List[string]
            if (-not [double]::IsNaN($st.Throughput)) { $parts.Add(('GC スループット {0}%' -f (Format-GcNum $st.Throughput 2))) }
            $parts.Add(('停止時間の最大 {0} ms (95 パーセンタイル {1} ms)' -f (Format-GcNum $st.MaxP 1), (Format-GcNum $st.P95 1)))
            if (-not [double]::IsNaN($st.HaMax)) {
                $hPart = ('GC 後のヒープ使用量 最大 {0} MB' -f (Format-GcNum $st.HaMax 1))
                if (-not [double]::IsNaN($heapMax)) { $hPart += (' / 最大ヒープ {0} MB{1}' -f (Format-GcNum $heapMax 0), $estText) }
                $parts.Add($hPart)
            }
            $sit = ('GC の状況に大きな問題は見られません。' + ($parts.ToArray() -join '、') + '。')
            $list.Add(@($script:SevInfo, 'GC の状況', ($sit + $leakNote), '-', '引き続き、負荷の高い時間帯の GC の停止時間とヒープ使用量の推移を確認してください。', ''))
        }
    }
    if ($Jvm.HeapMaxConfigured -and $Jvm.HasMeasure) {
        $list.Add(@($script:SevInfo, '最大ヒープの確認',
                ('GC ログに最大ヒープの設定値 (Heap Max Capacity・CommandLine flags の -Xmx など) がないため、評価の前提 (構成前提) の最大ヒープ (MAX) {0} MB を使って評価しています。' -f (Format-GcNum $Jvm.HeapMax 0)),
                'ローテーションなどで、JVM の起動時の情報を含む GC ログが残っていない可能性があります。',
                '実際の JVM の起動オプション (-Xmx) が評価の前提と同じか確認してください。', ''))
    }
    if ($Jvm.HeapMaxEstimated) {
        $list.Add(@($script:SevInfo, '最大ヒープの確認',
                ('GC ログから最大ヒープの設定値を確認できないため、確保済みのヒープ容量の最大値 ({0} MB) を最大ヒープとして評価しています。' -f (Format-GcNum $Jvm.HeapMax 0)),
                'GC ログに最大ヒープの設定値がなく、構成前提が未設定であるか、観測されたヒープ容量・使用量が構成前提の MAX を上回っています。',
                '正確に評価するには、JVM の起動オプション (-Xmx) を確認してください。', ''))
    }
    if ($st.NoTime -gt 0) {
        $list.Add(@($script:SevInfo, '時刻のない GC ログ',
                ('時刻・稼働時間のない GC の行が {0:N0} 件あり、時系列の集計の対象外としました。' -f $st.NoTime),
                'GC ログのデコレーター (-Xlog の time / uptime) または -XX:+PrintGCDateStamps が指定されていない可能性があります。',
                '-Xlog:gc*:file=gc.log:time,uptimemillis (JDK 9 以降) または -XX:+PrintGCDateStamps (JDK 8) の指定を検討してください。', ''))
    }
    return , $list
}

function Get-GcBucketCounts {
    param([int]$UnitMinutes)
    $ticks = [long]$UnitMinutes * $script:MinuteTicks
    # グラフと同じく対象開始日の 0:00 起点。1 日を割り切れない単位でも出力行数と一致させる。
    $offset = $script:graphDayFirst % $ticks
    $total = 0L
    $largest = 0L
    foreach ($j in $script:GcJvms) {
        if ($j.First -le 0) { continue }
        $first = $j.First - (($j.First - $offset) % $ticks)
        $last = $j.Last - (($j.Last - $offset) % $ticks)
        $count = [long](($last - $first) / $ticks) + 1
        $total += $count
        if ($count -gt $largest) { $largest = $count }
    }
    return @{ Total = $total; Largest = $largest }
}

$GcSeriesWidth = 48      # GC時系列の行データの項目数 (40 P50 / 41 P90 / 42 P99 / 43 目標超過 / 44 TTSP 最大 / 45 リクエスト数 / 46 5xx / 47 停止時間の目標)

function Get-GcAccessMinutes {
    # GC ログと同じ ECS タスク (コンテナ / サービス / タスクID) の access_log の 1 分ごとの件数 (0 リクエスト / 1 4xx / 2 5xx / 3 ヘルスチェック)。
    # タスク負荷分散 (-Section task) で access_log を集計していない場合は $null
    param($Jvm)
    if (-not (Test-Path 'variable:script:TaskLoads') -or $null -eq $script:TaskLoads -or $script:TaskLoads.Count -eq 0) { return $null }
    $task = [string]$Jvm.Task
    if ($task -eq '-') { $task = '(mid 直下)' }
    $tl = $null
    if (-not $script:TaskLoads.TryGetValue(('ACCESS|' + $Jvm.Container + '|' + $Jvm.Service + '|' + $task), [ref]$tl)) { return $null }
    return $tl.Min
}

function Get-GcSeriesRows {
    # GC時系列シート・GCグラフの元データ: JVM ごとに、集計単位の区間ごとの行を作る (JVM の SeriesFirst / SeriesCount に行の位置を設定する)
    param([int]$UnitMinutes)
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    $ut = [long]$UnitMinutes * $script:MinuteTicks
    $offset = $script:graphDayFirst % $ut
    foreach ($j in $script:GcJvms) {
        $j.SeriesFirst = $rows.Count
        $j.SeriesCount = 0
        if ($j.First -le 0) { continue }
        $buckets = New-Object 'System.Collections.Generic.Dictionary[long,double[]]'
        foreach ($kv in $j.Minutes.GetEnumerator()) {
            $bk = $kv.Key - (($kv.Key - $offset) % $ut)
            $acc = $null
            if (-not $buckets.TryGetValue($bk, [ref]$acc)) { $acc = $script:GaTemplate.Clone(); $buckets.Add($bk, $acc) }
            Merge-GcAgg $acc $kv.Value
        }
        # 区間ごとの備考 (JVM の起動・再起動・停止)
        $marks = New-Object 'System.Collections.Generic.Dictionary[long,string]'
        foreach ($pair in @(@($j.Restarts, 'JVM 再起動'), @($j.Exits, 'JVM 停止'))) {
            foreach ($t in $pair[0]) {
                $bk = $t - (($t - $offset) % $ut)
                if ($marks.ContainsKey($bk)) { $marks[$bk] += ' / ' + $pair[1] } else { $marks[$bk] = $pair[1] }
            }
        }
        # 区間ごとの停止時間の一覧 (P50 / P90 / P99 用) と、同じ ECS タスクの access_log のリクエスト数・5xx
        $bPauses = New-Object 'System.Collections.Generic.Dictionary[long,System.Collections.Generic.List[double]]'
        if ($null -ne $j.Deep) {
            foreach ($kv in $j.Deep.PauseMin.GetEnumerator()) {
                $bk = $kv.Key - (($kv.Key - $offset) % $ut)
                $lst = $null
                if (-not $bPauses.TryGetValue($bk, [ref]$lst)) { $lst = New-Object 'System.Collections.Generic.List[double]'; $bPauses.Add($bk, $lst) }
                $lst.AddRange($kv.Value)
            }
        }
        $bAcc = $null
        $accMin = Get-GcAccessMinutes $j
        if ($null -ne $accMin) {
            $bAcc = New-Object 'System.Collections.Generic.Dictionary[long,long[]]'
            foreach ($kv in $accMin.GetEnumerator()) {
                $bk = $kv.Key - (($kv.Key - $offset) % $ut)
                $aa = $null
                if (-not $bAcc.TryGetValue($bk, [ref]$aa)) { $aa = New-Object long[] 2; $bAcc.Add($bk, $aa) }
                $aa[0] += $kv.Value[0]; $aa[1] += $kv.Value[2]
            }
        }
        $heapMax = Get-GcCellValue $j.HeapMax
        $b0 = $j.First - (($j.First - $offset) % $ut)
        $b1 = $j.Last - (($j.Last - $offset) % $ut)
        # 区間の GC スループットを求める最小の稼働時間 (区間とログの期間の重なり): 区間の半分 (最大 5 分。GC所見の 10 分間の値と同じ考え方)。
        # ログの最初・最後の区間は重なりがごく短いことがあり (例: 区間の終わりの 10 ms 前に最初の GC)、その区間に記録された 1 回の停止だけで
        # スループットが 0% 近くになる (GC考察の GC オーバーヘッドを誤って警告にする) ため、重なりが短い区間は求めない
        $minAliveMs = [Math]::Min($ut / 20000.0, 300000.0)
        # GC 後の状態 (領域別の使用量・メタスペース・ヒープ容量) は、区間内に GC がない場合は直前の GC の値を引き継ぐ (JVM の再起動で引き継ぎをやめる)
        $carry = $script:GaTemplate.Clone()
        for ($bs = $b0; $bs -le $b1; $bs += $ut) {
            $acc = $null
            [void]$buckets.TryGetValue($bs, [ref]$acc)
            if ($null -eq $acc) { $acc = $script:GaTemplate.Clone() }
            $mk = $null
            [void]$marks.TryGetValue($bs, [ref]$mk)
            if ($acc[$script:GA_RESTART] -gt 0) { $carry = $script:GaTemplate.Clone() }
            foreach ($cf in $script:GaLastFields) {
                if ([double]::IsNaN($acc[$cf])) { $acc[$cf] = $carry[$cf] } else { $carry[$cf] = $acc[$cf] }
            }
            # JVM が稼働していた時間 (区間とログの期間の重なり)
            $as = [Math]::Max($bs, $j.First); $ae = [Math]::Min($bs + $ut, $j.Last)
            $aliveMs = ($ae - $as) / 10000.0
            $r = [object[]]::new($script:GcSeriesWidth)
            $r[0] = $j.No; $r[1] = $j.Container; $r[2] = $j.Service; $r[3] = $j.Task
            $r[4] = [datetime]::new($bs)
            $r[5] = [int]$acc[$script:GA_CNT]
            $r[6] = [int]$acc[$script:GA_YOUNG]; $r[7] = [int]$acc[$script:GA_MIXED]; $r[8] = [int]$acc[$script:GA_FULL]
            $r[9] = [int]$acc[$script:GA_CONCP]; $r[10] = [int]$acc[$script:GA_OTHER]; $r[11] = [int]$acc[$script:GA_CONC]
            $r[12] = $acc[$script:GA_PSUM]
            $r[13] = Get-GcCellValue $acc[$script:GA_PMAX]
            # 区間の停止時間の一覧 (停止時間の分かる停止のみ。停止時間の合計 GA_PSUM と同じ停止)
            $lst = $null
            [void]$bPauses.TryGetValue($bs, [ref]$lst)
            # 平均停止 = 停止時間の合計 ÷ 停止時間の分かる停止の回数 (GA_CNT は停止時間の分からない停止も数えるため、分母にすると平均が小さくなる)
            if ($null -ne $lst -and $lst.Count -gt 0) { $r[14] = $acc[$script:GA_PSUM] / $lst.Count }
            if ($aliveMs -gt 0 -and $aliveMs -ge $minAliveMs) { $r[15] = [Math]::Max(0.0, 100 * (1 - $acc[$script:GA_PSUM] / [Math]::Max($aliveMs, $acc[$script:GA_PSUM]))) }
            $r[16] = Get-GcCellValue $acc[$script:GA_HBMAX]
            $r[17] = Get-GcCellValue $acc[$script:GA_HAMIN]
            if ($acc[$script:GA_HACNT] -gt 0) { $r[18] = $acc[$script:GA_HASUM] / $acc[$script:GA_HACNT] }
            $r[19] = Get-GcCellValue $acc[$script:GA_HAMAX]
            # 観測区間には区間内の最大容量を表示し、未観測区間には直前の実測値を使う。
            $r[20] = Get-GcCellValue $acc[$script:GA_HCMAX]
            if ($null -eq $r[20]) { $r[20] = Get-GcCellValue $acc[$script:GA_HCLAST] }
            $r[21] = $heapMax
            $r[22] = Get-GcCellValue $acc[$script:GA_YALAST]
            $r[23] = Get-GcCellValue $acc[$script:GA_OALAST]
            $r[24] = Get-GcCellValue $acc[$script:GA_HUMLAST]
            $r[25] = Get-GcCellValue $acc[$script:GA_METALAST]
            $r[26] = Get-GcCellValue $acc[$script:GA_METACLAST]
            if ($j.HasAlloc) {
                $r[27] = $acc[$script:GA_ALLOC]
                $measuredMs = $acc[$script:GA_ALLOCMS]
                if ($measuredMs -gt 0) { $r[28] = $acc[$script:GA_ALLOC] / ($measuredMs / 1000) }
            }
            if ($j.HasPromo) {
                $r[29] = $acc[$script:GA_PROMO]
                $measuredMs = $acc[$script:GA_PROMOMS]
                if ($measuredMs -gt 0) { $r[30] = $acc[$script:GA_PROMOMEASURED] / ($measuredMs / 1000) }
            }
            if ($j.HasCpu) { $r[31] = $acc[$script:GA_USER]; $r[32] = $acc[$script:GA_SYS]; $r[33] = $acc[$script:GA_REAL] }
            $r[34] = [int]$acc[$script:GA_EVAC]; $r[35] = [int]$acc[$script:GA_HUMGC]; $r[36] = [int]$acc[$script:GA_SYSGC]
            if ($j.HasSp) { $r[37] = $acc[$script:GA_SPSUM]; $r[38] = Get-GcCellValue $acc[$script:GA_SPMAX] }
            $notes = [System.Collections.Generic.List[string]]::new()
            if ($null -ne $mk) { $notes.Add($mk) }
            if ($acc[$script:GA_FULL] -gt 0) { $notes.Add(('Full GC {0} 回' -f [int]$acc[$script:GA_FULL])) }
            if ($acc[$script:GA_EVAC] -gt 0) { $notes.Add(('退避失敗 {0} 回' -f [int]$acc[$script:GA_EVAC])) }
            if ($notes.Count -gt 0) { $r[39] = [string]::Join(' / ', $notes.ToArray()) }
            if ($null -ne $lst -and $lst.Count -gt 0) {
                $pa = $lst.ToArray()
                [Array]::Sort($pa)
                $r[40] = Get-GcPercentile $pa 50; $r[41] = Get-GcPercentile $pa 90; $r[42] = Get-GcPercentile $pa 99
            }
            $r[43] = [int]$acc[$script:GA_TGTX]
            if ($j.HasSp) { $r[44] = Get-GcCellValue $acc[$script:GA_TTSPMAX] }
            if ($null -ne $bAcc) {
                $aa = $null
                if ($bAcc.TryGetValue($bs, [ref]$aa)) { $r[45] = $aa[0]; $r[46] = $aa[1] }
            }
            if ($null -ne $j.Deep) { $r[47] = Get-GcCellValue $j.Deep.Target }
            $rows.Add($r)
            $j.SeriesCount++
        }
    }
    return , $rows
}

function Get-GcChartSummaries {
    # GCグラフシートの 8 つのグラフそれぞれについて、「読み取れること」と「評価」を算出する。
    # 評価基準は Get-GcFindings / GC解説 と完全に同一のしきい値を用い、測定値がないグラフは「評価不可」とする。
    param($Jvm, $SeriesRows, [int]$UnitMinutes, [string]$UnitText)
    $st = $Jvm.Stats
    $c = $st.Cnt
    $nYoung = $c[$script:GcCatYoung]
    $nMixed = $c[$script:GcCatMixed]
    $nFull = $c[$script:GcCatFull]
    $nConcP = $c[$script:GcCatConcPause]
    $nOther = $c[$script:GcCatOther]
    $stopTotal = $nYoung + $nMixed + $nFull + $nConcP + $nOther
    $heapMax = $Jvm.HeapMax
    $hasHeapMax = (-not [double]::IsNaN($heapMax) -and $heapMax -gt 0)
    $estTag = ''
    if ($Jvm.HeapMaxEstimated) { $estTag = ' (推定)' }
    elseif ($Jvm.HeapMaxConfigured) { $estTag = ' (構成前提)' }
    $hours = $st.ElapsedMs / 3600000.0
    $isNum = { param($v) ($null -ne $v) -and (-not [double]::IsNaN([double]$v)) }
    $fmtBk = {
        param($dt)
        if ($null -eq $dt) { return '' }
        if ($UnitMinutes -ge 1440) { return ([datetime]$dt).ToString('yyyy/MM/dd') }
        return ([datetime]$dt).ToString('MM/dd HH:mm')
    }
    $mkItem = {
        param([int]$Level, [string]$Reading, [string]$Evaluation)
        return @{ Level = $Level; Badge = (Get-GcLevelText $Level); Reading = $Reading; Evaluation = $Evaluation }
    }

    # GC時系列 (グラフに実際にプロットされる区間値) を 1 パスで走査する
    $s0 = $Jvm.SeriesFirst
    $sn = $Jvm.SeriesCount
    $hcMin = [double]::NaN; $hcMaxS = [double]::NaN
    $yMin = [double]::NaN; $yMax = [double]::NaN; $yCnt = 0
    $oMin = [double]::NaN; $oMax = [double]::NaN; $oRunFirst = [double]::NaN; $oLast = [double]::NaN; $oCnt = 0; $oRunCnt = 0
    $huMaxS = [double]::NaN; $huCnt = 0
    $areaMax = [double]::NaN; $areaMaxDt = $null
    $hbPeakDt = $null; $hbPeakVal = [double]::NaN
    $pSumPeak = 0.0; $pSumPeakDt = $null
    $cntPeak = 0; $cntPeakDt = $null
    $tpMin = [double]::NaN; $tpMinDt = $null; $tpCnt = 0
    $allocBMax = [double]::NaN; $allocBMaxDt = $null; $allocBCnt = 0
    $promoBMax = [double]::NaN; $promoBMaxDt = $null; $promoBCnt = 0
    $mcMin = [double]::NaN; $mcMaxS = [double]::NaN; $mcCnt = 0
    $realBMax = 0.0; $realBMaxDt = $null
    $hasRestart = ($Jvm.Restarts.Count -gt 0)
    for ($b = 0; $b -lt $sn; $b++) {
        $row = $SeriesRows[$s0 + $b]
        $dt = $row[4]
        $rem = $row[39]
        if ($null -ne $rem -and ([string]$rem).IndexOf('再起動', [System.StringComparison]::Ordinal) -ge 0) {
            $oRunFirst = [double]::NaN; $oRunCnt = 0
        }
        if (& $isNum $row[16]) {
            $v = [double]$row[16]
            if ([double]::IsNaN($hbPeakVal) -or $v -gt $hbPeakVal) { $hbPeakVal = $v; $hbPeakDt = $dt }
        }
        if (& $isNum $row[20]) {
            $v = [double]$row[20]
            if ([double]::IsNaN($hcMin) -or $v -lt $hcMin) { $hcMin = $v }
            if ([double]::IsNaN($hcMaxS) -or $v -gt $hcMaxS) { $hcMaxS = $v }
        }
        $aSum = 0.0; $aAny = $false
        if (& $isNum $row[22]) {
            $v = [double]$row[22]; $yCnt++; $aSum += $v; $aAny = $true
            if ([double]::IsNaN($yMin) -or $v -lt $yMin) { $yMin = $v }
            if ([double]::IsNaN($yMax) -or $v -gt $yMax) { $yMax = $v }
        }
        if (& $isNum $row[23]) {
            $v = [double]$row[23]; $oCnt++; $oRunCnt++; $aSum += $v; $aAny = $true
            if ([double]::IsNaN($oMin) -or $v -lt $oMin) { $oMin = $v }
            if ([double]::IsNaN($oMax) -or $v -gt $oMax) { $oMax = $v }
            if ([double]::IsNaN($oRunFirst)) { $oRunFirst = $v }
            $oLast = $v
        }
        if (& $isNum $row[24]) {
            $v = [double]$row[24]; $huCnt++; $aSum += $v; $aAny = $true
            if ([double]::IsNaN($huMaxS) -or $v -gt $huMaxS) { $huMaxS = $v }
        }
        if ($aAny -and ([double]::IsNaN($areaMax) -or $aSum -gt $areaMax)) { $areaMax = $aSum; $areaMaxDt = $dt }
        if (& $isNum $row[12]) {
            $v = [double]$row[12]
            if ($v -gt $pSumPeak) { $pSumPeak = $v; $pSumPeakDt = $dt }
        }
        if ($null -ne $row[5]) {
            $iv = [int]$row[5]
            if ($iv -gt $cntPeak) { $cntPeak = $iv; $cntPeakDt = $dt }
        }
        if (& $isNum $row[15]) {
            $v = [double]$row[15]; $tpCnt++
            if ([double]::IsNaN($tpMin) -or $v -lt $tpMin) { $tpMin = $v; $tpMinDt = $dt }
        }
        if (& $isNum $row[28]) {
            $v = [double]$row[28]; $allocBCnt++
            if ([double]::IsNaN($allocBMax) -or $v -gt $allocBMax) { $allocBMax = $v; $allocBMaxDt = $dt }
        }
        if (& $isNum $row[30]) {
            $v = [double]$row[30]; $promoBCnt++
            if ([double]::IsNaN($promoBMax) -or $v -gt $promoBMax) { $promoBMax = $v; $promoBMaxDt = $dt }
        }
        if (& $isNum $row[26]) {
            $v = [double]$row[26]; $mcCnt++
            if ([double]::IsNaN($mcMin) -or $v -lt $mcMin) { $mcMin = $v }
            if ([double]::IsNaN($mcMaxS) -or $v -gt $mcMaxS) { $mcMaxS = $v }
        }
        if (& $isNum $row[33]) {
            $v = [double]$row[33]
            if ($v -gt $realBMax) { $realBMax = $v; $realBMaxDt = $dt }
        }
    }

    # 共通判定フラグ (Get-GcFindings と同一しきい値)
    $liveRatio = [double]::NaN
    if ($hasHeapMax -and -not [double]::IsNaN($st.LiveMax)) { $liveRatio = $st.LiveMax / $heapMax * 100.0 }
    $liveRatioCmp = if ([double]::IsNaN($liveRatio)) { [double]::NaN } else { [Math]::Round($liveRatio, 12) }
    # メモリリークの判定は Get-GcLeakAssessment (GC所見と同じ結果) を使う
    $lk = $Jvm.Leak
    $hasLeak = ($null -ne $lk -and $lk.Status -ceq 'Leak')
    $leakSev = $script:SevInfo
    if ($hasLeak) { $leakSev = $lk.Severity }
    $failTotal = $st.Evac + $st.PromoFail + $st.CmFail + $st.MarkAbort
    $fullInfo = $null
    if ($nFull -gt 0) { $fullInfo = Get-GcFullGcSummary $Jvm }
    $humRatio = [double]::NaN
    if ($hasHeapMax -and -not [double]::IsNaN($st.HumMax)) { $humRatio = $st.HumMax / $heapMax * 100.0 }
    $humRatioCmp = if ([double]::IsNaN($humRatio)) { [double]::NaN } else { [Math]::Round($humRatio, 12) }
    $humByCount = ($st.HumGc -gt 0 -and ($st.HumGc -ge 10 -or ([long]$st.HumGc * 20L -ge [long]$nYoung)))
    $humByRatio = (-not [double]::IsNaN($humRatioCmp) -and $humRatioCmp -ge 10)
    $humSev = $script:SevInfo
    if (-not [double]::IsNaN($humRatioCmp) -and $humRatioCmp -ge 25) { $humSev = $script:SevWarn }
    elseif ($humByCount -or $humByRatio) { $humSev = $script:SevNote }
    $out = New-Object object[] 8

    # 0. ヒープ使用量 (MB)
    $hasAnyHeap = (-not [double]::IsNaN($st.HbMax) -or -not [double]::IsNaN($st.HaMax) -or -not [double]::IsNaN($st.HcMax))
    if (-not $hasAnyHeap) {
        $rText = '対象期間内にヒープ使用量の記録がないため、グラフに推移は表示されていません。'
        if ($hasHeapMax) { $rText += (' 最大ヒープ: {0} MB{1}。' -f (Format-GcNum $heapMax 0), $estTag) }
        if ($hasRestart) { $rText += (' JVM 再起動を {0:N0} 回検出しています。' -f $Jvm.Restarts.Count) }
        if ($failTotal -gt 0) {
            $eText = ('退避失敗・昇格失敗・並行マーキング中止等が計 {0:N0} 回発生しています。ヒープ使用量の推移は未記録ですが、空き領域不足のため重大です。' -f $failTotal)
            $out[0] = & $mkItem $script:SevCrit $rText $eText
        }
        else {
            $eText = 'ヒープ使用量の測定記録がないため評価できません (メモリリーク (GC 後ヒープの増加傾向) も判定できません)。'
            if ($hasRestart) { $eText += ' (JVM 再起動の詳細は GC所見シートを確認してください。)' }
            $out[0] = & $mkItem -1 $rText $eText
        }
    }
    else {
        $rp = New-Object System.Collections.Generic.List[string]
        if (-not [double]::IsNaN($st.HbMax)) {
            $s = ('GC 前最大 {0} MB' -f (Format-GcNum $st.HbMax 1))
            if ($hasHeapMax) { $s += (' ({0}%)' -f (Format-GcNum ($st.HbMax / $heapMax * 100.0) 1)) }
            if ($null -ne $hbPeakDt) { $s += (' [{0} 頃]' -f (& $fmtBk $hbPeakDt)) }
            $rp.Add($s)
        }
        if (-not [double]::IsNaN($st.HaMax)) {
            $rp.Add(('GC 後 {0}～{1} MB (平均 {2} MB)' -f (Format-GcNum $st.HaMin 1), (Format-GcNum $st.HaMax 1), (Format-GcNum $st.HaAvg 1)))
        }
        else { $rp.Add('GC 後ヒープの記録なし') }
        if (-not [double]::IsNaN($hcMin) -and -not [double]::IsNaN($hcMaxS)) {
            if ([Math]::Abs($hcMaxS - $hcMin) -lt 0.5) { $rp.Add(('確保済み容量 {0} MB (一定)' -f (Format-GcNum $hcMaxS 0))) }
            else { $rp.Add(('確保済み容量 {0}～{1} MB (変動あり)' -f (Format-GcNum $hcMin 0), (Format-GcNum $hcMaxS 0))) }
        }
        if ($hasHeapMax) { $rp.Add(('最大ヒープ {0} MB{1}' -f (Format-GcNum $heapMax 0), $estTag)) }
        else { $rp.Add('最大ヒープ 不明') }
        $rText = ($rp.ToArray() -join ' ／ ') + '。'
        if (-not [double]::IsNaN($st.LiveMax)) {
            $ls = (' 生存データ量 (10 分ごとの GC 後最小値の最大) は {0} MB' -f (Format-GcNum $st.LiveMax 1))
            if (-not [double]::IsNaN($liveRatio)) { $ls += (' (最大ヒープの {0}%)' -f (Format-GcNum $liveRatio 1)) }
            if ($st.LiveMaxTicks -gt 0) { $ls += (' [{0} 頃]' -f (Format-GcTime $st.LiveMaxTicks)) }
            $rText += $ls + '。'
        }
        if ($null -ne $lk -and $lk.Judgeable) {
            $rText += (' 増加傾向 (回帰): 約 {0} MB/時 (R²={1}、{2}→{3} MB、{4} 区間・{5} 時間)。' -f (Format-GcRate $lk.Slope 1), (Format-GcNum $lk.R2 2), (Format-GcNum $lk.From 1), (Format-GcNum $lk.To 1), $lk.Points, (Format-GcNum $lk.Span 1))
        }
        elseif ($null -ne $lk -and $lk.Provisional) {
            $rText += (' 増加傾向 (暫定の回帰。区間・期間が不足のため判定には使わない): 約 {0} MB/時 (R²={1}、{2} 区間・{3} 時間)。' -f (Format-GcRate $lk.Slope 1), (Format-GcNum $lk.R2 2), $lk.Points, (Format-GcNum $lk.Span 1))
        }
        elseif ($null -ne $lk -and $lk.Status -cne 'NoData') {
            $rText += (' 増加傾向は算出していません (10 分ごとの GC 後ヒープの最小値が {0} 区間・{1} 時間。判定には 8 区間以上・2 時間以上が必要)。' -f $lk.Points, (Format-GcNum $lk.Span 1))
        }
        if ($failTotal -gt 0) { $rText += (' 退避失敗・昇格失敗等 {0:N0} 回あり。' -f $failTotal) }
        if ($hasRestart) { $rText += (' JVM 再起動 {0:N0} 回 (生存データ量・傾向は最終起動以降で算出)。' -f $Jvm.Restarts.Count) }

        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($failTotal -gt 0) {
            $lv = [Math]::Max($lv, $script:SevCrit)
            $ep.Add(('退避失敗・昇格失敗・並行マーキング中止等が {0:N0} 回発生しており、空き領域が枯渇しています。ヒープ拡大や G1 設定見直しが必要です。' -f $failTotal))
        }
        if (-not [double]::IsNaN($liveRatioCmp) -and $liveRatioCmp -ge 70) {
            $sLv = $script:SevWarn; if ($liveRatioCmp -ge 85) { $sLv = $script:SevCrit }
            $lv = [Math]::Max($lv, $sLv)
            $ep.Add(('生存データ量が最大ヒープの {0}% と高く (基準: 70% 警告 / 85% 重大)、空きが少ない状態です。ヒープダンプ確認や -Xmx 拡大を検討してください。' -f (Format-GcNum $liveRatio 1)))
        }
        # メモリリーク: 増加傾向あり (警告 / 重大) と、判定に必要な情報が不足しているが緩やかな増加の兆候がある場合 (注意) は評価に含める。
        # それ以外 (判定不可・増加傾向なし) も、メモリリークの判定の結果を評価の文に必ず書く (判定できなかったことを読み落とさないため)
        $leakText = ''
        if ($null -ne $lk) { $leakText = $lk.Brief }
        if ($hasLeak) {
            $lv = [Math]::Max($lv, $leakSev)
            $ep.Add($leakText); $leakText = ''
        }
        elseif ($null -ne $lk -and $lk.Status -ceq 'Sign') {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add($leakText); $leakText = ''
        }
        if ($leakText.Length -gt 0) { $leakText = ' ' + $leakText }
        if ($ep.Count -gt 0) {
            $eText = ($ep.ToArray() -join ' ') + $leakText
            if ($Jvm.HeapMaxEstimated) { $eText += ' ※最大ヒープは確保済み容量からの推定値のため -Xmx の確認を推奨します。' }
            if ($hasRestart) { $eText += ' ※再起動直前のヒープ推移もあわせて確認してください。' }
            $out[0] = & $mkItem $lv $rText $eText
        }
        elseif ([double]::IsNaN($st.LiveMax)) {
            if ([double]::IsNaN($st.HaMax)) { $eText = 'GC 後のヒープ使用量が記録されていないため、生存データ量・メモリリーク (増加傾向) を評価できません。' }
            else { $eText = '最後の JVM の再起動以降に GC 後のヒープ使用量の記録がないため、生存データ量・メモリリーク (増加傾向) を評価できません。' }
            $out[0] = & $mkItem -1 $rText $eText
        }
        elseif (-not $hasHeapMax) {
            $out[0] = & $mkItem -1 $rText ('最大ヒープが不明のため、使用率の基準 (70% / 85%) による評価ができません。起動オプション (-Xmx) を確認してください。' + $leakText)
        }
        else {
            $eText = ('生存データ量は最大ヒープの {0}% で基準 (70% 未満) に収まり、空き容量に余裕があります。' -f (Format-GcNum $liveRatio 1))
            if (-not [double]::IsNaN($st.HbMax) -and [Math]::Round($st.HbMax / $heapMax * 100.0, 12) -ge 90) {
                $eText += (' (GC 前は一時的に {0}% まで上昇していますが、GC 後に回収されています。)' -f (Format-GcNum ($st.HbMax / $heapMax * 100.0) 1))
            }
            $eText += $leakText
            if ($Jvm.HeapMaxEstimated) { $eText += ' ※最大ヒープは確保済み容量からの推定値です。' }
            if ($hasRestart) { $eText += ' ※JVM 再起動を検出しているため、再起動直前の推移も確認してください。' }
            $out[0] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    # 1. GC 後の領域別の使用量 (MB) (積み上げ面グラフ)
    if ($yCnt -eq 0 -and $oCnt -eq 0 -and $huCnt -eq 0) {
        $rText = 'GC ログに領域別 (Young / Old / Humongous) の使用量が出力されていないため、グラフは空です (-Xlog:gc+heap=info / -XX:+PrintGCDetails なし、または非世代別形式)。'
        if ($st.HumGc -gt 0) { $rText += (' Humongous 割り当て起因の GC は {0:N0} 回記録されています。' -f $st.HumGc) }
        if ($humSev -ge $script:SevNote) {
            $eText = ('領域別の使用量グラフは空ですが、Humongous 割り当て起因の GC が {0:N0} 回発生しています (目安: 10 回以上または Young GC の 5% 以上)。巨大オブジェクトの分割や -XX:G1HeapRegionSize の見直しを検討してください。' -f $st.HumGc)
            $out[1] = & $mkItem $humSev $rText $eText
        }
        else {
            $out[1] = & $mkItem -1 $rText '領域別の使用量データが記録されていないため評価できません。'
        }
    }
    else {
        $rp = New-Object System.Collections.Generic.List[string]
        $fmtRange = {
            param([double]$mn, [double]$mx, [int]$cnt)
            if ($cnt -le 1) { return ('{0} MB' -f (Format-GcNum $mx 1)) }
            if ([Math]::Abs($mx - $mn) -lt 0.05) { return ('{0} MB (一定)' -f (Format-GcNum $mx 1)) }
            return ('{0}～{1} MB' -f (Format-GcNum $mn 1), (Format-GcNum $mx 1))
        }
        if ($yCnt -gt 0) { $rp.Add(('Young (GC 後) {0}' -f (& $fmtRange $yMin $yMax $yCnt))) }
        if ($oCnt -gt 0) {
            $os = ('Old (GC 後) {0}' -f (& $fmtRange $oMin $oMax $oCnt))
            if ($hasHeapMax) { $os += (' (最大は最大ヒープの {0}%)' -f (Format-GcNum ($oMax / $heapMax * 100.0) 1)) }
            if ($oRunCnt -ge 2 -and -not [double]::IsNaN($oRunFirst) -and -not [double]::IsNaN($oLast)) {
                $prefix = ''; if ($hasRestart) { $prefix = '最終起動後 ' }
                $os += (' [{0}{1}→{2} MB]' -f $prefix, (Format-GcNum $oRunFirst 1), (Format-GcNum $oLast 1))
            }
            $rp.Add($os)
        }
        if (-not [double]::IsNaN($st.HumMax)) {
            $hs = ('Humongous 最大 {0} MB' -f (Format-GcNum $st.HumMax 1))
            if (-not [double]::IsNaN($humRatio)) { $hs += (' ({0}%)' -f (Format-GcNum $humRatio 1)) }
            if ($st.HumGc -gt 0) { $hs += ('・起因 GC {0:N0} 回' -f $st.HumGc) }
            $rp.Add($hs)
        }
        elseif ($st.HumGc -gt 0) { $rp.Add(('Humongous 起因 GC {0:N0} 回' -f $st.HumGc)) }
        elseif ($Jvm.IsG1) { $rp.Add('Humongous 記録なし') }
        if (-not [double]::IsNaN($areaMax)) {
            $as = ('積み上げ合計最大 {0} MB' -f (Format-GcNum $areaMax 1))
            if ($null -ne $areaMaxDt) { $as += (' [{0} 頃]' -f (& $fmtBk $areaMaxDt)) }
            $rp.Add($as)
        }
        $rText = ($rp.ToArray() -join ' ／ ') + '。'

        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($humSev -ge $script:SevNote) {
            $lv = [Math]::Max($lv, $humSev)
            $hp = New-Object System.Collections.Generic.List[string]
            if ($humByRatio) { $hp.Add(('最大ヒープの {0}% (基準: 10% 注意 / 25% 警告)' -f (Format-GcNum $humRatio 1))) }
            if ($humByCount) { $hp.Add(('起因 GC {0:N0} 回' -f $st.HumGc)) }
            $ep.Add(('巨大オブジェクト (Humongous) が多く ({0})、断片化や Full GC の原因になります。データ分割や -XX:G1HeapRegionSize の見直しを検討してください。' -f ($hp.ToArray() -join '、')))
        }
        if ($oCnt -gt 0 -and $hasHeapMax -and -not [double]::IsNaN($liveRatioCmp) -and $liveRatioCmp -ge 70 -and [Math]::Round($oMax / $heapMax, 12) -ge 0.5) {
            $sLv = $script:SevWarn; if ($liveRatioCmp -ge 85) { $sLv = $script:SevCrit }
            $lv = [Math]::Max($lv, $sLv)
            $ep.Add(('Old 領域が最大 {0} MB (最大ヒープの {1}%) と大半を占めており、生存データ量の基準 (70% / 85%) を超えています。' -f (Format-GcNum $oMax 1), (Format-GcNum ($oMax / $heapMax * 100.0) 1)))
        }
        if ($hasLeak -and $oRunCnt -ge 2 -and -not [double]::IsNaN($oRunFirst) -and -not [double]::IsNaN($oLast) -and $oLast -gt $oRunFirst) {
            $lv = [Math]::Max($lv, $leakSev)
            $ep.Add(('Old 領域が {0}→{1} MB と増加しており、ヒープ全体の増加傾向 (約 {2} MB/時) と一致します。' -f (Format-GcNum $oRunFirst 1), (Format-GcNum $oLast 1), (Format-GcRate $lk.Slope 1)))
        }
        elseif ($null -ne $lk -and $lk.Status -ceq 'Sign' -and $oRunCnt -ge 2 -and -not [double]::IsNaN($oRunFirst) -and -not [double]::IsNaN($oLast) -and $oLast -gt $oRunFirst) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('Old 領域が {0}→{1} MB と増加しており、GC 後ヒープの緩やかな増加 (約 {2} MB/時) と一致します (メモリリークかどうかは、判定に必要な情報が不足しているため判定できません。ヒープ使用量のグラフの評価を参照)。' -f (Format-GcNum $oRunFirst 1), (Format-GcNum $oLast 1), (Format-GcRate $lk.Slope 1)))
        }
        if ($ep.Count -gt 0) {
            $eText = $ep.ToArray() -join ' '
            if ($Jvm.HeapMaxEstimated) { $eText += ' ※最大ヒープは推定値です。' }
            $out[1] = & $mkItem $lv $rText $eText
        }
        elseif (-not $hasHeapMax) {
            $out[1] = & $mkItem -1 $rText '最大ヒープが不明のため、領域占有率の基準 (Humongous 10% / 25%、生存データ量 70% / 85%) による評価ができません。'
        }
        else {
            $eText = '各領域とも過度な圧迫や Humongous の異常 (最大ヒープの 10% 以上 / 起因 GC 多発) は見られません。'
            if ($oCnt -gt 0 -and $yCnt -gt 0 -and $oMax -gt ($yMax * 2)) { $eText += ' GC 後の残存は主に Old 領域です (通常の世代別挙動)。' }
            if ($Jvm.HeapMaxEstimated) { $eText += ' ※最大ヒープは推定値です。' }
            $out[1] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    # 2. GC の停止時間 (ms)
    if ($st.PauseCount -eq 0) {
        if (-not $Jvm.HasMeasure) {
            $out[2] = & $mkItem -1 '対象期間内に GC 停止の測定記録がないため、グラフは空です。' '測定記録がないため評価できません。'
        }
        elseif ($stopTotal -gt 0) {
            $rText = ('停止を伴う GC が {0:N0} 回ありますが、停止時間 (ms) がログから読み取れないためグラフは空です。' -f $stopTotal)
            if ($null -ne $fullInfo) {
                $out[2] = & $mkItem $fullInfo.Severity $rText ('停止時間は未記録ですが、Full GC が {0:N0} 回発生しています。ログ形式を確認してください。' -f $nFull)
            }
            else {
                $out[2] = & $mkItem -1 $rText '停止時間 (ms) が未記録のため評価できません。'
            }
        }
        else {
            $extra = New-Object System.Collections.Generic.List[string]
            if ($st.ConcCnt -gt 0) { $extra.Add(('並行サイクル {0:N0} 回' -f $st.ConcCnt)) }
            if ($st.SpCnt -gt 0) { $extra.Add(('安全点停止 {0:N0} 回' -f $st.SpCnt)) }
            $rText = '対象期間内に GC による停止 (STW) の記録はありません'
            if ($extra.Count -gt 0) { $rText += (' (' + ($extra.ToArray() -join '、') + ')') }
            $rText += '。'
            $out[2] = & $mkItem $script:SevInfo $rText 'GC によるアプリ停止 (STW) は発生しておらず良好です。'
        }
    }
    else {
        $maxDesc = ($st.MaxPType + ' ' + $st.MaxPCause).Trim()
        $maxTail = ''
        if ($st.MaxPTicks -gt 0) { $maxTail = Format-GcTime $st.MaxPTicks }
        if ($maxDesc.Length -gt 0) { if ($maxTail.Length -gt 0) { $maxTail += ' / ' + $maxDesc } else { $maxTail = $maxDesc } }
        $rText = ('停止 {0:N0} 回・合計 {1} 秒 ／ 平均 {2} ms・P95 {3} ms・P99 {4} ms・最大 {5} ms' -f $st.PauseCount, (Format-GcNum ($st.PauseSum / 1000.0) 2), (Format-GcNum $st.PauseAvg 1), (Format-GcNum $st.P95 1), (Format-GcNum $st.P99 1), (Format-GcNum $st.MaxP 1))
        if ($maxTail.Length -gt 0) { $rText += (' [{0}]' -f $maxTail) }
        $rText += '。'
        if ($nFull -gt 0 -and -not [double]::IsNaN($st.MaxNF)) {
            $nfTime = ''; if ($st.MaxNFTicks -gt 0) { $nfTime = (' [{0}]' -f (Format-GcTime $st.MaxNFTicks)) }
            $rText += (' Full GC 以外の最大は {0} ms{1}。' -f (Format-GcNum $st.MaxNF 1), $nfTime)
        }
        if ($pSumPeak -gt 0 -and $null -ne $pSumPeakDt) {
            $rText += (' {0}区間の停止合計最大 {1} ms [{2} 頃]。' -f $UnitText, (Format-GcNum $pSumPeak 1), (& $fmtBk $pSumPeakDt))
        }
        if ($st.PauseGe200 -gt 0) {
            $spSub = New-Object System.Collections.Generic.List[string]
            if ($st.PauseGe500 -gt 0) { $spSub.Add(('500 ms 以上 {0:N0} 回' -f $st.PauseGe500)) }
            if ($st.PauseGe1000 -gt 0) { $spSub.Add(('1,000 ms 以上 {0:N0} 回' -f $st.PauseGe1000)) }
            $rText += (' 200 ms 以上: {0:N0} 回' -f $st.PauseGe200)
            if ($spSub.Count -gt 0) { $rText += (' (うち {0})' -f ($spSub.ToArray() -join '、')) }
            $rText += '。'
        }

        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($null -ne $fullInfo) {
            $lv = [Math]::Max($lv, $fullInfo.Severity)
            $fMaxStr = ''
            if (-not [double]::IsNaN($fullInfo.Max)) { $fMaxStr = (' (最大 {0} ms、合計 {1} 秒)' -f (Format-GcNum $fullInfo.Max 1), (Format-GcNum ($fullInfo.Sum / 1000.0) 2)) }
            if ($fullInfo.ExplicitOnly) {
                $ep.Add(('明示的/診断操作による Full GC が {0:N0} 回発生しています{1}。' -f $nFull, $fMaxStr))
            }
            elseif (-not $Jvm.FullIsNormal) {
                $ep.Add(('{0} では通常発生しない Full GC が {1:N0} 回発生しており{2}、応答時間への影響が大きい状態です。' -f $Jvm.Gc, $nFull, $fMaxStr))
            }
            else {
                $ep.Add(('{0} で Full GC が {1:N0} 回発生しています{2}。' -f $Jvm.Gc, $nFull, $fMaxStr))
            }
        }
        if (-not [double]::IsNaN($st.MaxNF) -and $st.MaxNF -ge 200) {
            $nfLv = $script:SevNote
            if ($st.MaxNF -ge 1000) { $nfLv = $script:SevCrit } elseif ($st.MaxNF -ge 500) { $nfLv = $script:SevWarn }
            $lv = [Math]::Max($lv, $nfLv)
            $g1Note = ''
            if ($Jvm.IsG1 -and $null -ne $Jvm.Deep -and $st.MaxNF -gt [double]$Jvm.Deep.Target) { $g1Note = (' (G1 の停止時間の目標 {0} ms 超過)' -f (Format-GcPreciseNum $Jvm.Deep.Target)) }
            $ep.Add(('Full GC 以外の最大停止が {0} ms で目安 (200 注意 / 500 警告 / 1,000 ms 重大) を超えています{1}。' -f (Format-GcNum $st.MaxNF 1), $g1Note))
            if ($st.Starved -gt 0) { $ep.Add(('CPU 待ちの疑いがある停止が {0:N0} 回あります。' -f $st.Starved)) }
        }
        if ($ep.Count -eq 0) {
            $eText = ('最大停止 {0} ms (P95: {1} ms) と、注意の目安 (200 ms) 未満に収まっており、GC 停止による応答遅延への影響は軽微です。' -f (Format-GcNum $st.MaxP 1), (Format-GcNum $st.P95 1))
            if ($Jvm.IsG1 -and $null -ne $Jvm.Deep -and $st.MaxP -gt [double]$Jvm.Deep.Target) {
                $eText += (' ※設定された G1 の停止時間目標 ({0} ms) は超えています。' -f (Format-GcPreciseNum $Jvm.Deep.Target))
            }
            $out[2] = & $mkItem $script:SevInfo $rText $eText
        }
        else {
            $out[2] = & $mkItem $lv $rText ($ep.ToArray() -join ' ')
        }
    }

    # 3. GC の回数 (区分別) (積み上げ縦棒グラフ)
    if ($stopTotal -eq 0 -and $st.ConcCnt -eq 0) {
        if ($Jvm.HasMeasure) {
            $out[3] = & $mkItem $script:SevInfo '対象期間内に GC の発生記録はありません (安全点停止のみ記録)。' 'GC は発生しておらず良好です。'
        }
        else {
            $out[3] = & $mkItem -1 '対象期間内に GC の発生記録がないため、グラフは空です。' '測定記録がないため評価できません。'
        }
    }
    elseif ($stopTotal -eq 0) {
        $rText = ('停止を伴う GC は 0 回です (並行サイクル [停止なし・グラフ外] {0:N0} 回)。' -f $st.ConcCnt)
        if ($st.MarkAbort -gt 0) {
            $out[3] = & $mkItem $script:SevCrit $rText ('並行マーキングの中止が {0:N0} 回発生しています。ヒープ不足の兆候のため重大です。' -f $st.MarkAbort)
        }
        else {
            $out[3] = & $mkItem $script:SevInfo $rText '停止を伴う GC は発生しておらず良好です。'
        }
    }
    else {
        $bkParts = New-Object System.Collections.Generic.List[string]
        $bkParts.Add(('Young {0:N0}' -f $nYoung))
        $bkParts.Add(('Mixed {0:N0}' -f $nMixed))
        $bkParts.Add(('Full {0:N0}' -f $nFull))
        if ($nConcP -gt 0) { $bkParts.Add(('Remark・Cleanup 等 {0:N0}' -f $nConcP)) }
        if ($nOther -gt 0) { $bkParts.Add(('その他 {0:N0}' -f $nOther)) }
        $rText = ('停止 GC 計 {0:N0} 回 ({1})' -f $stopTotal, ($bkParts.ToArray() -join ' / '))
        if ($st.ConcCnt -gt 0) { $rText += (' ／ 並行サイクル {0:N0} 回 (グラフ外)' -f $st.ConcCnt) }
        $rText += '。'
        if ($cntPeak -gt 0 -and $null -ne $cntPeakDt) {
            $rText += (' {0}区間最多 {1:N0} 回 [{2} 頃]。' -f $UnitText, $cntPeak, (& $fmtBk $cntPeakDt))
        }
        if (-not [double]::IsNaN($st.YoungInterval)) {
            $rText += (' Young / Mixed 平均間隔 {0} 秒。' -f (Format-GcNum $st.YoungInterval 2))
        }
        $notable = New-Object System.Collections.Generic.List[string]
        if ($null -ne $fullInfo) {
            $fcList = @($fullInfo.ByCause.Keys | Select-Object -First 2 | ForEach-Object { '{0} {1} 回' -f $_, $fullInfo.ByCause[$_] })
            $notable.Add(('Full 原因: {0}' -f ($fcList -join '・')))
        }
        if ($st.SysGc -gt 0) { $notable.Add(('System.gc() {0:N0} 回' -f $st.SysGc)) }
        if ($st.HumGc -gt 0) { $notable.Add(('Humongous 起因 {0:N0} 回' -f $st.HumGc)) }
        if ($st.MetaGc -gt 0) { $notable.Add(('Metadata GC Threshold {0:N0} 回' -f $st.MetaGc)) }
        if ($st.LastDitch -gt 0 -and ($null -eq $fullInfo -or @($fullInfo.ByCause.Keys | Where-Object { $_ -match 'Last ditch' }).Count -eq 0)) { $notable.Add(('Last ditch {0:N0} 回' -f $st.LastDitch)) }
        if ($notable.Count -gt 0) { $rText += (' 主な要因: {0}。' -f ($notable.ToArray() -join '、')) }

        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($null -ne $fullInfo) {
            $lv = [Math]::Max($lv, $fullInfo.Severity)
            if ($fullInfo.ExplicitOnly) {
                $ep.Add(('明示的/診断操作による Full GC が {0:N0} 回あります (実施時刻や -XX:+ExplicitGCInvokesConcurrent 等を確認)。' -f $nFull))
            }
            elseif (-not $Jvm.FullIsNormal) {
                $ep.Add(('{0} で Full GC が {1:N0} 回発生しています (通常は 0 回が望ましい)。GC原因別・GC所見で原因を確認してください。' -f $Jvm.Gc, $nFull))
            }
            else {
                $ep.Add(('{0} で Full GC が {1:N0} 回発生しています (基準: 1 秒以上または 10 分に 1 回以上で警告)。' -f $Jvm.Gc, $nFull))
            }
        }
        if ($st.MarkAbort -gt 0) {
            $lv = [Math]::Max($lv, $script:SevCrit)
            $ep.Add(('並行マーキングの中止が {0:N0} 回発生しています (ヒープ満杯の兆候)。' -f $st.MarkAbort))
        }
        if ($st.LastDitch -gt 0) {
            $lv = [Math]::Max($lv, $script:SevCrit)
            $ep.Add(('メタスペース不足による Last ditch collection が {0:N0} 回発生しています。' -f $st.LastDitch))
        }
        $nYoungMixed = $nYoung + $nMixed
        if (-not [double]::IsNaN($st.YoungInterval) -and $st.YoungInterval -lt 1 -and $nYoungMixed -ge 100) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('Young / Mixed GC が平均 {0} 秒ごとと高頻度です (基準: 1 秒未満かつ 100 回以上)。Young 領域の拡大を検討してください。' -f (Format-GcNum $st.YoungInterval 2)))
        }
        if ($st.SysGc -gt 0) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('System.gc() が {0:N0} 回呼ばれています (-XX:+DisableExplicitGC / +ExplicitGCInvokesConcurrent を検討)。' -f $st.SysGc))
        }
        if ($humByCount) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $humSub = ''
            if ($st.HumGc -lt 10 -and $nYoung -gt 0) { $humSub = (' (Young GC の {0}%)' -f (Format-GcNum ($st.HumGc / $nYoung * 100.0) 1)) }
            $ep.Add(('Humongous 起因の GC が {0:N0} 回{1}発生しています (基準: 10 回以上または Young GC の 5% 以上)。' -f $st.HumGc, $humSub))
        }
        if ($st.LastDitch -eq 0 -and $st.MetaGc -ge 3) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('Metadata GC Threshold が {0:N0} 回発生しています (基準: 3 回以上)。' -f $st.MetaGc))
        }
        if ($ep.Count -eq 0) {
            $kindDesc = 'Young GC'
            if ($nYoung -gt 0 -and $nMixed -gt 0) { $kindDesc = 'Young / Mixed GC' }
            elseif ($nYoung -eq 0 -and $nMixed -gt 0) { $kindDesc = 'Mixed GC' }
            elseif ($nYoung -eq 0 -and $nConcP -gt 0) { $kindDesc = '並行サイクルの短い停止' }
            elseif ($nYoung -eq 0) { $kindDesc = 'その他の停止' }
            $out[3] = & $mkItem $script:SevInfo $rText ('Full GC は 0 回で、{0} を中心とした通常の発生パターンです。過度な頻発や異常要因も見られません。' -f $kindDesc)
        }
        else {
            $out[3] = & $mkItem $lv $rText ($ep.ToArray() -join ' ')
        }
    }

    # 4. GC スループット (%)
    if (-not $Jvm.HasMeasure) {
        $out[4] = & $mkItem -1 '対象期間内に GC の測定記録がないため、スループットを算出できません。' '測定記録がないため評価できません。'
    }
    elseif ($stopTotal -gt 0 -and $st.PauseCount -eq 0) {
        $out[4] = & $mkItem -1 ('停止 GC が {0:N0} 回ありますが停止時間 (ms) が未記録のため、正確なスループットを算出できません。' -f $stopTotal) '停止時間 (ms) が未記録のため評価できません。'
    }
    elseif ([double]::IsNaN($st.Throughput)) {
        $out[4] = & $mkItem -1 '記録が 1 時点のみ (経過時間 0 秒) のため、GC スループットを算出できません。' '経過時間が 0 秒のため評価できません。'
    }
    else {
        $spanText = ('{0} 時間' -f (Format-GcNum $hours 1))
        if ($st.ElapsedMs -lt 60000) { $spanText = ('{0} 秒' -f (Format-GcNum ($st.ElapsedMs / 1000.0) 1)) }
        elseif ($st.ElapsedMs -lt 600000) { $spanText = ('{0} 分' -f (Format-GcNum ($st.ElapsedMs / 60000.0) 1)) }
        $rText = ('全体 {0}% (期間 {1}・停止合計 {2} 秒)' -f (Format-GcNum $st.Throughput 2), $spanText, (Format-GcNum ($st.PauseSum / 1000.0) 2))
        if (-not [double]::IsNaN($st.WorstTp)) {
            $wtTail = ''; if ($st.WorstTpTicks -gt 0) { $wtTail = (' [{0}～]' -f (Format-GcTime $st.WorstTpTicks)) }
            $rText += (' ／ 最低 10 分間 {0}%{1}' -f (Format-GcNum $st.WorstTp 2), $wtTail)
        }
        else { $rText += ' ／ 10 分間評価は稼働 5 分以上の区間がないため対象外' }
        if ($tpCnt -gt 0 -and -not [double]::IsNaN($tpMin)) {
            $rText += (' ／ {0}区間最小 {1}% [{2} 頃]' -f $UnitText, (Format-GcNum $tpMin 2), (& $fmtBk $tpMinDt))
        }
        $rText += '。'

        $tpCmp = [Math]::Round($st.Throughput, 12)
        $worstTpCmp = if ([double]::IsNaN($st.WorstTp)) { [double]::NaN } else { [Math]::Round($st.WorstTp, 12) }
        if ($tpCmp -lt 95) {
            $lv = $script:SevWarn; if ($tpCmp -lt 90) { $lv = $script:SevCrit }
            $eText = ('全体スループットが {0}% と低く (基準: 95% 未満警告 / 90% 未満重大)、処理時間の多くが GC 停止に消費されています。ヒープ設計やオブジェクト生成量の見直しが必要です。' -f (Format-GcNum $st.Throughput 2))
            $out[4] = & $mkItem $lv $rText $eText
        }
        elseif (-not [double]::IsNaN($worstTpCmp) -and $worstTpCmp -lt 90) {
            $lv = $script:SevNote; if ($worstTpCmp -lt 80) { $lv = $script:SevWarn }
            $eText = ('全体は {0}% ですが、10 分間の最低値が {1}% まで低下しています (基準: 90% 未満注意 / 80% 未満警告)。該当時間帯の負荷集中・アクセス状況を確認してください。' -f (Format-GcNum $st.Throughput 2), (Format-GcNum $st.WorstTp 2))
            $out[4] = & $mkItem $lv $rText $eText
        }
        else {
            $eText = ('全体 {0}% で基準 (95% 以上) を維持' -f (Format-GcNum $st.Throughput 2))
            if (-not [double]::IsNaN($st.WorstTp)) { $eText += ('し、最低 10 分間も {0}% (基準 90% 以上) と安定しています。' -f (Format-GcNum $st.WorstTp 2)) }
            else { $eText += 'しています。' }
            if ($tpCnt -gt 0 -and -not [double]::IsNaN($tpMin) -and [Math]::Round($tpMin, 12) -lt 90 -and $UnitMinutes -ne 10) {
                $eText += (' ※{0}単位では一時的に {1}% まで低下した区間があります。' -f $UnitText, (Format-GcNum $tpMin 2))
            }
            $out[4] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    # 5. 割り当て速度・昇格速度 (MB/秒)
    $promoShare = [double]::NaN
    if ($st.PromoAllocSum -gt 0) { $promoShare = $st.PromoSum / $st.PromoAllocSum * 100.0 }
    $promoShareCmp = if ([double]::IsNaN($promoShare)) { [double]::NaN } else { [Math]::Round($promoShare, 12) }
    if ([double]::IsNaN($st.AllocRate) -and [double]::IsNaN($st.PromoRate)) {
        $out[5] = & $mkItem -1 '前後ヒープを測定できた連続 GC (2 回以上) がないため、割り当て速度・昇格速度のグラフは空です。' '連続したヒープ測定記録がないため評価できません。'
    }
    else {
        $rp = New-Object System.Collections.Generic.List[string]
        if (-not [double]::IsNaN($st.AllocRate)) {
            $as = ('割り当て速度 平均 {0} MB/秒 (総量 {1} MB)' -f (Format-GcNum $st.AllocRate 1), (Format-GcNum $st.AllocSum 0))
            if (-not [double]::IsNaN($st.AllocPeak)) {
                $pt = ''; if ($st.AllocPeakTicks -gt 0) { $pt = (' [{0} 頃]' -f (Format-GcTime $st.AllocPeakTicks)) }
                $as += ('・1 分最大 {0} MB/秒{1}' -f (Format-GcNum $st.AllocPeak 1), $pt)
            }
            if ($UnitMinutes -gt 1 -and $allocBCnt -gt 0 -and -not [double]::IsNaN($allocBMax)) {
                $as += ('・{0}区間最大 {1} MB/秒 [{2} 頃]' -f $UnitText, (Format-GcNum $allocBMax 1), (& $fmtBk $allocBMaxDt))
            }
            $rp.Add($as)
        }
        if (-not [double]::IsNaN($st.PromoRate)) {
            $ps = ('昇格速度 平均 {0} MB/秒 (総量 {1} MB' -f (Format-GcNum $st.PromoRate 2), (Format-GcNum $st.PromoSum 0))
            if (-not [double]::IsNaN($promoShare)) { $ps += (' / 割り当て量の {0}%' -f (Format-GcNum $promoShare 1)) }
            $ps += ')'
            if ($promoBCnt -gt 0 -and -not [double]::IsNaN($promoBMax)) {
                $ps += ('・{0}区間最大 {1} MB/秒 [{2} 頃]' -f $UnitText, (Format-GcNum $promoBMax 2), (& $fmtBk $promoBMaxDt))
            }
            $rp.Add($ps)
        }
        else { $rp.Add('昇格速度は世代別の前後値がないため未算出') }
        $rText = ($rp.ToArray() -join ' ／ ') + '。'

        $hasHighAlloc = (-not [double]::IsNaN($st.AllocRate) -and [Math]::Round($st.AllocRate, 9) -ge 1000)
        $hasHighPromo = (-not [double]::IsNaN($st.PromoRate) -and -not [double]::IsNaN($st.PromoAllocRate) -and [Math]::Round($st.PromoAllocRate, 9) -ge 1 -and [Math]::Round($st.PromoSum, 9) -ge 100 -and -not [double]::IsNaN($promoShareCmp) -and $promoShareCmp -ge 20)
        $ep = New-Object System.Collections.Generic.List[string]
        if ($hasHighAlloc) {
            $ep.Add(('割り当て速度が平均 {0} MB/秒と高めです (目安: 1,000 MB/秒以上で注意)。一時オブジェクトの大量生成がないか確認してください。' -f (Format-GcNum $st.AllocRate 0)))
        }
        if ($hasHighPromo) {
            $ep.Add(('割り当て量に対する Old 領域への昇格割合が {0}% と高めです (目安: 20% 以上かつ昇格量 100 MB 以上で注意)。Young / Survivor 領域の見直しを検討してください。' -f (Format-GcNum $promoShare 1)))
        }
        if ($ep.Count -gt 0) {
            $out[5] = & $mkItem $script:SevNote $rText ($ep.ToArray() -join ' ')
        }
        else {
            $eText = ('割り当て速度は平均 {0} MB/秒で目安 (1,000 MB/秒未満) に収まっています。' -f (Format-GcNum $st.AllocRate 1))
            if (-not [double]::IsNaN($st.PromoRate)) {
                if (-not [double]::IsNaN($promoShareCmp)) {
                    if ($promoShareCmp -ge 20) {
                        $eText += (' 昇格割合は {0}% ですが、昇格量 ({1} MB) または割り当て速度が注意条件 (100 MB 以上・1 MB/秒以上) 未満です。' -f (Format-GcNum $promoShare 1), (Format-GcNum $st.PromoSum 0))
                    }
                    else {
                        $eText += (' 昇格割合も {0}% (目安 20% 未満) と良好です。' -f (Format-GcNum $promoShare 1))
                    }
                }
            }
            else { $eText += ' ※昇格速度は未記録のため未評価です。' }
            $out[5] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    # 6. メタスペース (MB)
    $hasMetaGrowth = (-not [double]::IsNaN($st.MetaFirst) -and -not [double]::IsNaN($st.MetaLast) -and $st.MetaFirst -gt 0 -and [Math]::Round($st.MetaLast - $st.MetaFirst, 9) -ge 32 -and [Math]::Round($st.MetaLast / $st.MetaFirst, 12) -ge 1.2 -and -not $hasRestart)
    if (-not $Jvm.HasMeta -and $mcCnt -eq 0) {
        $rText = 'GC ログにメタスペースの使用量が出力されていないため、グラフは空です (-Xlog:gc+metaspace=info 等なし)。'
        if ($st.LastDitch -gt 0 -or $st.MetaGc -gt 0) {
            $mp = New-Object System.Collections.Generic.List[string]
            if ($st.LastDitch -gt 0) { $mp.Add(('Last ditch {0:N0} 回' -f $st.LastDitch)) }
            if ($st.MetaGc -gt 0) { $mp.Add(('Metadata GC Threshold {0:N0} 回' -f $st.MetaGc)) }
            $rText += (' 関連 GC: {0}。' -f ($mp.ToArray() -join '、'))
        }
        if ($st.LastDitch -gt 0) {
            $out[6] = & $mkItem $script:SevCrit $rText ('使用量は未記録ですが、メタスペース不足による Last ditch collection が {0:N0} 回発生しています (OOM: Metaspace 直前)。' -f $st.LastDitch)
        }
        elseif ($st.MetaGc -ge 3) {
            $out[6] = & $mkItem $script:SevNote $rText ('使用量は未記録ですが、Metadata GC Threshold が {0:N0} 回発生しています (基準: 3 回以上)。-XX:MetaspaceSize 等を確認してください。' -f $st.MetaGc)
        }
        else {
            $out[6] = & $mkItem -1 $rText 'メタスペース使用量の測定記録がないため評価できません。'
        }
    }
    else {
        $rp = New-Object System.Collections.Generic.List[string]
        if ($Jvm.HasMeta) {
            $diff = $st.MetaLast - $st.MetaFirst
            $sign = '+'
            if ([Math]::Abs($diff) -lt 0.05) { $sign = '±'; $diff = 0.0 }
            elseif ($diff -lt 0) { $sign = '' }
            $pctStr = ''
            if ($st.MetaFirst -gt 0) {
                $pctVal = ($st.MetaLast - $st.MetaFirst) / $st.MetaFirst * 100.0
                if ([Math]::Abs($pctVal) -lt 0.05) { $pctStr = ' / ±0.0%' }
                else {
                    $pSign = '+'; if ($pctVal -lt 0) { $pSign = '' }
                    $pctStr = (' / {0}{1}%' -f $pSign, (Format-GcNum $pctVal 1))
                }
            }
            $rp.Add(('使用量 初回 {0}→最終 {1} MB ({2}{3} MB{4}、最大 {5} MB)' -f (Format-GcNum $st.MetaFirst 1), (Format-GcNum $st.MetaLast 1), $sign, (Format-GcNum $diff 1), $pctStr, (Format-GcNum $st.MetaMax 1)))
        }
        else { $rp.Add('使用量の記録なし') }
        if ($mcCnt -gt 0) {
            if ([Math]::Abs($mcMaxS - $mcMin) -lt 0.1) { $rp.Add(('コミット {0} MB (一定)' -f (Format-GcNum $mcMaxS 1))) }
            else { $rp.Add(('コミット {0}～{1} MB' -f (Format-GcNum $mcMin 1), (Format-GcNum $mcMaxS 1))) }
        }
        if ($st.MetaGc -gt 0) { $rp.Add(('Metadata GC Threshold {0:N0} 回' -f $st.MetaGc)) }
        if ($st.LastDitch -gt 0) { $rp.Add(('Last ditch {0:N0} 回' -f $st.LastDitch)) }
        $rText = ($rp.ToArray() -join ' ／ ') + '。'
        if ($hasRestart) { $rText += (' JVM 再起動 {0:N0} 回あり (初回→最終の増加判定は対象外)。' -f $Jvm.Restarts.Count) }

        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($st.LastDitch -gt 0) {
            $lv = [Math]::Max($lv, $script:SevCrit)
            $ep.Add(('メタスペース不足による Last ditch collection が {0:N0} 回発生しており、OutOfMemoryError: Metaspace 直前の状態です。' -f $st.LastDitch))
        }
        elseif ($st.MetaGc -ge 3) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('Metadata GC Threshold が {0:N0} 回発生しています (目安: 3 回以上)。-XX:MetaspaceSize の調整やクラス読み込み増加の有無を確認してください。' -f $st.MetaGc))
        }
        if ($hasMetaGrowth) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('使用量が {0}→{1} MB へ増加しています (目安: 20% 以上かつ 32 MB 以上)。起動直後以降も続く場合はクラスローダーリークを確認してください。' -f (Format-GcNum $st.MetaFirst 1), (Format-GcNum $st.MetaLast 1)))
        }
        if ($ep.Count -gt 0) {
            $out[6] = & $mkItem $lv $rText ($ep.ToArray() -join ' ')
        }
        elseif (-not $Jvm.HasMeta) {
            $out[6] = & $mkItem -1 $rText 'コミット値のみでメタスペース使用量が未記録のため評価できません。'
        }
        else {
            $eText = ('使用量は最大 {0} MB で安定しており、メタスペース不足や顕著な増加 (20% 以上かつ 32 MB 以上) は見られません。' -f (Format-GcNum $st.MetaMax 1))
            if ($st.MetaGc -gt 0) { $eText += (' ※しきい値 GC が {0:N0} 回ありますが目安 (3 回以上) 未満です。' -f $st.MetaGc) }
            if ($hasRestart) { $eText += ' ※再起動があるため初回→最終の増加傾向判定は対象外です。' }
            $out[6] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    # 7. GC の CPU 時間 (秒)
    if (-not $st.HasCpu) {
        $out[7] = & $mkItem -1 'GC ログに CPU 時間 (User / Sys / Real) が出力されていないため、グラフは空です (-Xlog:gc+cpu=info 等なし)。' 'CPU 時間の測定記録がないため評価できません。'
    }
    else {
        $rp = New-Object System.Collections.Generic.List[string]
        $rp.Add(('合計 User {0} 秒 / Sys {1} 秒 / Real {2} 秒' -f (Format-GcNum $st.UserSum 2), (Format-GcNum $st.SysSum 2), (Format-GcNum $st.RealSum 2)))
        $parRatio = [double]::NaN
        if ($st.RealSum -gt 0) {
            $parRatio = ($st.UserSum + $st.SysSum) / $st.RealSum
            $rp.Add(('並列度 (User+Sys)/Real 約 {0} 倍' -f (Format-GcNum $parRatio 2)))
        }
        $sysRatio = [double]::NaN
        if ($st.UserSum -gt 0) {
            $sysRatio = $st.SysSum / $st.UserSum * 100.0
            $rp.Add(('Sys/User {0}%' -f (Format-GcNum $sysRatio 1)))
        }
        if ($st.LongPauses -gt 0) {
            $rp.Add(('50 ms 以上停止 {0:N0} 回中 CPU 待ち疑い {1:N0} 回' -f $st.LongPauses, $st.Starved))
        }
        if ($realBMax -gt 0 -and $null -ne $realBMaxDt) {
            $rp.Add(('{0}区間 Real 最大 {1} 秒 [{2} 頃]' -f $UnitText, (Format-GcNum $realBMax 2), (& $fmtBk $realBMaxDt)))
        }
        $rText = ($rp.ToArray() -join ' ／ ') + '。'

        $hasCpuStarved = ($st.Starved -ge 3 -and $st.LongPauses -gt 0 -and ([long]$st.Starved * 10L -ge [long]$st.LongPauses))
        $hasHighSys = ([Math]::Round($st.UserSum + $st.SysSum, 9) -ge 1 -and $st.UserSum -gt 0 -and [Math]::Round($st.SysSum / $st.UserSum, 12) -ge 0.3)
        $lv = $script:SevInfo
        $ep = New-Object System.Collections.Generic.List[string]
        if ($hasCpuStarved) {
            $lv = [Math]::Max($lv, $script:SevWarn)
            $ep.Add(('50 ms 以上停止の {0}% ({1:N0}/{2:N0} 回) で User+Sys < Real×0.9 となっており、CPU 不足 (ECS の CPU スロットリング・競合・I/O 待ち等) の可能性があります。' -f (Format-GcNum ($st.Starved / $st.LongPauses * 100.0) 0), $st.Starved, $st.LongPauses))
        }
        if ($hasHighSys) {
            $lv = [Math]::Max($lv, $script:SevNote)
            $ep.Add(('カーネル時間 (Sys) が User の {0}% と大きめです (基準: 30% 以上)。ページフォルト・スワップ・THP の影響を確認し、-XX:+AlwaysPreTouch 等を検討してください。' -f (Format-GcNum $sysRatio 0)))
        }
        if ($ep.Count -gt 0) {
            $out[7] = & $mkItem $lv $rText ($ep.ToArray() -join ' ')
        }
        else {
            $head = 'GC の CPU 消費は小さく、'
            if (-not [double]::IsNaN($parRatio)) {
                if ($parRatio -ge 1.0) { $head = ('User+Sys は Real の約 {0} 倍で並列処理できており、' -f (Format-GcNum $parRatio 2)) }
                else { $head = ('User+Sys は Real の約 {0} 倍ですが、' -f (Format-GcNum $parRatio 2)) }
            }
            $eText = $head + 'CPU 不足 (50 ms 以上停止の 10% 以上かつ 3 回以上) やカーネル時間過多 (Sys/User 30% 以上) は見られません。'
            if ($st.Starved -gt 0) { $eText += (' ※CPU 待ち疑いの停止が {0:N0} 回ありますが基準未満です。' -f $st.Starved) }
            $out[7] = & $mkItem $script:SevInfo $rText $eText
        }
    }

    return , $out
}

function Get-GcFindingSev {
    # GC所見のうち、指定した項目の最も高い重要度 (該当なしは -9)
    param($Jvm, [string[]]$Titles)
    $sev = -9
    foreach ($fd in $Jvm.Findings) {
        if ($Titles -contains [string]$fd[1] -and [int]$fd[0] -gt $sev) { $sev = [int]$fd[0] }
    }
    return $sev
}

function Get-GcInsights {
    # GC考察: JVM ごとに、観点ごとの判定 (評価不可 -1 / 良好 0 / 注意 1 / 警告 2 / 重大 3)・根拠の数値・しきい値・考察・確認と対応を返す。
    # 判定はルール (GcRules と GC所見と同じしきい値) に基づき、根拠となるログの項目がない観点は「評価不可」として必要なログの設定を示す
    param($Jvm, $SeriesRows, [string]$UnitText)
    $R = $script:GcRules
    $st = $Jvm.Stats
    $d = $Jvm.Deep
    $c = $st.Cnt
    $list = New-Object System.Collections.Generic.List[object]
    $add = {
        param([string]$Key, [string]$Aspect, [int]$Level, [string]$Evidence, [string]$Threshold, [string]$Discussion, [string]$Action)
        $list.Add(@{ Key = $Key; Aspect = $Aspect; Level = $Level; Evidence = $Evidence; Threshold = $Threshold; Discussion = $Discussion; Action = $Action })
    }
    $fmt = { param([double]$v, [int]$n) Format-GcNum $v $n }
    $heapMax = $Jvm.HeapMax
    $hasHeapMax = (-not [double]::IsNaN($heapMax) -and $heapMax -gt 0)
    $pct = { param([double]$v) if ($hasHeapMax -and -not [double]::IsNaN($v)) { ' (最大ヒープの {0}%)' -f (Format-GcNum ($v / $heapMax * 100) 1) } else { '' } }
    $target = $d.Target
    $isG1 = [bool]$Jvm.IsG1
    $overall = $null; $evacStat = $null; $humStat = $null
    foreach ($s in $d.Stats) {
        if ($s.Cat -eq -1) { $overall = $s }
        elseif ($s.Name.IndexOf('退避失敗', [System.StringComparison]::Ordinal) -ge 0) { $evacStat = $s }
        elseif ($s.Name.IndexOf('Humongous', [System.StringComparison]::Ordinal) -ge 0) { $humStat = $s }
    }

    # ----- 1. 停止時間の分布と目標 -----
    $thr = ('目標 {0} ms ({1}) ／ P99 が目標超過: 注意、P99 {2} ms 以上: 警告 ／ 目標超過の割合 {3}% 以上: 注意、{4}% 以上: 警告 ／ Full GC 以外の最大 200 / 500 / 1,000 ms 以上: 注意 / 警告 / 重大 (GC所見と同じ)' -f
        (Format-GcPreciseNum $target 0), $d.TargetSrc, (Format-GcPreciseNum $R.P99WarnMs 0), (Format-GcPreciseNum $R.TargetExceedNotePct 0), (Format-GcPreciseNum $R.TargetExceedWarnPct 0))
    if ($null -eq $overall -or $overall.Cnt -eq 0) {
        & $add 'pause' '停止時間の分布と目標' -1 '停止時間の記録なし' $thr '対象期間内に停止時間の分かる GC がないため判定できません。' '-Xlog:gc (gc=info) の停止の要約行 (Pause … 12.345ms) が出力されているか確認してください。'
    }
    else {
        $ovPct = $overall.Over * 100.0 / $overall.Cnt
        $ovPctCmp = [Math]::Round($ovPct, 12)
        $lv = 0
        if ($overall.P99 -gt $target) { $lv = 1 }
        if ($overall.P99 -ge $R.P99WarnMs) { $lv = 2 }
        if ($ovPctCmp -ge $R.TargetExceedNotePct) { $lv = [Math]::Max($lv, 1) }
        if ($ovPctCmp -ge $R.TargetExceedWarnPct) { $lv = [Math]::Max($lv, 2) }
        $sevLong = Get-GcFindingSev $Jvm @('停止時間が長い (Young / Mixed GC など)')
        $lv = [Math]::Max($lv, $sevLong)
        $ev = ('停止 {0:N0} 回 ／ P50 {1} ms ／ P90 {2} ms ／ P99 {3} ms ／ 最大 {4} ms ／ 目標 {5} ms 超過 {6:N0} 回 ({7}%)' -f $overall.Cnt, (Format-GcPreciseNum $overall.P50 1), (Format-GcPreciseNum $overall.P90 1), (Format-GcPreciseNum $overall.P99 1), (Format-GcPreciseNum $overall.Max 1), (Format-GcPreciseNum $target 0), $overall.Over, (& $fmt $ovPct 2))
        $dis = New-Object System.Collections.Generic.List[string]
        if ($overall.Sum -gt 0) {
            $timeShare = $overall.OverSum / $overall.Sum * 100
            $ev += (' ／ 目標を超えた停止の累計 {0} ms (全停止時間の {1}%)' -f (& $fmt $overall.OverSum 1), (& $fmt $timeShare 1))
            if ($overall.Over -gt 0 -and [Math]::Round($timeShare, 12) -ge 50 -and $ovPctCmp -lt 50) {
                $dis.Add(('回数では {0}% の目標超過が、停止時間の {1}% を占めています。頻度より長い停止の原因を優先して確認してください。' -f (& $fmt $ovPct 1), (& $fmt $timeShare 1)))
            }
        }
        if ($overall.Cnt -lt 100) { $dis.Add('停止が 100 回未満のため、nearest-rank 法の P99 は最大値と同じです。') }
        if ($overall.P99 -le $target) {
            if ($overall.P99 -ge $R.P99WarnMs) {
                $dis.Add(('停止時間の 99% は {0} ms 以下で目標 {1} ms の範囲に収まっていますが、P99 が警告基準の {2} ms 以上です。' -f (Format-GcPreciseNum $overall.P99 1), (Format-GcPreciseNum $target 0), (Format-GcPreciseNum $R.P99WarnMs 0)))
            }
            else {
                $dis.Add(('停止時間の 99% は {0} ms 以下で、目標 {1} ms の範囲に収まっています。' -f (Format-GcPreciseNum $overall.P99 1), (Format-GcPreciseNum $target 0)))
            }
        }
        else {
            $p99Msg = ('P99 は {0} ms で、目標 {1} ms を超えています。停止と重なったリクエストでは JVM 内の処理が待たされる可能性があります。' -f (Format-GcPreciseNum $overall.P99 1), (Format-GcPreciseNum $target 0))
            if ($overall.P99 -ge $R.P99WarnMs) { $p99Msg += (' また、P99 が警告基準の {0} ms 以上です。' -f (Format-GcPreciseNum $R.P99WarnMs 0)) }
            $dis.Add($p99Msg)
        }
        if ($ovPctCmp -ge $R.TargetExceedNotePct) { $dis.Add(('目標を超えた停止が {0}% あり、目標の設定に対して GC の負荷が高い状態です。' -f (& $fmt $ovPct 1))) }
        if ($sevLong -ge 1) { $dis.Add(('Full GC 以外の最大停止が {0} ms で、GC所見の「停止時間が長い」に該当します (少数の停止でも、その時刻のリクエストはタイムアウトの危険があります)。' -f (& $fmt $st.MaxNF 1))) }
        if ($overall.P99 -gt 0 -and $overall.Max -ge 5 * $overall.P99) {
            $dis.Add(('最大 ({0} ms) は P99 の {1} 倍で、少数の突出した停止です。GC停止上位シートで、その時刻の種別・原因・フェーズ・CPU 時間を確認してください。' -f (Format-GcPreciseNum $overall.Max 1), (& $fmt ($overall.Max / $overall.P99) 1)))
        }
        # 停止時間の長い GC の種別の内訳
        $topTypes = [ordered]@{}
        foreach ($t in $d.Top) { $k = [string]$t[4]; if ($topTypes.Contains($k)) { $topTypes[$k]++ } else { $topTypes[$k] = 1 } }
        if ($d.Top.Count -gt 0) {
            $parts = @($topTypes.Keys | ForEach-Object { '{0} {1} 件' -f $_, $topTypes[$_] })
            $dis.Add(('停止時間の長い上位 {0} 件の内訳: {1}。' -f $d.Top.Count, ($parts -join '、')))
        }
        & $add 'pause' '停止時間の分布と目標' $lv $ev $thr ($dis -join ' ') '目標を超える停止が多い場合は、GC停止上位シートで種別 (Young / Mixed / Full) と G1 のフェーズの内訳を確認し、該当する観点 (フェーズ・Mixed GC・CPU) の対応を検討してください。目標値は -GcPauseTargetMs で変更できます。'
    }

    # ----- 2. 種別ごとの停止時間 -----
    $catAgg = @{}
    $remarkMax = [double]::NaN; $remarkName = ''
    foreach ($s in $d.Stats) {
        if ($s.Cat -lt 0 -or $s.Cnt -eq 0) { continue }
        $a = $catAgg[$s.Cat]
        if ($null -eq $a) { $a = @{ Cnt = 0; Sum = 0.0; Max = [double]::NaN }; $catAgg[$s.Cat] = $a }
        $a.Cnt += $s.Cnt; $a.Sum += $s.Sum
        if ([double]::IsNaN($a.Max) -or $s.Max -gt $a.Max) { $a.Max = $s.Max }
        if (($s.Name.IndexOf('Remark', [System.StringComparison]::Ordinal) -ge 0 -or $s.Name.IndexOf('Cleanup', [System.StringComparison]::Ordinal) -ge 0) -and ([double]::IsNaN($remarkMax) -or $s.Max -gt $remarkMax)) {
            $remarkMax = $s.Max; $remarkName = $s.Name
        }
    }
    $thr = ('Mixed GC の平均が Young GC の平均の {0} 倍以上: 注意 ／ Remark・Cleanup の最大 {1} ms 以上: 注意' -f (Format-GcPreciseNum $R.TypeMixedRatio 1), (Format-GcPreciseNum $R.RemarkNoteMs 0))
    if ($catAgg.Count -eq 0) {
        & $add 'type' '種別ごとの停止時間' -1 '停止時間の記録なし' $thr '停止時間の分かる GC がないため判定できません。' '-'
    }
    else {
        $total = 0.0
        foreach ($a in $catAgg.Values) { $total += $a.Sum }
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($cat in @($script:GcCatYoung, $script:GcCatMixed, $script:GcCatFull, $script:GcCatConcPause, $script:GcCatOther)) {
            $a = $catAgg[$cat]
            if ($null -eq $a) { continue }
            $share = 0.0
            if ($total -gt 0) { $share = $a.Sum / $total * 100 }
            $parts.Add(('{0} {1:N0} 回 平均 {2} ms 最大 {3} ms (停止時間の合計の {4}%)' -f $script:GcCatNames[$cat], $a.Cnt, (& $fmt ($a.Sum / $a.Cnt) 1), (& $fmt $a.Max 1), (& $fmt $share 1)))
        }
        $lv = 0
        $dis = New-Object System.Collections.Generic.List[string]
        $ay = $catAgg[$script:GcCatYoung]; $am = $catAgg[$script:GcCatMixed]
        if ($null -ne $ay -and $null -ne $am -and $ay.Sum -gt 0 -and $am.Cnt -gt 0) {
            $ratio = ($am.Sum / $am.Cnt) / ($ay.Sum / $ay.Cnt)
            if ([Math]::Round($ratio, 12) -ge $R.TypeMixedRatio) {
                $lv = 1
                $dis.Add(('Mixed GC の平均停止は Young GC の {0} 倍です。Mixed GC 1 回で回収する Old 領域 (コレクションセット) が大きい可能性があります。' -f (& $fmt $ratio 1)))
            }
            else { $dis.Add(('Mixed GC の平均停止は Young GC の {0} 倍で、Old 領域の回収による停止の増加は小さい範囲です。' -f (& $fmt $ratio 1))) }
        }
        elseif ($null -ne $ay -and $null -ne $am) {
            $lv = -1
            $dis.Add('Young GC の平均停止が 0 ms のため、Mixed GC との倍率を算出できません。')
        }
        if (-not [double]::IsNaN($remarkMax) -and $remarkMax -ge $R.RemarkNoteMs) {
            $lv = [Math]::Max($lv, 1)
            $dis.Add(('{0} の最大が {1} ms です。Remark は参照の処理・クラスのアンロード、Cleanup はリージョンの集計を行うため、参照 (SoftReference・WeakReference・Finalizer) やクラスが多いと長くなります。' -f $remarkName, (& $fmt $remarkMax 1)))
        }
        $big = $null; $bigShare = 0.0
        foreach ($cat in $catAgg.Keys) { $a = $catAgg[$cat]; if ($total -gt 0 -and $a.Sum / $total * 100 -gt $bigShare) { $bigShare = $a.Sum / $total * 100; $big = $cat } }
        if ($null -ne $big) { $dis.Insert(0, ('停止時間の合計の {0}% を {1} が占めています。' -f (& $fmt $bigShare 1), $script:GcCatNames[$big])) }
        $act = '種別ごとの P50 / P90 / P99 と分布は GC停止分析シートを参照してください。'
        if ($lv -gt 0) { $act += ' Mixed GC が長い場合は -XX:G1MixedGCCountTarget を増やす (1 回の回収量を減らす)、-XX:G1OldCSetRegionThresholdPercent を下げることを検討してください。Remark が長い場合は -Xlog:gc+phases=debug,gc+ref=debug で内訳を確認してください。' }
        & $add 'type' '種別ごとの停止時間' $lv ($parts -join ' ／ ') $thr ($dis -join ' ') $act
    }

    # ----- 3. G1 のフェーズの内訳 -----
    $thr = ('前処理 (Pre Evacuate + Merge Heap Roots) が停止の {0}% 以上: 注意 ／ 後処理 + その他 (Post Evacuate + Other) が {1}% 以上: 注意' -f (Format-GcPreciseNum $R.PhasePreNotePct 0), (Format-GcPreciseNum $R.PhasePostNotePct 0))
    if ($d.PhCnt -eq 0) {
        $why = 'G1 のフェーズ別の時間 (gc+phases) の行がないため判定できません。'
        if (-not $isG1) { $why = ('{0} のため対象外です (G1 のフェーズ別の時間で判定します)。' -f $Jvm.Gc) }
        & $add 'phase' 'G1 のフェーズの内訳 (Young / Mixed GC)' -1 'フェーズ別の時間の記録なし' $thr $why 'G1 の場合は -Xlog:gc*:file=... (gc+phases=info を含む) で出力すると判定できます。'
    }
    elseif ($d.PhPauseSum -le 0) {
        & $add 'phase' 'G1 のフェーズの内訳 (Young / Mixed GC)' -1 '停止時間の合計 0 ms' $thr '停止時間に対する各フェーズの割合を算出できません。' 'GC一覧で各停止の記録を確認してください。'
    }
    else {
        $tot = $d.PhPauseSum
        $preP = $d.PhPre * 100 / $tot
        $evP = $d.PhEvac * 100 / $tot
        $postP = ($d.PhPost + $d.PhOther) * 100 / $tot
        $n = $d.PhCnt
        $ev = ('{0:N0} 回の平均: 前処理 {1} ms ({2}%) ／ 退避 (Evacuate Collection Set) {3} ms ({4}%) ／ 後処理 {5} ms・その他 {6} ms (計 {7}%)' -f $n,
            (& $fmt ($d.PhPre / $n) 2), (& $fmt $preP 1), (& $fmt ($d.PhEvac / $n) 2), (& $fmt $evP 1), (& $fmt ($d.PhPost / $n) 2), (& $fmt ($d.PhOther / $n) 2), (& $fmt $postP 1))
        $lv = 0
        $dis = New-Object System.Collections.Generic.List[string]
        $act = New-Object System.Collections.Generic.List[string]
        if ([Math]::Round($preP, 12) -ge $R.PhasePreNotePct) {
            $lv = 1
            $dis.Add('前処理 (リメンバードセットの統合・カードのスキャンの準備) の割合が高く、Old 領域から Young 領域への参照が多い (リメンバードセットが大きい) 可能性があります。')
            $act.Add('-Xlog:gc+phases=debug で Merge Heap Roots の内訳を確認してください。')
        }
        if ([Math]::Round($postP, 12) -ge $R.PhasePostNotePct) {
            $lv = 1
            $dis.Add('後処理・その他の割合が高く、参照の処理 (Reference Processing)・コレクションセットの解放・Humongous の回収などに時間がかかっている可能性があります。')
            $act.Add('-Xlog:gc+phases=debug,gc+ref=debug で Post Evacuate Collection Set の内訳 (Reference Processing など) を確認してください。')
        }
        if ($lv -eq 0) { $dis.Add(('停止の大部分 ({0}%) は生存オブジェクトのコピー (退避) で、停止時間は Young 領域で生き残るデータ量に比例する通常の構成です。' -f (& $fmt $evP 1))) }
        else { $dis.Add(('退避 (生存オブジェクトのコピー) は {0}% です。' -f (& $fmt $evP 1))) }
        if ($act.Count -eq 0) { $act.Add('退避が長い場合は、Young 領域で生き残るデータ (短命でないオブジェクト) を減らすか、Young 領域のサイズを確認してください。') }
        & $add 'phase' 'G1 のフェーズの内訳 (Young / Mixed GC)' $lv $ev $thr ($dis -join ' ') ($act -join ' ')
    }

    # ----- 4. Full GC と Full GC 後のヒープ -----
    $nFull = $c[$script:GcCatFull]
    $thr = ('G1 / CMS の Full GC: 重大 (System.gc()・診断操作のみは注意。GC所見と同じ) ／ Full GC 後のヒープが最大ヒープの {0}% 以上: 警告、{1}% 以上: 重大 ／ 同一稼働区間で、Full GC 後の使用量が連続する 3 回以上の Full GC にわたって増加 (前回の Full GC 後より 2 回以上続けて増加): 警告' -f (Format-GcPreciseNum $R.FullLiveWarnPct 0), (Format-GcPreciseNum $R.FullLiveCritPct 0))
    if ($nFull -eq 0 -and $overall.Cnt -eq 0) {
        & $add 'full' 'Full GC と Full GC 後のヒープ' -1 'GC 停止の記録なし' $thr '対象期間内に GC 停止の測定値がないため、Full GC の発生状況は評価できません。' '-'
    }
    elseif ($nFull -eq 0) {
        & $add 'full' 'Full GC と Full GC 後のヒープ' 0 'Full GC 0 回' $thr '対象期間内に Full GC は発生していません。' '-'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('Full GC の発生')))
        $ev = New-Object System.Collections.Generic.List[string]
        $ev.Add(('Full GC {0:N0} 回' -f $nFull))
        $dis = New-Object System.Collections.Generic.List[string]
        if ($d.FullPairCnt -gt 0) {
            $ev.Add(('前後のヒープを測定 {0:N0}/{1:N0} 回 ／ 正味の回収量 平均 {2} MB ／ 使用量の減少なし {3:N0} 回' -f $d.FullPairCnt, $nFull,
                (Format-GcRate ($d.FullReclaimSum / $d.FullPairCnt) 1), $d.FullNoReductionCnt))
            if ($d.FullBeforeSum -gt 0) { $ev.Add(('GC 前の使用量に対する正味の回収率 {0}%' -f (Format-GcRate ($d.FullReclaimSum / $d.FullBeforeSum * 100) 1))) }
            if ($d.FullNoReductionCnt -gt 0) { $dis.Add('使用量の減少が見えない Full GC がありました。回収後の使用量の推移とログの容量値の丸めを考慮し、保持データの増加が続くかを確認してください。') }
        }
        else { $ev.Add('前後のヒープを測定できた回なし') }
        if ($d.PostFullCnt -gt 0) {
            $ev.Add(('Full GC 後のヒープ 初回 {0} MB → 最後 {1} MB ／ 最大 {2} MB{3} ({4})' -f (& $fmt $d.PostFullFirst 1), (& $fmt $d.PostFullLast 1), (& $fmt $d.PostFullMax 1), (& $pct $d.PostFullMax), (Format-GcTime $d.PostFullMaxTicks)))
            if ($hasHeapMax) {
                $lp = $d.PostFullMax / $heapMax * 100
                $lpCmp = [Math]::Round($lp, 12)
                if ($lpCmp -ge $R.FullLiveCritPct) { $lv = [Math]::Max($lv, 3); $dis.Add(('Full GC の後でもヒープの {0}% が使用中で、回収できない生存データが最大ヒープに近づいています (ヒープ不足またはメモリリーク)。' -f (& $fmt $lp 1))) }
                elseif ($lpCmp -ge $R.FullLiveWarnPct) { $lv = [Math]::Max($lv, 2); $dis.Add(('Full GC の後でもヒープの {0}% が使用中で、生存データに対してヒープの余裕が少ない状態です。' -f (& $fmt $lp 1))) }
                else { $dis.Add(('Full GC 後のヒープ (生存データの実測値) は最大ヒープの {0}% です。この測定値だけでは継続的なヒープ圧迫を裏付けられません。割り当ての急増や Humongous 領域、並行サイクルの状況を確認してください。' -f (& $fmt $lp 1))) }
            }
            if ($d.FullLongestRise -ge 3) {
                $lv = [Math]::Max($lv, 2)
                # (FullLongestRise は増え続けた Full GC の回数 (最初の 1 回を含む)。増加の回数はその 1 つ少ない)
                $dis.Add(('同一の JVM 稼働区間で、Full GC 後の使用量が連続する {0} 回の Full GC にわたって増え続けました (前回の Full GC 後より増加が {1} 回連続)。同程度の負荷でも増加が続く場合は、クラス別の保持量を比較してください。' -f $d.FullLongestRise, ($d.FullLongestRise - 1)))
            }
        }
        if ($d.FpCnt -gt 0) {
            $fpT = $d.Fp[0] + $d.Fp[1] + $d.Fp[2] + $d.Fp[3]
            if ($fpT -gt 0) {
                $ev.Add(('フェーズの平均 (Full GC {0} 回): マーク {1} ms ({2}%) ／ 準備 {3} ms ／ 参照の更新 {4} ms ／ コンパクション {5} ms ({6}%)' -f $d.FpCnt, (& $fmt ($d.Fp[0] / $d.FpCnt) 1), (& $fmt ($d.Fp[0] / $fpT * 100) 0),
                    (& $fmt ($d.Fp[1] / $d.FpCnt) 1), (& $fmt ($d.Fp[2] / $d.FpCnt) 1), (& $fmt ($d.Fp[3] / $d.FpCnt) 1), (& $fmt ($d.Fp[3] / $fpT * 100) 0)))
                if ($d.Fp[0] / $fpT -ge 0.5) { $dis.Add('Full GC の時間の半分以上はマーク (生存オブジェクトの探索) で、生存データの量が停止時間を決めています。') }
                elseif ($d.Fp[3] / $fpT -ge 0.5) { $dis.Add('Full GC の時間の半分以上はコンパクション (オブジェクトの移動) です。') }
            }
        }
        if ($d.FullInCycle -gt 0) {
            $lv = [Math]::Max($lv, 3)
            $ev.Add(('並行サイクルの途中の Full GC {0} 回 (初回 {1})' -f $d.FullInCycle, (Format-GcTime $d.FullInCycleFirst)))
            $dis.Add('Full GC は並行マーキングサイクルの記録区間内に発生しています。直前のヒープ使用率と Full GC の原因を照合してください。')
        }
        $fi = Get-GcFullGcSummary $Jvm
        $causeParts = @($fi.ByCause.Keys | ForEach-Object { '{0} {1} 回' -f $_, $fi.ByCause[$_] })
        if ($causeParts.Length -gt 0) { $ev.Add(('原因: {0}' -f ($causeParts -join '、'))) }
        $act = '原因・時刻は GC停止上位・GC一覧シートを参照してください。Full GC 後のヒープが高い・増加している場合はヒープダンプ (jcmd <pid> GC.heap_dump) で保持しているオブジェクトを確認し、そうでない場合は -XX:InitiatingHeapOccupancyPercent を下げる・-XX:G1ReservePercent を増やす・ヒープを増やすことを検討してください。'
        & $add 'full' 'Full GC と Full GC 後のヒープ' $lv ($ev -join ' ／ ') $thr ($dis -join ' ') $act
    }

    # ----- 5. 退避失敗 (to-space exhausted) -----
    $thr = '退避失敗・昇格失敗・concurrent mode failure が 1 回以上: 重大 (GC所見と同じ)'
    $nEv = $st.Evac + $st.PromoFail + $st.CmFail
    if ($nEv -eq 0 -and $overall.Cnt -eq 0) {
        & $add 'evac' '退避失敗 (to-space exhausted / Evacuation Failure)' -1 'GC 停止の記録なし' $thr '対象期間内に GC 停止の測定値がないため、退避失敗の発生状況は評価できません。' '-'
    }
    elseif ($nEv -eq 0) {
        & $add 'evac' '退避失敗 (to-space exhausted / Evacuation Failure)' 0 '退避失敗・昇格失敗・concurrent mode failure 0 回' $thr '退避先 (Survivor・Old 領域) の不足による退避失敗は発生していません。' '-'
    }
    else {
        $ev = ('退避失敗 {0:N0} 回・昇格失敗 {1:N0} 回・concurrent mode failure {2:N0} 回 (初回 {3})' -f $st.Evac, $st.PromoFail, $st.CmFail, (Format-GcTime $st.EvacFirst))
        if ($null -ne $evacStat) { $ev += (' ／ 退避失敗を伴う停止 平均 {0} ms・最大 {1} ms' -f (& $fmt $evacStat.Avg 1), (& $fmt $evacStat.Max 1)) }
        $dis = '退避 (生存オブジェクトのコピー) 先の空きが不足し、コピーできなかったオブジェクトをその場に残す処理が発生しています。停止が長くなり、続けて Full GC になることがあります。'
        if ($st.HumGc -gt 0) { $dis += (' Humongous の割り当てによる GC が {0:N0} 回あり、巨大オブジェクトがヒープの空きを分断している可能性があります。' -f $st.HumGc) }
        if (-not [double]::IsNaN($d.IhopAvgPct) -and [Math]::Round($d.IhopAvgPct, 12) -ge $R.IhopNotePct) { $dis += (' 並行マーキングの開始時のヒープ使用率が平均 {0}% と高く、開始が遅い可能性があります。' -f (& $fmt $d.IhopAvgPct 1)) }
        & $add 'evac' '退避失敗 (to-space exhausted / Evacuation Failure)' 3 $ev $thr $dis 'ヒープの拡大、-XX:G1ReservePercent の増加、-XX:InitiatingHeapOccupancyPercent を下げる (マーキングを早く開始する) ことを検討してください。'
    }

    # ----- 6. Humongous (巨大オブジェクト) -----
    $thr = 'Humongous の割り当てによる GC 10 回以上 (または Young GC の 5% 以上)、Humongous 領域が最大ヒープの 10% 以上: 注意、25% 以上: 警告 (GC所見と同じ)'
    if (-not $isG1) {
        & $add 'hum' 'Humongous (巨大オブジェクト) の割り当て' -1 '-' $thr ('{0} のため対象外です (G1 のみ)。' -f $Jvm.Gc) '-'
    }
    elseif (-not $Jvm.HasMeasure) {
        & $add 'hum' 'Humongous (巨大オブジェクト) の割り当て' -1 '対象期間内の測定記録なし' $thr '対象期間内に GC の測定記録がないため、Humongous 割り当ての発生状況は評価できません。' '-'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('巨大オブジェクト (Humongous) の割り当て')))
        $ev = ('Humongous の割り当てによる GC {0:N0} 回' -f $st.HumGc)
        if (-not [double]::IsNaN($st.HumMax)) { $ev += (' ／ GC 後の Humongous 領域 最大 {0} MB{1}' -f (& $fmt $st.HumMax 1), (& $pct $st.HumMax)) }
        if ($null -ne $humStat) { $ev += (' ／ その停止 平均 {0} ms・最大 {1} ms' -f (& $fmt $humStat.Avg 1), (& $fmt $humStat.Max 1)) }
        if ($d.ConcUndo -gt 0) { $ev += (' ／ Concurrent Undo Cycle {0:N0} 回' -f $d.ConcUndo) }
        $dis = 'Humongous の割り当ては少なく、影響は小さいと考えられます。'
        if ($lv -gt 0) { $dis = 'リージョンの半分以上の大きさのオブジェクト (大きな配列・文字列・バッファ) が多く割り当てられています。Humongous は連続したリージョンを使うため、ヒープの断片化・並行マーキングの開始・退避失敗の原因になります。' }
        if ($d.ConcUndo -gt 0) { $dis += ' Concurrent Undo Cycle は、Humongous の割り当てで開始したマーキングが、短命な Humongous の回収で不要になり取り消されたことを示します。' }
        if ([double]::IsNaN($st.HumMax) -and $st.HumGc -eq 0) { $ev += ' (Humongous 領域の行 (gc+heap) がない場合は領域の量を判定できません)' }
        & $add 'hum' 'Humongous (巨大オブジェクト) の割り当て' $lv $ev $thr $dis '大きなデータを分割して処理するか、-XX:G1HeapRegionSize を大きくする (Humongous と判定されるサイズを上げる) ことを検討してください。'
    }

    # ----- 7. 並行マーキング (並行サイクル) -----
    $thr = ('並行マーキングの中止・マーキングサイクル中の Full GC: 重大 ／ 並行サイクルの最大 {0} 秒以上: 注意 ／ 開始時の全ヒープ使用率 (平均) {1}% 以上: 注意' -f (Format-GcPreciseNum $R.ConcCycleNoteSec 0), (Format-GcPreciseNum $R.IhopNotePct 0))
    if (-not $isG1) {
        & $add 'conc' '並行マーキング (並行サイクル)' -1 '-' $thr ('{0} のため対象外です (G1 の並行サイクルで判定します)。' -f $Jvm.Gc) '-'
    }
    elseif ($d.ConcDurStats.Cnt -eq 0 -and $c[$script:GcCatConcPause] -eq 0 -and $st.MarkAbort -eq 0) {
        $msg = '対象期間内に並行サイクルの要約行を確認できません。ログの出力設定、ローテーション、期間端での記録切れを確認してください。'
        $lvc = -1
        if ($c[$script:GcCatFull] -gt 0 -or $st.Evac -gt 0) { $msg += ' Full GC・退避失敗は記録されているため、その直前のログで並行マーキングの開始有無を確認してください。'; $lvc = 1 }
        & $add 'conc' '並行マーキング (並行サイクル)' $lvc '並行サイクル 0 回' $thr $msg '-'
    }
    else {
        $cs = $d.ConcDurStats; $ms = $d.ConcMarkStats
        $ev = New-Object System.Collections.Generic.List[string]
        if ($cs.Cnt -gt 0) { $ev.Add(('所要時間の記録あり {0:N0} 回 (P50 {1} ms・最大 {2} ms)' -f $cs.Cnt, (& $fmt $cs.P50 0), (& $fmt $cs.Max 0))) }
        else { $ev.Add('並行サイクル全体の所要時間の記録なし') }
        if ($ms.Cnt -gt 0) { $ev.Add(('Concurrent Mark P50 {0} ms・最大 {1} ms' -f (& $fmt $ms.P50 0), (& $fmt $ms.Max 0))) }
        if ($d.ConcRebuildStats.Cnt -gt 0) { $ev.Add(('Rebuild Remembered Sets 最大 {0} ms' -f (& $fmt $d.ConcRebuildStats.Max 0))) }
        if (-not [double]::IsNaN($d.IhopAvgPct)) { $ev.Add(('マーキング開始時のヒープ使用率 平均 {0}%・最大 {1}% ({2:N0} 回)' -f (& $fmt $d.IhopAvgPct 1), (& $fmt $d.IhopMaxPct 1), $d.IhopCnt)) }
        if ($d.MixedPhases -gt 0) {
            $ev.Add(('Mixed GC の連続 {0:N0} 回 (1 回あたり Mixed GC {1} 回)' -f $d.MixedPhases, (& $fmt ($d.MixedInPhases / $d.MixedPhases) 1)))
            if ($d.MixedReclaimCnt -gt 0) { $ev.Add(('Mixed GC 1 回あたりの Old 領域の回収 {0} MB' -f (& $fmt ($d.MixedReclaim / $d.MixedReclaimCnt) 1))) }
        }
        if ($st.MarkAbort -gt 0) { $ev.Add(('並行マーキングの中止 {0:N0} 回' -f $st.MarkAbort)) }
        if ($d.ConcUndo -gt 0) { $ev.Add(('Concurrent Undo Cycle {0:N0} 回' -f $d.ConcUndo)) }
        $lv = 0
        $dis = New-Object System.Collections.Generic.List[string]
        if ($st.MarkAbort -gt 0) { $lv = 3; $dis.Add('並行マーキングの中止が記録されています。同時刻の Full GC や直前の退避失敗を確認してください。') }
        if ($d.FullInCycle -gt 0) { $lv = 3; $dis.Add(('並行マーキングサイクル中に Full GC が {0} 回発生しています。ヒープ消費の速さ、マーキングの進み方、Full GC の発生原因を照合してください。' -f $d.FullInCycle)) }
        if (-not [double]::IsNaN($cs.Max) -and [Math]::Round($cs.Max, 9) -ge [Math]::Round($R.ConcCycleNoteSec * 1000, 9)) { $lv = [Math]::Max($lv, 1); $dis.Add(('並行サイクルが最大 {0} 秒かかっています ({1})。マーキングが長いと、その間に Old 領域が埋まり退避失敗・Full GC の危険が高まります。' -f (& $fmt ($cs.Max / 1000) 1), (Format-GcTime $d.ConcMaxTicks))) }
        if (-not [double]::IsNaN($d.IhopAvgPct) -and [Math]::Round($d.IhopAvgPct, 12) -ge $R.IhopNotePct) { $lv = [Math]::Max($lv, 1); $dis.Add(('開始時の全ヒープ使用率は平均 {0}% です。Old 領域を基準とする IHOP の設定値とは分母が異なるため、実際の開始条件は gc+ihop の記録で確認してください。' -f (& $fmt $d.IhopAvgPct 1))) }
        if ($d.MixedPhases -eq 0 -and $cs.Cnt -gt 0) { $dis.Add('並行サイクルの後に Mixed GC が発生していません (回収する価値のある Old 領域が少ない、または Concurrent Undo Cycle)。') }
        if ($dis.Count -eq 0) { $dis.Add('観測した範囲では並行マーキングの中止やサイクル中の Full GC は記録されていません。') }
        & $add 'conc' '並行マーキング (並行サイクル)' $lv ($ev -join ' ／ ') $thr ($dis -join ' ') 'マーキングが間に合わない場合は -XX:InitiatingHeapOccupancyPercent を下げる (または -XX:-G1UseAdaptiveIHOP を確認)、-XX:ConcGCThreads を増やす、ECS タスクの CPU を確認してください。'
    }

    # ----- 8. Mixed GC 後のヒープの推移 (メモリリークの指標) -----
    # ルールで最小点数を下げても、回帰には異なる時刻の 2 点以上が必要。
    $minPoints = [Math]::Max(2.0, [Math]::Ceiling([double]$R.MixedLiveMinPoints))
    $thr = ('Mixed GC の連続が終わった時点のヒープ ({0} 点以上) の回帰直線: 決定係数 {1} 以上 かつ 増加量が最大ヒープの {2}% 以上: 警告 ／ 増加量がしきい値未満でも、このペースで 24 時間以内の記録でしきい値に達する (増加量 5 MB 以上): 注意 (判定に必要な期間が不足) ／ 最大ヒープが不明で増加している (増加量 5 MB 以上): 注意 (判定に必要な情報が不足)' -f $minPoints, (Format-GcPreciseNum $R.MixedLiveR2 2), (Format-GcPreciseNum $R.MixedLiveHeapPct 0))
    $mt = $d.MixedTrend
    $mtAction = '増加傾向がある場合は、時間をおいて 2 回ヒープダンプ (jcmd <pid> GC.heap_dump) またはクラスヒストグラム (jcmd <pid> GC.class_histogram) を取得し、増えているオブジェクトを比較してください。'
    if (-not $isG1) {
        & $add 'mixedtrend' 'Mixed GC 後のヒープの推移 (リークの指標)' -1 '-' $thr ('{0} のため対象外です (Full GC と Full GC 後のヒープ・メモリリーク (GC 後ヒープの増加傾向) の観点を参照してください)。' -f $Jvm.Gc) '-'
    }
    elseif ($mt.N -lt $minPoints) {
        $ev = ('Mixed GC の連続が終わった時点 {0} 点' -f $mt.N)
        if ($mt.N -ge 2) { $ev += (' ／ {0} MB → {1} MB' -f (& $fmt $mt.First 1), (& $fmt $mt.Last 1)) }
        elseif ($mt.N -eq 1) { $ev += (' ／ {0} MB' -f (& $fmt $mt.First 1)) }
        $dis = ('Mixed GC の連続 (並行サイクル後の Old 領域の回収) が終わった時点が {0} 点に満たないため、この観点では評価できません (情報不足)。メモリリーク (GC 後ヒープの増加傾向) の観点を参照してください。' -f $minPoints)
        & $add 'mixedtrend' 'Mixed GC 後のヒープの推移 (リークの指標)' -1 $ev $thr $dis '-'
    }
    elseif ([double]::IsNaN($mt.Slope)) {
        & $add 'mixedtrend' 'Mixed GC 後のヒープの推移 (リークの指標)' -1 ('{0} 点' -f $mt.N) $thr '測定時刻がすべて同じため、時間に対する増加傾向を判定できません。' $mtAction
    }
    else {
        $inc = $mt.To - $mt.From
        $ev = ('{0} 点 ({1} 時間) ／ {2} MB → {3} MB (回帰直線: {4} MB → {5} MB、傾き {6} MB/時、決定係数 {7})' -f $mt.N, (& $fmt $mt.Span 1), (& $fmt $mt.First 1), (& $fmt $mt.Last 1), (& $fmt $mt.From 1), (& $fmt $mt.To 1), (Format-GcRate $mt.Slope 2), (& $fmt $mt.R2 2))
        $lv = 0
        $dis = ''
        $incPct = [double]::NaN
        if ($hasHeapMax) { $incPct = $inc / $heapMax * 100 }
        $mtR2Cmp = if ([double]::IsNaN($mt.R2)) { [double]::NaN } else { [Math]::Round($mt.R2, 12) }
        $incCmp = [Math]::Round($inc, 9)
        $incPctCmp = if ([double]::IsNaN($incPct)) { [double]::NaN } else { [Math]::Round($incPct, 12) }
        $mtRising = ($mt.Slope -gt 0 -and -not [double]::IsNaN($mtR2Cmp) -and $mtR2Cmp -ge $R.MixedLiveR2)
        if ($mtRising -and -not [double]::IsNaN($incPctCmp) -and $incPctCmp -ge $R.MixedLiveHeapPct) {
            $lv = 2
            $dis = ('Old 領域を回収した直後 (Mixed GC の連続の終了時点) のヒープが、期間中に {0} MB (最大ヒープの {1}%) 増えています。Mixed GC で回収できないデータが増え続けており、メモリリークまたはキャッシュ等の増加の可能性があります。' -f (& $fmt $inc 1), (& $fmt $incPct 1))
            if ($hasHeapMax -and $mt.To -lt $heapMax) { $dis += (' このペースが続くと約 {0} 時間で最大ヒープに達します。' -f (& $fmt (($heapMax - $mt.To) / $mt.Slope) 0)) }
        }
        elseif ($mtRising -and -not $hasHeapMax) {
            # (最大ヒープが不明なため、増加量の割合 (しきい値) を判定できない)
            if ($incCmp -ge 5) {
                $lv = 1
                $dis = ('Mixed GC 後のヒープが期間中に {0} MB 増えています (傾き {1} MB/時・決定係数 {2}) が、最大ヒープが不明なため、増加量がしきい値 (最大ヒープの {3}%) 以上かどうかを判断できません (情報不足)。メモリリークの兆候の可能性があるため、起動オプション (-Xmx) を確認のうえ、長時間のログで検証してください。' -f (& $fmt $inc 1), (Format-GcRate $mt.Slope 1), (& $fmt $mt.R2 2), (Format-GcPreciseNum $R.MixedLiveHeapPct 0))
            }
            else { $dis = ('Mixed GC 後のヒープはわずかに増加していますが (期間中 {0} MB)、増加量が小さく (5 MB 未満)、増加の兆候とはしていません (最大ヒープが不明なため、増加量の割合は判定していません)。' -f (& $fmt $inc 1)) }
        }
        elseif ($mtRising) {
            # (増加量はしきい値未満。このペースでしきい値に達するまでの記録の時間で、兆候かどうかを見る)
            $thrMb = $heapMax * $R.MixedLiveHeapPct / 100
            $toThr = $thrMb / $mt.Slope
            if ($incCmp -ge 5 -and [Math]::Round($toThr, 9) -le 24) {
                $lv = 1
                $dis = ('Mixed GC 後のヒープは緩やかに増加しています (傾き {0} MB/時・決定係数 {1})。期間中の増加量 {2} MB (最大ヒープの {3}%) はしきい値 ({4}%) 未満のため警告とはしていませんが、このペースでは約 {5} 時間の記録でしきい値に達するため、メモリリークの兆候の可能性があります (期間不足)。約 {6} 時間以上のログで確認してください。' -f
                    (Format-GcRate $mt.Slope 1), (& $fmt $mt.R2 2), (& $fmt $inc 1), (& $fmt $incPct 1), (Format-GcPreciseNum $R.MixedLiveHeapPct 0), (& $fmt $toThr 1), (& $fmt ([Math]::Ceiling($toThr * 10) / 10) 1))
            }
            elseif ($incCmp -lt 5) { $dis = ('Mixed GC 後のヒープはわずかに増加していますが (期間中 {0} MB)、増加量が小さく (5 MB 未満)、増加の兆候とはしていません。' -f (& $fmt $inc 1)) }
            else { $dis = ('Mixed GC 後のヒープはわずかに増加していますが (期間中 {0} MB)、増加量はしきい値未満で、このペースでは 24 時間の記録でもしきい値 (最大ヒープの {1}%) に達しません。' -f (& $fmt $inc 1), (Format-GcPreciseNum $R.MixedLiveHeapPct 0)) }
        }
        elseif ($mt.Slope -gt 0) { $dis = ('Mixed GC 後のヒープは上下の変動が大きく (決定係数 {0})、一定の増加傾向とは判定していません。Full GC・再起動をはさむ場合は、その前後で水準が変わっていないかを GCグラフで確認してください。' -f (& $fmt $mt.R2 2)) }
        else { $dis = 'Mixed GC 後のヒープに増加傾向は見られません (回収後の水準が安定しています)。' }
        if ($lv -eq 0 -and -not $hasHeapMax -and -not $mtRising) { $dis += ' (最大ヒープが不明なため、増加量の割合は判定していません)' }
        if ($Jvm.HeapMaxEstimated -and $lv -ge 1) { $dis += ' (最大ヒープは推定値です)' }
        & $add 'mixedtrend' 'Mixed GC 後のヒープの推移 (リークの指標)' $lv $ev $thr $dis $mtAction
    }

    # ----- 9. 生存データ量の推定 (10 分ごとの GC 後ヒープの最小値) -----
    $thr = '生存データ量が最大ヒープの 70% 以上: 警告、85% 以上: 重大 (GC所見と同じ)'
    if ([double]::IsNaN($st.LiveMax)) {
        if ([double]::IsNaN($st.HaMax)) { $dis = 'GC 後のヒープ使用量の記録がないため判定できません。' }
        else { $dis = '最後の JVM の再起動以降に GC 後のヒープ使用量の記録がないため判定できません。' }
        & $add 'live' '生存データ量の推定 (10 分ごとの GC 後ヒープの最小値)' -1 '-' $thr $dis '-Xlog:gc (停止の要約行のヒープ使用量) を確認してください。'
    }
    else {
        $ev = ('最大 {0} MB{1} ({2})' -f (& $fmt $st.LiveMax 1), (& $pct $st.LiveMax), (Format-GcTime $st.LiveMaxTicks))
        if (-not $hasHeapMax) {
            & $add 'live' '生存データ量の推定 (10 分ごとの GC 後ヒープの最小値)' -1 $ev $thr '最大ヒープが不明なため、生存データ量の割合を判定できません。' '起動オプション (-Xmx) で最大ヒープを確認してください。'
        }
        else {
            $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('ヒープの空きが少ない (生存データが多い)')))
            $dis = ('生存データ量は最大ヒープの {0}% で、ヒープに余裕があります。' -f (& $fmt ($st.LiveMax / $heapMax * 100) 1))
            if ($lv -ge 2) { $dis = '生存データ量が多く、ヒープの空きが少ない状態です。詳細は GC所見シートの該当項目を参照してください。' }
            if ($Jvm.HeapMaxEstimated) { $dis += ' (最大ヒープは推定値です)' }
            $dis += ' 時間とともに増えているか (メモリリーク) は、メモリリーク (GC 後ヒープの増加傾向) の観点を参照してください。'
            & $add 'live' '生存データ量の推定 (10 分ごとの GC 後ヒープの最小値)' $lv $ev $thr $dis '-'
        }
    }

    # ----- 9-2. メモリリーク (GC 後ヒープの増加傾向)。判定は GC所見と同じ (Get-GcLeakAssessment)。判定できない場合は評価不可とし、理由と必要なログを示す -----
    $thr = ('最後の JVM の起動以降の 10 分ごとの GC 後ヒープの最小値 (8 区間以上・2 時間以上) の回帰直線: 決定係数 R² 0.6 以上・増加量が最大ヒープの 5% (最低 20 MB) 以上: 警告、24 時間以内に最大ヒープの 90% に達するペース: 重大 ／ 区間・期間・増加量が足りないが、傾きが正・R² 0.6 以上・増加量 5 MB (しきい値の 10%) 以上で、このペースでは 24 時間以内の記録で増加量がしきい値に達する: 注意 (増加の兆候。判定に必要な情報が不足) ／ 区間・期間が足りず増加の兆候もない: 評価不可 (GC所見と同じ)')
    $lk = $Jvm.Leak
    if ($null -ne $lk) {
        $lkDis = $lk.Situation
        if ($lk.Status -ceq 'None') { $lkDis = $lk.Brief }
        $lkAction = $lk.Action
        if ($lkAction.Length -eq 0) { $lkAction = '-' }
        & $add 'leak' 'メモリリーク (GC 後ヒープの増加傾向)' $lk.Level $lk.Evidence $thr $lkDis $lkAction
    }

    # ----- 10. GC オーバーヘッド (全体・区間ごと) -----
    $thr = ('全体の GC スループット 95% 未満: 警告、90% 未満: 重大 (GC所見と同じ) ／ {0}区間の GC オーバーヘッド {1}% 以上: 注意、{2}% 以上: 警告 (区間の値は、ログの期間との重なりが区間の半分 (最大 5 分) 以上の区間で求める)' -f $UnitText, (Format-GcPreciseNum $R.BucketOverheadNotePct 0), (Format-GcPreciseNum $R.BucketOverheadWarnPct 0))
    if ([double]::IsNaN($st.Throughput)) {
        & $add 'overhead' 'GC オーバーヘッド (停止時間の割合)' -1 '-' $thr '経過時間が 0 秒 (GC が 1 回のみ等) のため判定できません。' '-'
    }
    else {
        $worst = [double]::NaN; $worstDt = $null; $nNote = 0; $nB = 0
        for ($b = 0; $b -lt $Jvm.SeriesCount; $b++) {
            $row = $SeriesRows[$Jvm.SeriesFirst + $b]
            if ($null -eq $row[15]) { continue }
            $nB++
            $oh = [Math]::Max(0.0, [Math]::Round(100 - [double]$row[15], 12))
            if ($oh -ge $R.BucketOverheadNotePct) { $nNote++ }
            if ([double]::IsNaN($worst) -or $oh -gt $worst) { $worst = $oh; $worstDt = $row[4] }
        }
        $tpLv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('GC スループットが低い')))
        $bucketLv = 0
        if (-not [double]::IsNaN($worst)) {
            if ($worst -ge $R.BucketOverheadWarnPct) { $bucketLv = 2 } elseif ($worst -ge $R.BucketOverheadNotePct) { $bucketLv = 1 }
        }
        $lv = [Math]::Max($tpLv, $bucketLv)
        $ev = ('全体 {0}% (スループット {1}%)' -f (& $fmt (100 - $st.Throughput) 2), (& $fmt $st.Throughput 2))
        if ($nB -gt 0) {
            $ev += (' ／ {0}区間の最大 {1}% ({2}) ／ {3}% 以上の区間 {4:N0} / {5:N0}' -f $UnitText, (& $fmt $worst 2),
                $(if ($null -ne $worstDt) { ([datetime]$worstDt).ToString('yyyy/MM/dd HH:mm') } else { '-' }), (Format-GcPreciseNum $R.BucketOverheadNotePct 0), $nNote, $nB)
        }
        else { $ev += (' ／ {0}区間の値なし (どの区間もログの期間との重なりが区間の半分 (最大 5 分) 未満)' -f $UnitText) }
        $disParts = New-Object System.Collections.Generic.List[string]
        if ($tpLv -ge 1) { $disParts.Add(('期間全体の GC スループットが {0}% で、経過時間の {1}% が GC の停止に使われています (GC所見の「GC スループットが低い」)。' -f (& $fmt $st.Throughput 2), (& $fmt (100 - $st.Throughput) 1))) }
        if ($bucketLv -ge 1) { $disParts.Add(('GC による停止が集中した区間があり、その区間ではアプリケーションの処理可能時間が {0}% 減少しています。同時刻の応答時間やエラーとあわせて確認してください。' -f (& $fmt $worst 1))) }
        if ($disParts.Count -eq 0) { $disParts.Add('GC による停止は経過時間のごく一部で、アプリケーションの処理能力への影響は小さいと考えられます。') }
        & $add 'overhead' 'GC オーバーヘッド (停止時間の割合)' $lv $ev $thr ($disParts -join ' ') 'GC時系列シートの GC スループット・停止時間の合計、GCグラフの「GC スループット」で区間を確認してください。'
    }

    # ----- 11. 割り当て・昇格 -----
    $thr = '割り当て速度 平均 1,000 MB/秒 以上 ／ Young GC が平均 1 秒未満ごと ／ 昇格量が割り当て量の 20% 以上 (昇格量 100 MB 以上): 注意 (GC所見と同じ)'
    if (-not $Jvm.HasAlloc) {
        & $add 'alloc' '割り当て速度・昇格 (Young 領域の使われ方)' -1 '-' $thr 'GC 前後のヒープ使用量が 2 回以上ないため、割り当て速度を求められません。' '-'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('割り当て速度が高い', 'Young GC の頻度が高い', 'Old 領域への昇格が多い')))
        $ev = ('割り当て 平均 {0} MB/秒・1 分ごとの最大 {1} MB/秒 ({2}) ／ 測定間隔 {3:N0} 件 (計 {4} 秒)' -f (& $fmt $st.AllocRate 1), (& $fmt $st.AllocPeak 1),
            (Format-GcTime $st.AllocPeakTicks), $st.AllocCnt, (& $fmt ($st.AllocMs / 1000) 1))
        if (-not [double]::IsNaN($st.YoungInterval)) { $ev += (' ／ Young / Mixed GC の間隔 平均 {0} 秒' -f (& $fmt $st.YoungInterval 2)) }
        if ($st.PromoCnt -gt 0) {
            $ev += (' ／ 昇格 平均 {0} MB/秒 (両方を測定した間隔 {1:N0} 件)' -f (& $fmt $st.PromoRate 2), $st.PromoCnt)
            if ($st.PromoAllocSum -gt 0) { $ev += (' ／ 同じ間隔の昇格量 ÷ 割り当て量 {0}%' -f (& $fmt ($st.PromoSum / $st.PromoAllocSum * 100) 1)) }
        }
        else { $ev += ' ／ 昇格速度の測定に必要な組み合わせなし' }
        $dis = '測定できた区間では、割り当て速度・昇格量とも注意基準の範囲内に収まっています。'
        if ($lv -gt 0) { $dis = '割り当てまたは昇格が多い状態です。昇格が多いと Old 領域が早く埋まり、並行マーキング・Mixed GC の頻度が上がります。詳細は GC所見シートを参照してください。' }
        $dis += ' 割り当て速度は連続する停止間のヒープ使用量の差に基づく推定です。並行回収がある場合は実際の割り当て量より小さくなることがあります。'
        & $add 'alloc' '割り当て速度・昇格 (Young 領域の使われ方)' $lv $ev $thr $dis 'GCグラフの「割り当て速度・昇格速度」で、負荷 (リクエスト数) との対応を確認してください。'
    }

    # ----- 12. ヒープの構成とサイジング -----
    $thr = ('初期ヒープ < 最大ヒープ で、ヒープ容量の変化が {0} 回以上: 注意 ／ 並列ワーカー数が利用可能な CPU 数を超える: 注意' -f $R.HeapResizeNoteCount)
    $ev = New-Object System.Collections.Generic.List[string]
    if ($hasHeapMax) { $ev.Add(('最大 {0} MB{1}' -f (& $fmt $heapMax 0), $(if ($Jvm.HeapMaxEstimated) { ' (推定)' } elseif ($Jvm.HeapMaxConfigured) { ' (構成前提)' } else { '' }))) }
    if (-not [double]::IsNaN($d.HeapInit)) { $ev.Add(('初期 {0} MB{1}' -f (& $fmt $d.HeapInit 0), $(if ($Jvm.HeapInitConfigured) { ' (構成前提)' } else { '' }))) }
    if (-not [double]::IsNaN($d.HeapMin)) { $ev.Add(('最小 {0} MB' -f (& $fmt $d.HeapMin 0))) }
    if (-not [double]::IsNaN($d.HcMin)) { $ev.Add(('容量 (確保済み) {0} ～ {1} MB・変化 {2:N0} 回' -f (& $fmt $d.HcMin 0), (& $fmt $d.HcMax 0), $d.HcChanges)) }
    if ($Jvm.ContainsKey('Region') -and [string]$Jvm.Region -ne '') { $ev.Add(('リージョン {0}' -f $Jvm.Region)) }
    if ($d.Workers -gt 0) { $ev.Add(('並列ワーカー {0}' -f $d.Workers)) }
    if ([string]$Jvm.Cpus -ne '') { $ev.Add(('CPU {0}' -f $Jvm.Cpus)) }
    if ($Jvm.MemoryMiB -gt 0) {
        $ev.Add(('メモリ {0} MiB ({1})' -f (& $fmt $Jvm.MemoryMiB 0), $Jvm.MemorySource))
        if ($hasHeapMax) { $ev.Add(('最大ヒープはメモリの {0}% 相当' -f (& $fmt ($heapMax * 100 / $Jvm.MemoryMiB) 1))) }
    }
    if ($ev.Count -eq 0) {
        & $add 'heap' 'ヒープの構成とサイジング' -1 '-' $thr 'JVM の設定 (gc+init の行・CommandLine flags) とヒープ容量の記録がないため判定できません。ローテーションで GC ログの先頭が残っていない可能性があります。' 'ローテーションされた最初のファイル (gc.log.0 など) を含めて取得してください。'
    }
    elseif ($Jvm.HeapMaxConfigured -and $Jvm.HeapInitConfigured -and [double]::IsNaN($d.HcMin) -and ($d.Workers -le 0 -or $d.CpuAvail -le 0)) {
        & $add 'heap' 'ヒープの構成とサイジング' -1 ($ev -join ' ／ ') $thr '初期ヒープと最大ヒープはどちらも評価の前提 (構成前提) の値です。ヒープ容量の実測値がなく、並列ワーカー数と利用可能な CPU 数も比べられないため、判定できません。' 'JVM の起動時の設定 (gc+init の行・CommandLine flags) と、GC 前後のヒープ容量を含む GC ログを取得して確認してください。'
    }
    else {
        $lv = 0
        $dis = New-Object System.Collections.Generic.List[string]
        if (-not [double]::IsNaN($d.HeapInit) -and $hasHeapMax -and $d.HeapInit -lt $heapMax - 0.5 -and $d.HcChanges -ge $R.HeapResizeNoteCount) {
            $lv = 1
            $dis.Add(('初期ヒープ ({0} MB) が最大ヒープより小さく、ヒープ容量が {1:N0} 回変化しています。容量の拡張・縮小は GC の頻度・停止時間の変動の原因になります。' -f (& $fmt $d.HeapInit 0), $d.HcChanges))
        }
        if ($d.Workers -gt 0 -and $d.CpuAvail -gt 0 -and $d.Workers -gt $d.CpuAvail) {
            $lv = [Math]::Max($lv, 1)
            $dis.Add(('並列ワーカー数 ({0}) が利用可能な CPU 数 ({1}) より多く、GC スレッドが CPU を取り合う可能性があります。' -f $d.Workers, $d.CpuAvail))
        }
        if ($dis.Count -eq 0) { $dis.Add('ヒープの構成に注意が必要な点は見られません。') }
        if ($Jvm.HeapMaxEstimated) { $dis.Add('最大ヒープは GC ログの設定から確認できず、確保済みの容量の最大値で代用しています (最大ヒープに対する割合の判定は目安です)。') }
        if ($null -ne $Jvm.Allocation -and $d.CpuAvail -eq 0 -and $d.Workers -gt 0) {
            $dis.Add(('利用可能な CPU 数は GC ログから分かりません。並列ワーカー数 {0} に対し、このコンテナへの割り当ての前提は {1} vCPU です。CPU のスロットリング (ECS の CPU 制限) が起きていないか、実際の使用状況と照らし合わせてください。' -f $d.Workers, $Jvm.Allocation.VCpu))
        }
        $action = '初期ヒープ・最大ヒープと並列ワーカー数 (-XX:ParallelGCThreads) が、JVM の起動設定と一致しているか確認してください。'
        if ($null -ne $Jvm.Allocation -and -not $Jvm.Infos.Contains('CommandLine flags')) {
            $action += (' (ヒープの指定方法の前提: {0})' -f $script:ReportConfig.HeapOptions)
        }
        & $add 'heap' 'ヒープの構成とサイジング' $lv ($ev -join ' ／ ') $thr ($dis -join ' ') $action
    }

    # ----- 13. CPU 時間と並列度 -----
    $thr = ('50 ms 以上の停止の 10% 以上 (3 回以上) で User + Sys < Real × 0.9: 警告 ／ Sys が User の 30% 以上 (User + Sys が 1 秒以上): 注意 (GC所見と同じ) ／ 停止ごとの並列度 ÷ 実ワーカー数の平均が {0}% 未満: 注意' -f (Format-GcPreciseNum $R.ParallelEffNotePct 0))
    if (-not $Jvm.HasCpu) {
        & $add 'cpu' 'GC の CPU 時間と並列度' -1 '-' $thr 'CPU 時間 (gc+cpu の User= Sys= Real= の行) がないため判定できません。' '-Xlog:gc* (gc+cpu=info を含む) で出力すると判定できます。'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('GC スレッドの CPU 不足の可能性', 'GC のカーネル時間 (Sys) が大きい')))
        $ev = ('User {0} 秒・Sys {1} 秒・Real {2} 秒 ／ 50 ms 以上の停止 {3:N0} 回 (CPU 待ちの疑い {4:N0} 回)' -f (& $fmt $st.UserSum 2), (& $fmt $st.SysSum 2), (& $fmt $st.RealSum 2), $st.LongPauses, $st.Starved)
        $dis = New-Object System.Collections.Generic.List[string]
        if (-not [double]::IsNaN($d.ParAvg)) {
            $ev += (' ／ 50 ms 以上の停止の並列度 (User+Sys)/Real 平均 {0} 倍' -f (& $fmt $d.ParAvg 2))
            if (-not [double]::IsNaN($d.ParEff)) {
                $ev += (' ／ 実ワーカー数で割った並列度 平均 {0}% (記録あり {1:N0}/{2:N0} 回)' -f (& $fmt $d.ParEff 1), $d.ParEffCnt, $d.ParCnt)
                if ([Math]::Round($d.ParEff, 12) -lt $R.ParallelEffNotePct) { $lv = [Math]::Max($lv, 1); $dis.Add(('長い停止の CPU 時間を実際のワーカー数で割った割合は平均 {0}% です。直列フェーズやワーカー間の偏り、CPU 待ちでも低くなります。フェーズの内訳と、その時刻の CPU 制限・スロットリングを照合してください。' -f (& $fmt $d.ParEff 0))) }
            }
        }
        if ($dis.Count -eq 0) {
            if ($lv -gt 0) { $dis.Add('CPU 待ちまたはカーネル時間のしきい値に該当します。GC所見シートに根拠を記載しています。') }
            elseif ($d.ParCnt -gt 0) { $dis.Add('記録された CPU 時間から、CPU 待ちやカーネル時間過多の兆候は見られません。') }
        }
        if ($d.ParEffCnt -eq 0) { $dis.Add('50 ms 以上の停止で CPU 時間と実ワーカー数が揃う記録がなく、ワーカー数に対する並列度は評価できません。') }
        if ($d.ParCnt -eq 0 -and $lv -eq 0) { $lv = -1 }
        & $add 'cpu' 'GC の CPU 時間と並列度' $lv $ev $thr ($dis -join ' ') '停止が長かった時刻の ECS タスクの CPU 使用率・スロットリング (CloudWatch の CPUUtilization・cpu_throttled) を確認してください。'
    }

    # ----- 14. メタスペース -----
    $thr = 'Last ditch collection: 重大 ／ Metadata GC Threshold 3 回以上・メタスペースの 20% 以上の増加: 注意 (GC所見と同じ)'
    if (-not $Jvm.HasMeta) {
        & $add 'meta' 'メタスペース' -1 '-' $thr 'メタスペースの使用量 (gc+metaspace の行) がないため判定できません。' '-Xlog:gc* (gc+metaspace=info を含む) で出力すると判定できます。'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('メタスペースの不足', 'メタスペースのしきい値による GC', 'メタスペースの増加')))
        $metaCMaxPart = ''
        if (-not [double]::IsNaN($st.MetaCMax)) { $metaCMaxPart = ('・コミット最大 {0} MB' -f (& $fmt $st.MetaCMax 1)) }
        $ev = ('{0} MB → {1} MB (最大 {2} MB{3}) ／ Metadata GC Threshold {4:N0} 回・Last ditch {5:N0} 回' -f (& $fmt $st.MetaFirst 1), (& $fmt $st.MetaLast 1), (& $fmt $st.MetaMax 1), $metaCMaxPart, $st.MetaGc, $st.LastDitch)
        $dis = 'メタスペースは安定しています。'
        if ($lv -gt 0) { $dis = 'メタスペースが増加している、またはメタスペースによる GC が発生しています。再デプロイ・動的なクラス生成 (プロキシ・スクリプト) によるクラスローダーのリークの可能性があります。' }
        & $add 'meta' 'メタスペース' $lv $ev $thr $dis 'jcmd <pid> VM.classloader_stats / VM.metaspace でクラスローダーごとの使用量を確認してください。'
    }

    # ----- 15. 安全点 (safepoint) と到達時間 (TTSP) -----
    $thr = ('到達時間 (TTSP) の最大 {0} ms 以上: 注意、{1} ms 以上: 警告 ／ GC 以外の安全点の停止の最大 {2} ms 以上: 注意 ／ 安全点の停止 1 秒以上: 警告 (GC所見と同じ)' -f (Format-GcPreciseNum $R.TtspNoteMs 0), (Format-GcPreciseNum $R.TtspWarnMs 0), (Format-GcPreciseNum $R.NonGcSafepointNoteMs 0))
    if (-not $Jvm.HasSp) {
        & $add 'ttsp' '安全点 (safepoint) の停止と到達時間 (TTSP)' -1 '-' $thr '安全点の行 (-Xlog:safepoint) がないため、GC 以外の停止・安全点に到達するまでの時間を判定できません。' 'JVM の起動オプションに -Xlog:safepoint=info を追加すると判定できます (例: -Xlog:gc*,safepoint:file=gc.log:time,uptimemillis:filecount=5,filesize=3M)。'
    }
    else {
        $lv = [Math]::Max(0, (Get-GcFindingSev $Jvm @('安全点での長い停止')))
        $ev = New-Object System.Collections.Generic.List[string]
        $ev.Add(('安全点 {0:N0} 回・合計 {1} 秒・最大 {2} ms' -f $st.SpCnt, (& $fmt ($st.SpSum / 1000) 2), (& $fmt $st.SpMax 1)))
        $dis = New-Object System.Collections.Generic.List[string]
        if ($d.TtspCnt -gt 0) {
            $ev.Add(('到達時間 P50 {0} ms・P99 {1} ms・最大 {2} ms ({3} {4})・{5} ms 以上 {6:N0} 回' -f (& $fmt $d.TtspP50 2), (& $fmt $d.TtspP99 2), (& $fmt $d.TtspMax 1), (Format-GcTime $d.TtspMaxTicks), $d.TtspMaxOp, (Format-GcPreciseNum $R.TtspNoteMs 0), $d.TtspGe))
            if ($d.TtspMax -ge $R.TtspWarnMs) { $lv = [Math]::Max($lv, 2) } elseif ($d.TtspMax -ge $R.TtspNoteMs) { $lv = [Math]::Max($lv, 1) }
            if ($d.TtspMax -ge $R.TtspNoteMs) { $dis.Add(('安全点に到達するまでに最大 {0} ms かかっています。この間、到達済みのスレッドは停止して待つため、GC の停止時間に加えて応答が遅れます。到達が遅いのは、安全点チェックが入らない長いループ (int カウンターの counted loop 等)・大きな配列のコピー・JNI 実行中などのスレッドがあるためです。' -f (& $fmt $d.TtspMax 1))) }
        }
        if ($d.NonGcCnt -gt 0) {
            $ev.Add(('GC 以外の安全点 {0:N0} 回・合計 {1} ms・最大 {2} ms ({3} {4})' -f $d.NonGcCnt, (& $fmt $d.NonGcSum 1), (& $fmt $d.NonGcMax 1), $d.NonGcMaxOp, (Format-GcTime $d.NonGcMaxTicks)))
            if ($d.NonGcMax -ge $R.NonGcSafepointNoteMs) { $lv = [Math]::Max($lv, 1); $dis.Add(('GC 以外の安全点 ({0}) で {1} ms 停止しています。スレッドダンプ・クラスの再定義・コードの最適化の解除などによる停止です。' -f $d.NonGcMaxOp, (& $fmt $d.NonGcMax 1))) }
        }
        if ($d.Ops.Count -gt 0) {
            $opArr = @($d.Ops.GetEnumerator() | Sort-Object { $_.Value[1] } -Descending | Select-Object -First 3 | ForEach-Object { '{0} {1:N0} 回 {2} ms' -f $_.Key, [int]$_.Value[0], (Format-GcNum $_.Value[1] 1) })
            $ev.Add(('停止時間の多い操作: {0}' -f ($opArr -join '、')))
        }
        if ($dis.Count -eq 0) { $dis.Add('安全点への到達は速く、GC 以外の長い停止もありません。') }
        & $add 'ttsp' '安全点 (safepoint) の停止と到達時間 (TTSP)' $lv ($ev -join ' ／ ') $thr ($dis -join ' ') '到達が遅い場合は、その時刻のスレッドダンプで長いループ・配列のコピーを行っているスレッドを確認してください (-Xlog:safepoint+stats や -XX:+SafepointTimeout -XX:SafepointTimeoutDelay=<ms> で遅いスレッドを特定できます)。'
    }

    # ----- 16. JVM の再起動 -----
    $thr = 'JVM の再起動: 警告 (GC所見と同じ)'
    if ($Jvm.Restarts.Count -gt 0) {
        $rt = @($Jvm.Restarts | Select-Object -First 3 | ForEach-Object { Format-GcTime $_ })
        & $add 'restart' 'JVM の再起動' 2 ('再起動 {0:N0} 回 ({1})' -f $Jvm.Restarts.Count, ($rt -join '、')) $thr '対象期間内に JVM が再起動しています。OutOfMemoryError やヘルスチェック失敗による ECS タスクの入れ替えが疑われます。再起動の前後で生存データ量・増加傾向は別々に扱っています。' '再起動の直前の server.log (OutOfMemoryError) と ECS タスクの停止理由を確認してください。'
    }
    elseif (-not $Jvm.HasMeasure) {
        & $add 'restart' 'JVM の再起動' -1 '対象期間内の測定記録なし' $thr '対象期間内に GC の測定記録がないため、JVM の再起動有無は評価できません。' '-'
    }
    else { & $add 'restart' 'JVM の再起動' 0 '再起動 0 回' $thr '対象期間内に JVM の再起動はありません。' '-' }

    # ----- 17. access_log (同じ ECS タスク) との突合せ -----
    $thr = ('GC 高負荷区間 = {0}区間内の最大停止 {1} ms 以上、または Full GC・退避失敗あり ／ 両群にリクエストがあり、高負荷区間の 5xx 率が比較先より高く、{2} 倍以上かつ 5xx {3} 件以上: 注意' -f $UnitText, (Format-GcPreciseNum $R.CorrPauseMs 0), (Format-GcPreciseNum $R.Corr5xxRatio 1), $R.Corr5xxMin)
    $hasAcc = $false
    for ($b = 0; $b -lt $Jvm.SeriesCount; $b++) { if ($null -ne $SeriesRows[$Jvm.SeriesFirst + $b][45]) { $hasAcc = $true; break } }
    if ($Jvm.UptimeOnly) {
        & $add 'corr' 'access_log との突合せ (同じ ECS タスク・同じ区間)' -1 'GC 時刻に ZIP 更新日時からの推定を含む' $thr 'GC と access_log の時刻を同じ区間で比較できる精度が確認できません。' 'GC ログに time デコレーターを追加し、access_log と同じタイムゾーンで出力してください。'
    }
    elseif (-not $hasAcc) {
        & $add 'corr' 'access_log との突合せ (同じ ECS タスク・同じ区間)' -1 '-' $thr 'GC の時系列と重なる同一タスクの access_log の記録がなく、リクエスト・5xx の関係を評価できません。' '-Section に task を含めて (画面では「タスク負荷分散」もチェックして) 実行すると、同じ ECS タスクの access_log の区間ごとのリクエスト数・5xx と突き合わせます。'
    }
    else {
        $hReq = 0L; $h5 = 0L; $hN = 0; $hWithReq = 0; $oReq = 0L; $o5 = 0L; $oN = 0; $oWithReq = 0
        $hot = New-Object System.Collections.Generic.List[string]
        for ($b = 0; $b -lt $Jvm.SeriesCount; $b++) {
            $row = $SeriesRows[$Jvm.SeriesFirst + $b]
            $req = [long]$row[45]; $e5 = [long]$row[46]
            $heavy = (($null -ne $row[13] -and [double]$row[13] -ge $R.CorrPauseMs) -or [int]$row[8] -gt 0 -or [int]$row[34] -gt 0)
            if ($heavy) {
                $hN++; $hReq += $req; $h5 += $e5
                if ($req -gt 0) { $hWithReq++ }
                if ($hot.Count -lt 5) {
                    $maxText = '最大停止の記録なし'
                    if ($null -ne $row[13]) { $maxText = ('最大停止 {0} ms' -f (& $fmt $row[13] 0)) }
                    $reqText = 'リクエスト記録なし'
                    if ($req -gt 0) { $reqText = ('リクエスト {0:N0}・5xx {1:N0}' -f $req, $e5) }
                    $hot.Add(('{0} ({1}・{2})' -f ([datetime]$row[4]).ToString('MM/dd HH:mm'), $maxText, $reqText))
                }
            }
            else {
                $oN++; $oReq += $req; $o5 += $e5
                if ($req -gt 0) { $oWithReq++ }
            }
        }
        $hRate = [double]::NaN; $oRate = [double]::NaN
        if ($hReq -gt 0) { $hRate = $h5 / $hReq * 100 }
        if ($oReq -gt 0) { $oRate = $o5 / $oReq * 100 }
        $hRateText = ''; $oRateText = ''
        if ($hReq -gt 0) { $hRateText = (' ({0}%)' -f (& $fmt $hRate 2)) }
        if ($oReq -gt 0) { $oRateText = (' ({0}%)' -f (& $fmt $oRate 2)) }
        $ev = ('高負荷 {0:N0} 区間 (リクエストあり {1:N0}) ／ リクエスト {2:N0}・5xx {3:N0}{4} ／ その他 {5:N0} 区間 (リクエストあり {6:N0}) ／ リクエスト {7:N0}・5xx {8:N0}{9}' -f
            $hN, $hWithReq, $hReq, $h5, $hRateText, $oN, $oWithReq, $oReq, $o5, $oRateText)
        if ($hot.Count -gt 0) { $ev += (' ／ 高負荷区間 (先頭 {0:N0} 件) : {1}' -f $hot.Count, ($hot -join '、')) }
        $lv = -1
        if ($hN -eq 0) { $dis = '観測期間内に比較基準を満たす GC 高負荷区間がありません。' }
        elseif ($hReq -eq 0) { $dis = '高負荷区間に比較できるリクエストがありません。' }
        elseif ($oReq -eq 0) { $dis = '比較先の区間にリクエストがなく、5xx 率の差を判定できません。' }
        else {
            $lv = 0
            $ev += (' ／ 5xx 率の差 {0} ポイント' -f (Format-GcRate ($hRate - $oRate) 2))
            $corrRatio = [double]::NaN
            if ($o5 -gt 0) {
                $corrRatio = ([double]$h5 * $oReq) / ([double]$o5 * $hReq)
                $ev += (' (高負荷 ÷ その他 {0} 倍)' -f (& $fmt $corrRatio 2))
            }
            $corrRatioOk = ($o5 -eq 0 -and $h5 -gt 0) -or ($o5 -gt 0 -and ([decimal]$h5 * [decimal]$oReq) -gt ([decimal]$o5 * [decimal]$hReq) -and [Math]::Round($corrRatio, 12) -ge $R.Corr5xxRatio)
            if ($h5 -ge $R.Corr5xxMin -and $corrRatioOk) {
                $lv = 1
                $dis = 'GC 高負荷区間と 5xx の増加が同じ時間帯に見られます。GC 停止の時刻、HTTP エラーの内容、負荷の変化を照合してください。'
                if ($o5 -eq 0) { $dis += ' 比較先にリクエストはありますが 5xx は 0 件のため、率の倍率は求めていません。' }
            }
            else { $dis = '高負荷区間とその他の区間で 5xx 率を比較しましたが、注意基準に達する差は見られませんでした。' }
        }
        $dis += (' (時刻は各ログの表示時刻を使うため、タイムゾーンの一致を確認してください。比較は{0}区間単位です)' -f $UnitText)
        & $add 'corr' 'access_log との突合せ (同じ ECS タスク・同じ区間)' $lv $ev $thr $dis 'GC時系列シートの access_log リクエスト数・5xx の列と、停止時間の合計・最大の列を並べて確認してください。'
    }

    return , $list.ToArray()
}

function Get-GcChartSummariesDeep {
    # GCグラフの追加のグラフ (9: 停止時間の分布 / 10: 安全点 または 目標超過) の「読み取れること」「評価」(GC考察と同じ判定)
    param($Jvm, $SeriesRows, [string]$UnitText, [string[]]$Kinds)
    $ins = $Jvm.Insights
    if ($null -eq $ins) { $ins = Get-GcInsights $Jvm $SeriesRows $UnitText; $Jvm.Insights = $ins }
    $byKey = @{}
    foreach ($it in $ins) { $byKey[$it.Key] = $it }
    $out = New-Object object[] $Kinds.Length
    for ($i = 0; $i -lt $Kinds.Length; $i++) {
        $k = $Kinds[$i]
        $src = 'pause'
        if ($k -eq 'sp') { $src = 'ttsp' }
        $it = $byKey[$src]
        $reading = $it.Evidence
        if ($k -eq 'dist' -or $k -eq 'tgt') {
            # 区間ごとの P99 の最大と、目標超過の多い区間
            $p99Max = [double]::NaN; $p99Dt = $null; $txMax = 0; $txDt = $null
            for ($b = 0; $b -lt $Jvm.SeriesCount; $b++) {
                $row = $SeriesRows[$Jvm.SeriesFirst + $b]
                if ($null -ne $row[42] -and ([double]::IsNaN($p99Max) -or [double]$row[42] -gt $p99Max)) { $p99Max = [double]$row[42]; $p99Dt = $row[4] }
                if ($null -ne $row[43] -and [int]$row[43] -gt $txMax) { $txMax = [int]$row[43]; $txDt = $row[4] }
            }
            if ($null -ne $p99Dt) { $reading += (' ／ {0}区間の P99 の最大 {1} ms [{2} 頃]' -f $UnitText, (Format-GcNum $p99Max 1), ([datetime]$p99Dt).ToString('MM/dd HH:mm')) }
            if ($null -ne $txDt) { $reading += (' ／ 目標超過の最多 {0} 回 [{1} 頃]' -f $txMax, ([datetime]$txDt).ToString('MM/dd HH:mm')) }
        }
        $level = $it.Level
        $evaluation = $it.Discussion
        if ($k -eq 'tgt') {
            # 目標超過・退避失敗・Full GC の回数: 停止時間の分布ではなく、回数の観点 (GC考察の 退避失敗・Full GC) で評価する
            $parts = New-Object System.Collections.Generic.List[string]
            $evals = New-Object System.Collections.Generic.List[string]
            $level = -1
            $ov = $null
            foreach ($s in $Jvm.Deep.Stats) { if ($s.Cat -eq -1) { $ov = $s } }
            if ($null -ne $ov -and $ov.Cnt -gt 0) {
                $parts.Add(('目標 {0} ms 超過 {1} 回 ({2}%)' -f (Format-GcPreciseNum $Jvm.Deep.Target), $ov.Over, (Format-GcNum ($ov.Over * 100.0 / $ov.Cnt) 2)))
                $ovPct = $ov.Over * 100.0 / $ov.Cnt
                $ovPctCmp = [Math]::Round($ovPct, 12)
                $lvT = 0
                if ($ovPctCmp -ge $script:GcRules.TargetExceedNotePct) { $lvT = 1 }
                if ($ovPctCmp -ge $script:GcRules.TargetExceedWarnPct) { $lvT = 2 }
                $level = $lvT
                if ($lvT -gt 0) { $evals.Add(('目標を超えた停止が {0}% あります。' -f (Format-GcNum $ovPct 1))) }
            }
            foreach ($ik in 'evac', 'full') {
                if ($level -lt 0 -or -not $byKey.ContainsKey($ik)) { continue }     # (停止の記録がない場合は評価不可)
                $ii = $byKey[$ik]
                $parts.Add(([string]$ii.Evidence -split ' ／ ')[0])
                if ($ii.Level -gt $level) { $level = $ii.Level }
                if ($ii.Level -ge 1) { $evals.Add([string]$ii.Discussion) }
            }
            if ($parts.Count -gt 0) { $reading = [string]::Join(' ／ ', $parts.ToArray()) }
            if ($level -lt 0) { $evaluation = '対象期間内に停止時間の分かる GC がないため判定できません。' }
            elseif ($evals.Count -eq 0) { $evaluation = '目標超過・退避失敗・Full GC はいずれも基準未満です (GC考察シートの各観点を参照)。' }
            else { $evaluation = [string]::Join(' ', $evals.ToArray()) }
        }
        $out[$i] = @{ Level = $level; Badge = (Get-GcLevelText $level); Reading = ($reading + '。'); Evaluation = $evaluation }
    }
    return , $out
}

#endregion

#region ---------- Excel(xlsx) 出力用関数 ----------

$script:ColNames = New-Object string[] 16384    # A ～ XFD (Excel の列数の上限。長い警告の続きの列にも使う)
for ($i = 0; $i -lt $script:ColNames.Length; $i++) {
    $colNo = $i + 1
    $colName = ''
    while ($colNo -gt 0) {
        $colRem = ($colNo - 1) % 26
        $colName = [string][char](65 + $colRem) + $colName
        $colNo = [int](($colNo - 1 - $colRem) / 26)
    }
    $script:ColNames[$i] = $colName
}
$script:RowSb = New-Object System.Text.StringBuilder 4096
# XML エスケープまたは除去が必要な文字 (含まれないセルはそのまま出力して高速化する)
$script:XmlSpecialChars = [char[]](@(38, 60, 62, 0xFFFE, 0xFFFF) + (0..8) + @(11, 12) + (14..31))
$script:XmlInvalidChars = [char[]](@(0xFFFE, 0xFFFF) + (0..8) + @(11, 12) + (14..31))
$script:SheetDefs = New-Object System.Collections.Generic.List[object]

# セルスタイル番号 (styles.xml の cellXfs の並びと一致させること)
$S_DEFAULT = 0; $S_TITLE = 1; $S_SECTION = 2; $S_HEADER = 3; $S_WRAP = 4; $S_TEXT = 5; $S_INT = 6; $S_DT = 7
$S_ALERT_B = 8; $S_ALERT_C = 9; $S_LABEL = 10; $S_NOTE = 11; $S_ALERT_NOTE = 12; $S_INT_ALERT_B = 13
$S_CENTER = 14; $S_INT_ALERT = 15; $S_INT_LABEL = 16; $S_UNIT_LABEL = 17; $S_UNIT_INPUT = 18
# グレーアウトしたシート (1 行マージ前の MW エラー) 用
$S_G_TITLE = 19; $S_G_HEADER = 20; $S_G_WRAP = 21; $S_G_TEXT = 22; $S_G_INT = 23; $S_G_DT = 24; $S_G_CENTER = 25
# 小数 (GC の停止時間・使用量など) / 所見の重要度
$S_DEC1 = 26; $S_DEC2 = 27; $S_DEC3 = 28; $S_SEV_CRIT = 29; $S_SEV_INFO = 30; $S_DEC1_ALERT = 31; $S_DT_MIN = 32
# 小数 2 桁 (警告・太字) / 数値の入力欄 (ECS突合せの試算) / 判定 (折り返し・中央: 均等・参考 / やや偏り・中 / 偏りあり・高)
$S_DEC2_ALERT = 33; $S_INPUT_NUM = 34; $S_JUDGE0 = 35; $S_JUDGE1 = 36; $S_JUDGE2 = 37
# XML フラグ強調 (<ErrorFlag> / <CA_ERRORFLG>): 見出し(バーガンディ背景・白太字) / エラー値(赤背景・濃赤太字) / 通常値(淡黄背景)
$S_HDR_FLAG = 38; $S_FLAG_ALERT = 39; $S_FLAG_NORM = 40
$SevStyles = @($S_SEV_INFO, $S_CENTER, $S_ALERT_C, $S_SEV_CRIT)      # 所見の重要度 (情報 / 注意 / 警告 / 重大) のスタイル
# グレーアウトするときのスタイルの置き換え (元のスタイル番号 → グレーのスタイル番号)
$GrayStyleMap = @{
    $S_TITLE = $S_G_TITLE; $S_NOTE = $S_NOTE; $S_ALERT_NOTE = $S_NOTE; $S_HEADER = $S_G_HEADER
    $S_WRAP = $S_G_WRAP; $S_ALERT_B = $S_G_WRAP; $S_TEXT = $S_G_TEXT; $S_INT = $S_G_INT; $S_INT_ALERT = $S_G_INT; $S_INT_ALERT_B = $S_G_INT
    $S_DT = $S_G_DT; $S_CENTER = $S_G_CENTER; $S_ALERT_C = $S_G_CENTER
}

function ConvertTo-XmlText {
    param([string]$Text)
    if ($Text.Length -gt $script:ExcelMaxCellChars) {
        $keep = $script:ExcelMaxCellChars - $script:TruncSuffix.Length
        if ($keep -lt 1) { $keep = $script:ExcelMaxCellChars }
        if ($keep -gt 1 -and [char]::IsHighSurrogate($Text[$keep - 1])) { $keep-- }
        $Text = $Text.Substring(0, $keep) + $script:TruncSuffix
    }
    if ($Text.IndexOfAny($script:XmlInvalidChars) -ge 0) { $Text = $script:ReXmlInvalid.Replace($Text, '') }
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
    # TabColor: シートの見出しの色 (RRGGBB。グレーアウトしたシートなど)
    param($Zip, [string]$Name, [double[]]$ColWidths, [int]$FreezeRow = 0, [switch]$Selected, [string]$ActiveCell, [string]$TabColor)

    $sheetNo = $script:SheetDefs.Count + 1
    $def = [pscustomobject]@{ No = $sheetNo; Name = $Name; FilterRef = $null; TitleRow = $FreezeRow; DrawingNo = 0 }
    $script:SheetDefs.Add($def)

    $entry = $Zip.CreateEntry(('xl/worksheets/sheet{0}.xml' -f $sheetNo), [System.IO.Compression.CompressionLevel]::Optimal)
    $sw = New-Object System.IO.StreamWriter($entry.Open(), $script:Utf8NoBom, 65536)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$sb.Append('<sheetPr>')
    if ($TabColor) { [void]$sb.Append('<tabColor rgb="FF').Append($TabColor).Append('"/>') }
    [void]$sb.Append('<pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"')
    if ($Selected -or $sheetNo -eq 1) { [void]$sb.Append(' tabSelected="1"') }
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
    if ($Row -gt $script:MaxSheetRows) { throw ('「{0}」が Excel の行数上限を超えます。解析対象を絞り込んでください。' -f $Sheet.Def.Name) }

    $sb = $script:RowSb
    $colNames = $script:ColNames
    $maxChars = $script:ExcelMaxCellChars
    $xmlSpec = $script:XmlSpecialChars
    $inv = $script:Inv
    [void]$sb.Clear()
    [void]$sb.Append('<row r="').Append($Row).Append('"')
    if ($Height -gt 0) { [void]$sb.Append(' ht="').Append($Height.ToString($inv)).Append('" customHeight="1"') }
    [void]$sb.Append('>')
    for ($i = 0; $i -lt $Values.Length; $i++) {
        $s = $Styles[$i]
        if ($s -lt 0) { continue }
        $v = $Values[$i]
        [void]$sb.Append('<c r="').Append($colNames[$i]).Append($Row).Append('" s="').Append($s).Append('"')
        if ($null -eq $v) {
            [void]$sb.Append('/>')
        }
        elseif ($v -is [string]) {
            if ($v.Length -eq 0) { [void]$sb.Append('/>') }
            else {
                if ($v.Length -gt $maxChars -or $v.IndexOfAny($xmlSpec) -ge 0) { $v = ConvertTo-XmlText $v }
                [void]$sb.Append(' t="inlineStr"><is><t xml:space="preserve">').Append($v).Append('</t></is></c>')
            }
        }
        elseif ($v -is [int] -or $v -is [long]) {
            [void]$sb.Append('><v>').Append($v.ToString($inv)).Append('</v></c>')
        }
        elseif ($v -is [datetime]) {
            [void]$sb.Append('><v>').Append($v.ToOADate().ToString('R', $inv)).Append('</v></c>')
        }
        elseif ($v -is [hashtable]) {
            if ($v.ContainsKey('N')) {
                # 数値を返す数式 (N は Excel が再計算するまでの表示値。$null の場合は値なし)
                [void]$sb.Append('><f>').Append((ConvertTo-XmlText $v.F)).Append('</f>')
                if ($null -ne $v.N) {
                    $dn = [double]$v.N
                    if (-not [double]::IsNaN($dn) -and -not [double]::IsInfinity($dn)) { [void]$sb.Append('<v>').Append($dn.ToString('R', $inv)).Append('</v>') }
                }
                [void]$sb.Append('</c>')
            }
            else {
                # 文字列を返す数式 (V は Excel が再計算するまでの表示値)
                [void]$sb.Append(' t="str"><f>').Append((ConvertTo-XmlText $v.F)).Append('</f><v>').Append((ConvertTo-XmlText $v.V)).Append('</v></c>')
            }
        }
        else {
            $dv = [double]$v
            if ([double]::IsNaN($dv) -or [double]::IsInfinity($dv)) { [void]$sb.Append('/>') }
            else { [void]$sb.Append('><v>').Append($dv.ToString('R', $inv)).Append('</v></c>') }
        }
    }
    [void]$sb.Append('</row>')
    $Sheet.Writer.Write($sb.ToString())
}

function Close-XlsxSheet {
    # ValidationXml: 入力規則 (<dataValidations> 要素) / CondFormatXml: 条件付き書式 (<conditionalFormatting> 要素の並び)
    param($Sheet, [string]$AutoFilterRef, [string[]]$Merges, [int]$DrawingNo = 0, [string]$ValidationXml, [string]$CondFormatXml)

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
    if ($CondFormatXml) { [void]$sb.Append($CondFormatXml) }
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

function Expand-WarningColumns {
    # 分析・一覧とも行データの位置 8 が本文。既存列の位置と 1 件 1 行の対応を保つ。
    param($Rows, [object[]]$Columns, [ref]$Note)
    $limit = $script:ExcelMaxCellChars
    $extra = 0
    $split = @{}
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $text = [string]$Rows[$i][8]
        if ($text.Length -le $limit) { continue }
        $parts = [System.Collections.Generic.List[string]]::new()
        for ($offset = 0; $offset -lt $text.Length; $offset += $length) {
            $length = [Math]::Min($limit, $text.Length - $offset)
            if ($offset + $length -lt $text.Length -and [char]::IsHighSurrogate($text[$offset + $length - 1])) { $length-- }
            $parts.Add($text.Substring($offset, $length))
        }
        $extra = [Math]::Max($extra, $parts.Count - 1)
        $split[$i] = $parts
    }
    if ($extra -eq 0) { return , $Columns }
    $Note.Value = '※ 1 セルに収まらない警告 (32,767 文字超) は、同じ行の右端の「警告の内容 (続き 2)」以降の列に続けて出力しています。'
    # Excel の列数の上限 (XFD 列) を超える分は出力できないため、最後の列の末尾に省略を示す (1 件の警告で約 5 億文字を超える場合だけ)
    $maxExtra = $script:ColNames.Length - $Columns.Length
    if ($extra -gt $maxExtra) {
        $extra = [Math]::Max(0, $maxExtra)
        foreach ($key in @($split.Keys)) {
            $parts = $split[$key]
            if ($parts.Count -le $extra + 1) { continue }
            $parts.RemoveRange($extra + 1, $parts.Count - $extra - 1)
            $lastPart = $parts[$extra]
            $keepLast = $lastPart.Length - $script:TruncSuffix.Length
            if ($keepLast -gt 1 -and [char]::IsHighSurrogate($lastPart[$keepLast - 1])) { $keepLast-- }
            $parts[$extra] = $lastPart.Substring(0, $keepLast) + $script:TruncSuffix
        }
        $Note.Value += (' Excel の列数の上限を超える部分は省略しています。')
    }
    $width = $Rows[0].Length
    for ($k = 0; $k -lt $extra; $k++) {
        $Columns += @{ H = ('警告の内容 (続き {0})' -f ($k + 2)); W = 60; S = $script:S_WRAP; I = ($width + $k) }
    }
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = [object[]]::new($width + $extra)
        [Array]::Copy($Rows[$i], $row, $width)
        if ($split.ContainsKey($i)) {
            $parts = $split[$i]
            $row[8] = $parts[0]
            for ($k = 1; $k -lt $parts.Count; $k++) { $row[$width + $k - 1] = $parts[$k] }
        }
        $Rows[$i] = $row
    }
    return , $Columns
}

function Write-TableSheet {
    # タイトル(1行目) / 注記(2行目) / 見出し(4行目) / データ(5行目～) の一覧シートを出力する
    # Columns: @{ H = 見出し; W = 列幅; S = スタイル番号; I = 行データ内の位置 (-1 は連番); SI = 行データ内のスタイル番号の位置 (省略可。セルごとにスタイルを変える場合) }
    # Gray: シートをグレーアウトする (見出しの色・文字色をグレーにする。参考として残すシート用)
    # Note2: 3 行目に出力する注記 (省略可)
    param($Zip, [string]$Name, [string]$Title, [string]$Note, [bool]$NoteIsAlert, [object[]]$Columns, $Rows, [switch]$Gray, [string]$Note2)

    $n = $Columns.Length
    $widths = New-Object double[] $n
    $styles = New-Object int[] $n
    $index = New-Object int[] $n
    $styleIdx = New-Object int[] $n
    $headers = New-Object object[] $n
    $hStyles = New-Object int[] $n
    $hasSi = $false
    for ($i = 0; $i -lt $n; $i++) {
        $widths[$i] = [double]$Columns[$i].W
        $styles[$i] = [int]$Columns[$i].S
        $index[$i] = [int]$Columns[$i].I
        $styleIdx[$i] = -1
        if ($Columns[$i].ContainsKey('SI')) { $styleIdx[$i] = [int]$Columns[$i].SI; $hasSi = $true }
        $headers[$i] = [string]$Columns[$i].H
        $hStyles[$i] = $script:S_HEADER
        if ($Columns[$i].ContainsKey('HS')) { $hStyles[$i] = [int]$Columns[$i].HS }
    }
    $titleStyle = $script:S_TITLE
    $noteStyle = $script:S_NOTE
    if ($NoteIsAlert) { $noteStyle = $script:S_ALERT_NOTE }
    $tab = $null
    if ($Gray) {
        # グレーアウト: スタイルをグレーのものに置き換える
        $map = $script:GrayStyleMap
        for ($i = 0; $i -lt $n; $i++) {
            $gs = $map[$styles[$i]]
            if ($null -ne $gs) { $styles[$i] = [int]$gs } else { $styles[$i] = $script:S_G_TEXT }
            $hStyles[$i] = $script:S_G_HEADER
        }
        $titleStyle = $script:S_G_TITLE
        $noteStyle = $script:S_NOTE
        $tab = $script:GrayTabColor
    }

    $sheet = Open-XlsxSheet -Zip $Zip -Name $Name -ColWidths $widths -FreezeRow 4 -TabColor $tab
    Write-XlsxRow $sheet 1 @($Title) @($titleStyle) 27
    Write-XlsxRow $sheet 2 @($Note) @($noteStyle)
    if ($Note2) { Write-XlsxRow $sheet 3 @($Note2) @($noteStyle) }
    Write-XlsxRow $sheet 4 $headers $hStyles 30

    $r = 4
    $maxSheetRows = $script:MaxSheetRows
    $sheetName = $sheet.Def.Name
    $writer = $sheet.Writer
    $sb = $script:RowSb
    $colNames = $script:ColNames
    $maxChars = $script:ExcelMaxCellChars
    $xmlSpec = $script:XmlSpecialChars
    $xmlInv = $script:XmlInvalidChars
    $reXmlInv = $script:ReXmlInvalid
    $inv = $script:Inv
    $colHead = [string[]]::new($n)
    $styleMid = [string[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) {
        $colHead[$i] = '<c r="' + $colNames[$i]
        $styleMid[$i] = '" s="' + $styles[$i].ToString($inv) + '"'
    }
    if ($script:Fast) {
        # 高速化の処理 (C#): 下の PowerShell の処理と同じ XML を書き出す (戻り値は最後の行の番号。Excel の行数の上限を超える場合は -1)
        $r = $script:FastSheet::WriteRows($writer, $Rows, 4, $maxSheetRows, $colHead, $styleMid, $styles, $index, $styleIdx, $hasSi, $maxChars, $xmlSpec, $xmlInv, $reXmlInv, $script:TruncSuffix)
        if ($r -lt 0) { throw ('「{0}」が Excel の行数上限を超えます。解析対象を絞り込んでください。' -f $sheetName) }
        $Rows = @()         # (書き出し済みのため、下の PowerShell の処理は行わない)
    }
    [void]$sb.Clear()
    foreach ($row in $Rows) {
        $r++
        if ($r -gt $maxSheetRows) { throw ('「{0}」が Excel の行数上限を超えます。解析対象を絞り込んでください。' -f $sheetName) }
        $rStr = $r.ToString($inv)
        [void]$sb.Append('<row r="').Append($rStr).Append('">')
        for ($i = 0; $i -lt $n; $i++) {
            $mid = $styleMid[$i]
            if ($hasSi -and $styleIdx[$i] -ge 0 -and $null -ne $row[$styleIdx[$i]]) {
                $s = [int]$row[$styleIdx[$i]]
                if ($s -lt 0) { continue }
                [void]$sb.Append($colHead[$i]).Append($rStr).Append('" s="').Append($s.ToString($inv)).Append('"')
            }
            else {
                if ($styles[$i] -lt 0) { continue }
                [void]$sb.Append($colHead[$i]).Append($rStr).Append($mid)
            }
            $idx = $index[$i]
            if ($idx -lt 0) {
                [void]$sb.Append('><v>').Append(($r - 4).ToString($inv)).Append('</v></c>')
                continue
            }
            $v = $row[$idx]
            if ($null -eq $v) {
                [void]$sb.Append('/>')
            }
            elseif ($v -is [string]) {
                if ($v.Length -eq 0) { [void]$sb.Append('/>') }
                else {
                    if ($v.Length -gt $maxChars) {
                        $keep = $maxChars - $script:TruncSuffix.Length
                        if ($keep -lt 1) { $keep = $maxChars }
                        if ($keep -gt 1 -and [char]::IsHighSurrogate($v[$keep - 1])) { $keep-- }
                        $v = $v.Substring(0, $keep) + $script:TruncSuffix
                    }
                    if ($v.IndexOfAny($xmlSpec) -ge 0) {
                        if ($v.IndexOfAny($xmlInv) -ge 0) { $v = $reXmlInv.Replace($v, '') }
                        $v = $v.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
                    }
                    [void]$sb.Append(' t="inlineStr"><is><t xml:space="preserve">').Append($v).Append('</t></is></c>')
                }
            }
            elseif ($v -is [int] -or $v -is [long]) {
                [void]$sb.Append('><v>').Append($v.ToString($inv)).Append('</v></c>')
            }
            elseif ($v -is [datetime]) {
                [void]$sb.Append('><v>').Append($v.ToOADate().ToString('R', $inv)).Append('</v></c>')
            }
            elseif ($v -is [hashtable]) {
                if ($v.ContainsKey('N')) {
                    [void]$sb.Append('><f>').Append((ConvertTo-XmlText $v.F)).Append('</f>')
                    if ($null -ne $v.N) {
                        $dn = [double]$v.N
                        if (-not [double]::IsNaN($dn) -and -not [double]::IsInfinity($dn)) { [void]$sb.Append('<v>').Append($dn.ToString('R', $inv)).Append('</v>') }
                    }
                    [void]$sb.Append('</c>')
                }
                else {
                    [void]$sb.Append(' t="str"><f>').Append((ConvertTo-XmlText $v.F)).Append('</f><v>').Append((ConvertTo-XmlText $v.V)).Append('</v></c>')
                }
            }
            else {
                $dv = [double]$v
                if ([double]::IsNaN($dv) -or [double]::IsInfinity($dv)) { [void]$sb.Append('/>') }
                else { [void]$sb.Append('><v>').Append($dv.ToString('R', $inv)).Append('</v></c>') }
            }
        }
        [void]$sb.Append('</row>')
        if ($sb.Length -ge 32768) {
            $writer.Write($sb.ToString())
            [void]$sb.Clear()
        }
    }
    if ($sb.Length -gt 0) {
        $writer.Write($sb.ToString())
        [void]$sb.Clear()
    }
    if ($r -eq 4) {
        $r++
        Write-XlsxRow $sheet $r @('該当するデータはありません。') @($noteStyle)
        Close-XlsxSheet $sheet $null $null
    }
    else {
        Close-XlsxSheet $sheet ('A4:' + $colNames[$n - 1] + $r) $null
    }
}

function Write-FlagOverviewSheet {
    # 一覧シートの概要: フラグ (<ErrorFlag> / <CA_ERRORFLG>) の値ごとの件数と、1 時間ごとの件数分布 (一覧の出力上限に関係なく全件を集計)
    #   Hours: [1 時間の開始 Ticks (0 = 時刻不明)] = [値] = 件数 / Values: [値] = 件数 / Total: 全件数 / Shown: 一覧シートに出力した行数
    #   HttpFiles: 指定した場合 (accesslog)、上段にアプリケーションの accesslog (XML) の HTTP 応答状況の表を出力する (Write-HttpStatusTable)
    param($Zip, [string]$Name, [string]$Title, [string]$FlagName, [string]$ListSheet, $Hours, $Values, [long]$Total, [long]$Shown, [string]$ScopeNote, [object[]]$HttpFiles = $null, [long]$Abnormal = -1)
    # 値の並び: 正常値 (空・0・false 等) → 異常値 (どちらも件数の多い順)。$FlagOverviewMaxCols を超える値は「その他」にまとめる
    # 内部キー (N / S:<単一値> / M:<値1>\n<値2>...) から直接正誤を判定し、表示名どうしが紛らわしい場合は明示的に区別する
    $ordCmp = [System.StringComparison]::Ordinal
    $singleSlashRaw = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $multiJoinedCount = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::Ordinal)
    foreach ($p in $Values.GetEnumerator()) {
        $k = $p.Key
        if ($k.StartsWith('S:', $ordCmp)) {
            $raw = $k.Substring(2)
            if ($raw.IndexOf(' / ', $ordCmp) -ge 0) { [void]$singleSlashRaw.Add($raw) }
        }
        elseif ($k.StartsWith('M:', $ordCmp)) {
            $joined = ($k.Substring(2).Split([char]10) -join ' / ')
            $mc = 0; [void]$multiJoinedCount.TryGetValue($joined, [ref]$mc)
            $multiJoinedCount[$joined] = $mc + 1
        }
    }
    $errMap = [System.Collections.Generic.Dictionary[string,bool]]::new([System.StringComparer]::Ordinal)
    $norm = New-Object System.Collections.Generic.List[object]
    $abn = New-Object System.Collections.Generic.List[object]
    $labelCount = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::Ordinal)
    foreach ($p in $Values.GetEnumerator()) {
        $k = $p.Key
        $isErr = $false
        $label = $script:FlagNoValue
        if ($k -ceq 'N') {
            $isErr = $false
            $label = $script:FlagNoValue
        }
        elseif ($k.StartsWith('S:', $ordCmp)) {
            $raw = $k.Substring(2)
            $isErr = Test-IsFlagError $raw
            if ($raw -ceq $script:FlagNoValue) { $label = ('"{0}" (実値)' -f $raw) }
            elseif ($raw.IndexOf(' / ', $ordCmp) -ge 0) { $label = ('{0} (単一値)' -f $raw) }
            else { $label = $raw }
        }
        elseif ($k.StartsWith('M:', $ordCmp)) {
            $raw = $k.Substring(2)
            $isErr = Test-IsFlagError $raw
            $parts = $raw.Split([char]10)
            $joined = ($parts -join ' / ')
            $partHasSep = $false
            foreach ($pt in $parts) { if ($pt.IndexOf(' / ', $ordCmp) -ge 0) { $partHasSep = $true; break } }
            $mc = 0; [void]$multiJoinedCount.TryGetValue($joined, [ref]$mc)
            if ($partHasSep -or $mc -gt 1) {
                $qParts = @($parts | ForEach-Object { '"' + $_.Replace('"', '\"') + '"' })
                $label = (($qParts -join ' / ') + ' (複数値)')
            }
            elseif ($singleSlashRaw.Contains($joined)) { $label = ($joined + ' (複数値)') }
            else { $label = $joined }
        }
        else {
            $isErr = ($k -cne $script:FlagNoValue) -and (Test-IsFlagError $k)
            $label = $k
        }
        $errMap[$k] = $isErr
        $lc = 0; [void]$labelCount.TryGetValue($label, [ref]$lc); $labelCount[$label] = $lc + 1
        $item = [pscustomobject]@{ Key = $k; Label = $label; Count = $p.Value; Err = $isErr }
        if ($isErr) { $abn.Add($item) } else { $norm.Add($item) }
    }
    foreach ($lst in @($norm, $abn)) {
        foreach ($it in $lst) {
            if ($labelCount[$it.Label] -gt 1) {
                if ($it.Key.StartsWith('S:', $ordCmp)) { $it.Label = ('"{0}" (単一値)' -f $it.Key.Substring(2).Replace('"', '\"')) }
                elseif ($it.Key.StartsWith('M:', $ordCmp)) {
                    $qParts = @($it.Key.Substring(2).Split([char]10) | ForEach-Object { '"' + $_.Replace('"', '\"') + '"' })
                    $it.Label = (($qParts -join ' / ') + ' (複数値)')
                }
            }
        }
    }
    $ordered = @(@($norm.ToArray() | Sort-Object -CaseSensitive -Property @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Label'; Descending = $false }, @{ Expression = 'Key'; Descending = $false }) +
        @($abn.ToArray() | Sort-Object -CaseSensitive -Property @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Label'; Descending = $false }, @{ Expression = 'Key'; Descending = $false }))
    $cols = @($ordered | Select-Object -First $script:FlagOverviewMaxCols)
    $rest = @($ordered | Select-Object -Skip $script:FlagOverviewMaxCols)
    # 値の列の位置 (大文字・小文字だけが違う値 (TRUE / true) も別の列にするため、序数比較の辞書を使う)
    $colIdx = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::Ordinal)
    for ($i = 0; $i -lt $cols.Length; $i++) { $colIdx[$cols[$i].Key] = $i }
    $nV = $cols.Length
    $hasRest = ($rest.Length -gt 0)
    $nCols = 1 + $nV + [int]$hasRest + 2
    $hasHttp = ($null -ne $HttpFiles -and $HttpFiles.Length -gt 0)
    $minCols = 5
    if ($hasHttp) { $minCols = 8 }
    $widths = New-Object double[] ([Math]::Max($nCols, $minCols))
    $widths[0] = 20
    for ($i = 1; $i -lt $widths.Length; $i++) { $widths[$i] = 13 }
    $widths[$nCols - 1] = 22                                 # 時間帯別の表の「異常 (…以外)」の列
    $sheet = Open-XlsxSheet -Zip $Zip -Name $Name -ColWidths $widths
    $sheet.Def.TitleRow = 0
    Write-XlsxRow $sheet 1 @($Title) @($script:S_TITLE) 27
    # 一覧シートには FlagName が正常値以外 (異常) の行だけを出力する。この概要は正常な行を含む全件を集計する
    $cut = ('一覧シートへの出力は {0} が 0 以外 (異常) の行だけの {1:N0} 行ですが、' -f $FlagName, $Shown)
    if ($Abnormal -ge 0 -and $Shown -lt $Abnormal) { $cut = ('一覧シートへの出力は {0} が 0 以外 (異常) の {1:N0} 行のうち {2:N0} 行 (出力上限) ですが、' -f $FlagName, $Abnormal, $Shown) }
    Write-XlsxRow $sheet 2 @(('{0} ／ {1}この概要は正常な行を含む全 {2:N0} 行を集計しています (一覧の出力条件・出力上限に関係なく全件) ／ 一覧は「{3}」シート' -f $ScopeNote, $cut, $Total, $ListSheet)) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @(('異常 = {0} が正常値 ({1}。大文字・小文字は区別しない) 以外の値 (一覧シートで赤く強調している値。値が複数ある行は、どれか 1 つでも異常なら異常) ／ 時間帯は 1 時間ごと (時刻のない行は直前のログの時刻。時刻が分からない行は「時刻不明」)' -f $FlagName, $script:FlagNormalText)) @($script:S_NOTE)

    # ■ アプリケーションの accesslog (XML) の HTTP 応答状況 (accesslog のみ。サマリーと同じ表)
    $merges = New-Object System.Collections.Generic.List[string]
    $r = 5
    if ($hasHttp) { $r = (Write-HttpStatusTable $sheet $r $HttpFiles $merges) + 2 }

    # ■ 値ごとの件数
    Write-XlsxRow $sheet $r @(('■ {0} の値ごとの件数' -f $FlagName), $null, $null, $null) @($script:S_SECTION, $script:S_SECTION, $script:S_SECTION, $script:S_SECTION) 22
    $r++
    Write-XlsxRow $sheet $r @(('{0} の値' -f $FlagName), '件数', '割合 (%)', '判定') @($script:S_HEADER, $script:S_HEADER, $script:S_HEADER, $script:S_HEADER) 22
    foreach ($it in $ordered) {
        $r++
        $share = $null
        if ($Total -gt 0) { $share = 100.0 * $it.Count / $Total }
        $judge = '正常'; $js = $script:S_CENTER; $cs = $script:S_INT
        if ($it.Err) { $judge = '異常'; $js = $script:S_FLAG_ALERT; $cs = $script:S_INT_ALERT }
        Write-XlsxRow $sheet $r @($it.Label, $it.Count, $share, $judge) @($script:S_TEXT, $cs, $script:S_DEC1, $js)
    }
    if ($ordered.Length -eq 0) {
        $r++
        Write-XlsxRow $sheet $r @('(対象の行なし)', 0, $null, '-') @($script:S_TEXT, $script:S_INT, $script:S_DEC1, $script:S_CENTER)
    }
    $r++
    Write-XlsxRow $sheet $r @('合計', $Total, $(if ($Total -gt 0) { 100.0 } else { $null }), '') @($script:S_LABEL, $script:S_INT_LABEL, $script:S_DEC1, $script:S_LABEL)

    # ■ 時間帯別 (1 時間ごと)
    $r += 2
    $secV = New-Object object[] $nCols
    $secS = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $secS[$i] = $script:S_SECTION }
    $secV[0] = ('■ 時間帯別の件数分布 ({0} の値ごと、1 時間ごと)' -f $FlagName)
    Write-XlsxRow $sheet $r $secV $secS 22
    $r++
    $hv = New-Object object[] $nCols
    $hs = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $hs[$i] = $script:S_HEADER }
    $hv[0] = '時間帯 (開始)'
    for ($i = 0; $i -lt $nV; $i++) {
        $hv[1 + $i] = ('{0}={1}' -f $FlagName, $cols[$i].Label)
        if ($cols[$i].Err) { $hs[1 + $i] = $script:S_HDR_FLAG }
    }
    if ($hasRest) { $hv[1 + $nV] = ('その他' + "`n" + ('({0} 種類)' -f $rest.Length)) }
    $hv[$nCols - 2] = '合計'
    $hv[$nCols - 1] = ('異常' + "`n" + '(' + $script:FlagErrorLabel + ')')
    $hs[$nCols - 1] = $script:S_HDR_FLAG
    Write-XlsxRow $sheet $r $hv $hs 32
    $hdrRow = $r
    # 時間帯の並び: 最初 ～ 最後の時間帯を連続して並べる (区間が多すぎる場合は件数のある時間帯のみ)。時刻不明は末尾
    $keys = New-Object System.Collections.Generic.List[long]
    $known = @($Hours.Keys | Where-Object { $_ -gt 0 } | Sort-Object)
    if ($known.Length -gt 0) {
        $span = [long](($known[$known.Length - 1] - $known[0]) / $script:HourTicks) + 1
        if ($span -le $script:FlagOverviewMaxHours) {
            for ($k = [long]0; $k -lt $span; $k++) { $keys.Add($known[0] + $k * $script:HourTicks) }
        }
        else { foreach ($k in $known) { $keys.Add([long]$k) } }
    }
    if ($Hours.ContainsKey([long]0)) { $keys.Add([long]0) }
    $rs = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $rs[$i] = $script:S_INT }
    $rs[0] = $script:S_DT_MIN
    $colTotals = New-Object long[] ($nCols)
    foreach ($hk in $keys) {
        $r++
        $vals = New-Object object[] $nCols
        $sts = [int[]]$rs.Clone()
        if ($hk -eq 0) { $vals[0] = '時刻不明'; $sts[0] = $script:S_TEXT } else { $vals[0] = [datetime]::new($hk) }
        $m = $null
        [void]$Hours.TryGetValue($hk, [ref]$m)
        $line = New-Object long[] $nCols
        if ($null -ne $m) {
            foreach ($p in $m.GetEnumerator()) {
                $ci = 0
                if ($colIdx.TryGetValue($p.Key, [ref]$ci)) { $line[1 + $ci] += $p.Value } else { $line[1 + $nV] += $p.Value }
                $line[$nCols - 2] += $p.Value
                $isErr = $false
                [void]$errMap.TryGetValue($p.Key, [ref]$isErr)
                if ($isErr) { $line[$nCols - 1] += $p.Value }
            }
        }
        for ($i = 1; $i -lt $nCols; $i++) {
            $vals[$i] = $line[$i]
            $colTotals[$i] += $line[$i]
            if ($i -le $nV -and $cols[$i - 1].Err -and $line[$i] -gt 0) { $sts[$i] = $script:S_INT_ALERT }
        }
        if ($line[$nCols - 1] -gt 0) { $sts[$nCols - 1] = $script:S_INT_ALERT }
        Write-XlsxRow $sheet $r $vals $sts
    }
    $r++
    $tv = New-Object object[] $nCols
    $ts = New-Object int[] $nCols
    for ($i = 0; $i -lt $nCols; $i++) { $ts[$i] = $script:S_INT_LABEL }
    $tv[0] = '合計'; $ts[0] = $script:S_LABEL
    for ($i = 1; $i -lt $nCols; $i++) { $tv[$i] = $colTotals[$i] }
    Write-XlsxRow $sheet $r $tv $ts
    $filter = $null
    if ($keys.Count -gt 0) { $filter = ('A{0}:{1}{2}' -f $hdrRow, $script:ColNames[$nCols - 1], ($r - 1)) }
    $mergeRefs = $null
    if ($merges.Count -gt 0) { $mergeRefs = $merges.ToArray() }
    Close-XlsxSheet $sheet $filter $mergeRefs
}

function Get-StylesXml {
    $t = $script:ColorText; $a = $script:ColorAccent; $w = $script:ColorAlert
    $fontTail = '<name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<numFmts count="6"><numFmt numFmtId="164" formatCode="yyyy/mm/dd\ hh:mm:ss.000"/><numFmt numFmtId="165" formatCode="#,##0"/>')
    [void]$sb.Append('<numFmt numFmtId="166" formatCode="#,##0.0"/><numFmt numFmtId="167" formatCode="#,##0.00"/><numFmt numFmtId="168" formatCode="#,##0.000"/>')
    [void]$sb.Append('<numFmt numFmtId="169" formatCode="yyyy/mm/dd\ hh:mm"/></numFmts>')
    # fonts: 0 標準 / 1 太字 / 2 タイトル / 3 見出し(白) / 4 警告太字 / 5 警告 / 6 セクション / 7 注記 / 8 タイトル(グレー) / 9 太字(グレー) / 10 標準(グレー) / 11 フラグ異常(濃赤太字)
    [void]$sb.Append('<fonts count="12">')
    [void]$sb.Append('<font><sz val="10"/><color rgb="FF' + $t + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF' + $t + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="16"/><color rgb="FF' + $a + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FFFFFFFF"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF' + $w + '"/>' + $fontTail)
    [void]$sb.Append('<font><sz val="10"/><color rgb="FF' + $w + '"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="12"/><color rgb="FF' + $a + '"/>' + $fontTail)
    [void]$sb.Append('<font><sz val="9"/><color rgb="FF7F7F7F"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="16"/><color rgb="FFA6A6A6"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF7F7F7F"/>' + $fontTail)
    [void]$sb.Append('<font><sz val="10"/><color rgb="FF8C8C8C"/>' + $fontTail)
    [void]$sb.Append('<font><b/><sz val="10"/><color rgb="FF9C0006"/>' + $fontTail)
    [void]$sb.Append('</fonts>')
    # fills: 0 なし / 1 gray125(予約) / 2 ネイビー / 3 ライトグレー / 4 グレー / 5 バーガンディ(フラグ見出し) / 6 赤(フラグ異常) / 7 淡黄(フラグ列)
    [void]$sb.Append('<fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $a + '"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FFEDEDED"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $w + '"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>')
    [void]$sb.Append('<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills>')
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
    [void]$sb.Append('<cellXfs count="41">')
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
    [void]$sb.Append((& $xf 0 8 0 0 'vertical="center"'))                                   # 19 タイトル (グレー)
    [void]$sb.Append((& $xf 0 9 4 1 'horizontal="center" vertical="center" wrapText="1"'))  # 20 表見出し (グレー)
    [void]$sb.Append((& $xf 0 10 0 1 'vertical="top" wrapText="1"'))                        # 21 文字列(折り返し・グレー)
    [void]$sb.Append((& $xf 0 10 0 1 'vertical="top"'))                                     # 22 文字列 (グレー)
    [void]$sb.Append((& $xf 165 10 0 1 'horizontal="right" vertical="top"'))                # 23 整数 (グレー)
    [void]$sb.Append((& $xf 164 10 0 1 'horizontal="left" vertical="top"'))                 # 24 日時 (グレー)
    [void]$sb.Append((& $xf 0 10 0 1 'horizontal="center" vertical="top"'))                 # 25 文字列(中央・グレー)
    [void]$sb.Append((& $xf 166 0 0 1 'horizontal="right" vertical="top"'))                 # 26 小数 1 桁
    [void]$sb.Append((& $xf 167 0 0 1 'horizontal="right" vertical="top"'))                 # 27 小数 2 桁
    [void]$sb.Append((& $xf 168 0 0 1 'horizontal="right" vertical="top"'))                 # 28 小数 3 桁
    [void]$sb.Append((& $xf 0 4 0 1 'horizontal="center" vertical="top"'))                  # 29 重要度: 重大 (警告・太字・中央)
    [void]$sb.Append((& $xf 0 7 0 1 'horizontal="center" vertical="top"'))                  # 30 重要度: 情報・良好 (注記・中央)
    [void]$sb.Append((& $xf 166 4 0 1 'horizontal="right" vertical="top"'))                 # 31 小数 1 桁 (警告・太字)
    [void]$sb.Append((& $xf 169 0 0 1 'horizontal="left" vertical="top"'))                  # 32 日時 (分まで)
    [void]$sb.Append((& $xf 167 4 0 1 'horizontal="right" vertical="top"'))                 # 33 小数 2 桁 (警告・太字)
    [void]$sb.Append((& $xf 166 1 0 3 'horizontal="center" vertical="center"'))             # 34 数値の入力欄 (小数 1 桁・太字・ネイビーの枠)
    [void]$sb.Append((& $xf 0 7 0 1 'horizontal="center" vertical="top" wrapText="1"'))     # 35 判定: 均等・参考 (注記・中央・折り返し)
    [void]$sb.Append((& $xf 0 5 0 1 'horizontal="center" vertical="top" wrapText="1"'))     # 36 判定: やや偏り・中 (警告・中央・折り返し)
    [void]$sb.Append((& $xf 0 4 0 1 'horizontal="center" vertical="top" wrapText="1"'))     # 37 判定: 偏りあり・高 (警告・太字・中央・折り返し)
    [void]$sb.Append((& $xf 0 3 5 1 'horizontal="center" vertical="center" wrapText="1"'))  # 38 フラグ強調見出し (バーガンディ背景・白太字)
    [void]$sb.Append((& $xf 0 11 6 1 'horizontal="center" vertical="top" wrapText="1"'))    # 39 フラグ異常値 (赤背景・濃赤太字・中央)
    [void]$sb.Append((& $xf 0 0 7 1 'horizontal="center" vertical="top" wrapText="1"'))     # 40 フラグ通常値 (淡黄背景・中央)
    [void]$sb.Append('</cellXfs>')
    [void]$sb.Append('<cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles>')
    # 条件付き書式 (GCグラフの各グラフ直下の「評価」セル用: 0 重大 / 1 警告 / 2 注意 / 3 良好・評価不可)
    [void]$sb.Append('<dxfs count="4">')
    [void]$sb.Append('<dxf><font><b/><color rgb="FF' + $w + '"/></font></dxf>')
    [void]$sb.Append('<dxf><font><b val="0"/><color rgb="FF' + $w + '"/></font></dxf>')
    [void]$sb.Append('<dxf><font><b val="0"/><color rgb="FF' + $t + '"/></font></dxf>')
    [void]$sb.Append('<dxf><font><b val="0"/><color rgb="FF7F7F7F"/></font></dxf>')
    [void]$sb.Append('</dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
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
    # グラフ。Kind: bar = 縦棒 (Stacked: 積み上げ / それ以外: 集合) / line = 折れ線 / area = 積み上げ面
    # Series: @{ Name = 凡例名; ValRef = 値の参照; Color = 色; Cache = 値のキャッシュ (数値の配列。NaN / $null は値なし。省略可);
    #            Dash = 破線にするか (基準線など。折れ線のみ) }
    # CatRef / ValRef にはセル範囲のほか、範囲を返す名前 ('シート名'!名前) も指定できる
    # TitleRef: タイトルを連動させるセル (指定時、Title はセルの値を Excel が読み込むまでの表示値)
    # CatCache / Series の Cache: 参照先の値のキャッシュ。Excel は開くときに参照先から読み直すが、
    #   名前の参照に対応していないアプリケーション (LibreOffice など) はキャッシュの値を表示する
    # CatNumCache: 項目が日時 (数値) の場合の項目のキャッシュ (OLE オートメーション日付)。CatFormat: 項目軸の日時の表示形式
    #   (項目軸は日付軸にせず、区間を等間隔に並べる)
    # ValMin: 数値軸の最小値 ($null は自動)。ValFormat: 数値軸の表示形式。PlotVisibleOnly: 非表示の行・列の値を描画しない
    # TickSkip: 項目軸のラベル・目盛りを表示する間隔 (項目の数。0 は自動)
    param([string]$Title, [string]$CatRef, [object[]]$Series, [bool]$Stacked, [int]$AxisId, [bool]$Outline = $true, [string]$TitleRef, [string[]]$CatCache,
        [string]$Kind = 'bar', [double[]]$CatNumCache, [string]$CatFormat = 'm/d h:mm', $ValMin = 0, [string]$ValFormat = '#,##0', [bool]$PlotVisibleOnly = $true, $ValMax = $null,
        [int]$TickSkip = 0)

    $txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>' + (Get-ChartTextXml 'a:defRPr' 900 $false $script:ColorText) + '</a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
    $numCat = ($null -ne $CatNumCache)
    $cb = New-Object System.Text.StringBuilder
    if ($numCat) {
        [void]$cb.Append('<c:cat><c:numRef><c:f>').Append($CatRef).Append('</c:f><c:numCache><c:formatCode>').Append((ConvertTo-XmlText $CatFormat)).Append('</c:formatCode>')
        [void]$cb.Append('<c:ptCount val="').Append($CatNumCache.Length).Append('"/>')
        for ($p = 0; $p -lt $CatNumCache.Length; $p++) {
            [void]$cb.Append('<c:pt idx="').Append($p).Append('"><c:v>').Append($CatNumCache[$p].ToString('R', $script:Inv)).Append('</c:v></c:pt>')
        }
        [void]$cb.Append('</c:numCache></c:numRef></c:cat>')
    }
    else {
        [void]$cb.Append('<c:cat><c:strRef><c:f>').Append($CatRef).Append('</c:f>')
        if ($null -ne $CatCache -and $CatCache.Length -gt 0) {
            [void]$cb.Append('<c:strCache><c:ptCount val="').Append($CatCache.Length).Append('"/>')
            for ($p = 0; $p -lt $CatCache.Length; $p++) {
                [void]$cb.Append('<c:pt idx="').Append($p).Append('"><c:v>').Append((ConvertTo-XmlText $CatCache[$p])).Append('</c:v></c:pt>')
            }
            [void]$cb.Append('</c:strCache>')
        }
        [void]$cb.Append('</c:strRef></c:cat>')
    }
    $catXml = $cb.ToString()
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
    [void]$sb.Append('<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>')
    if ($Kind -eq 'line') {
        [void]$sb.Append('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>')
    }
    elseif ($Kind -eq 'area') {
        [void]$sb.Append('<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>')
    }
    else {
        [void]$sb.Append('<c:barChart><c:barDir val="col"/>')
        if ($Stacked) { [void]$sb.Append('<c:grouping val="stacked"/>') } else { [void]$sb.Append('<c:grouping val="clustered"/>') }
        [void]$sb.Append('<c:varyColors val="0"/>')
    }
    for ($i = 0; $i -lt $Series.Length; $i++) {
        $s = $Series[$i]
        [void]$sb.Append('<c:ser><c:idx val="').Append($i).Append('"/><c:order val="').Append($i).Append('"/>')
        [void]$sb.Append('<c:tx><c:v>').Append((ConvertTo-XmlText $s.Name)).Append('</c:v></c:tx>')
        if ($Kind -eq 'line') {
            # 折れ線: 細い線 (1.5pt)・マーカーなし。基準線は細い破線
            if ($s.ContainsKey('Dash') -and $s.Dash) {
                [void]$sb.Append('<c:spPr><a:ln w="12700" cap="rnd"><a:solidFill><a:srgbClr val="').Append($s.Color).Append('"/></a:solidFill><a:prstDash val="dash"/><a:round/></a:ln></c:spPr>')
            }
            else {
                [void]$sb.Append('<c:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="').Append($s.Color).Append('"/></a:solidFill><a:round/></a:ln></c:spPr>')
            }
            [void]$sb.Append('<c:marker><c:symbol val="none"/></c:marker>')
        }
        elseif ($Kind -eq 'area') {
            # 積み上げ面: 面の境目に細い白い線
            [void]$sb.Append('<c:spPr><a:solidFill><a:srgbClr val="').Append($s.Color).Append('"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>')
        }
        else {
            [void]$sb.Append('<c:spPr><a:solidFill><a:srgbClr val="').Append($s.Color).Append('"/></a:solidFill>')
            # 棒同士の境目を示す白い輪郭線 (棒が細くなる場合は塗りが隠れるため付けない)
            if ($Outline) { [void]$sb.Append('<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>') }
            else { [void]$sb.Append('<a:ln><a:noFill/></a:ln></c:spPr>') }
            [void]$sb.Append('<c:invertIfNegative val="0"/>')
        }
        [void]$sb.Append($catXml)
        [void]$sb.Append('<c:val><c:numRef><c:f>').Append($s.ValRef).Append('</c:f>')
        if ($s.ContainsKey('Cache') -and $null -ne $s.Cache) {
            $cache = $s.Cache
            [void]$sb.Append('<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="').Append($cache.Length).Append('"/>')
            for ($p = 0; $p -lt $cache.Length; $p++) {
                $cv = $cache[$p]
                if ($null -eq $cv) { continue }
                $dv = [double]$cv
                if ([double]::IsNaN($dv)) { continue }
                [void]$sb.Append('<c:pt idx="').Append($p).Append('"><c:v>').Append($dv.ToString('R', $script:Inv)).Append('</c:v></c:pt>')
            }
            [void]$sb.Append('</c:numCache>')
        }
        [void]$sb.Append('</c:numRef></c:val>')
        if ($Kind -eq 'line') { [void]$sb.Append('<c:smooth val="0"/>') }
        [void]$sb.Append('</c:ser>')
    }
    if ($Kind -eq 'line') {
        [void]$sb.Append('<c:marker val="1"/><c:axId val="').Append($AxisId).Append('"/><c:axId val="').Append($AxisId + 1).Append('"/></c:lineChart>')
    }
    elseif ($Kind -eq 'area') {
        [void]$sb.Append('<c:axId val="').Append($AxisId).Append('"/><c:axId val="').Append($AxisId + 1).Append('"/></c:areaChart>')
    }
    else {
        if ($Stacked) { [void]$sb.Append('<c:gapWidth val="40"/><c:overlap val="100"/>') } else { [void]$sb.Append('<c:gapWidth val="80"/><c:overlap val="0"/>') }
        [void]$sb.Append('<c:axId val="').Append($AxisId).Append('"/><c:axId val="').Append($AxisId + 1).Append('"/></c:barChart>')
    }
    # 項目軸 (日時の項目も日付軸にはせず、区間を等間隔に並べる)
    [void]$sb.Append('<c:catAx><c:axId val="').Append($AxisId).Append('"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>')
    if ($numCat) { [void]$sb.Append('<c:numFmt formatCode="').Append((ConvertTo-XmlText $CatFormat)).Append('" sourceLinked="0"/>') }
    else { [void]$sb.Append('<c:numFmt formatCode="General" sourceLinked="0"/>') }
    [void]$sb.Append('<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>')
    [void]$sb.Append('<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill></a:ln></c:spPr>').Append($txPr)
    [void]$sb.Append('<c:crossAx val="').Append($AxisId + 1).Append('"/><c:crosses val="autoZero"/>')
    if ($numCat) { [void]$sb.Append('<c:auto val="0"/>') } else { [void]$sb.Append('<c:auto val="1"/>') }
    [void]$sb.Append('<c:lblAlgn val="ctr"/><c:lblOffset val="100"/>')
    if ($TickSkip -gt 1) { [void]$sb.Append('<c:tickLblSkip val="').Append($TickSkip).Append('"/><c:tickMarkSkip val="').Append($TickSkip).Append('"/>') }
    [void]$sb.Append('<c:noMultiLvlLbl val="0"/></c:catAx>')
    # 数値軸
    [void]$sb.Append('<c:valAx><c:axId val="').Append($AxisId + 1).Append('"/><c:scaling><c:orientation val="minMax"/>')
    if ($null -ne $ValMax) { [void]$sb.Append('<c:max val="').Append(([double]$ValMax).ToString('R', $script:Inv)).Append('"/>') }
    if ($null -ne $ValMin) { [void]$sb.Append('<c:min val="').Append(([double]$ValMin).ToString('R', $script:Inv)).Append('"/>') }
    [void]$sb.Append('</c:scaling><c:delete val="0"/><c:axPos val="l"/>')
    [void]$sb.Append('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E0E0E0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>')
    [void]$sb.Append('<c:numFmt formatCode="').Append((ConvertTo-XmlText $ValFormat)).Append('" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>')
    [void]$sb.Append('<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>').Append($txPr)
    $between = 'between'
    if ($Kind -eq 'area') { $between = 'midCat' }
    [void]$sb.Append('<c:crossAx val="').Append($AxisId).Append('"/><c:crosses val="autoZero"/><c:crossBetween val="').Append($between).Append('"/></c:valAx>')
    [void]$sb.Append('<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>')
    [void]$sb.Append('<c:legend><c:legendPos val="b"/><c:overlay val="0"/>').Append($txPr).Append('</c:legend>')
    $blanks = 'gap'
    if ($Kind -eq 'line') { $blanks = 'span' } elseif ($Kind -eq 'area') { $blanks = 'zero' }
    $pvo = '1'
    if (-not $PlotVisibleOnly) { $pvo = '0' }
    [void]$sb.Append('<c:plotVisOnly val="').Append($pvo).Append('"/><c:dispBlanksAs val="').Append($blanks).Append('"/></c:chart>')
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

#region ---------- タスク負荷分散 (集計) ----------
# tracelog (ファイル名の IP アドレス = タスク) / access_log (mid/<ECSタスクID>/ = タスク) の分ごとのリクエスト数から、
# 集計元・コンテナ・ECS サービスごとに、タスク別のリクエスト数・割合・偏り・ピーク (1 分 / 1 時間) と、
# 1 タスクに集中した場合の負荷 (= 同時刻の全タスクの合計) を求める

$TaskSrcLabels = @{ ACCESS = 'access_log (ECS タスクID 別)'; TRACE = 'tracelog (IP アドレス別)' }
$TaskSrcShort = @{ ACCESS = 'access_log'; TRACE = 'tracelog' }
$TaskJudgeStyles = @($S_JUDGE0, $S_JUDGE1, $S_JUDGE2)             # 判定のレベル (0 均等・平均的 / 1 やや偏り / 2 偏りあり) のスタイル
$TaskPrioLabels = @('参考', '中', '高')                            # ECS突合せ: 確認の優先度
$TaskPrioStyles = @($S_JUDGE0, $S_JUDGE1, $S_JUDGE2)

function Get-TaskLoad {
    # ファイルのタスク (集計元 / コンテナ / サービス / ECS タスクID または IP アドレス) の集計先を返す (なければ作成する)
    param($File)
    $tl = $File.TaskLoad
    if ($null -ne $tl) { return $tl }
    $key = $File.TaskSrc + '|' + $File.Container + '|' + $File.Service + '|' + $File.TaskKey
    if (-not $script:TaskLoads.TryGetValue($key, [ref]$tl)) {
        # 分ごとの件数の区分: access_log = 0 リクエスト / 1 4xx / 2 5xx / 3 ヘルスチェック、tracelog = 抽出区分ごとの行数 + タイムスタンプ付きの行数
        $width = 4
        if ($File.TaskSrc -eq 'TRACE') { $width = $script:TraceKeywords.Length + 1 }
        $taskId = ''
        if ($File.TaskSrc -eq 'ACCESS' -or $File.Kind -eq 'MW') { $taskId = $File.TaskKey }
        $tl = @{
            Src = $File.TaskSrc; Container = $File.Container; Service = $File.Service; Key = $File.TaskKey; Ip = $File.TaskIp; TaskId = $taskId
            Width = $width
            Files = (New-Object System.Collections.Generic.List[object])
            Min = (New-Object 'System.Collections.Generic.Dictionary[long,int[]]')
            Zones = (New-Object System.Collections.Generic.List[string])
            Unparsed = 0; NoStatus = 0; Sampled = 0
            IpCounts = (New-Object 'System.Collections.Generic.Dictionary[string,int]')
        }
        $script:TaskLoads.Add($key, $tl)
    }
    $tl.Files.Add($File)
    $File.TaskLoad = $tl
    $File.TaskCounts = New-Object long[] $tl.Width
    return $tl
}

function Get-TaskShortId {
    # グラフ・表の表示名: ECS タスクID (32 桁の 16 進数など) は先頭 8 文字
    param([string]$Key)
    if ($Key.Length -ge 32 -and $Key -match '^[0-9a-fA-F-]+$') { return $Key.Substring(0, 8) }
    return $Key
}

function Get-TaskZoneOffset {
    # access_log のタイムゾーン (+0900 / +09:00 / Z) の時差 (範囲外・解釈できない場合は $null)
    param([string]$Zone)
    if ($Zone -ceq 'Z') { return [TimeSpan]::Zero }
    $m = [regex]::Match($Zone, '^(?<s>[+-])(?<h>\d{2}):?(?<m>\d{2})$')
    if (-not $m.Success) { return $null }
    $hh = [int]$m.Groups['h'].Value
    $mm = [int]$m.Groups['m'].Value
    if ($hh -gt 14 -or $mm -gt 59 -or ($hh -eq 14 -and $mm -gt 0)) { return $null }
    $ts = [TimeSpan]::new($hh, $mm, 0)
    if ($m.Groups['s'].Value -eq '-') { $ts = $ts.Negate() }
    return $ts
}

function Get-TaskNum {
    # セルに出力する数値 (NaN・無限大は $null)
    param([double]$Value)
    if ([double]::IsNaN($Value) -or [double]::IsInfinity($Value)) { return $null }
    return $Value
}

function Get-TaskDate {
    # Ticks の日時 (不明な場合は $null)
    param([long]$Ticks)
    if ($Ticks -le 0 -or $Ticks -eq [long]::MaxValue) { return $null }
    return [datetime]::new($Ticks)
}

function Get-TaskUtc {
    # ログの時刻を UTC に換算した日時 (タイムゾーンが不明な場合は $null)
    param($G, [long]$Ticks)
    if ($null -eq $G.ZoneOffset -or $Ticks -le 0 -or $Ticks -eq [long]::MaxValue) { return $null }
    return [datetime]::new(($Ticks - $G.ZoneOffset.Ticks))
}

function Get-TaskTimeText {
    param([long]$Ticks, [string]$Format = 'yyyy/MM/dd HH:mm')
    if ($Ticks -le 0 -or $Ticks -eq [long]::MaxValue) { return '' }
    return ([datetime]::new($Ticks)).ToString($Format)
}

function Get-TaskPeriodText {
    # 期間の表示 (開始 ～ 終了の 2 行。終了が同じ年の場合は年を省く。Short: 開始も月日から)
    param([long]$First, [long]$Last, [switch]$Short)
    $a = [datetime]::new($First)
    $b = [datetime]::new($Last)
    $f1 = 'yyyy/MM/dd HH:mm'
    $f2 = 'yyyy/MM/dd HH:mm'
    if ($Short -or $a.Year -eq $b.Year) { $f2 = 'MM/dd HH:mm' }
    if ($Short) { $f1 = 'MM/dd HH:mm' }
    $fmt = '{0}' + "`n" + '～ {1}'
    return ($fmt -f $a.ToString($f1), $b.ToString($f2))
}

function Get-TaskRange {
    # タスクの、From から To の直前までのリクエスト数 (計数の基準の件数)
    param($Task, [long]$From, [long]$To)
    if ($From -le $Task.LifeFirst -and $To -gt $Task.LifeLast) { return [long]$Task.Total }
    $c = [long]0
    $arr = $null
    $b = $Task.Basis
    $min = $Task.Min
    $step = $script:MinuteTicks
    for ($m = $From - ($From % $step); $m -lt $To; $m += $step) {
        if ($min.TryGetValue($m, [ref]$arr)) { $c += $arr[$b] }
    }
    return $c
}

function Get-TaskFairShare {
    # タスク T の、From から To の直前までの「均等に分散した場合の件数」
    # (各分の全タスクの合計を、その分に稼働していたタスクで均等に分けた件数を、T が稼働していた分だけ合計する)
    param($G, $T, [long]$From, [long]$To)
    if ($To -le $From) { return 0.0 }
    if ($From -le $T.LifeFirst -and $To -gt $T.LifeLast) { return [double]$T.Even }
    $step = $script:MinuteTicks
    $first = [Math]::Max($From - ($From % $step), $T.LifeFirst)
    $last = [Math]::Min(($To - 1) - (($To - 1) % $step), $T.LifeLast)
    if ($first -gt $last) { return 0.0 }
    if ($G.ContainsKey('FairKeys') -and $null -ne $G.FairKeys) {
        $fKeys = $G.FairKeys
        if ($fKeys.Length -eq 0) { return 0.0 }
        $idx = [Array]::BinarySearch($fKeys, $first)
        if ($idx -lt 0) { $idx = -bnot $idx }
        $fParts = $G.FairParts
        $sum = 0.0
        for ($i = $idx; $i -lt $fKeys.Length -and $fKeys[$i] -le $last; $i++) {
            $sum += $fParts[$i]
        }
        return $sum
    }
    $sum = 0.0
    $tot = [long]0
    for ($m = $first; $m -le $last; $m += $step) {
        if (-not $G.TotalMin.TryGetValue($m, [ref]$tot)) { continue }
        $na = 0
        foreach ($x in $G.Tasks) { if ($x.LifeFirst -le $m -and $x.LifeLast -ge $m) { $na++ } }
        if ($na -gt 0) { $sum += $tot / [double]$na }
    }
    return $sum
}

function Get-TaskPeakInfo {
    # From から Span の間の、タスク別の件数と、合計 (= 1 タスクに集中した場合)・稼働タスク数・最大・最小・1 タスク平均
    param([object[]]$Tasks, [long]$From, [long]$Span)
    $to = $From + $Span
    $counts = New-Object long[] $Tasks.Length
    $total = [long]0; $act = 0
    $maxV = [long]0; $maxTask = $null; $minV = [long]0; $minTask = $null
    for ($i = 0; $i -lt $Tasks.Length; $i++) {
        $t = $Tasks[$i]
        $c = Get-TaskRange $t $From $to
        $counts[$i] = $c
        $total += $c
        if ($t.LifeFirst -lt $to -and $t.LifeLast -ge $From) {
            $act++
            if ($null -eq $maxTask -or $c -gt $maxV) { $maxV = $c; $maxTask = $t }
            if ($null -eq $minTask -or $c -lt $minV) { $minV = $c; $minTask = $t }
        }
    }
    $avg = [double]::NaN
    if ($act -gt 0) { $avg = $total / [double]$act }
    return @{ Ticks = $From; Span = $Span; Total = $total; Tasks = $Tasks; Counts = $counts; Active = $act; Max = $maxV; MaxTask = $maxTask; Min = $minV; MinTask = $minTask; Avg = $avg }
}

function Get-TaskJudge {
    # サービス (集計元) の判定: @(表示, レベル (0 均等 / 1 やや偏り / 2 偏りあり))
    param($G)
    if ($G.N -le 1) { return , @('分散なし (1 タスク)', 1) }
    if (-not $G.HasSharedMinute) { return , @('判定不可 (同時稼働中のリクエストなし)', 0) }
    if ($G.EligibleCount -le 1) { return , @('判定不可 (判定対象が 1 タスク以下)', 0) }
    $level = 0
    if ($G.RatioMax -ge $script:TaskBalanceWarn -or $G.RatioMin -le $script:TaskBalanceWarnLow) { $level = 2 }
    elseif ($G.RatioMax -ge $script:TaskBalanceNote -or $G.RatioMin -le $script:TaskBalanceNoteLow) { $level = 1 }
    $text = @('均等', 'やや偏り', '偏りあり')[$level]
    if ($G.MeanCount -lt $script:TaskMinMeanCount) {
        $text += ' (参考: 件数が少ない)'
        if ($level -gt 1) { $level = 1 }
    }
    return , @($text, $level)
}

function Get-TaskJudgeTask {
    # タスクの判定: @(表示, レベル)。リクエスト数 ÷ 均等に分散した場合の件数 (平均との比) で判定する
    param($T, $G)
    if ($T.Total -eq 0) { return , @('リクエストなし', 2) }
    if ($G.N -le 1) { return , @('-', 0) }
    if (-not $G.HasSharedMinute) { return , @('判定不可 (同時稼働中のリクエストなし)', 0) }
    if (-not $T.Eligible) { return , @('ログの期間が短い (判定の対象外)', 1) }
    $r = $T.Ratio
    $res = @('平均的', 0)
    if ($r -ge $script:TaskBalanceWarn) { $res = @('多い (偏り)', 2) }
    elseif ($r -ge $script:TaskBalanceNote) { $res = @('やや多い', 1) }
    elseif ($r -le $script:TaskBalanceWarnLow) { $res = @('少ない (偏り)', 2) }
    elseif ($r -le $script:TaskBalanceNoteLow) { $res = @('やや少ない', 1) }
    if ($G.MeanCount -lt $script:TaskMinMeanCount -and $res[1] -gt 0) {
        $res[0] = $res[0] + ' (参考)'
        $res[1] = 1
    }
    if ($T.Short) {
        $res[0] = $res[0] + ' ／ ログの期間が短い'
        if ($res[1] -lt 1) { $res[1] = 1 }
    }
    return , $res
}

function New-TaskGroup {
    # 集計元・コンテナ・サービスが同じタスクをまとめて、タスク別・サービス全体の統計を求める (リクエストがない場合は $null)
    param([object[]]$Tasks)
    $minT = $script:MinuteTicks
    $hourT = 60 * $minT
    $src = $Tasks[0].Src
    $width = $Tasks[0].Width

    # 計数の基準: access_log はリクエスト (ヘルスチェックを除く)。tracelog は抽出区分のうちサービス内で最初に件数のある区分 (なければタイムスタンプ付きの行)
    $basis = 0
    $basisText = ('access_log の 1 行 = 1 リクエスト ({0} を含む行 (ELB のヘルスチェック) と、リクエストのパスが {1} の行は除く。ただし JMeter の User-Agent の {1} はリクエストに含める)' -f $script:TaskHealthWord, $script:MwAccessHealthPath)
    if ($src -eq 'TRACE') {
        $sums = New-Object long[] $width
        foreach ($t in $Tasks) {
            foreach ($arr in $t.Min.Values) { for ($k = 0; $k -lt $width; $k++) { $sums[$k] += $arr[$k] } }
        }
        $basis = $width - 1
        $basisText = 'タイムスタンプ付きの行 = 1 リクエスト (抽出条件に一致する行がないため、ログの行数で代用)'
        for ($k = 0; $k -lt $width - 1; $k++) {
            if ($sums[$k] -gt 0) {
                $basis = $k
                $basisText = ('{0} と {1} を含む行 = 1 リクエスト' -f $script:TraceRequired, $script:TraceKeywords[$k])
                break
            }
        }
    }

    $gTotal = [long]0; $g4 = [long]0; $g5 = [long]0; $gh = [long]0; $unparsed = 0; $noStatus = 0
    $reqFirst = [long]::MaxValue; $reqLast = [long]0
    $totalMin = New-Object 'System.Collections.Generic.Dictionary[long,long]'
    $totalHour = New-Object 'System.Collections.Generic.Dictionary[long,long]'
    $zones = New-Object System.Collections.Generic.List[string]
    $live = New-Object System.Collections.Generic.List[object]
    foreach ($t in $Tasks) {
        $total = [long]0; $c4 = [long]0; $c5 = [long]0; $ch = [long]0
        $tf = [long]::MaxValue; $tz = [long]0; $pk = [long]0; $pv = [long]0
        $hours = New-Object 'System.Collections.Generic.Dictionary[long,long]'
        $err5 = New-Object 'System.Collections.Generic.Dictionary[long,long]'
        foreach ($p in $t.Min.GetEnumerator()) {
            $mk = $p.Key
            $arr = $p.Value
            $hk = $mk - ($mk % $hourT)
            if ($src -eq 'ACCESS') {
                $c4 += $arr[1]; $c5 += $arr[2]; $ch += $arr[3]
                if ($arr[2] -gt 0) { $cur = [long]0; [void]$err5.TryGetValue($hk, [ref]$cur); $err5[$hk] = $cur + $arr[2] }
            }
            $v = [long]$arr[$basis]
            if ($v -le 0) { continue }
            $total += $v
            if ($mk -lt $tf) { $tf = $mk }
            if ($mk -gt $tz) { $tz = $mk }
            if ($v -gt $pv -or ($v -eq $pv -and $mk -lt $pk)) { $pk = $mk; $pv = $v }
            $cur = [long]0; [void]$totalMin.TryGetValue($mk, [ref]$cur); $totalMin[$mk] = $cur + $v
            $cur = [long]0; [void]$hours.TryGetValue($hk, [ref]$cur); $hours[$hk] = $cur + $v
            $cur = [long]0; [void]$totalHour.TryGetValue($hk, [ref]$cur); $totalHour[$hk] = $cur + $v
        }
        # 稼働期間: ログの期間 (ファイルの最初・最後の時刻) とリクエストの期間を合わせた範囲 (分単位)
        #   ファイルの期間は対象期間 (ログの終了日の 0:00 ～ 終了時刻) の範囲に切り詰める (対象期間の外だけのファイルは含めない)
        $lf = [long]::MaxValue; $ll = [long]0
        foreach ($f in $t.Files) {
            $ff = [long]0; $fz = [long]0
            if ($null -ne $f.First) { $ff = $f.First.Ticks }
            if ($null -ne $f.Last) { $fz = $f.Last.Ticks }
            if ($script:WinOn) {
                if (($fz -gt 0 -and $fz -lt $script:WinStart) -or ($ff -gt $script:WinEnd)) { continue }
                if ($ff -gt 0 -and $ff -lt $script:WinStart) { $ff = $script:WinStart }
                if ($fz -gt $script:WinEnd) { $fz = $script:WinEnd }
            }
            if ($ff -gt 0 -and $ff -lt $lf) { $lf = $ff }
            if ($fz -gt $ll) { $ll = $fz }
        }
        if ($total -gt 0) {
            if ($tf -lt $lf) { $lf = $tf }
            if ($tz -gt $ll) { $ll = $tz }
        }
        if ($ll -le 0 -or $lf -eq [long]::MaxValue) { continue }      # 時刻の分かるログがないタスクは対象外
        $lf -= $lf % $minT
        $ll -= $ll % $minT
        $phk = [long]0; $phv = [long]0
        foreach ($p in $hours.GetEnumerator()) { if ($p.Value -gt $phv -or ($p.Value -eq $phv -and $p.Key -lt $phk)) { $phk = $p.Key; $phv = $p.Value } }
        $t.Basis = $basis; $t.Total = $total; $t.C4xx = $c4; $t.C5xx = $c5; $t.Health = $ch
        $t.ReqFirst = $tf; $t.ReqLast = $tz; $t.PeakMin = $pk; $t.PeakMinCount = $pv; $t.PeakHour = $phk; $t.PeakHourCount = $phv
        $t.Hours = $hours; $t.Err5Hours = $err5
        $t.LifeFirst = $lf; $t.LifeLast = $ll; $t.LifeMinutes = [long](($ll - $lf) / $minT) + 1
        $t.MatchTask = $null; $t.MatchMethod = ''; $t.MatchScore = [double]::NaN; $t.MatchConf = ''
        $t.SeriesIdx = -1; $t.Color = $script:TaskOtherColor
        $live.Add($t)
        $gTotal += $total; $g4 += $c4; $g5 += $c5; $gh += $ch
        $unparsed += $t.Unparsed; $noStatus += $t.NoStatus
        if ($total -gt 0) {
            if ($tf -lt $reqFirst) { $reqFirst = $tf }
            if ($tz -gt $reqLast) { $reqLast = $tz }
        }
        foreach ($z in $t.Zones) { if (-not $zones.Contains($z)) { $zones.Add($z) } }
    }
    if ($gTotal -le 0 -or $live.Count -eq 0) { return $null }

    $liveTasks = @($live.ToArray() | Sort-Object { $_.LifeFirst }, { $_.Key })
    $n = $liveTasks.Length
    $winF = [long]::MaxValue; $winL = [long]0
    foreach ($t in $liveTasks) {
        if ($t.LifeFirst -lt $winF) { $winF = $t.LifeFirst }
        if ($t.LifeLast -gt $winL) { $winL = $t.LifeLast }
    }
    $winMin = [long](($winL - $winF) / $minT) + 1

    # 表示名 (tracelog は IP アドレス、access_log は ECS タスクID の先頭 8 文字)
    $usedLabels = @{}
    foreach ($t in $liveTasks) {
        if ($t.Src -eq 'TRACE' -and $t.TaskId.Length -eq 0 -and $t.Ip.Length -gt 0) { $label = $t.Ip } else { $label = Get-TaskShortId $t.Key }
        if ($usedLabels.ContainsKey($label)) { $label = $t.Key }
        $usedLabels[$label] = 1
        $t.Label = $label
    }

    # 均等に分散した場合の件数: 各分の全タスクの合計を、その分に稼働していたタスクで均等に分けた件数の合計
    # (タスクの入れ替わりと、時間帯による負荷の増減を考慮する。平均との比 = リクエスト数 ÷ 均等に分散した場合の件数)
    foreach ($t in $liveTasks) { $t.Even = 0.0 }
    $alive = New-Object 'object[]' $n
    $fkList = [System.Collections.Generic.List[long]]::new($totalMin.Count)
    $fpList = [System.Collections.Generic.List[double]]::new($totalMin.Count)
    $fairNeedSort = $false
    # タスクが順に入れ替わっただけの場合、各比は必ず 1 になり、分散の判断材料にはならない。
    $hasSharedMinute = $false
    $prevFk = [long]::MinValue
    foreach ($p in $totalMin.GetEnumerator()) {
        $mk = $p.Key
        $na = 0
        for ($i = 0; $i -lt $n; $i++) {
            $t = $liveTasks[$i]
            if ($t.LifeFirst -le $mk -and $t.LifeLast -ge $mk) { $alive[$na] = $t; $na++ }
        }
        if ($na -eq 0) { continue }
        if ($na -gt 1) { $hasSharedMinute = $true }
        $part = $p.Value / [double]$na
        if ($mk -lt $prevFk) { $fairNeedSort = $true }
        $prevFk = $mk
        $fkList.Add($mk)
        $fpList.Add($part)
        for ($i = 0; $i -lt $na; $i++) { $x = $alive[$i]; $x.Even = $x.Even + $part }
    }
    $fairKeys = $fkList.ToArray()
    $fairParts = $fpList.ToArray()
    if ($fairNeedSort -and $fairKeys.Length -gt 1) { [Array]::Sort($fairKeys, $fairParts) }
    $meanCount = $gTotal / [double]$n
    $el = New-Object System.Collections.Generic.List[object]
    $topTask = $null
    foreach ($t in $liveTasks) {
        $t.Share = $t.Total * 100.0 / $gTotal
        $t.Ratio = [double]::NaN
        # (均等配分は分ごとの按分 (合計 ÷ 稼働タスク数) の和で、浮動小数点の誤差を含む (例: 1.0999999999999999)。
        #  しきい値ちょうど (1.10 / 0.90 など) の判定が誤差で変わらないよう、比は小数第 9 位に丸める)
        if ($t.Even -gt 0) { $t.Ratio = [Math]::Round($t.Total / $t.Even, 9) }
        $t.Rate = $t.Total / [double]$t.LifeMinutes
        $t.Short = ($winMin -gt 10 -and $t.LifeMinutes -lt $script:TaskShortLife * $winMin)
        $t.Eligible = ($t.Even -gt 0 -and ($winMin -le 10 -or [Math]::Round($t.Even, 9) -ge [Math]::Round($script:TaskEligibleLife * $meanCount, 9)))
        if ($t.Eligible) { $el.Add($t) }
        if ($null -eq $topTask -or $t.Total -gt $topTask.Total) { $topTask = $t }
    }
    # 最大・最小の割合は、期間のほぼすべてで稼働していたタスクで比べる (途中で入れ替わったタスクは割合が小さくなるため)
    $full = @($liveTasks | Where-Object { -not $_.Short })
    if ($full.Length -eq 0) { $full = $liveTasks }
    $maxShare = [double]::NaN; $minShare = [double]::NaN
    foreach ($t in $full) {
        if ([double]::IsNaN($maxShare) -or $t.Share -gt $maxShare) { $maxShare = $t.Share }
        if ([double]::IsNaN($minShare) -or $t.Share -lt $minShare) { $minShare = $t.Share }
    }
    $ratioMax = [double]::NaN; $ratioMin = [double]::NaN; $maxTask = $null; $minTask = $null; $cv = [double]::NaN
    if ($el.Count -gt 0) {
        $sum = 0.0
        foreach ($t in $el) {
            $sum += $t.Ratio
            if ($null -eq $maxTask -or $t.Ratio -gt $ratioMax) { $ratioMax = $t.Ratio; $maxTask = $t }
            if ($null -eq $minTask -or $t.Ratio -lt $ratioMin) { $ratioMin = $t.Ratio; $minTask = $t }
        }
        $mean = $sum / $el.Count
        $var = 0.0
        foreach ($t in $el) { $var += ($t.Ratio - $mean) * ($t.Ratio - $mean) }
        if ($el.Count -gt 1 -and $mean -gt 0) { $cv = [Math]::Sqrt($var / $el.Count) / $mean * 100 }
    }

    # 同時に稼働していたタスク数の最大
    $starts = New-Object long[] $n
    $ends = New-Object long[] $n
    for ($i = 0; $i -lt $n; $i++) { $starts[$i] = $liveTasks[$i].LifeFirst; $ends[$i] = $liveTasks[$i].LifeLast + $minT }
    [Array]::Sort($starts)
    [Array]::Sort($ends)
    $i = 0; $j = 0; $act = 0; $maxAct = 0
    while ($i -lt $n) {
        if ($starts[$i] -lt $ends[$j]) {
            $act++
            if ($act -gt $maxAct) { $maxAct = $act }
            $i++
        }
        else { $act--; $j++ }
    }

    # ピーク 1 分 (全タスクの合計の多い順に 3 つ。前後 30 分以内は同じピークとみなす) と、ピーク 1 時間
    $peaks = New-Object System.Collections.Generic.List[object]
    $sep = 30 * $minT
    for ($round = 0; $round -lt 3; $round++) {
        $bk = [long]0; $bv = [long]0
        foreach ($p in $totalMin.GetEnumerator()) {
            if ($p.Value -lt $bv -or ($p.Value -eq $bv -and $p.Key -gt $bk)) { continue }
            $near = $false
            foreach ($q in $peaks) { if ([Math]::Abs($p.Key - $q.Ticks) -le $sep) { $near = $true; break } }
            if (-not $near) { $bk = $p.Key; $bv = $p.Value }
        }
        if ($bv -le 0) { break }
        $peaks.Add((Get-TaskPeakInfo $liveTasks $bk $minT))
    }
    $hk = [long]0; $hv = [long]0
    foreach ($p in $totalHour.GetEnumerator()) { if ($p.Value -gt $hv -or ($p.Value -eq $hv -and $p.Key -lt $hk)) { $hk = $p.Key; $hv = $p.Value } }
    $peakHour = Get-TaskPeakInfo $liveTasks $hk $hourT

    $g = @{
        Src = $src; Container = $Tasks[0].Container; Service = $Tasks[0].Service
        SrcLabel = $script:TaskSrcLabels[$src]; SrcShort = $script:TaskSrcShort[$src]
        Label = ('{0} / {1} ／ {2}' -f $Tasks[0].Container, $Tasks[0].Service, $script:TaskSrcShort[$src])
        Tasks = $liveTasks; N = $n; Basis = $basis; BasisText = $basisText
        Total = $gTotal; C4xx = $g4; C5xx = $g5; Health = $gh; Unparsed = $unparsed; NoStatus = $noStatus
        ReqFirst = $reqFirst; ReqLast = $reqLast; WinFirst = $winF; WinLast = $winL; WinMinutes = $winMin
        DispFirst = $winF; DispLast = $winL
        Concurrent = $maxAct; HasSharedMinute = $hasSharedMinute; EligibleCount = $el.Count; MeanCount = $meanCount
        RatioMax = $ratioMax; RatioMin = $ratioMin; RatioMaxTask = $maxTask; RatioMinTask = $minTask; Cv = $cv
        MaxShare = $maxShare; MinShare = $minShare; EvenShare = (100.0 / [Math]::Max(1, $maxAct)); TopTask = $topTask
        Peaks = $peaks.ToArray(); Peak = $peaks[0]; PeakHour = $peakHour
        Zone = ''; ZoneOffset = $null; ZoneMixed = $false; Pair = $null; Findings = ''; Judge = ''; JudgeLevel = 0
        Shown = @(); Others = @(); TotalMin = $totalMin; FairKeys = $fairKeys; FairParts = $fairParts
    }
    if ($zones.Count -gt 0) {
        $distinctOffs = [System.Collections.Generic.List[TimeSpan]]::new()
        $hasUnparsedZone = $false
        foreach ($zv in $zones) {
            $off = Get-TaskZoneOffset $zv
            if ($null -eq $off) { $hasUnparsedZone = $true }
            elseif (-not $distinctOffs.Contains($off)) { $distinctOffs.Add($off) }
        }
        if ($distinctOffs.Count -eq 1 -and -not $hasUnparsedZone) {
            $g.Zone = $zones[0]
            $g.ZoneOffset = $distinctOffs[0]
        }
        elseif ($zones.Count -eq 1) {
            $g.Zone = $zones[0]
        }
        else {
            $g.Zone = ($zones.ToArray() -join ' / ')
            $g.ZoneMixed = $true
        }
    }
    $jr = Get-TaskJudge $g
    $g.Judge = $jr[0]; $g.JudgeLevel = [int]$jr[1]
    foreach ($t in $liveTasks) {
        $jt = Get-TaskJudgeTask $t $g
        $t.Judge = $jt[0]; $t.JudgeLevel = [int]$jt[1]
    }
    return $g
}

function Set-TaskSeries {
    # グラフの系列 (色) の割り当て。表示順に 0 から割り当て、タスクが $TaskMaxSeries を超える場合は、件数の多い ($TaskMaxSeries - 1) タスク
    # 以外を「その他」(-1) にまとめる。tracelog のタスクは、対応付けた access_log のタスクと同じ系列 (色) にする
    param($G)
    $max = $script:TaskMaxSeries
    $tasks = $G.Tasks
    $shown = $tasks
    if ($tasks.Length -gt $max) {
        $top = @($tasks | Sort-Object { $_.Total } -Descending | Select-Object -First ($max - 1))
        $shown = @($tasks | Where-Object { $top -contains $_ })
    }
    foreach ($t in $tasks) { $t.SeriesIdx = -1; $t.Color = $script:TaskOtherColor }
    $usedIdx = New-Object bool[] $max
    if ($G.Src -eq 'TRACE') {
        foreach ($t in $shown) {
            $a = $t.MatchTask
            if ($null -ne $a -and $a.SeriesIdx -ge 0 -and -not $usedIdx[$a.SeriesIdx]) { $t.SeriesIdx = $a.SeriesIdx; $usedIdx[$a.SeriesIdx] = $true }
        }
    }
    $k = 0
    foreach ($t in $shown) {
        if ($t.SeriesIdx -ge 0) { continue }
        while ($k -lt $max -and $usedIdx[$k]) { $k++ }
        if ($k -ge $max) { break }
        $t.SeriesIdx = $k
        $usedIdx[$k] = $true
    }
    foreach ($t in $tasks) { if ($t.SeriesIdx -ge 0) { $t.Color = $script:TaskPalette[$t.SeriesIdx] } }
    $G.Shown = @($tasks | Where-Object { $_.SeriesIdx -ge 0 } | Sort-Object { $_.SeriesIdx })
    $G.Others = @($tasks | Where-Object { $_.SeriesIdx -lt 0 })
}

function Get-TaskVectors {
    # タスクごとの、W1 ～ W2 の区間 (Bt ごと。M 区間) のリクエスト数
    param([object[]]$Tasks, [long]$W1, [long]$W2, [long]$Bt, [int]$M)
    $vecs = New-Object 'object[]' $Tasks.Length
    for ($i = 0; $i -lt $Tasks.Length; $i++) {
        $t = $Tasks[$i]
        $v = New-Object double[] $M
        $b = $t.Basis
        foreach ($p in $t.Min.GetEnumerator()) {
            $mk = $p.Key
            if ($mk -lt $W1 -or $mk -gt $W2) { continue }
            $off = $mk - $W1
            $v[[int](($off - ($off % $Bt)) / $Bt)] += $p.Value[$b]
        }
        $vecs[$i] = $v
    }
    return , $vecs
}

function Get-TaskResiduals {
    # 相関係数を求めるための、長さ 1 に正規化したベクトル (すべて 0 の場合は $null)
    #   Resid: サービス全体の増減を除く (各タスクの値 - 全タスクの合計 × そのタスクの割合)。そうでない場合は平均を引く
    param([object[]]$Vecs, [int]$M, [bool]$Resid)
    $tot = New-Object double[] $M
    foreach ($v in $Vecs) { for ($k = 0; $k -lt $M; $k++) { $tot[$k] += $v[$k] } }
    $sumTot = 0.0
    for ($k = 0; $k -lt $M; $k++) { $sumTot += $tot[$k] }
    $res = New-Object 'object[]' $Vecs.Length
    for ($i = 0; $i -lt $Vecs.Length; $i++) {
        $v = $Vecs[$i]
        $s = 0.0
        for ($k = 0; $k -lt $M; $k++) { $s += $v[$k] }
        $e = New-Object double[] $M
        if ($Resid) {
            $share = 0.0
            if ($sumTot -gt 0) { $share = $s / $sumTot }
            for ($k = 0; $k -lt $M; $k++) { $e[$k] = $v[$k] - $share * $tot[$k] }
        }
        else {
            $mean = $s / $M
            for ($k = 0; $k -lt $M; $k++) { $e[$k] = $v[$k] - $mean }
        }
        $norm = 0.0
        for ($k = 0; $k -lt $M; $k++) { $norm += $e[$k] * $e[$k] }
        if ($norm -le 1e-12) { $res[$i] = $null; continue }
        $norm = [Math]::Sqrt($norm)
        for ($k = 0; $k -lt $M; $k++) { $e[$k] = $e[$k] / $norm }
        $res[$i] = $e
    }
    return , $res
}

function Set-TaskMatch {
    # tracelog のタスク (T) と access_log のタスク (A) を対応付ける
    param($T, $A, [string]$Method, [double]$Score, [string]$Conf)
    $T.MatchTask = $A; $T.MatchMethod = $Method; $T.MatchScore = $Score; $T.MatchConf = $Conf
    $A.MatchTask = $T; $A.MatchMethod = $Method; $A.MatchScore = $Score; $A.MatchConf = $Conf
}

function Resolve-TaskIpMap {
    # tracelog の IP アドレス (タスク) と、同じコンテナ・サービスの access_log の ECS タスクID を対応付ける
    #   1. access_log の行のほぼすべて ($TaskIpCoverage 以上) に tracelog の IP アドレスが出現する (アクセスログの書式に %A (ローカル IP) を含む場合など)
    #   2. tracelog・access_log ともタスクが 1 つ (期間が重なる場合)
    #   3. 分ごとのリクエスト数の時系列の一致度: サービス全体の増減 (各タスクの割合で按分した値) を除いた残差の相関係数が大きい順に対応付ける
    #      (同じタスクに届いたリクエストは両方のログに出力されるため、偶然のばらつきまで一致する)
    param($TraceGroup, $AccessGroup)
    $tt = $TraceGroup.Tasks; $at = $AccessGroup.Tasks
    $nT = $tt.Length; $nA = $at.Length
    $usedT = New-Object bool[] $nT
    $usedA = New-Object bool[] $nA
    # (mid/<ECSタスクID>/ 配下の tracelog は、同じ ECS タスクID の access_log と対応する)
    for ($i = 0; $i -lt $nT; $i++) {
        if ($tt[$i].TaskId.Length -eq 0) { continue }
        for ($j = 0; $j -lt $nA; $j++) {
            if ($usedA[$j] -or $at[$j].Key -ne $tt[$i].TaskId) { continue }
            Set-TaskMatch $tt[$i] $at[$j] '同じ ECS タスクID のフォルダー' 1.0 '高'
            $usedT[$i] = $true
            $usedA[$j] = $true
            break
        }
    }
    for ($j = 0; $j -lt $nA; $j++) {
        $a = $at[$j]
        if ($usedA[$j] -or $a.Sampled -le 0) { continue }
        $best = -1; $bestCov = 0.0
        for ($i = 0; $i -lt $nT; $i++) {
            if ($usedT[$i] -or $tt[$i].Ip.Length -eq 0) { continue }
            $c = 0
            if ($a.IpCounts.TryGetValue($tt[$i].Ip, [ref]$c)) {
                $cov = $c / [double]$a.Sampled
                if ($cov -ge $script:TaskIpCoverage -and $cov -gt $bestCov) { $best = $i; $bestCov = $cov }
            }
        }
        if ($best -ge 0) {
            Set-TaskMatch $tt[$best] $a ('access_log の行に記録された IP アドレス ({0:N0}% の行に出現)' -f [Math]::Min(100.0, $bestCov * 100)) $bestCov '高'
            $usedT[$best] = $true
            $usedA[$j] = $true
        }
    }
    if ($nT -eq 1 -and $nA -eq 1) {
        if (-not $usedT[0] -and $tt[0].LifeFirst -le $at[0].LifeLast -and $at[0].LifeFirst -le $tt[0].LifeLast) {
            Set-TaskMatch $tt[0] $at[0] '1 対 1 (tracelog・access_log ともタスクが 1 つ)' 1.0 '高'
        }
        return
    }
    $remT = @(for ($i = 0; $i -lt $nT; $i++) { if (-not $usedT[$i]) { $i } })
    $remA = @(for ($j = 0; $j -lt $nA; $j++) { if (-not $usedA[$j]) { $j } })
    if ($remT.Length -eq 0 -or $remA.Length -eq 0) { return }
    $minT = $script:MinuteTicks
    $w1 = [Math]::Max($TraceGroup.ReqFirst, $AccessGroup.ReqFirst)
    $w2 = [Math]::Min($TraceGroup.ReqLast, $AccessGroup.ReqLast)
    if ($w2 -lt $w1) { return }
    $minutes = [long](($w2 - $w1) / $minT) + 1
    if ($minutes -lt 10) { return }
    # 区間数は最大 4,320 (3 日分の 1 分ごと) に抑える
    $bt = [long][Math]::Max(1, [Math]::Ceiling($minutes / 4320.0)) * $minT
    $m = [int](((($w2 - $w1) - (($w2 - $w1) % $bt)) / $bt)) + 1
    $resid = ($nT -ge 2 -and $nA -ge 2)
    $eT = Get-TaskResiduals (Get-TaskVectors $tt $w1 $w2 $bt $m) $m $resid
    $eA = Get-TaskResiduals (Get-TaskVectors $at $w1 $w2 $bt $m) $m $resid
    $sc = New-Object 'object[]' $nT
    for ($i = 0; $i -lt $nT; $i++) {
        $row = New-Object double[] $nA
        for ($j = 0; $j -lt $nA; $j++) {
            $row[$j] = [double]::NaN
            $x = $eT[$i]; $y = $eA[$j]
            if ($null -eq $x -or $null -eq $y) { continue }
            $s = 0.0
            for ($k = 0; $k -lt $m; $k++) { $s += $x[$k] * $y[$k] }
            $row[$j] = $s
        }
        $sc[$i] = $row
    }
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($i in $remT) {
        foreach ($j in $remA) {
            $v = $sc[$i][$j]
            if (-not [double]::IsNaN($v) -and $v -ge $script:TaskMatchMin) { $pairs.Add(@($v, $i, $j)) }
        }
    }
    foreach ($p in @($pairs.ToArray() | Sort-Object { $_[0] } -Descending)) {
        $v = [double]$p[0]; $i = [int]$p[1]; $j = [int]$p[2]
        if ($usedT[$i] -or $usedA[$j]) { continue }
        # 次点 (同じ IP の他のタスクID・同じタスクID の他の IP の最大値) との差で信頼度を決める
        $second = -1.0
        for ($q = 0; $q -lt $nA; $q++) { if ($q -ne $j -and -not [double]::IsNaN($sc[$i][$q]) -and $sc[$i][$q] -gt $second) { $second = $sc[$i][$q] } }
        for ($q = 0; $q -lt $nT; $q++) { if ($q -ne $i -and -not [double]::IsNaN($sc[$q][$j]) -and $sc[$q][$j] -gt $second) { $second = $sc[$q][$j] } }
        $vCmp = [Math]::Round($v, 12)
        $margin = [Math]::Round($v - $second, 12)
        $conf = '低'
        if ($vCmp -ge 0.7 -and $margin -ge 0.2) { $conf = '高' }
        elseif ($vCmp -ge 0.5 -and $margin -ge 0.1) { $conf = '中' }
        Set-TaskMatch $tt[$i] $at[$j] ('分ごとのリクエスト数の時系列の一致 (相関係数 {0:N2})' -f $v) $v $conf
        $usedT[$i] = $true
        $usedA[$j] = $true
    }
}

function Get-TaskCapacityText {
    param($serviceConfig, [string]$Container)
    $part = $serviceConfig[$Container]
    $vCpuText = ($serviceConfig.CpuUnits / 1024).ToString('0.###', $script:Inv)
    $memGiBText = ($serviceConfig.MemoryMiB / 1024).ToString('0.###', $script:Inv)
    return ('タスク: CPU {0:N0} ユニット ({1} vCPU)・メモリ {2:N0} MiB ({3} GiB) ／ {4} コンテナ: {5} vCPU・メモリ {6} GiB' -f
        $serviceConfig.CpuUnits, $vCpuText, $serviceConfig.MemoryMiB, $memGiBText, $Container, $part.VCpu, $part.MemoryGiB)
}

function Get-TaskFindingText {
    # 所見 (状況の説明)
    param($G)
    $lines = New-Object System.Collections.Generic.List[string]
    $p = $G.Peak
    $lines.Add($script:RoutingSentence)
    $serviceConfig = $script:ReportServices[$G.Service]
    if ($null -ne $serviceConfig) {
        $lines.Add(('リソース割り当ての前提: {0}。ピーク時の CPU・メモリの使用率と照らし合わせてください。' -f (Get-TaskCapacityText $serviceConfig $G.Container)))
    }
    if (-not $script:IsRoundRobin) { $lines.Add($script:NotRoundRobinNote) }
    $ph = $G.PeakHour
    # 分散の状況
    if ($G.N -le 1) {
        $lines.Add(('ログ上のタスクは 1 つ ({0}) のみで、リクエスト {1:N0} 件はすべてこのタスクが処理しています (分散されていません)。' -f $G.Tasks[0].Label, $G.Total))
    }
    elseif (-not $G.HasSharedMinute) {
        $lines.Add(('{0} タスクのログがありますが、リクエストがあった各分に稼働していたのは 1 タスクだけで、偏りは判定できません。' -f $G.N))
    }
    elseif ($G.EligibleCount -le 1) {
        $lines.Add(('{0} タスクのうち偏りの判定対象が 1 タスク以下のため、比較できません。' -f $G.N))
    }
    else {
        $s = ('{0} タスク (同時に稼働していたタスクは最大 {1}) でリクエスト {2:N0} 件を処理しています。均等に分散した場合 (各時刻に稼働していたタスクで均等に分けた場合) の件数に対して、最も多いタスクが {3:N2} 倍、最も少ないタスクが {4:N2} 倍 (変動係数 {5:N1}%) で、' -f $G.N, $G.Concurrent, $G.Total, $G.RatioMax, $G.RatioMin, $G.Cv)
        if ($G.JudgeLevel -eq 0) { $s += '各タスクにほぼ均等に分散しています。' }
        else {
            $deg = 'やや'
            if ($G.JudgeLevel -ge 2) { $deg = '' }
            $s += ('タスク間に{0}偏りがあります (最も多い {1} ／ 最も少ない {2})。' -f $deg, $G.RatioMaxTask.Label, $G.RatioMinTask.Label)
        }
        if ($G.MeanCount -lt $script:TaskMinMeanCount) { $s += 'ただし、1 タスクあたりの件数が少ないため、偶然のばらつきを含む参考値です。' }
        $lines.Add($s)
        if ($G.JudgeLevel -ge 1 -and $G.MeanCount -ge $script:TaskMinMeanCount) {
            $lines.Add('偏りの原因としては、ALB ターゲットグループのヘルスチェックや登録状態 (登録遅延・draining)、スティッキーセッションの維持時間、クライアント側の接続再利用 (Keep-Alive による同一タスクへの集中) が考えられます。')
        }
    }
    # 1 タスクに集中した場合と分散後
    $s = ('1 タスクに集中した場合、ピーク時 ({0}) は 1 タスクで {1:N0} 件/分 (毎秒 {2:N1} 件) を処理する必要があります。' -f (Get-TaskTimeText $p.Ticks), $p.Total, ($p.Total / 60.0))
    if ($p.Active -gt 1 -and $p.Max -lt $p.Total -and $p.Max -gt 0 -and $null -ne $p.MaxTask) {
        $s += ('{0} タスクへの分散により、同時刻の負荷は 1 タスクあたり平均 {1:N1} 件/分、最大 {2:N0} 件/分 ({3}) となり、集中した場合の {4:N1}% ({5:N1} 分の 1) に抑えられています。' -f $p.Active, $p.Avg, $p.Max, $p.MaxTask.Label, ($p.Max * 100.0 / $p.Total), ($p.Total / [double]$p.Max))
    }
    $lines.Add($s)
    if ($ph.Total -gt 0) {
        $s = ('ピーク 1 時間 ({0} 台) は全タスクの合計 {1:N0} 件 (1 タスクに集中した場合の 1 時間の件数) ' -f (Get-TaskTimeText $ph.Ticks 'yyyy/MM/dd HH:00'), $ph.Total)
        if ($ph.Active -gt 1 -and $ph.Max -gt 0 -and $ph.Avg -gt 0 -and $null -ne $ph.MaxTask) {
            $s += ('で、最も多いタスクは {0:N0} 件 ({1}: 同じ時間帯の 1 タスク平均の {2:N2} 倍) です。' -f $ph.Max, $ph.MaxTask.Label, ($ph.Max / $ph.Avg))
        }
        else { $s += 'です。' }
        $lines.Add($s)
    }
    # リクエストがないタスク・ログの期間が短いタスク
    $zero = @($G.Tasks | Where-Object { $_.Total -eq 0 } | ForEach-Object { $_.Label })
    if ($zero.Length -gt 0) {
        $lines.Add(('リクエストが記録されていないタスクがあります ({0})。タスクの状態と、ALB のターゲットグループへの登録状態・ヘルスチェックの結果を確認してください。' -f ($zero -join '、')))
    }
    $short = @($G.Tasks | Where-Object { $_.Short } | ForEach-Object { '{0}: {1} ～ {2}' -f $_.Label, (Get-TaskTimeText $_.LifeFirst 'MM/dd HH:mm'), (Get-TaskTimeText $_.LifeLast 'MM/dd HH:mm') })
    if ($short.Length -gt 0) {
        $lines.Add(('ログ期間が短いタスクがあります ({0})。デプロイ・ヘルスチェック失敗・スケーリング等により期間途中で起動・停止したか、ログが一部欠落している可能性があります。ECS サービスのイベント履歴と停止理由を確認してください。' -f ($short -join '、')))
    }
    # access_log: 計数の基準・5xx・ヘルスチェック
    if ($G.Src -eq 'ACCESS') {
        $lines.Add(('access_log のリクエスト数と 4xx・5xx は「{0}」で数えています。' -f $G.BasisText))
        if ($G.C5xx -gt 0) {
            $top = $null
            foreach ($t in $G.Tasks) { if ($null -eq $top -or $t.C5xx -gt $top.C5xx) { $top = $t } }
            $pct = $top.C5xx * 100.0 / $G.C5xx
            if ($G.N -gt 1 -and $G.C5xx -ge 10 -and $pct -ge 50) {
                $lines.Add(('5xx 応答 {0:N0} 件 (リクエストの {1:N2}%) のうち {2:N0}% がタスク {3} に集中しています。このタスクのエラー (MW_エラー一覧の同じ ECS タスクID) と、同時刻の CPU・メモリを確認してください。' -f $G.C5xx, ($G.C5xx * 100.0 / $G.Total), $pct, $top.Label))
            }
            else { $lines.Add(('5xx 応答は {0:N0} 件 (リクエストの {1:N2}%) です。' -f $G.C5xx, ($G.C5xx * 100.0 / $G.Total))) }
        }
        if ($G.Health -gt 0) {
            $s = ('ヘルスチェック ({0} を含む行と、パスが {1} の行) の {2:N0} 件は、リクエスト数・4xx・5xx に含めていません。' -f $script:TaskHealthWord, $script:MwAccessHealthPath, $G.Health)
            if ($script:optMwAccess) { $s += ('ヘルスチェックの 4xx・5xx は「{0}」シートのヘルスチェックの区分で確認できます。' -f $script:MwAccessSheetSummary) }
            $lines.Add($s)
        }
    }
    # tracelog: 計数の基準・access_log との比較・ECS タスクID との対応
    if ($G.Src -eq 'TRACE') {
        $lines.Add(('tracelog のリクエスト数は「{0}」で数えています。' -f $G.BasisText))
        if ($null -ne $G.Pair) {
            $lines.Add(('同じサービスの access_log に対するリクエスト数の比率は {0:N2} です (access_log には静的ファイルや認証対象外 URL など、tracelog に記録されないリクエストも含まれます)。' -f ($G.Total / [double]$G.Pair.Total)))
            $mapped = @($G.Tasks | Where-Object { $null -ne $_.MatchTask }).Length
            $lines.Add(('IP アドレスと ECS タスクID の対応: {0} タスクのうち {1} タスクを対応付けました (方法・信頼度は「{2}」シートを参照。ECS コンソールのタスクの詳細 (プライベート IP) で確認してください)。' -f $G.N, $mapped, $script:TaskSheetEcs))
        }
        else {
            $lines.Add('同じサービスの access_log がないため、IP アドレスに対応する ECS タスクID は特定できません。ECS コンソールのタスクの詳細 (ネットワークのプライベート IP) で確認してください。')
        }
    }
    return [string]::Join("`n", $lines.ToArray())
}

function Get-TaskGroups {
    # 集計元・コンテナ・サービスごとのタスクの集計 (表示順: コンテナ → サービス → access_log → tracelog)。
    # 同じサービスの tracelog の IP アドレスと access_log の ECS タスクID の対応付け・グラフの系列 (色)・所見も求める
    $byKey = @{}
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($tl in $script:TaskLoads.Values) {
        $gk = $tl.Src + '|' + $tl.Container + '|' + $tl.Service
        if (-not $byKey.ContainsKey($gk)) { $byKey[$gk] = New-Object System.Collections.Generic.List[object]; $keys.Add($gk) }
        $byKey[$gk].Add($tl)
    }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($gk in $keys) {
        $g = New-TaskGroup $byKey[$gk].ToArray()
        if ($null -ne $g) { $list.Add($g) }
    }
    $groups = @($list.ToArray() | Sort-Object @{ Expression = { [Array]::IndexOf($script:KnownContainers, $_.Container) } }, @{ Expression = { $_.Service } }, @{ Expression = { if ($_.Src -eq 'ACCESS') { 0 } else { 1 } } })
    foreach ($ag in $groups) { if ($ag.Src -eq 'ACCESS') { Set-TaskSeries $ag } }
    foreach ($tg in $groups) {
        if ($tg.Src -ne 'TRACE') { continue }
        foreach ($ag in $groups) {
            if ($ag.Src -ne 'ACCESS' -or $ag.Container -ne $tg.Container -or $ag.Service -ne $tg.Service) { continue }
            $tg.Pair = $ag
            $ag.Pair = $tg
            if ($null -eq $tg.ZoneOffset -and -not $tg.ZoneMixed) {
                if ($null -ne $ag.ZoneOffset) { $tg.Zone = $ag.Zone; $tg.ZoneOffset = $ag.ZoneOffset }
                elseif ($ag.ZoneMixed) { $tg.Zone = $ag.Zone; $tg.ZoneMixed = $true }
                elseif ($tg.Zone.Length -eq 0 -and $ag.Zone.Length -gt 0) { $tg.Zone = $ag.Zone }
            }
            Resolve-TaskIpMap $tg $ag
            # tracelog のタスクを、対応付けた access_log のタスクの表示順に並べる (対応しないタスクは後ろ)
            $ordered = New-Object System.Collections.Generic.List[object]
            foreach ($a in $ag.Tasks) { if ($null -ne $a.MatchTask) { $ordered.Add($a.MatchTask) } }
            foreach ($t in $tg.Tasks) { if ($null -eq $t.MatchTask) { $ordered.Add($t) } }
            $tg.Tasks = $ordered.ToArray()
        }
        Set-TaskSeries $tg
    }
    foreach ($g in $groups) { $g.Findings = Get-TaskFindingText $g }
    return , $groups
}

function Get-TaskBuckets {
    # 時系列 (Unit ごと): 系列 (Shown のタスク + Others をまとめた「その他」) ごとの件数・全タスクの合計・最大のタスク・稼働タスク数・1 タスク平均
    #   区間は表示の開始時刻 (DispFirst。グラフと同じ、ログの終了日の 0:00) から Unit ごとに区切り、DispLast を含む区間までとする
    #   Align: (互換のため残している引数。区間の開始は DispFirst にそろえる)
    #   値は double の配列で、タスクが稼働していない区間 (ログの期間外) は NaN (グラフでは線を描かず、表では空欄にする)
    #   FirstTicks / LastTicks: 期間を指定する場合 (タスク負荷時間帯シートは、対象期間内のサービスの期間を日付の 0:00 から出力する)
    param($G, [long]$Unit, [object[]]$Shown, [object[]]$Others, [long]$Align = 0, [long]$FirstTicks = -1, [long]$LastTicks = -1)
    $first = $G.DispFirst
    $lastT = $G.DispLast
    if ($FirstTicks -ge 0) { $first = $FirstTicks; $lastT = $LastTicks }
    $span = $lastT - $first
    if ($span -lt 0) { $span = 0 }
    $count = [int](($span - ($span % $Unit)) / $Unit) + 1
    $nS = $Shown.Length
    $cols = $nS
    if ($Others.Length -gt 0) { $cols++ }
    $data = New-Object 'object[]' $cols
    $alive = New-Object 'object[]' $cols
    for ($c = 0; $c -lt $cols; $c++) { $data[$c] = New-Object double[] $count; $alive[$c] = New-Object bool[] $count }
    $sum = New-Object long[] $count
    $top = New-Object long[] $count
    $maxTask = New-Object 'object[]' $count
    $active = New-Object int[] $count
    $all = New-Object System.Collections.Generic.List[object]
    foreach ($t in $Shown) { $all.Add($t) }
    foreach ($t in $Others) { $all.Add($t) }
    for ($i = 0; $i -lt $all.Count; $i++) {
        $t = $all[$i]
        $col = [Math]::Min($i, $nS)
        $out = $data[$col]
        $live = $alive[$col]
        $own = New-Object long[] $count
        $b = $t.Basis
        foreach ($p in $t.Min.GetEnumerator()) {
            $v = $p.Value[$b]
            if ($v -le 0) { continue }
            $off = $p.Key - $first
            # 開始より前の分は、負の剰余だと区間 0 に入る。表示開始より前は数えない
            if ($off -lt 0) { continue }
            $idx = [int](($off - ($off % $Unit)) / $Unit)
            if ($idx -ge 0 -and $idx -lt $count) { $own[$idx] += $v }
        }
        # 稼働期間 (LifeFirst ～ LifeLast) の区間。表示の開始より前に終わったタスクは稼働区間なし
        $off = [Math]::Max([long]0, $t.LifeFirst - $first)
        $lb = [int](($off - ($off % $Unit)) / $Unit)
        $off = [Math]::Max([long]0, $t.LifeLast - $first)
        $le = [int](($off - ($off % $Unit)) / $Unit)
        if ($t.LifeLast -lt $first) { $le = -1 }
        for ($k = 0; $k -lt $count; $k++) {
            $v = $own[$k]
            if ($v -gt 0) {
                $out[$k] += $v
                $sum[$k] += $v
                if ($v -gt $top[$k]) { $top[$k] = $v; $maxTask[$k] = $t }
            }
            if ($k -ge $lb -and $k -le $le) { $active[$k]++; $live[$k] = $true }
        }
    }
    # 稼働していない区間は NaN にする (系列ごと / 全タスクの合計・最大・平均は、稼働しているタスクがない区間)
    $total = New-Object double[] $count
    $max = New-Object double[] $count
    $avg = New-Object double[] $count
    for ($k = 0; $k -lt $count; $k++) {
        for ($c = 0; $c -lt $cols; $c++) { if (-not $alive[$c][$k]) { $data[$c][$k] = [double]::NaN } }
        if ($active[$k] -gt 0) {
            $total[$k] = $sum[$k]; $max[$k] = $top[$k]; $avg[$k] = $sum[$k] / [double]$active[$k]
        }
        else { $total[$k] = [double]::NaN; $max[$k] = [double]::NaN; $avg[$k] = [double]::NaN }
    }
    return @{ First = $first; Unit = $Unit; Count = $count; Data = $data; Total = $total; Max = $max; MaxTask = $maxTask; Active = $active; Avg = $avg }
}

function Get-TaskTickInfo {
    # 時系列グラフの項目軸: ラベルを表示する間隔 (区間の数) と、きりのよい時刻にそろえる単位 (Ticks)・ラベルの表示形式
    param($G, [long]$Unit)
    $minT = $script:MinuteTicks
    $unitMin = [long]($Unit / $minT)
    $spanMin = [long](($G.DispLast - $G.DispFirst) / $minT) + $unitMin
    $skip = 1
    $align = $Unit
    $found = $false
    foreach ($cand in @(5, 10, 15, 30, 60, 120, 180, 360, 720, 1440, 2880, 10080)) {
        if ($cand -lt $unitMin -or ($cand % $unitMin) -ne 0) { continue }
        if ($cand -gt $spanMin -and $cand -gt ($unitMin * 14)) { break }
        $skip = [int]($cand / $unitMin)
        $align = [long]$cand * $minT
        $found = $true
        if (($spanMin / [double]$cand) -le 14) { break }
    }
    if (-not $found -or ($spanMin / [double]($unitMin * $skip)) -gt 14) {
        $skip = [int][Math]::Max(1, [Math]::Ceiling($spanMin / (14.0 * $unitMin)))
        $align = $Unit
    }
    $fmt = 'm/d h:mm'
    if ($unitMin -ge 1440) { $fmt = 'yyyy/m/d' }
    elseif (([datetime]::new($G.DispFirst)).Date -eq ([datetime]::new($G.DispLast)).Date) { $fmt = 'h:mm' }
    return @{ Skip = $skip; Align = $align; Format = $fmt }
}

function Get-TaskLayout {
    # タスク負荷データシートの配置 (グラフが参照する行・列) と時系列 (Unit ごと)
    #   1 ～ 3 行目: タイトル・注記 / 4 行目～: 全サービスの比較 / その下: サービス (集計元) ごとの時系列の表 (見出し + 区間ごとの行)
    param([object[]]$Groups, [long]$Unit)
    $ovFirst = 6
    $lay = @{ Overview = @{ First = $ovFirst; Last = $ovFirst + $Groups.Length - 1 }; Groups = (New-Object System.Collections.Generic.List[object]) }
    $r = $ovFirst + $Groups.Length + 2
    foreach ($g in $Groups) {
        $tick = Get-TaskTickInfo $g $Unit
        $bk = Get-TaskBuckets $g $Unit $g.Shown $g.Others $tick.Align
        $names = New-Object System.Collections.Generic.List[string]
        foreach ($t in $g.Shown) { $names.Add($t.Label) }
        if ($g.Others.Length -gt 0) { $names.Add(('その他 ({0} タスク)' -f $g.Others.Length)) }
        $nS = $names.Count
        $lay.Groups.Add(@{
                Section = $r; Header = $r + 1; First = $r + 2; Last = $r + 1 + $bk.Count
                SeriesCount = $nS; ShownCount = $g.Shown.Length; SeriesNames = $names.ToArray()
                TotalCol = 1 + $nS; MaxCol = 2 + $nS; AvgCol = 3 + $nS; ActiveCol = 4 + $nS; MaxNameCol = 5 + $nS
                Bk = $bk; Tick = $tick
            })
        $r = $r + 2 + $bk.Count + 2
    }
    return $lay
}

function Get-TaskIdText {
    # タスクの ECS タスクID (tracelog は対応付けたタスクID。特定できない場合は「(未特定)」)
    param($T)
    if ($T.TaskId.Length -gt 0) { return $T.TaskId }
    if ($null -ne $T.MatchTask) { return $T.MatchTask.Key }
    return '(未特定)'
}

function Get-TaskIpText {
    # タスクの IP アドレス (access_log は対応付けた tracelog の IP アドレス)
    param($T)
    if ($T.Src -eq 'TRACE') { return $T.Ip }
    if ($null -ne $T.MatchTask) { return $T.MatchTask.Ip }
    return ''
}

function Get-TaskPrimaryGroups {
    # コンテナ・サービスごとの代表の集計 (access_log があれば access_log、なければ tracelog)
    param([object[]]$Groups)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($g in $Groups) {
        if ($g.Src -eq 'TRACE' -and $null -ne $g.Pair) { continue }
        $list.Add($g)
    }
    return , $list.ToArray()
}

#endregion

#region ---------- タスク負荷分散 (Excel 出力) ----------

function Write-TaskSection {
    # セクションの見出しの行
    param($Sheet, [int]$Row, [string]$Text, [int]$Cols)
    $v = New-Object object[] $Cols
    $s = New-Object int[] $Cols
    for ($i = 0; $i -lt $Cols; $i++) { $s[$i] = $script:S_SECTION }
    $v[0] = $Text
    Write-XlsxRow $Sheet $Row $v $s 22
}

function Write-TaskTable {
    # 見出し (Row 行目) と行 (Row + 1 行目以降) の表を出力し、最後の行の番号を返す
    #   Columns: @{ H = 見出し; S = スタイル番号 } の配列
    #   Rows   : 行の値 (列と同じ数の object[]) の並び。値が @{ V = 値; S = スタイル番号 } の場合は、そのセルのスタイルを変える
    param($Sheet, [int]$Row, [object[]]$Columns, $Rows, [double]$HeaderHeight = 32)
    $n = $Columns.Length
    $hv = New-Object object[] $n
    $hs = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) { $hv[$i] = $Columns[$i].H; $hs[$i] = $script:S_HEADER }
    Write-XlsxRow $Sheet $Row $hv $hs $HeaderHeight
    $r = $Row
    foreach ($item in $Rows) {       # (変数名は大文字・小文字を区別しないため、$row は [int]$Row と同じ変数になる。別の名前にすること)
        $r++
        $vals = New-Object object[] $n
        $sts = New-Object int[] $n
        for ($i = 0; $i -lt $n; $i++) {
            $v = $item[$i]
            if ($v -is [hashtable] -and $v.ContainsKey('S')) { $vals[$i] = $v.V; $sts[$i] = [int]$v.S }
            else { $vals[$i] = $v; $sts[$i] = [int]$Columns[$i].S }
        }
        Write-XlsxRow $Sheet $r $vals $sts
    }
    return $r
}

function Get-TaskTextHeight {
    # 折り返して表示する文字列の行の高さの目安 (Width: 結合したセルの列幅の合計)
    param([string]$Text, [double]$Width)
    $lines = 0
    foreach ($ln in $Text.Split("`n")) {
        $units = 0.0
        foreach ($ch in $ln.ToCharArray()) { if ([int]$ch -lt 0x80) { $units += 1.0 } else { $units += 1.7 } }
        $lines += [Math]::Max(1, [int][Math]::Ceiling($units / ($Width * 0.98)))
    }
    return [Math]::Max(18.0, $lines * 14.5 + 5)
}

function Write-TaskSheets {
    # タスク負荷分散のシート (タスク負荷分散 / タスク負荷グラフ / タスク負荷時間帯 / ECS突合せ)。グラフの描画は $script:TaskDrawing に設定する
    param($Xlsx)
    Write-TaskAnalysisSheet $Xlsx $script:taskGroups
    Write-TaskChartSheet $Xlsx $script:taskGroups $script:taskLayout
    Write-TaskHourlySheet $Xlsx $script:taskGroups
    Write-TaskEcsSheet $Xlsx $script:taskGroups
}

function Write-TaskAnalysisSheet {
    # タスク負荷分散: サービス別の負荷分散の状況 / 1 タスクに集中した場合と分散後の比較 / 所見
    param($Xlsx, [object[]]$Groups)
    $widths = [double[]]@(6, 14, 9, 13, 18, 14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 20, 17)
    $nc = $widths.Length
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:TaskSheetAnalysis -ColWidths $widths
    $sheet.Def.TitleRow = 0
    $merges = New-Object System.Collections.Generic.List[string]
    Write-XlsxRow $sheet 1 @('タスク負荷分散 (ECS タスクごとのリクエスト数と、1 タスクに集中した場合の負荷)') @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ tracelog {1:N0} ファイル (ファイル名の IP アドレス = タスク) ／ access_log {2:N0} ファイル (mid/<ECSタスクID>/ = タスク)' -f $script:scopeNote, $script:taskTraceFiles.Length, $script:taskAccessFiles.Length)) @($script:S_NOTE)
    $note3 = ('偏り (最大 ÷ 均等配分 / 最小 ÷ 均等配分) = タスクのリクエスト数 ÷ 均等配分 (均等に分散した場合の件数: 各時刻の全タスクの合計を、その時刻に稼働していたタスクで均等に分けた件数) の最大 / 最小 (単純な 1 タスク平均で割った値ではない。{0:N2} 以上 / {1:N2} 以下: やや偏り、{2:N2} 以上 / {3:N2} 以下: 偏りあり) ／ 1 タスクに集中した場合 = 同時刻の全タスクの合計 ／ グラフは「{4}」、1 時間ごとの表は「{5}」、ECS メトリクスとの突き合わせは「{6}」シート' -f $script:TaskBalanceNote, $script:TaskBalanceNoteLow, $script:TaskBalanceWarn, $script:TaskBalanceWarnLow, $script:TaskSheetChart, $script:TaskSheetHourly, $script:TaskSheetEcs)
    Write-XlsxRow $sheet 3 @($note3) @($script:S_NOTE)

    # ----- サービス別の負荷分散の状況 -----
    #   5xx (access_log) はヘルスチェックを除いたリクエスト (JMeter・通常リクエスト) の 5xx。MW アクセス集計の 5xx の合計とは、ヘルスチェックの区分の分だけ異なる
    $r = 5
    $secText = '■ サービス別の負荷分散の状況 ／ 5xx (access_log) = ヘルスチェックを除いたリクエスト (JMeter と通常リクエスト) の 5xx'
    if ($script:optMwAccess -and $script:mwAccessFiles.Length -gt 0) { $secText += ('。区分別 (ヘルスチェックを含む) の内訳は「{0}」シート' -f $script:MwAccessSheetSummary) }
    Write-TaskSection $sheet $r $secText $nc
    $r++
    $cols = @(
        @{ H = 'No'; S = $script:S_INT }, @{ H = '判定'; S = $script:S_JUDGE0 }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = '集計元'; S = $script:S_WRAP }, @{ H = 'タスク数'; S = $script:S_INT }, @{ H = ('同時稼働' + "`n" + 'タスク数 (最大)'); S = $script:S_INT },
        @{ H = ('リクエスト数' + "`n" + '(合計)'); S = $script:S_INT }, @{ H = ('1 タスク' + "`n" + '平均'); S = $script:S_DEC1 },
        @{ H = ('最大の' + "`n" + '割合 (%)'); S = $script:S_DEC1 }, @{ H = ('最小の' + "`n" + '割合 (%)'); S = $script:S_DEC1 }, @{ H = ('均等時の' + "`n" + '割合 (%)'); S = $script:S_DEC1 },
        @{ H = ('偏り (最大 ÷ ' + "`n" + '均等配分)'); S = $script:S_DEC2 }, @{ H = ('偏り (最小 ÷ ' + "`n" + '均等配分)'); S = $script:S_DEC2 }, @{ H = ('変動係数' + "`n" + '(%)'); S = $script:S_DEC1 },
        @{ H = ('5xx (access_log)' + "`n" + 'ヘルスチェック除く'); S = $script:S_INT }, @{ H = '期間'; S = $script:S_WRAP }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 0
    foreach ($g in $Groups) {
        $no++
        $hiS = $script:S_DEC2
        if ($g.RatioMax -ge $script:TaskBalanceNote) { $hiS = $script:S_DEC2_ALERT }
        $loS = $script:S_DEC2
        if ($g.RatioMin -le $script:TaskBalanceNoteLow) { $loS = $script:S_DEC2_ALERT }
        $c5 = $null
        if ($g.Src -eq 'ACCESS') { $c5 = $g.C5xx }
        $rows.Add([object[]]@($no, @{ V = $g.Judge; S = $script:TaskJudgeStyles[$g.JudgeLevel] }, $g.Container, $g.Service, $g.SrcLabel, $g.N, $g.Concurrent, $g.Total, $g.MeanCount,
                $g.MaxShare, $g.MinShare, $g.EvenShare, @{ V = (Get-TaskNum $g.RatioMax); S = $hiS }, @{ V = (Get-TaskNum $g.RatioMin); S = $loS }, (Get-TaskNum $g.Cv), $c5,
                (Get-TaskPeriodText $g.WinFirst $g.WinLast)))
    }
    $r = Write-TaskTable $sheet $r $cols $rows

    # ----- 1 タスクに集中した場合と分散後の比較 -----
    $r += 2
    Write-TaskSection $sheet $r '■ 1 タスクに集中した場合と、タスクに分散した場合の負荷の比較' $nc
    $r++
    $cols = @(
        @{ H = 'No'; S = $script:S_INT }, @{ H = '指標'; S = $script:S_LABEL }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = '集計元'; S = $script:S_WRAP }, @{ H = '時刻'; S = $script:S_WRAP },
        @{ H = ('1 タスクに' + "`n" + '集中した場合' + "`n" + '(全タスクの合計)'); S = $script:S_INT_ALERT_B },
        @{ H = ('毎秒換算' + "`n" + '(件/秒)'); S = $script:S_DEC1 },
        @{ H = ('分散後:' + "`n" + '最大のタスク'); S = $script:S_INT },
        @{ H = ('最大の' + "`n" + 'タスク'); S = $script:S_WRAP },
        @{ H = ('分散後:' + "`n" + '1 タスク平均'); S = $script:S_DEC1 },
        @{ H = ('稼働' + "`n" + 'タスク数'); S = $script:S_INT },
        @{ H = ('最大のタスク' + "`n" + 'の負荷 (集中時' + "`n" + 'に対する %)'); S = $script:S_DEC1 },
        @{ H = ('集中時は' + "`n" + '最大のタスク' + "`n" + 'の何倍か'); S = $script:S_DEC1 }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 0
    foreach ($g in $Groups) {
        $no++
        $p = $g.Peak
        $ph = $g.PeakHour
        $specs = @(
            @(('ピーク 1 分' + "`n" + '(件/分)'), (Get-TaskTimeText $p.Ticks 'MM/dd HH:mm'), $p.Total, ($p.Total / 60.0), $p.Max, $p.MaxTask, $p.Avg, $p.Active),
            @(('ピーク 1 時間' + "`n" + '(件/時)'), (Get-TaskTimeText $ph.Ticks 'MM/dd HH:00'), $ph.Total, ($ph.Total / 3600.0), $ph.Max, $ph.MaxTask, $ph.Avg, $ph.Active),
            @(('期間全体' + "`n" + '(件)'), (Get-TaskPeriodText $g.WinFirst $g.WinLast -Short), $g.Total, ($g.Total / ($g.WinMinutes * 60.0)), $g.TopTask.Total, $g.TopTask, ($g.Total / [double]$g.N), $g.N)
        )
        foreach ($sp in $specs) {
            $label = ''
            if ($null -ne $sp[5]) { $label = $sp[5].Label }
            $pct = $null; $times = $null
            if ($sp[2] -gt 0) { $pct = $sp[4] * 100.0 / $sp[2] }
            if ($sp[4] -gt 0) { $times = $sp[2] / [double]$sp[4] }
            $rows.Add([object[]]@($no, $sp[0], $g.Container, $g.Service, $g.SrcLabel, $sp[1], $sp[2], $sp[3], $sp[4], $label, (Get-TaskNum $sp[6]), $sp[7], $pct, $times))
        }
    }
    $r = Write-TaskTable $sheet $r $cols $rows 44

    # ----- 所見 -----
    $r += 2
    Write-TaskSection $sheet $r '■ 所見 (状況の説明)' $nc
    $r++
    $hv = New-Object object[] $nc
    $hs = New-Object int[] $nc
    for ($i = 0; $i -lt $nc; $i++) { $hs[$i] = $script:S_HEADER }
    $hv[0] = 'No'; $hv[1] = '判定'; $hv[2] = 'コンテナ'; $hv[3] = 'ECS サービス'; $hv[4] = '集計元'
    $hv[5] = '状況 (分散の状況・1 タスクに集中した場合の負荷・確認すること)'
    Write-XlsxRow $sheet $r $hv $hs 24
    $merges.Add(('F{0}:Q{0}' -f $r))
    $textWidth = 0.0
    for ($i = 5; $i -lt $nc; $i++) { $textWidth += $widths[$i] }
    $no = 0
    foreach ($g in $Groups) {
        $no++
        $r++
        $rv = New-Object object[] $nc
        $rs = New-Object int[] $nc
        for ($i = 0; $i -lt $nc; $i++) { $rs[$i] = $script:S_WRAP }
        $rv[0] = $no; $rs[0] = $script:S_INT
        $rv[1] = $g.Judge; $rs[1] = $script:TaskJudgeStyles[$g.JudgeLevel]
        $rv[2] = $g.Container; $rs[2] = $script:S_CENTER
        $rv[3] = $g.Service; $rs[3] = $script:S_TEXT
        $rv[4] = $g.SrcLabel
        $rv[5] = $g.Findings
        Write-XlsxRow $sheet $r $rv $rs (Get-TaskTextHeight $g.Findings $textWidth)
        $merges.Add(('F{0}:Q{0}' -f $r))
    }
    Close-XlsxSheet $sheet $null $merges.ToArray()
}

function Write-TaskChartSheet {
    # タスク負荷グラフ: 全サービスの比較と、サービス (集計元) ごとのグラフ 3 つ (タスク別の推移 / 1 タスクに集中した場合と分散後 / タスク別の件数) と表
    param($Xlsx, [object[]]$Groups, $Layout)
    $cw = New-Object double[] 24
    for ($i = 0; $i -lt 24; $i++) { $cw[$i] = 9.5 }
    $cw[23] = 18                       # 表の「判定」の列 (グラフの右端の列を兼ねる)
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:TaskSheetChart -ColWidths $cw
    $sheet.Def.TitleRow = 0
    $merges = New-Object System.Collections.Generic.List[string]
    $anchors = New-Object System.Text.StringBuilder
    $charts = New-Object System.Collections.Generic.List[string]
    $ds = "'" + $script:TaskSheetData + "'"
    $cs = "'" + $script:TaskSheetChart + "'"
    $unitText = $script:taskUnitText
    Write-XlsxRow $sheet 1 @('タスク負荷グラフ (タスクごとのリクエスト数と、1 タスクに集中した場合の負荷)') @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ 時系列は {1}ごとに集計 ({4} から。グラフシートと同じ時間帯) ／ 元データは「{2}」シート、1 時間ごとの表は「{3}」シート' -f $script:scopeNote, $unitText, $script:TaskSheetData, $script:TaskSheetHourly, $script:WinStartPhrase)) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @('1 タスクに集中した場合 = 同時刻の全タスクの合計 (すべてのリクエストが 1 つのタスクに届いた場合の負荷) ／ 均等に分散した場合 = 各時刻の全タスクの合計を、その時刻に稼働していたタスクで均等に分けた件数 (タスクの入れ替わりと時間帯による増減を考慮) ／ access_log と tracelog で対応付けたタスクは同じ色') @($script:S_NOTE)

    # ----- 全サービスの比較 -----
    $r = 5
    Write-TaskSection $sheet $r '■ 全サービスの比較' 24
    $ov = $Layout.Overview
    $nG = $Groups.Length
    $catRef = ('{0}!$A${1}:$A${2}' -f $ds, $ov.First, $ov.Last)
    $catCache = New-Object string[] $nG
    $cTot = New-Object double[] $nG; $cMax = New-Object double[] $nG; $cAvg = New-Object double[] $nG
    $cHi = New-Object double[] $nG; $cEven = New-Object double[] $nG; $cLo = New-Object double[] $nG
    for ($i = 0; $i -lt $nG; $i++) {
        $g = $Groups[$i]
        $catCache[$i] = $g.Label
        $cTot[$i] = $g.Peak.Total; $cMax[$i] = $g.Peak.Max; $cAvg[$i] = $g.Peak.Avg
        $cHi[$i] = $g.MaxShare; $cEven[$i] = $g.EvenShare; $cLo[$i] = $g.MinShare
    }
    $ovRef = { param([string]$Col) ('{0}!${1}${2}:${1}${3}' -f $ds, $Col, $ov.First, $ov.Last) }
    $series = @(
        @{ Name = '1 タスクに集中した場合 (全タスクの合計)'; Color = $script:TaskColorTotal; ValRef = (& $ovRef 'B'); Cache = $cTot },
        @{ Name = '分散後: 最大のタスク'; Color = $script:TaskColorMax; ValRef = (& $ovRef 'C'); Cache = $cMax },
        @{ Name = '分散後: 1 タスク平均'; Color = $script:TaskColorAvg; ValRef = (& $ovRef 'D'); Cache = $cAvg }
    )
    $charts.Add((Get-ChartXml -Title 'ピーク 1 分のリクエスト数: 1 タスクに集中した場合と分散後 (件/分)' -CatRef $catRef -CatCache $catCache -Series $series -Stacked $false -AxisId 3000))
    [void]$anchors.Append((Get-AnchorXml $charts.Count 0 $r 12 ($r + 18)))
    $series = @(
        @{ Name = '最大のタスク'; Color = $script:TaskColorTotal; ValRef = (& $ovRef 'E'); Cache = $cHi },
        @{ Name = '均等に分散した場合'; Color = $script:TaskColorAvg; ValRef = (& $ovRef 'F'); Cache = $cEven },
        @{ Name = '最小のタスク'; Color = $script:TaskColorMin; ValRef = (& $ovRef 'G'); Cache = $cLo }
    )
    $charts.Add((Get-ChartXml -Title 'タスクごとのリクエスト数の割合: 最大・最小と均等時 (%)' -CatRef $catRef -CatCache $catCache -Series $series -Stacked $false -AxisId 3010 -ValFormat '0.0'))
    [void]$anchors.Append((Get-AnchorXml $charts.Count 12 $r 24 ($r + 18)))
    $r += 20

    # ----- サービス (集計元) ごと -----
    for ($gi = 0; $gi -lt $nG; $gi++) {
        $g = $Groups[$gi]
        $gl = $Layout.Groups[$gi]
        $bk = $gl.Bk
        Write-TaskSection $sheet $r ('■ {0}  ／ {1} タスク ／ リクエスト {2:N0} 件 ／ 判定: {3}' -f $g.Label, $g.N, $g.Total, $g.Judge) 24
        $fv = New-Object object[] 24
        $fs = New-Object int[] 24
        for ($i = 0; $i -lt 24; $i++) { $fs[$i] = $script:S_WRAP }
        $fv[0] = $g.Findings
        Write-XlsxRow $sheet ($r + 1) $fv $fs (Get-TaskTextHeight $g.Findings 228)
        $merges.Add(('A{0}:X{0}' -f ($r + 1)))
        $top = $r + 1                  # グラフの上端 (0 起点の行位置。所見の行の次の行)
        $catRef = ('{0}!$A${1}:$A${2}' -f $ds, $gl.First, $gl.Last)
        $catNum = New-Object double[] $bk.Count
        for ($b = 0; $b -lt $bk.Count; $b++) { $catNum[$b] = ([datetime]::new($bk.First + [long]$b * $bk.Unit)).ToOADate() }
        $colRef = { param([int]$Col) ('{0}!${1}${2}:${1}${3}' -f $ds, $script:ColNames[$Col], $gl.First, $gl.Last) }
        # (a) タスク別のリクエスト数の推移 (タスクごとの色は表示順に固定。9 個目以降は「その他」)
        $series = @()
        for ($s = 0; $s -lt $gl.SeriesCount; $s++) {
            $color = $script:TaskOtherColor
            if ($s -lt $gl.ShownCount) { $color = $g.Shown[$s].Color }
            $series += @{ Name = $gl.SeriesNames[$s]; Color = $color; ValRef = (& $colRef (1 + $s)); Cache = $bk.Data[$s] }
        }
        $charts.Add((Get-ChartXml -Title ('タスク別のリクエスト数の推移 ({0}ごと)' -f $unitText) -CatRef $catRef -CatNumCache $catNum -CatFormat $gl.Tick.Format -TickSkip $gl.Tick.Skip -Series $series -Stacked $false `
                    -AxisId (3100 + $gi * 30) -Kind 'line' -PlotVisibleOnly $false))
        [void]$anchors.Append((Get-AnchorXml $charts.Count 0 $top 12 ($top + 18)))
        # (b) 1 タスクに集中した場合 (全タスクの合計) と、分散後の最大のタスク・1 タスクあたり平均
        $series = @(
            @{ Name = '全タスクの合計 (1 タスクに集中した場合)'; Color = $script:TaskColorTotal; ValRef = (& $colRef $gl.TotalCol); Cache = $bk.Total },
            @{ Name = '分散後: 最大のタスク'; Color = $script:TaskColorMax; ValRef = (& $colRef $gl.MaxCol); Cache = $bk.Max },
            @{ Name = '分散後: 1 タスクあたり平均'; Color = $script:TaskColorAvg; Dash = $true; ValRef = (& $colRef $gl.AvgCol); Cache = $bk.Avg }
        )
        $charts.Add((Get-ChartXml -Title ('1 タスクに集中した場合と分散後の負荷 ({0}ごと)' -f $unitText) -CatRef $catRef -CatNumCache $catNum -CatFormat $gl.Tick.Format -TickSkip $gl.Tick.Skip -Series $series -Stacked $false `
                    -AxisId (3110 + $gi * 30) -Kind 'line' -PlotVisibleOnly $false))
        [void]$anchors.Append((Get-AnchorXml $charts.Count 12 $top 24 ($top + 18)))
        # (c) タスク別のリクエスト数 (期間全体) と均等に分散した場合。右側にタスク別の表
        $th = $top + 21                # 表の見出しの行 (1 起点。グラフ (c) の上端と同じ高さ)
        $hv = New-Object object[] 24
        $hs = New-Object int[] 24
        for ($i = 0; $i -lt 24; $i++) { $hs[$i] = -1 }
        $hv[12] = 'タスク (表示名)'
        $hv[14] = 'ECS タスクID'
        if ($g.Src -eq 'TRACE') { $hv[14] = 'ECS タスクID (対応付けの結果)' }
        $hv[18] = 'リクエスト数'; $hv[19] = ('割合' + "`n" + '(%)'); $hv[20] = ('均等に分散' + "`n" + 'した場合'); $hv[21] = ('均等配分' + "`n" + 'との比'); $hv[22] = ('ピーク' + "`n" + '1 分'); $hv[23] = '判定'
        for ($i = 12; $i -lt 24; $i++) { $hs[$i] = $script:S_HEADER }
        Write-XlsxRow $sheet $th $hv $hs 30
        $merges.Add(('M{0}:N{0}' -f $th)); $merges.Add(('O{0}:R{0}' -f $th))
        $rr = $th
        $labels = New-Object string[] $g.N
        $totals = New-Object double[] $g.N
        $evens = New-Object double[] $g.N
        for ($q = 0; $q -lt $g.N; $q++) {
            $t = $g.Tasks[$q]
            $rr++
            $rv = New-Object object[] 24
            $rs = New-Object int[] 24
            for ($i = 0; $i -lt 24; $i++) { $rs[$i] = -1 }
            $rv[12] = $t.Label; $rs[12] = $script:S_TEXT; $rs[13] = $script:S_TEXT
            $rv[14] = (Get-TaskIdText $t)
            for ($i = 14; $i -le 17; $i++) { $rs[$i] = $script:S_TEXT }
            $rv[18] = $t.Total; $rs[18] = $script:S_INT
            $rv[19] = $t.Share; $rs[19] = $script:S_DEC1
            $rv[20] = $t.Even; $rs[20] = $script:S_INT
            $rv[21] = (Get-TaskNum $t.Ratio); $rs[21] = $script:S_DEC2
            if ($g.N -gt 1 -and ($t.Ratio -ge $script:TaskBalanceNote -or $t.Ratio -le $script:TaskBalanceNoteLow)) { $rs[21] = $script:S_DEC2_ALERT }
            $rv[22] = $t.PeakMinCount; $rs[22] = $script:S_INT
            $rv[23] = $t.Judge; $rs[23] = $script:TaskJudgeStyles[$t.JudgeLevel]
            Write-XlsxRow $sheet $rr $rv $rs
            $merges.Add(('M{0}:N{0}' -f $rr)); $merges.Add(('O{0}:R{0}' -f $rr))
            $labels[$q] = $t.Label; $totals[$q] = $t.Total; $evens[$q] = $t.Even
        }
        $rr++
        $rv = New-Object object[] 24
        $rs = New-Object int[] 24
        for ($i = 0; $i -lt 24; $i++) { $rs[$i] = -1 }
        $rv[12] = '合計'
        for ($i = 12; $i -le 17; $i++) { $rs[$i] = $script:S_LABEL }
        $rv[18] = $g.Total; $rs[18] = $script:S_INT_LABEL
        $rv[19] = 100; $rs[19] = $script:S_INT_LABEL
        $rv[20] = $g.Total; $rs[20] = $script:S_INT_LABEL
        Write-XlsxRow $sheet $rr $rv $rs
        $merges.Add(('M{0}:N{0}' -f $rr)); $merges.Add(('O{0}:R{0}' -f $rr))
        $series = @(
            @{ Name = 'リクエスト数'; Color = $script:TaskColorTotal; ValRef = ('{0}!$S${1}:$S${2}' -f $cs, ($th + 1), ($th + $g.N)); Cache = $totals },
            @{ Name = '均等に分散した場合 (各時刻の稼働タスクで均等割)'; Color = $script:TaskColorAvg; ValRef = ('{0}!$U${1}:$U${2}' -f $cs, ($th + 1), ($th + $g.N)); Cache = $evens }
        )
        $charts.Add((Get-ChartXml -Title 'タスク別のリクエスト数 (期間全体)' -CatRef ('{0}!$M${1}:$M${2}' -f $cs, ($th + 1), ($th + $g.N)) -CatCache $labels -Series $series -Stacked $false `
                    -AxisId (3120 + $gi * 30) -Outline ($g.N -le 24)))
        [void]$anchors.Append((Get-AnchorXml $charts.Count 0 ($top + 20) 12 ($top + 38)))
        $r = [Math]::Max($top + 40, $rr + 2)
    }
    Close-XlsxSheet $sheet $null $merges.ToArray() 3
    $script:TaskDrawing = @{ SheetNo = $sheet.Def.No; Anchors = $anchors; Charts = $charts }
}

function Write-TaskHourlySheet {
    # タスク負荷時間帯: サービス (集計元) ごと・1 時間ごとのタスク別のリクエスト数 (色の濃さで件数を示す)
    param($Xlsx, [object[]]$Groups)
    $unit = $script:taskHourTicks
    $plans = New-Object System.Collections.Generic.List[object]
    $maxS = 1
    foreach ($g in $Groups) {
        $tasks = $g.Tasks
        $shown = $tasks
        $others = @()
        if ($tasks.Length -gt $script:TaskMaxHourlyCols) {
            $top = @($tasks | Sort-Object { $_.Total } -Descending | Select-Object -First ($script:TaskMaxHourlyCols - 1))
            $shown = @($tasks | Where-Object { $top -contains $_ })
            $others = @($tasks | Where-Object { $top -notcontains $_ })
        }
        $nS = $shown.Length
        if ($others.Length -gt 0) { $nS++ }
        if ($nS -gt $maxS) { $maxS = $nS }
        $plans.Add(@{ G = $g; Shown = $shown; Others = $others; NS = $nS })
    }
    $nCols = 1 + $maxS + 5
    $widths = New-Object double[] $nCols
    $widths[0] = 17
    for ($i = 1; $i -lt $nCols; $i++) { $widths[$i] = 12 }
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:TaskSheetHourly -ColWidths $widths
    $sheet.Def.TitleRow = 0
    Write-XlsxRow $sheet 1 @(('タスク負荷時間帯 (タスクごとの {0}ごとのリクエスト数)' -f $script:taskHourText)) @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ セルの色が濃いほどリクエストが多い (サービスごとに、最小 = 白 ～ 最大 = 青) ／ 合計 = 1 タスクに集中した場合の件数 ／ 偏り (最大 ÷ 時間帯の平均) = その時間帯の最大のタスクの件数 ÷ その時間帯の 1 タスク平均 (合計 ÷ 稼働タスク数。稼働タスクが 2 つ以上・1 タスク平均 30 件以上の時間帯で {1:N2} 以上を強調。「{2}」シートの均等配分との比とは別の指標)' -f $script:scopeNote, $script:TaskBalanceWarn, $script:TaskSheetAnalysis)) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @(('時系列のグラフは「{0}」シート、ECS メトリクス (1 分値) と比べるピーク時刻は「{1}」シートを参照してください。' -f $script:TaskSheetChart, $script:TaskSheetEcs)) @($script:S_NOTE)
    $cf = New-Object System.Text.StringBuilder
    $prio = 0
    $r = 5
    foreach ($pl in $plans) {
        $g = $pl.G
        $nS = $pl.NS
        $hfirst = ([datetime]::new($g.WinFirst)).Date.Ticks
        if ($script:WinOn) {
            # 対象期間の開始時刻を含む時間帯 (1 時間または 1 日) の先頭から出力する (既定の 0:00 開始は従来と同じ)
            $hsD = ([datetime]::new($script:WinStart)).Date.Ticks
            $hsOff = $script:WinStart - $hsD
            $hsFloor = $hsD + ($hsOff - ($hsOff % $unit))
            if ($hsFloor -gt $hfirst) { $hfirst = $hsFloor }
        }
        $bk = Get-TaskBuckets $g $unit $pl.Shown $pl.Others 0 $hfirst $g.WinLast
        Write-TaskSection $sheet $r ('■ {0}  ({1}ごと)' -f $g.Label, $script:taskHourText) $nCols
        $hv = New-Object object[] $nCols
        $hs = New-Object int[] $nCols
        for ($i = 0; $i -lt $nCols; $i++) { $hs[$i] = -1 }
        $hv[0] = '時間帯 (開始)'; $hs[0] = $script:S_HEADER
        for ($q = 0; $q -lt $pl.Shown.Length; $q++) { $hv[1 + $q] = $pl.Shown[$q].Label; $hs[1 + $q] = $script:S_HEADER }
        if ($pl.Others.Length -gt 0) { $hv[$nS] = ('その他' + "`n" + ('({0} タスク)' -f $pl.Others.Length)); $hs[$nS] = $script:S_HEADER }
        $cT = $nS + 1
        $hv[$cT] = ('合計 (1 タスクに' + "`n" + '集中した場合)'); $hv[$cT + 1] = ('稼働' + "`n" + 'タスク数'); $hv[$cT + 2] = ('1 タスク' + "`n" + '平均')
        $hv[$cT + 3] = '最大のタスク'; $hv[$cT + 4] = ('偏り (最大 ÷ ' + "`n" + '時間帯の平均)')
        for ($i = $cT; $i -le $cT + 4; $i++) { $hs[$i] = $script:S_HEADER }
        Write-XlsxRow $sheet ($r + 1) $hv $hs 32
        $first = $r + 2
        for ($b = 0; $b -lt $bk.Count; $b++) {
            $rv = New-Object object[] $nCols
            $rs = New-Object int[] $nCols
            for ($i = 0; $i -lt $nCols; $i++) { $rs[$i] = -1 }
            $rv[0] = [datetime]::new($bk.First + [long]$b * $bk.Unit)
            $rs[0] = $script:S_DT_MIN
            for ($q = 0; $q -lt $nS; $q++) { $rv[1 + $q] = (Get-TaskNum $bk.Data[$q][$b]); $rs[1 + $q] = $script:S_INT }
            $rv[$cT] = (Get-TaskNum $bk.Total[$b]); $rs[$cT] = $script:S_INT
            $rv[$cT + 1] = $bk.Active[$b]; $rs[$cT + 1] = $script:S_INT
            $rv[$cT + 2] = (Get-TaskNum $bk.Avg[$b]); $rs[$cT + 2] = $script:S_DEC1
            if ($null -ne $bk.MaxTask[$b]) { $rv[$cT + 3] = $bk.MaxTask[$b].Label }
            $rs[$cT + 3] = $script:S_TEXT
            $ratio = $null
            if ($bk.Max[$b] -gt 0 -and $bk.Avg[$b] -gt 0) { $ratio = $bk.Max[$b] / $bk.Avg[$b] }
            $rv[$cT + 4] = $ratio
            $rs[$cT + 4] = $script:S_DEC2
            if ($null -ne $ratio -and [Math]::Round($ratio, 9) -ge $script:TaskBalanceWarn -and $bk.Avg[$b] -ge 30 -and $bk.Active[$b] -gt 1) { $rs[$cT + 4] = $script:S_DEC2_ALERT }
            Write-XlsxRow $sheet ($first + $b) $rv $rs
        }
        $last = $first + $bk.Count - 1
        $prio++
        [void]$cf.Append(('<conditionalFormatting sqref="B{0}:{1}{2}"><cfRule type="colorScale" priority="{3}"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF{4}"/></colorScale></cfRule></conditionalFormatting>' -f $first, $script:ColNames[$nS], $last, $prio, $script:TaskHeatColor))
        $r = $last + 3
    }
    Close-XlsxSheet $sheet $null $null -CondFormatXml $cf.ToString()
}

function New-TaskCheckItem {
    # ECS突合せの「確認すべきタスク」の 1 行 (From ～ To の時間帯のこのタスクのリクエスト数と、同じ時間帯の均等に分散した場合の件数)
    param($G, $T, [int]$Prio, [string]$Reason, [long]$From, [long]$To, [string]$Hint, [int]$Order)
    $cnt = Get-TaskRange $T $From $To
    $fair = Get-TaskFairShare $G $T $From $To
    $avg = $null; $ratio = $null
    if ($fair -gt 0) { $avg = $fair; $ratio = $cnt / $fair }
    $c5 = $null
    if ($G.Src -eq 'ACCESS') { $c5 = $T.C5xx }
    $row = [object[]]@($null, @{ V = $script:TaskPrioLabels[$Prio]; S = $script:TaskPrioStyles[$Prio] }, $G.Container, $G.Service, (Get-TaskIdText $T), (Get-TaskIpText $T), $Reason,
        (Get-TaskDate $From), (Get-TaskDate $To), (Get-TaskUtc $G $From), (Get-TaskUtc $G $To), $cnt, $avg, $ratio, $T.Total, $T.Share, $c5, $Hint, $G.SrcLabel)
    return @{ Prio = $Prio; Order = $Order; Row = $row }
}

function Get-TaskCheckRows {
    # ECS突合せ: 確認すべきタスク (理由ごとに 1 行。優先度の高い順)
    param([object[]]$Primary)
    $minT = $script:MinuteTicks
    $hourT = 60 * $minT
    $win = $script:TaskCheckMinutes * $minT
    $hint = @{
        Peak  = 'ピーク時刻の CPU 使用率 (CpuUtilized)・メモリ使用率 (MemoryUtilized) の 1 分値を同じサービスの他のタスクと比べ、リクエスト数の比率と CPU の比率が見合っているか (CPU だけが高い場合は、処理の重いリクエストの偏り・GC・バッチ処理などを確認)'
        High  = 'CPU・メモリ・ネットワーク受信量 (NetworkRxBytes) が他のタスクより高くないか。ALB のターゲットの登録状態・スティッキーセッションの設定、接続の再利用 (Keep-Alive) による偏り'
        Low   = 'ALB のターゲットのヘルスチェックの状態 (healthy / unhealthy / draining)・ターゲットグループへの登録時刻、タスクの起動時刻。CPU が他のタスクより低いままか'
        Zero  = 'タスクの状態 (RUNNING か)、ALB のターゲットグループへの登録状態・ヘルスチェックの結果'
        Short = 'ECS のサービスのイベント、停止したタスクの停止理由 (ヘルスチェックの失敗・OutOfMemory・デプロイ・スケールイン)、タスクの開始・停止時刻'
        Err   = '同時刻の CPU・メモリ、MW_エラー一覧 (同じ ECS タスクID) のエラー、GC分析 (同じ ECS タスクID)、ヘルスチェックの状態'
        Ip    = 'ECS コンソールのタスクの詳細 (設定 → ネットワーク → プライベート IP) で、この IP アドレスのタスクID を確認'
    }
    $items = New-Object System.Collections.Generic.List[object]
    $order = 0
    foreach ($g in $Primary) {
        $p = $g.Peak
        # サービス全体のピーク時に最もリクエストが多いタスク (分散後の最大の負荷。CPU と比べる基準)
        if ($null -ne $p.MaxTask -and $p.Max -gt 0) {
            $prio = 1
            if ($g.N -gt 1 -and $p.Avg -gt 0 -and [Math]::Round($p.Max / $p.Avg, 9) -ge $script:TaskBalanceWarn -and $g.MeanCount -ge $script:TaskMinMeanCount) { $prio = 2 }
            $reason = ('サービス全体のピーク時 ({0}、全タスクの合計 {1:N0} 件/分) に最もリクエストが多いタスク (このタスク {2:N0} 件/分、1 タスク平均 {3:N1} 件/分)' -f (Get-TaskTimeText $p.Ticks), $p.Total, $p.Max, $p.Avg)
            $order++
            $items.Add((New-TaskCheckItem $g $p.MaxTask $prio $reason ($p.Ticks - $win) ($p.Ticks + $minT + $win) $hint.Peak $order))
        }
        $weak = ($g.MeanCount -lt $script:TaskMinMeanCount)
        foreach ($t in $g.Tasks) {
            if ($t.Total -eq 0) {
                $order++
                $items.Add((New-TaskCheckItem $g $t 2 'リクエストが記録されていない' $t.LifeFirst ($t.LifeLast + $minT) $hint.Zero $order))
                continue
            }
            if ($g.N -gt 1 -and $t.Eligible) {
                if ($t.Ratio -ge $script:TaskBalanceNote) {
                    $prio = 1
                    if ($t.Ratio -ge $script:TaskBalanceWarn -and -not $weak) { $prio = 2 }
                    $order++
                    $items.Add((New-TaskCheckItem $g $t $prio ('リクエストが多い (均等に分散した場合の {0:N2} 倍、割合 {1:N1}%)。時間帯はこのタスクのピーク 1 時間' -f $t.Ratio, $t.Share) $t.PeakHour ($t.PeakHour + $hourT) $hint.High $order))
                }
                elseif ($t.Ratio -le $script:TaskCheckLowRatio) {
                    $prio = 1
                    if ($t.Ratio -le $script:TaskBalanceWarnLow -and -not $weak) { $prio = 2 }
                    # 時間帯: サービス全体のピーク 1 時間 (このタスクが稼働していなかった場合は、このタスクのピーク 1 時間)
                    $from = $g.PeakHour.Ticks
                    $what = 'サービス全体のピーク 1 時間'
                    if ($t.LifeFirst -ge ($from + $hourT) -or $t.LifeLast -lt $from) { $from = $t.PeakHour; $what = 'このタスクのピーク 1 時間' }
                    $order++
                    $items.Add((New-TaskCheckItem $g $t $prio ('リクエストが少ない (均等に分散した場合の {0:N2} 倍、割合 {1:N1}%)。時間帯は{2}' -f $t.Ratio, $t.Share, $what) $from ($from + $hourT) $hint.Low $order))
                }
            }
            if ($t.Short) {
                # 期間の途中で起動した場合は起動時刻、途中で停止した場合は停止時刻の前後
                $center = $t.LifeLast
                $what = '停止'
                if (($t.LifeFirst - $g.WinFirst) -gt ($g.WinLast - $t.LifeLast)) { $center = $t.LifeFirst; $what = '起動' }
                $order++
                $items.Add((New-TaskCheckItem $g $t 1 ('ログの期間が短い ({0} ～ {1})。期間の途中で{2}した可能性' -f (Get-TaskTimeText $t.LifeFirst), (Get-TaskTimeText $t.LifeLast), $what) ($center - $win) ($center + $minT + $win) $hint.Short $order))
            }
            if ($g.Src -eq 'ACCESS' -and $g.N -gt 1 -and $t.C5xx -ge 10 -and ($t.C5xx * 2) -ge $g.C5xx) {
                $ek = [long]0; $ev = [long]0
                foreach ($e in $t.Err5Hours.GetEnumerator()) {
                    if ($e.Value -gt $ev -or ($e.Value -eq $ev -and ($ek -eq 0 -or $e.Key -lt $ek))) { $ek = $e.Key; $ev = $e.Value }
                }
                $order++
                $items.Add((New-TaskCheckItem $g $t 2 ('5xx 応答が集中 ({0:N0} 件 ／ サービス全体の {1:N0}%)。時間帯は 5xx が最も多い 1 時間' -f $t.C5xx, ($t.C5xx * 100.0 / $g.C5xx)) $ek ($ek + $hourT) $hint.Err $order))
            }
        }
        # tracelog の IP アドレスに対応する ECS タスクID を特定できない場合
        if ($g.Src -eq 'ACCESS' -and $null -ne $g.Pair) {
            foreach ($t in $g.Pair.Tasks) {
                if ($null -ne $t.MatchTask) { continue }
                $order++
                $items.Add((New-TaskCheckItem $g.Pair $t 0 'tracelog の IP アドレスに対応する ECS タスクID を特定できない' $t.LifeFirst ($t.LifeLast + $minT) $hint.Ip $order))
            }
        }
    }
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 0
    foreach ($it in @($items.ToArray() | Sort-Object @{ Expression = { $_.Prio }; Descending = $true }, @{ Expression = { $_.Order } })) {
        $no++
        $it.Row[0] = $no
        $rows.Add($it.Row)
    }
    return , $rows
}

function Write-TaskEcsSheet {
    # ECS突合せ: 確認すべきタスク / ピーク時刻のタスク別の件数 / タスク一覧 (ECS タスクID と IP アドレスの対応) / 1 タスクに集中した場合の試算 / 確認方法
    param($Xlsx, [object[]]$Groups)
    $widths = [double[]]@(6, 8, 9, 13, 34, 14, 42, 17, 17, 17, 17, 12, 12, 10, 12, 10, 10, 52, 16)
    $nc = $widths.Length
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:TaskSheetEcs -ColWidths $widths
    $sheet.Def.TitleRow = 0
    $merges = New-Object System.Collections.Generic.List[string]
    $minT = $script:MinuteTicks
    $primary = Get-TaskPrimaryGroups $Groups
    # ログの時刻のタイムゾーン (access_log の時刻から判定)
    $zoneList = New-Object System.Collections.Generic.List[string]
    $unknownZone = 0
    $mixedZone = 0
    foreach ($g in $primary) {
        if ($g.ZoneMixed) { $mixedZone++ }
        if ($null -eq $g.ZoneOffset) { $unknownZone++ }
        if ($g.Zone.Length -gt 0 -and -not $zoneList.Contains($g.Zone)) { $zoneList.Add($g.Zone) }
    }
    if ($zoneList.Count -eq 0) { $zoneText = '時刻はログに出力された時刻です (タイムゾーンが不明なため、UTC の列は空欄)' }
    elseif ($zoneList.Count -eq 1 -and $unknownZone -eq 0 -and $mixedZone -eq 0) { $zoneText = ('時刻はログに出力された時刻です (タイムゾーン {0}: access_log の時刻から判定)。UTC の列は、この時差で換算した時刻です' -f $zoneList[0]) }
    elseif ($mixedZone -gt 0) { $zoneText = ('時刻はログに出力された時刻です (タイムゾーン: {0}。同一サービス内で異なるタイムゾーンが混在する集計 {1:N0} 件は安全のため UTC 換算を空欄としています)' -f ($zoneList.ToArray() -join ' / '), $mixedZone) }
    else { $zoneText = ('時刻はログに出力された時刻です (タイムゾーン: {0})。UTC の列は、サービスごとの access_log のタイムゾーンで換算しています (不明な場合は空欄)' -f ($zoneList.ToArray() -join ' / ')) }
    Write-XlsxRow $sheet 1 @('ECS メトリクスとの突き合わせ (確認すべきタスクとリクエスト状況)') @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ {1}' -f $script:scopeNote, $zoneText)) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @('tracelog の IP アドレスと ECS タスクID の対応は推定を含みます (対応付けの方法・信頼度を参照)。ECS コンソールのタスクの詳細 (設定 → ネットワーク → プライベート IP) で確認してください。リクエスト数・5xx は、access_log があるサービスは access_log (ヘルスチェックの行を除く)、ないサービスは tracelog の件数です。') @($script:S_NOTE)

    # ----- 確認すべきタスク -----
    $r = 5
    Write-TaskSection $sheet $r '■ 確認すべきタスク (優先度の高い順): 「確認する時間帯」の CPU・メモリなどのメトリクスを、同じサービスの他のタスクと比べてください' $nc
    $r++
    $cols = @(
        @{ H = 'No'; S = $script:S_INT }, @{ H = '優先度'; S = $script:S_JUDGE0 }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = 'ECS タスクID'; S = $script:S_TEXT }, @{ H = 'IP アドレス'; S = $script:S_TEXT }, @{ H = '確認する理由'; S = $script:S_WRAP },
        @{ H = ('確認する時間帯' + "`n" + '開始 (ログの時刻)'); S = $script:S_DT_MIN }, @{ H = ('確認する時間帯' + "`n" + '終了 (ログの時刻)'); S = $script:S_DT_MIN },
        @{ H = ('確認する時間帯' + "`n" + '開始 (UTC)'); S = $script:S_DT_MIN }, @{ H = ('確認する時間帯' + "`n" + '終了 (UTC)'); S = $script:S_DT_MIN },
        @{ H = ('その時間帯の' + "`n" + 'リクエスト数' + "`n" + '(このタスク)'); S = $script:S_INT }, @{ H = ('同じ時間帯の' + "`n" + '均等に分散した' + "`n" + '場合の件数'); S = $script:S_DEC1 },
        @{ H = ('均等配分' + "`n" + 'との比'); S = $script:S_DEC2 }, @{ H = ('期間全体の' + "`n" + 'リクエスト数'); S = $script:S_INT }, @{ H = ('割合' + "`n" + '(%)'); S = $script:S_DEC1 },
        @{ H = '5xx'; S = $script:S_INT }, @{ H = '確認するメトリクス・観点'; S = $script:S_WRAP }, @{ H = '集計元'; S = $script:S_WRAP }
    )
    $rows = Get-TaskCheckRows $primary
    $r = Write-TaskTable $sheet $r $cols $rows 44
    if ($rows.Count -eq 0) {
        $r++
        Write-XlsxRow $sheet $r @('確認すべきタスクはありません。') @($script:S_NOTE)
    }

    # ----- ピーク時刻のタスク別リクエスト数 -----
    $r += 2
    Write-TaskSection $sheet $r '■ ピーク時刻のタスク別リクエスト数 (1 分間): CloudWatch の 1 分値 (CPU・メモリ) と比べてください' $nc
    $r++
    $cols = @(
        @{ H = 'No'; S = $script:S_INT }, @{ H = '順位'; S = $script:S_INT }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = '集計元'; S = $script:S_WRAP }, @{ H = ('全タスクの合計' + "`n" + '(1 タスクに' + "`n" + '集中した場合)'); S = $script:S_INT_ALERT_B },
        @{ H = 'タスク別の件数 (内訳)'; S = $script:S_WRAP },
        @{ H = '時刻 (ログの時刻)'; S = $script:S_DT_MIN }, @{ H = '時刻 (UTC)'; S = $script:S_DT_MIN },
        @{ H = '稼働タスク数'; S = $script:S_INT }, @{ H = ('1 タスク' + "`n" + '平均'); S = $script:S_DEC1 },
        @{ H = ('最大' + "`n" + '(件)'); S = $script:S_INT }, @{ H = '最大のタスク'; S = $script:S_TEXT },
        @{ H = ('最小' + "`n" + '(件)'); S = $script:S_INT }, @{ H = '最小のタスク'; S = $script:S_TEXT },
        @{ H = ('偏り' + "`n" + '(最大 ÷ 平均)'); S = $script:S_DEC2 }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 0
    foreach ($g in $Groups) {
        $rank = 0
        foreach ($p in $g.Peaks) {
            $rank++
            $no++
            $parts = New-Object System.Collections.Generic.List[string]
            for ($i = 0; $i -lt $p.Tasks.Length; $i++) { $parts.Add(('{0}: {1:N0}' -f $p.Tasks[$i].Label, $p.Counts[$i])) }
            $ratio = $null
            if ($p.Avg -gt 0) { $ratio = $p.Max / $p.Avg }
            $maxL = ''
            if ($null -ne $p.MaxTask) { $maxL = $p.MaxTask.Label }
            $minL = ''
            if ($null -ne $p.MinTask) { $minL = $p.MinTask.Label }
            $rows.Add([object[]]@($no, $rank, $g.Container, $g.Service, $g.SrcLabel, $p.Total, ($parts.ToArray() -join ' / '),
                    (Get-TaskDate $p.Ticks), (Get-TaskUtc $g $p.Ticks), $p.Active, (Get-TaskNum $p.Avg), $p.Max, $maxL, $p.Min, $minL, $ratio))
        }
    }
    $r = Write-TaskTable $sheet $r $cols $rows 44

    # ----- タスク一覧 (ECS タスクID と IP アドレスの対応) -----
    $r += 2
    Write-TaskSection $sheet $r '■ タスク一覧 (ECS タスクID と IP アドレスの対応・リクエスト状況)' $nc
    $r++
    $cols = @(
        @{ H = 'No'; S = $script:S_INT }, @{ H = '判定'; S = $script:S_JUDGE0 }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = 'ECS タスクID'; S = $script:S_TEXT }, @{ H = ('IP アドレス' + "`n" + '(tracelog)'); S = $script:S_TEXT }, @{ H = '対応付けの方法 (信頼度)'; S = $script:S_WRAP },
        @{ H = ('ログの期間' + "`n" + '開始'); S = $script:S_DT_MIN }, @{ H = ('ログの期間' + "`n" + '終了'); S = $script:S_DT_MIN },
        @{ H = ('ピーク 1 分' + "`n" + 'の時刻'); S = $script:S_DT_MIN }, @{ H = ('ピーク 1 分' + "`n" + '(件)'); S = $script:S_INT },
        @{ H = ('access_log' + "`n" + 'リクエスト数'); S = $script:S_INT }, @{ H = ('割合' + "`n" + '(%)'); S = $script:S_DEC1 }, @{ H = ('均等配分' + "`n" + 'との比'); S = $script:S_DEC2 },
        @{ H = ('tracelog' + "`n" + 'リクエスト数'); S = $script:S_INT }, @{ H = ('割合' + "`n" + '(%)'); S = $script:S_DEC1 },
        @{ H = '5xx'; S = $script:S_INT }, @{ H = '備考'; S = $script:S_WRAP }, @{ H = '集計元'; S = $script:S_WRAP }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 0
    foreach ($g in $primary) {
        $ag = $null
        $tg = $null
        if ($g.Src -eq 'ACCESS') { $ag = $g; $tg = $g.Pair } else { $tg = $g }
        if ($null -ne $ag) {
            foreach ($a in $ag.Tasks) {
                $no++
                $t = $a.MatchTask
                $method = '-'
                if ($null -ne $t) { $method = ('{0} (信頼度: {1})' -f $a.MatchMethod, $a.MatchConf) }
                elseif ($null -ne $tg) { $method = '対応する tracelog の IP アドレスなし' }
                $note = ('4xx {0:N0} 件 ／ ヘルスチェック {1:N0} 件' -f $a.C4xx, $a.Health)
                if ($a.Key -eq 'current' -or $a.Key.StartsWith('(')) { $note += ' ／ ECS タスクID のフォルダーではないため、タスクID は不明' }
                if ($a.Short) { $note += ' ／ ログの期間が短い (途中で起動・停止した可能性)' }
                $tCnt = $null; $tShare = $null; $ip = ''; $srcText = 'access_log'
                if ($null -ne $t) { $tCnt = $t.Total; $tShare = $t.Share; $ip = $t.Ip; $srcText = 'access_log + tracelog' }
                $ratioS = $script:S_DEC2
                if ($ag.N -gt 1 -and ($a.Ratio -ge $script:TaskBalanceNote -or $a.Ratio -le $script:TaskBalanceNoteLow)) { $ratioS = $script:S_DEC2_ALERT }
                $rows.Add([object[]]@($no, @{ V = $a.Judge; S = $script:TaskJudgeStyles[$a.JudgeLevel] }, $ag.Container, $ag.Service, $a.Key, $ip, $method,
                        (Get-TaskDate $a.LifeFirst), (Get-TaskDate $a.LifeLast), (Get-TaskDate $a.PeakMin), $a.PeakMinCount,
                        $a.Total, $a.Share, @{ V = (Get-TaskNum $a.Ratio); S = $ratioS }, $tCnt, $tShare, $a.C5xx, $note, $srcText))
            }
        }
        if ($null -ne $tg) {
            foreach ($t in $tg.Tasks) {
                if ($null -ne $ag -and $null -ne $t.MatchTask) { continue }
                $no++
                $method = '- (access_log なし)'
                if ($null -ne $ag) { $method = '対応する ECS タスクID を特定できない' }
                $note = 'ECS コンソールで、プライベート IP がこの IP アドレスのタスクを確認してください'
                if ($t.TaskId.Length -gt 0) { $note = 'mid/<ECSタスクID>/ 配下の tracelog' }
                elseif ($t.Ip.Length -eq 0) { $note = 'ファイル名に IP アドレスが含まれていない tracelog です' }
                if ($t.Short) { $note += ' ／ ログの期間が短い (途中で起動・停止した可能性)' }
                $judgeV = '-'; $judgeS = $script:S_JUDGE0; $ratioV = $null; $ratioS = $script:S_DEC2
                if ($null -eq $ag) {
                    $judgeV = $t.Judge; $judgeS = $script:TaskJudgeStyles[$t.JudgeLevel]; $ratioV = (Get-TaskNum $t.Ratio)
                    if ($tg.N -gt 1 -and ($t.Ratio -ge $script:TaskBalanceNote -or $t.Ratio -le $script:TaskBalanceNoteLow)) { $ratioS = $script:S_DEC2_ALERT }
                }
                $rows.Add([object[]]@($no, @{ V = $judgeV; S = $judgeS }, $tg.Container, $tg.Service, (Get-TaskIdText $t), $t.Ip, $method,
                        (Get-TaskDate $t.LifeFirst), (Get-TaskDate $t.LifeLast), (Get-TaskDate $t.PeakMin), $t.PeakMinCount,
                        $null, $null, @{ V = $ratioV; S = $ratioS }, $t.Total, $t.Share, $null, $note, 'tracelog'))
            }
        }
    }
    $r = Write-TaskTable $sheet $r $cols $rows 44

    # ----- 1 タスクに集中した場合の試算 (CPU 使用率を入力すると計算する) -----
    $r += 2
    Write-TaskSection $sheet $r '■ 1 タスクに集中した場合の負荷の試算: ピーク時刻の CPU 使用率 (L 列) を入力すると、1 タスクに集中した場合の目安を計算します' $nc
    $r++
    $hv = New-Object object[] $nc
    $hs = New-Object int[] $nc
    for ($i = 0; $i -lt $nc; $i++) { $hs[$i] = $script:S_HEADER }
    $hs[15] = -1; $hs[16] = -1; $hs[18] = -1
    $hv[0] = 'No'; $hv[1] = ''; $hv[2] = 'コンテナ'; $hv[3] = 'ECS サービス'; $hv[4] = '最も負荷の高いタスク (ECS タスクID)'
    $hv[5] = ('そのタスクの' + "`n" + '件数 (件/分)'); $hv[6] = '集計元'; $hv[7] = ('ピーク時刻' + "`n" + '(ログの時刻)'); $hv[8] = ('ピーク時刻' + "`n" + '(UTC)')
    $hv[9] = ('全タスクの合計' + "`n" + '= 1 タスクに集中' + "`n" + 'した場合 (件/分)'); $hv[10] = ('倍率' + "`n" + '(合計 ÷' + "`n" + 'そのタスク)')
    $hv[11] = ('[入力]' + "`n" + 'そのタスクの' + "`n" + 'CPU 使用率 (%)'); $hv[12] = ('1 タスクに集中' + "`n" + 'した場合の CPU' + "`n" + '使用率の目安 (%)')
    $hv[13] = ('[入力]' + "`n" + '目標の CPU' + "`n" + '使用率 (%)'); $hv[14] = ('必要な' + "`n" + 'タスク数' + "`n" + 'の目安'); $hv[17] = '判定'
    Write-XlsxRow $sheet $r $hv $hs 58
    $inFirst = $r + 1
    $no = 0
    foreach ($g in $primary) {
        $p = $g.Peak
        if ($null -eq $p.MaxTask -or $p.Max -le 0) { continue }
        $r++
        $no++
        $rv = New-Object object[] $nc
        $rs = New-Object int[] $nc
        for ($i = 0; $i -lt $nc; $i++) { $rs[$i] = -1 }
        $rv[0] = $no; $rs[0] = $script:S_INT
        $rs[1] = $script:S_TEXT
        $rv[2] = $g.Container; $rs[2] = $script:S_CENTER
        $rv[3] = $g.Service; $rs[3] = $script:S_TEXT
        $idText = Get-TaskIdText $p.MaxTask
        if ($p.MaxTask.Src -eq 'TRACE' -and $p.MaxTask.Ip.Length -gt 0) { $idText = ('{0} (IP: {1})' -f $idText, $p.MaxTask.Ip) }
        $rv[4] = $idText; $rs[4] = $script:S_WRAP
        $rv[5] = $p.Max; $rs[5] = $script:S_INT
        $rv[6] = $g.SrcLabel; $rs[6] = $script:S_WRAP
        $rv[7] = (Get-TaskDate $p.Ticks); $rs[7] = $script:S_DT_MIN
        $rv[8] = (Get-TaskUtc $g $p.Ticks); $rs[8] = $script:S_DT_MIN
        $rv[9] = $p.Total; $rs[9] = $script:S_INT_ALERT_B
        $rv[10] = @{ F = ('IF(F{0}>0,J{0}/F{0},"")' -f $r); N = ($p.Total / [double]$p.Max) }; $rs[10] = $script:S_DEC1
        $rv[11] = $null; $rs[11] = $script:S_INPUT_NUM
        $rv[12] = @{ F = ('IF(ISNUMBER(L{0}),L{0}*K{0},"")' -f $r); N = $null }; $rs[12] = $script:S_DEC1
        $rv[13] = 70; $rs[13] = $script:S_INPUT_NUM
        $rv[14] = @{ F = ('IF(AND(ISNUMBER(M{0}),ISNUMBER(N{0}),N{0}>0),ROUNDUP(M{0}/N{0},0),"")' -f $r); N = $null }; $rs[14] = $script:S_INT
        $prompt = '← L 列に、ピーク時刻のこのタスクの CPU 使用率 (%) を入力してください'
        $judgeF = ('IF(NOT(ISNUMBER(M{0})),"{1}",IF(M{0}>=100,"1 タスクに集中すると CPU が不足し、処理しきれない見込みです",IF(AND(ISNUMBER(N{0}),M{0}>N{0}),"1 タスクに集中すると、目標の CPU 使用率を超える見込みです","1 タスクに集中しても、目標の CPU 使用率以内の見込みです")))' -f $r, $prompt)
        $rv[17] = @{ F = $judgeF; V = $prompt }; $rs[17] = $script:S_WRAP
        Write-XlsxRow $sheet $r $rv $rs
    }
    $inLast = $r
    $r++
    Write-XlsxRow $sheet $r @('※ CPU 使用率はリクエスト数に比例すると仮定した目安です (アイドル時の CPU・GC・バッチ処理などは考慮していません)。メモリ使用率はリクエスト数に比例しないため、試算の対象外です。CPU 使用率は Container Insights の CpuUtilized ÷ CpuReserved × 100 で確認できます。') @($script:S_NOTE)
    $dv = ''
    if ($inLast -ge $inFirst) {
        $dv = ('<dataValidations count="1"><dataValidation type="decimal" operator="between" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="CPU 使用率 (%)" error="0 以上の数値を入力してください。" promptTitle="CPU 使用率 (%)" prompt="ECS メトリクス (Container Insights) で確認した CPU 使用率 (%) を入力します。目標の CPU 使用率は、1 タスクあたりの上限の目安です。" sqref="L{0}:L{1} N{0}:N{1}"><formula1>0</formula1><formula2>100000</formula2></dataValidation></dataValidations>' -f $inFirst, $inLast)
    }

    # ----- CloudWatch での確認方法 -----
    $r += 2
    Write-TaskSection $sheet $r '■ CloudWatch での確認方法' $nc
    $guide = New-Object System.Collections.Generic.List[object]
    $guide.Add(@('タスク配置と振り分け', $script:RoutingNote))
    $guide.Add(@('タスクごとの CPU・メモリ', 'Container Insights のパフォーマンスログ (ロググループ /aws/ecs/containerinsights/<クラスター名>/performance) を CloudWatch Logs Insights で検索します。標準の Container Insights では、タスク単位の値はメトリクスではなく、このログの Type = "Task" の行 (TaskId・CpuUtilized・MemoryUtilized) で確認します。拡張オブザーバビリティを有効にしている場合は、ECS/ContainerInsights のタスク単位のメトリクスでも確認できます。'))
    foreach ($g in $primary) {
        $serviceConfig = $script:ReportServices[$g.Service]
        if ($null -ne $serviceConfig) {
            $guide.Add(@(('{0} / {1} の割り当て (構成前提)' -f $g.Service, $g.Container),
                ((Get-TaskCapacityText $serviceConfig $g.Container) + '。CPU・メモリの使用率は、タスク全体の割り当てとコンテナごとの割り当てを区別して比べてください。タスク定義で実際の割り当てを確認できる場合は、そちらを基準にしてください。')))
        }
        $ids = New-Object System.Collections.Generic.List[string]
        foreach ($t in $g.Tasks) {
            $id = Get-TaskIdText $t
            if ($id -match '^[0-9A-Za-z][0-9A-Za-z-]{7,}$' -and -not $ids.Contains($id)) { $ids.Add($id) }
        }
        $label = ('クエリの例' + "`n" + ('({0} / {1})' -f $g.Container, $g.Service))
        if ($ids.Count -gt 0) {
            $quoted = New-Object System.Collections.Generic.List[string]
            foreach ($id in $ids) { $quoted.Add(('"' + $id + '"')) }
            $q = 'fields @timestamp, TaskId, CpuUtilized, MemoryUtilized' + "`n" + '| filter Type = "Task" and TaskId in [' + ($quoted.ToArray() -join ', ') + ']' + "`n" + '| sort @timestamp asc'
        }
        else {
            $q = 'ECS タスクID が特定できないため、ECS コンソールで IP アドレスからタスクID を確認し、次のクエリの <ECS タスクID> を置き換えてください。' + "`n" +
            'fields @timestamp, TaskId, CpuUtilized, MemoryUtilized' + "`n" + '| filter Type = "Task" and TaskId = "<ECS タスクID>"' + "`n" + '| sort @timestamp asc'
        }
        $guide.Add(@($label, $q))
    }
    $guide.Add(@('1 分ごとの集計', 'Logs Insights で | stats avg(CpuUtilized), avg(MemoryUtilized) by bin(1m), TaskId とすると、タスクごとの 1 分ごとの値になり、このシートのピーク時刻のリクエスト数 (1 分間) と比べられます。'))
    $guide.Add(@('サービス全体の CPU・メモリ', 'AWS/ECS 名前空間の CPUUtilization・MemoryUtilization (ClusterName・ServiceName) は、サービス内のタスクの平均です。タスク間の偏りは分からないため、上記のタスク単位の値と比べてください。'))
    $guide.Add(@('IP アドレスとタスクID', 'ECS コンソール → クラスター → サービス → タスク → タスクを選ぶと、設定 (ネットワーク) にプライベート IP が表示されます。ALB のアクセスログの target:port の列でも、タスク (IP アドレス) ごとのリクエスト数を確認できます。'))
    $guide.Add(@('タイムゾーン', ('{0}。CloudWatch のコンソールは UTC またはローカル時刻で表示されるため、表示のタイムゾーンを合わせて比べてください。' -f $zoneText)))
    $textW = 0.0
    for ($i = 4; $i -lt $nc; $i++) { $textW += $widths[$i] }
    foreach ($gd in $guide) {
        $r++
        $rv = New-Object object[] $nc
        $rs = New-Object int[] $nc
        for ($i = 0; $i -lt $nc; $i++) { $rs[$i] = -1 }
        $rv[1] = $gd[0]
        for ($i = 1; $i -le 3; $i++) { $rs[$i] = $script:S_LABEL }
        $rv[4] = $gd[1]
        for ($i = 4; $i -lt $nc; $i++) { $rs[$i] = $script:S_WRAP }
        $h = [Math]::Max((Get-TaskTextHeight $gd[1] $textW), (Get-TaskTextHeight $gd[0] 30))
        Write-XlsxRow $sheet $r $rv $rs $h
        $merges.Add(('B{0}:D{0}' -f $r)); $merges.Add(('E{0}:S{0}' -f $r))
    }
    Close-XlsxSheet $sheet $null $merges.ToArray() 0 -ValidationXml $dv
}

function Write-TaskDataSheet {
    # タスク負荷データ: タスク負荷グラフの元データ (全サービスの比較 / サービス (集計元) ごとの時系列)
    param($Xlsx, [object[]]$Groups, $Layout)
    $maxS = 1
    foreach ($gl in $Layout.Groups) { if ($gl.SeriesCount -gt $maxS) { $maxS = $gl.SeriesCount } }
    $nCols = [Math]::Max(7, 1 + $maxS + 5)
    $widths = New-Object double[] $nCols
    $widths[0] = 30
    for ($i = 1; $i -lt $nCols; $i++) { $widths[$i] = 13 }
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:TaskSheetData -ColWidths $widths
    $sheet.Def.TitleRow = 0
    Write-XlsxRow $sheet 1 @('タスク負荷データ (タスク負荷グラフの元データ)') @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ 時系列は {1}ごとに集計 ({2} から、ログの最終時刻を含む区間まで。グラフシートと同じ時間帯。すべてのシートが同じ対象期間)' -f $script:scopeNote, $script:taskUnitText, $script:WinStartPhrase)) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @(('※「{0}」シートのグラフがこの表を行・列の位置で参照しています。行・列の挿入・削除・並べ替えはしないでください (絞り込みは可能)。' -f $script:TaskSheetChart)) @($script:S_NOTE)
    Write-TaskSection $sheet 4 '■ 全サービスの比較 (ピーク 1 分・タスクごとの割合)' 7
    $hdr = $script:S_HEADER
    Write-XlsxRow $sheet 5 @('サービス ／ 集計元', ('1 タスクに集中した場合' + "`n" + '(ピーク 1 分の合計)'), ('分散後:' + "`n" + '最大のタスク'), ('分散後:' + "`n" + '1 タスク平均'), ('最大の割合' + "`n" + '(%)'), ('均等時の割合' + "`n" + '(%)'), ('最小の割合' + "`n" + '(%)')) @($hdr, $hdr, $hdr, $hdr, $hdr, $hdr, $hdr) 32
    $r = $Layout.Overview.First
    foreach ($g in $Groups) {
        Write-XlsxRow $sheet $r @($g.Label, $g.Peak.Total, $g.Peak.Max, (Get-TaskNum $g.Peak.Avg), $g.MaxShare, $g.EvenShare, $g.MinShare) @($script:S_TEXT, $script:S_INT, $script:S_INT, $script:S_DEC1, $script:S_DEC1, $script:S_DEC1, $script:S_DEC1)
        $r++
    }
    for ($gi = 0; $gi -lt $Groups.Length; $gi++) {
        $g = $Groups[$gi]
        $gl = $Layout.Groups[$gi]
        $bk = $gl.Bk
        $n = 1 + $gl.SeriesCount + 5
        Write-TaskSection $sheet $gl.Section ('■ {0}  ({1}ごと)' -f $g.Label, $script:taskUnitText) $n
        $hv = New-Object object[] $n
        $hs = New-Object int[] $n
        for ($i = 0; $i -lt $n; $i++) { $hs[$i] = $script:S_HEADER }
        $hv[0] = '時間帯 (開始)'
        for ($s = 0; $s -lt $gl.SeriesCount; $s++) { $hv[1 + $s] = $gl.SeriesNames[$s] }
        $hv[$gl.TotalCol] = ('全タスクの合計' + "`n" + '(1 タスクに集中した場合)')
        $hv[$gl.MaxCol] = ('分散後:' + "`n" + '最大のタスク')
        $hv[$gl.AvgCol] = ('分散後:' + "`n" + '1 タスクあたり平均')
        $hv[$gl.ActiveCol] = '稼働タスク数'
        $hv[$gl.MaxNameCol] = '最大のタスク (表示名)'
        Write-XlsxRow $sheet $gl.Header $hv $hs 32
        $rs = New-Object int[] $n
        for ($i = 0; $i -lt $n; $i++) { $rs[$i] = $script:S_INT }
        $rs[0] = $script:S_DT_MIN
        $rs[$gl.AvgCol] = $script:S_DEC1
        $rs[$gl.MaxNameCol] = $script:S_TEXT
        for ($b = 0; $b -lt $bk.Count; $b++) {
            $rv = New-Object object[] $n
            $rv[0] = [datetime]::new($bk.First + [long]$b * $bk.Unit)
            for ($s = 0; $s -lt $gl.SeriesCount; $s++) { $rv[1 + $s] = (Get-TaskNum $bk.Data[$s][$b]) }
            $rv[$gl.TotalCol] = (Get-TaskNum $bk.Total[$b])
            $rv[$gl.MaxCol] = (Get-TaskNum $bk.Max[$b])
            $rv[$gl.AvgCol] = (Get-TaskNum $bk.Avg[$b])
            $rv[$gl.ActiveCol] = $bk.Active[$b]
            if ($null -ne $bk.MaxTask[$b]) { $rv[$gl.MaxNameCol] = $bk.MaxTask[$b].Label }
            Write-XlsxRow $sheet ($gl.First + $b) $rv $rs
        }
    }
    Close-XlsxSheet $sheet $null $null
}

#endregion

#region ---------- MW アクセスログ集計 (Excel 出力) ----------

function Get-HttpStatusClass {
    param([string]$Status)
    if ([string]::IsNullOrEmpty($Status) -or $Status -eq '(不明)') { return '不明' }
    switch ($Status[0]) {
        '2' { return '2xx 成功' }
        '3' { return '3xx リダイレクト' }
        '4' { return '4xx クライアントエラー' }
        '5' { return '5xx サーバーエラー' }
        '1' { return '1xx 情報' }
        default { return '不明' }
    }
}

function Get-MwStatusBucket {
    # 0: 2xx / 1: 3xx / 2: 4xx / 3: 5xx / 4: その他・不明
    param([string]$Status)
    if ([string]::IsNullOrEmpty($Status) -or $Status -eq '(不明)') { return 4 }
    switch ($Status[0]) {
        '2' { return 0 }
        '3' { return 1 }
        '4' { return 2 }
        '5' { return 3 }
        default { return 4 }
    }
}

function New-MwStatBucket {
    return @{
        Total  = [long]0
        B      = [long[]]@(0L, 0L, 0L, 0L, 0L)
        ElbErr = [long]0
        Ips    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
        Status = [System.Collections.Generic.Dictionary[string,long]]::new([System.StringComparer]::Ordinal)
        First  = [long]::MaxValue
        Last   = [long]0
    }
}

function Add-MwStatBucket {
    # 集約レコード 1 件を統計に加える (レコードの多い集計は、同じ処理をループの中で行う Get-MwStatGroups を使う)
    param($Bucket, $Rec)
    $Bucket.Total += $Rec.Count
    $bi = Get-MwStatusBucket $Rec.Status
    $Bucket.B[$bi] += $Rec.Count
    [void]$Bucket.Ips.Add($Rec.Ip)
    $prev = [long]0
    [void]$Bucket.Status.TryGetValue($Rec.Status, [ref]$prev)
    $Bucket.Status[$Rec.Status] = $prev + $Rec.Count
    if ($Rec.First -gt 0 -and $Rec.First -lt $Bucket.First) { $Bucket.First = $Rec.First }
    if ($Rec.Last -gt $Bucket.Last) { $Bucket.Last = $Rec.Last }
}

function Get-MwSortedStatusCodes {
    param($StatusDict, [int]$Limit = 0)
    $numeric = [System.Collections.Generic.List[string]]::new()
    $other = [System.Collections.Generic.List[string]]::new()
    foreach ($k in $StatusDict.Keys) {
        if ($k -match '^\d{3}$') { $numeric.Add($k) } else { $other.Add($k) }
    }
    $numeric.Sort([System.StringComparer]::Ordinal)
    $other.Sort([System.StringComparer]::Ordinal)
    $all = [System.Collections.Generic.List[string]]::new()
    foreach ($k in $numeric) { $all.Add($k) }
    foreach ($k in $other) { $all.Add($k) }
    if ($Limit -gt 0 -and $all.Count -gt $Limit) {
        # 上限を超える場合は件数の多いステータスコードを優先して残す
        $topKeys = @($StatusDict.GetEnumerator() | Sort-Object @{ Expression = 'Value'; Descending = $true }, @{ Expression = 'Key' } | Select-Object -First $Limit | ForEach-Object { $_.Key })
        $topSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($tk in $topKeys) { [void]$topSet.Add($tk) }
        $filtered = New-Object System.Collections.Generic.List[string]
        foreach ($k in $all) { if ($topSet.Contains($k)) { $filtered.Add($k) } }
        return , $filtered.ToArray()
    }
    return , $all.ToArray()
}

function Format-MwStatusBreakdown {
    param($StatusDict)
    $codes = Get-MwSortedStatusCodes $StatusDict
    if ($codes.Length -eq 0) { return '' }
    $parts = [System.Collections.Generic.List[string]]::new()
    foreach ($code in $codes) {
        $parts.Add(('{0}: {1:N0}' -f $code, $StatusDict[$code]))
    }
    return ($parts.ToArray() -join ' / ')
}

function Get-MwStatGroups {
    # MW アクセスログの集約レコードを、区分と指定の項目の組み合わせごとにまとめた統計 (New-MwStatBucket) を返す
    # (レコード 1 件ごとに関数を呼ぶと時間がかかるため、Add-MwStatBucket・Get-MwStatusBucket と同じ処理をこの中のループで行う)
    #   By: All (全体) / Cat (区分) / Svc (区分 × コンテナ × サービス) / Ip (区分 × コンテナ × サービス × 送信元IP) / Hour (区分 × 時間帯 × コンテナ × サービス)
    #   戻り値: キー → @{ Cat; Container; Service; Ip; Hour; Stat } の辞書 (項目の値は、まとまりの最初のレコードの値。キーの順はレコードの順)
    param($Records, [string]$By)
    $map = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $unknown = $script:MwUnknownText
    foreach ($rec in $Records) {
        if ($By -ceq 'Ip') { $key = ([string]$rec.Cat) + "`n" + $rec.Container + "`n" + $rec.Service + "`n" + $rec.Ip }
        elseif ($By -ceq 'Hour') { $key = ([string]$rec.Cat) + "`n" + $rec.Hour + "`n" + $rec.Container + "`n" + $rec.Service }
        elseif ($By -ceq 'Svc') { $key = ([string]$rec.Cat) + "`n" + $rec.Container + "`n" + $rec.Service }
        elseif ($By -ceq 'Cat') { $key = [string]$rec.Cat }
        else { $key = '*' }
        $grp = $null
        if (-not $map.TryGetValue($key, [ref]$grp)) {
            $grp = @{ Cat = $rec.Cat; Container = $rec.Container; Service = $rec.Service; Ip = $rec.Ip; Hour = $rec.Hour; Stat = (New-MwStatBucket) }
            $map.Add($key, $grp)
        }
        $b = $grp.Stat
        $cnt = $rec.Count
        $st = $rec.Status
        $b.Total += $cnt
        $bi = 4                     # (Get-MwStatusBucket と同じ: 0 2xx / 1 3xx / 2 4xx / 3 5xx / 4 その他・不明)
        if (-not [string]::IsNullOrEmpty($st) -and $st -ne $unknown) {
            $c0 = $st[0]
            if ($c0 -eq '2') { $bi = 0 } elseif ($c0 -eq '3') { $bi = 1 } elseif ($c0 -eq '4') { $bi = 2 } elseif ($c0 -eq '5') { $bi = 3 }
        }
        $b.B[$bi] += $cnt
        if ($rec.Cat -eq 1 -and ($bi -eq 2 -or $bi -eq 3)) { $b.ElbErr += $rec.ElbCount }
        [void]$b.Ips.Add($rec.Ip)
        $prev = [long]0
        [void]$b.Status.TryGetValue($st, [ref]$prev)
        $b.Status[$st] = $prev + $cnt
        if ($rec.First -gt 0 -and $rec.First -lt $b.First) { $b.First = $rec.First }
        if ($rec.Last -gt $b.Last) { $b.Last = $rec.Last }
    }
    return $map
}

function Get-MwAccessCategorySummary {
    # サマリーシート・MWアクセス集計シート共用: 区分 (0 JMeter / 1 ヘルスチェック / 2 通常リクエスト) ごと、および全体の統計
    # (1 パスで区分別を集計し、3 区分を合算して全体を作る。集計の後は変わらないため 1 回だけ求めて使い回す)
    if ($null -ne $script:MwCatSummary) { return $script:MwCatSummary }
    $byCat = Get-MwStatGroups $script:MwAccessAgg.Values 'Cat'
    $cats = [object[]]::new(3)
    $all = New-MwStatBucket
    for ($ci = 0; $ci -lt 3; $ci++) {
        $g = $null
        if ($byCat.TryGetValue([string]$ci, [ref]$g)) {
            $cb = $g.Stat
            $cats[$ci] = $cb
            $all.Total += $cb.Total
            $all.ElbErr += $cb.ElbErr
            for ($bi = 0; $bi -lt 5; $bi++) { $all.B[$bi] += $cb.B[$bi] }
            $all.Ips.UnionWith($cb.Ips)
            foreach ($sp in $cb.Status.GetEnumerator()) {
                $prev = [long]0
                [void]$all.Status.TryGetValue($sp.Key, [ref]$prev)
                $all.Status[$sp.Key] = $prev + $sp.Value
            }
            if ($cb.First -lt $all.First) { $all.First = $cb.First }
            if ($cb.Last -gt $all.Last) { $all.Last = $cb.Last }
        }
        else { $cats[$ci] = New-MwStatBucket }
    }
    $script:MwCatSummary = @{ Cats = $cats; All = $all }
    return $script:MwCatSummary
}

function Select-MwDetailTopRows {
    # MWアクセス_詳細集計の並び順 (Cat, Hour, KnownContainers 順, Service, Task, Ip, Status, 元順) で上位 Limit 件を返す
    # (Limit * 4 < N のときはサイズ Limit の最大ヒープ、それ以外は直接ソート。C# と PowerShell で同一順序)
    param([object[]]$Records, [int]$Limit)
    $n = $Records.Length
    if ($n -eq 0 -or $Limit -le 0) { return , @() }
    $k = [Math]::Min($n, $Limit)
    if ($script:Fast -and $null -ne $script:FastMwSelector) {
        return , ($script:FastMwSelector::SelectTop($Records, [string[]]$script:KnownContainers, $k))
    }
    $contMap = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::OrdinalIgnoreCase)
    for ($ci = 0; $ci -lt $script:KnownContainers.Length; $ci++) { $contMap[$script:KnownContainers[$ci]] = $ci }
    $cmpInfo = [System.Globalization.CultureInfo]::CurrentCulture.CompareInfo
    $cmpOpt = [System.Globalization.CompareOptions]::IgnoreCase
    if (([long]$k * 4L) -lt [long]$n) {
        # サイズ k の最大ヒープで上位 k 件のみ保持 (メモリ O(k)、比較 O(n log k))
        $heap = [object[]]::new($k)
        $cmpNode = {
            param($a, $b)
            $d = $a.Cat - $b.Cat; if ($d -ne 0) { return $d }
            if ($a.Hour -lt $b.Hour) { return -1 } elseif ($a.Hour -gt $b.Hour) { return 1 }
            $d = $a.ContOrd - $b.ContOrd; if ($d -ne 0) { return $d }
            $d = $cmpInfo.Compare($a.Service, $b.Service, $cmpOpt); if ($d -ne 0) { return $d }
            $d = $cmpInfo.Compare($a.Task, $b.Task, $cmpOpt); if ($d -ne 0) { return $d }
            $d = $cmpInfo.Compare($a.Ip, $b.Ip, $cmpOpt); if ($d -ne 0) { return $d }
            $d = $cmpInfo.Compare($a.Status, $b.Status, $cmpOpt); if ($d -ne 0) { return $d }
            return ($a.Idx - $b.Idx)
        }
        for ($i = 0; $i -lt $k; $i++) {
            $r = $Records[$i]
            $co = -1; if (-not $contMap.TryGetValue($r.Container, [ref]$co)) { $co = -1 }
            $heap[$i] = [pscustomobject]@{ Cat = [int]$r.Cat; Hour = [long]$r.Hour; ContOrd = $co; Service = [string]$r.Service; Task = [string]$r.Task; Ip = [string]$r.Ip; Status = [string]$r.Status; Idx = $i; Rec = $r }
        }
        for ($s = [int][Math]::Floor($k / 2) - 1; $s -ge 0; $s--) {
            $cur = $s
            while ($true) {
                $l = $cur * 2 + 1
                if ($l -ge $k) { break }
                $big = $l
                $rt = $l + 1
                if ($rt -lt $k -and (& $cmpNode $heap[$rt] $heap[$big]) -gt 0) { $big = $rt }
                if ((& $cmpNode $heap[$big] $heap[$cur]) -gt 0) { $tmp = $heap[$cur]; $heap[$cur] = $heap[$big]; $heap[$big] = $tmp; $cur = $big }
                else { break }
            }
        }
        for ($i = $k; $i -lt $n; $i++) {
            $r = $Records[$i]
            $top = $heap[0]
            $rc = [int]$r.Cat
            if ($rc -gt $top.Cat) { continue }
            $rh = [long]$r.Hour
            if ($rc -eq $top.Cat -and $rh -gt $top.Hour) { continue }
            $co = -1; if (-not $contMap.TryGetValue($r.Container, [ref]$co)) { $co = -1 }
            if ($rc -eq $top.Cat -and $rh -eq $top.Hour -and $co -gt $top.ContOrd) { continue }
            $cand = [pscustomobject]@{ Cat = $rc; Hour = $rh; ContOrd = $co; Service = [string]$r.Service; Task = [string]$r.Task; Ip = [string]$r.Ip; Status = [string]$r.Status; Idx = $i; Rec = $r }
            if ((& $cmpNode $cand $top) -lt 0) {
                $heap[0] = $cand
                $cur = 0
                while ($true) {
                    $l = $cur * 2 + 1
                    if ($l -ge $k) { break }
                    $big = $l
                    $rt = $l + 1
                    if ($rt -lt $k -and (& $cmpNode $heap[$rt] $heap[$big]) -gt 0) { $big = $rt }
                    if ((& $cmpNode $heap[$big] $heap[$cur]) -gt 0) { $tmp = $heap[$cur]; $heap[$cur] = $heap[$big]; $heap[$big] = $tmp; $cur = $big }
                    else { break }
                }
            }
        }
        $ordered = @($heap | Sort-Object Cat, Hour, ContOrd, Service, Task, Ip, Status, Idx)
        $res = [object[]]::new($ordered.Length)
        for ($i = 0; $i -lt $ordered.Length; $i++) { $res[$i] = $ordered[$i].Rec }
        return , $res
    }
    $wrapped = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) {
        $r = $Records[$i]
        $co = -1; if (-not $contMap.TryGetValue($r.Container, [ref]$co)) { $co = -1 }
        $wrapped[$i] = [pscustomobject]@{ Cat = [int]$r.Cat; Hour = [long]$r.Hour; ContOrd = $co; Service = [string]$r.Service; Task = [string]$r.Task; Ip = [string]$r.Ip; Status = [string]$r.Status; Idx = $i; Rec = $r }
    }
    $ordered = @($wrapped | Sort-Object Cat, Hour, ContOrd, Service, Task, Ip, Status, Idx)
    $res = [object[]]::new($k)
    for ($i = 0; $i -lt $k; $i++) { $res[$i] = $ordered[$i].Rec }
    return , $res
}

function Write-MwAccessSheets {
    # MW アクセスログ (access_log) の 4 シートを出力する:
    #   MWアクセス集計 / MWアクセス_IP別 / MWアクセス_時間帯別 / MWアクセス_詳細集計
    param($Xlsx)

    $allRecs = @($script:MwAccessAgg.Values)
    $catSum = Get-MwAccessCategorySummary
    $cats = $catSum.Cats
    $allBucket = $catSum.All
    $allStatusCodes = Get-MwSortedStatusCodes $allBucket.Status $script:MaxMwAccessStatusCols

    # ===== 1. MWアクセス集計 =====
    $widths = [double[]]@(20, 20, 15, 13, 11, 30, 22, 22, 12, 12, 28, 30, 23, 23)
    $nc = $widths.Length
    $sheet = Open-XlsxSheet -Zip $Xlsx -Name $script:MwAccessSheetSummary -ColWidths $widths
    $sheet.Def.TitleRow = 0
    Write-XlsxRow $sheet 1 @('ミドルウェア アクセスログ集計 (JMeter / ヘルスチェック / 通常リクエスト)') @($script:S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ 対象 access_log {1:N0} ファイル ／ 合計 {2:N0} リクエスト (JMeter {3:N0} / ヘルスチェック {4:N0} / 通常リクエスト {5:N0})' -f $script:scopeNote, $script:mwAccessFiles.Length, $script:MwAccessTotal, $script:MwAccessCatTotals[0], $script:MwAccessCatTotals[1], $script:MwAccessCatTotals[2])) @($script:S_NOTE)
    Write-XlsxRow $sheet 3 @(('分類基準: ヘルスチェック = {0} またはリクエストパス {1} (JMeter の User-Agent を除く) ／ JMeter = User-Agent に {2} または JMeter を含む行 ／ 通常リクエスト = それ以外の行 ／ その他・不明 = 1xx またはステータス不明 ／ IP別・時間帯別・詳細集計シートで各区分をオートフィルターで絞り込めます。' -f $script:TaskHealthWord, $script:MwAccessHealthPath, $script:MwAccessJmeterWord)) @($script:S_NOTE)
    Write-XlsxRow $sheet 4 @($script:RoutingSentence) @($script:S_NOTE)

    # ■ リクエスト区分別サマリー
    $r = 5
    Write-TaskSection $sheet $r '■ リクエスト区分別サマリー' $nc
    $r++
    $cols = @(
        @{ H = 'リクエスト区分'; S = $script:S_LABEL }, @{ H = 'リクエスト数'; S = $script:S_INT }, @{ H = '割合 (%)'; S = $script:S_DEC2 },
        @{ H = '送信元IP数'; S = $script:S_INT }, @{ H = '2xx'; S = $script:S_INT }, @{ H = '3xx'; S = $script:S_INT },
        @{ H = '4xx'; S = $script:S_INT }, @{ H = '5xx'; S = $script:S_INT }, @{ H = 'その他・不明'; S = $script:S_INT },
        @{ H = ('エラー率' + "`n" + '(4xx+5xx, %)'); S = $script:S_DEC2 }, @{ H = 'ステータスコード別内訳'; S = $script:S_WRAP },
        @{ H = '初回時刻'; S = $script:S_DT }, @{ H = '最終時刻'; S = $script:S_DT }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    for ($ci = 0; $ci -lt 3; $ci++) {
        $b = $cats[$ci]
        $share = $null
        if ($allBucket.Total -gt 0) { $share = 100.0 * $b.Total / $allBucket.Total }
        $errRate = $null
        if ($b.Total -gt 0) { $errRate = 100.0 * ($b.B[2] + $b.B[3]) / $b.Total }
        $s4 = $script:S_INT; if ($b.B[2] -gt 0) { $s4 = $script:S_INT_ALERT }
        $s5 = $script:S_INT; if ($b.B[3] -gt 0) { $s5 = $script:S_INT_ALERT_B }
        $sEr = $script:S_DEC2; if ($null -ne $errRate -and $errRate -gt 0) { $sEr = $script:S_DEC2_ALERT }
        $rows.Add([object[]]@(
                $script:MwAccessCatLabels[$ci], $b.Total, $share, $b.Ips.Count,
                $b.B[0], $b.B[1], @{ V = $b.B[2]; S = $s4 }, @{ V = $b.B[3]; S = $s5 }, $b.B[4],
                @{ V = $errRate; S = $sEr }, (Format-MwStatusBreakdown $b.Status),
                (Get-TaskDate $b.First), (Get-TaskDate $b.Last)
            ))
    }
    $allErrRate = $null
    if ($allBucket.Total -gt 0) { $allErrRate = 100.0 * ($allBucket.B[2] + $allBucket.B[3]) / $allBucket.Total }
    $rows.Add([object[]]@(
            @{ V = '合計'; S = $script:S_LABEL }, @{ V = $allBucket.Total; S = $script:S_INT_LABEL }, @{ V = $(if ($allBucket.Total -gt 0) { 100.0 } else { $null }); S = $script:S_DEC2 },
            @{ V = $allBucket.Ips.Count; S = $script:S_INT_LABEL },
            @{ V = $allBucket.B[0]; S = $script:S_INT_LABEL }, @{ V = $allBucket.B[1]; S = $script:S_INT_LABEL },
            @{ V = $allBucket.B[2]; S = $script:S_INT_LABEL }, @{ V = $allBucket.B[3]; S = $script:S_INT_LABEL }, @{ V = $allBucket.B[4]; S = $script:S_INT_LABEL },
            $allErrRate, (Format-MwStatusBreakdown $allBucket.Status),
            (Get-TaskDate $allBucket.First), (Get-TaskDate $allBucket.Last)
        ))
    $r = Write-TaskTable $sheet $r $cols $rows

    # ■ コンテナ × ECS サービス × リクエスト区分別集計
    $svcMap = Get-MwStatGroups $allRecs 'Svc'
    $r += 2
    Write-TaskSection $sheet $r '■ コンテナ × ECS サービス × リクエスト区分別集計' $nc
    $r++
    $cols = @(
        @{ H = 'リクエスト区分'; S = $script:S_LABEL }, @{ H = 'コンテナ'; S = $script:S_CENTER }, @{ H = 'ECS サービス'; S = $script:S_TEXT },
        @{ H = 'リクエスト数'; S = $script:S_INT }, @{ H = '送信元IP数'; S = $script:S_INT },
        @{ H = '2xx'; S = $script:S_INT }, @{ H = '3xx'; S = $script:S_INT }, @{ H = '4xx'; S = $script:S_INT }, @{ H = '5xx'; S = $script:S_INT },
        @{ H = 'その他・不明'; S = $script:S_INT }, @{ H = ('エラー率' + "`n" + '(4xx+5xx, %)'); S = $script:S_DEC2 },
        @{ H = 'ステータスコード別内訳'; S = $script:S_WRAP }, @{ H = '初回時刻'; S = $script:S_DT }, @{ H = '最終時刻'; S = $script:S_DT }
    )
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($svcMap.Values | Sort-Object Cat, @{ Expression = { [Array]::IndexOf($script:KnownContainers, $_.Container) } }, Service)) {
        $b = $item.Stat
        $errRate = $null
        if ($b.Total -gt 0) { $errRate = 100.0 * ($b.B[2] + $b.B[3]) / $b.Total }
        $s4 = $script:S_INT; if ($b.B[2] -gt 0) { $s4 = $script:S_INT_ALERT }
        $s5 = $script:S_INT; if ($b.B[3] -gt 0) { $s5 = $script:S_INT_ALERT_B }
        $rows.Add([object[]]@(
                $script:MwAccessCatLabels[$item.Cat], $item.Container, $item.Service,
                $b.Total, $b.Ips.Count, $b.B[0], $b.B[1], @{ V = $b.B[2]; S = $s4 }, @{ V = $b.B[3]; S = $s5 }, $b.B[4],
                $errRate, (Format-MwStatusBreakdown $b.Status), (Get-TaskDate $b.First), (Get-TaskDate $b.Last)
            ))
    }
    if ($rows.Count -eq 0) {
        $r++
        Write-XlsxRow $sheet $r @('該当するデータはありません。') @($script:S_NOTE)
    }
    else {
        $r = Write-TaskTable $sheet $r $cols $rows
    }

    # ■ 区分別 ステータスコード集計 (JMeter / ヘルスチェック / 通常リクエスト をそれぞれ独立して出力)
    $stByCat = @(
        (New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)),
        (New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)),
        (New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal))
    )
    foreach ($rec in $allRecs) {
        $dict = $stByCat[$rec.Cat]
        $entry = $null
        if (-not $dict.TryGetValue($rec.Status, [ref]$entry)) {
            $entry = @{ Status = $rec.Status; Count = [long]0; Ips = (New-Object 'System.Collections.Generic.Dictionary[string,long]' ([System.StringComparer]::Ordinal)); First = [long]::MaxValue; Last = [long]0 }
            $dict.Add($rec.Status, $entry)
        }
        $entry.Count += $rec.Count
        $prevIp = [long]0
        [void]$entry.Ips.TryGetValue($rec.Ip, [ref]$prevIp)
        $entry.Ips[$rec.Ip] = $prevIp + $rec.Count
        if ($rec.First -gt 0 -and $rec.First -lt $entry.First) { $entry.First = $rec.First }
        if ($rec.Last -gt $entry.Last) { $entry.Last = $rec.Last }
    }
    $stCols = @(
        @{ H = 'ステータスコード'; S = $script:S_CENTER }, @{ H = 'ステータス分類'; S = $script:S_TEXT },
        @{ H = 'リクエスト数'; S = $script:S_INT }, @{ H = '区分内割合 (%)'; S = $script:S_DEC2 },
        @{ H = '送信元IP数'; S = $script:S_INT }, @{ H = '主な送信元IP (上位 5 件)'; S = $script:S_WRAP },
        @{ H = '初回時刻'; S = $script:S_DT }, @{ H = '最終時刻'; S = $script:S_DT }
    )
    for ($ci = 0; $ci -lt 3; $ci++) {
        $r += 2
        Write-TaskSection $sheet $r ('■ {0}：ステータスコード別集計 (合計 {1:N0} 件)' -f $script:MwAccessCatLabels[$ci], $cats[$ci].Total) $nc
        $r++
        $dict = $stByCat[$ci]
        if ($dict.Count -eq 0) {
            Write-XlsxRow $sheet $r @(('{0} に該当するリクエストはありません。' -f $script:MwAccessCatLabels[$ci])) @($script:S_NOTE)
            continue
        }
        $sRows = New-Object System.Collections.Generic.List[object]
        $codes = Get-MwSortedStatusCodes $cats[$ci].Status
        foreach ($code in $codes) {
            $e = $dict[$code]
            $pct = $null
            if ($cats[$ci].Total -gt 0) { $pct = 100.0 * $e.Count / $cats[$ci].Total }
            $topIps = @($e.Ips.GetEnumerator() | Sort-Object @{ Expression = 'Value'; Descending = $true }, @{ Expression = 'Key' } | Select-Object -First 5 | ForEach-Object { '{0} ({1:N0})' -f $_.Key, $_.Value })
            $stStyle = $script:S_CENTER
            if ($code.StartsWith('5')) { $stStyle = $script:S_SEV_CRIT }
            elseif ($code.StartsWith('4')) { $stStyle = $script:S_ALERT_C }
            $sRows.Add([object[]]@(
                    @{ V = $code; S = $stStyle }, (Get-HttpStatusClass $code),
                    $e.Count, $pct, $e.Ips.Count, ($topIps -join ' / '),
                    (Get-TaskDate $e.First), (Get-TaskDate $e.Last)
                ))
        }
        $r = Write-TaskTable $sheet $r $stCols $sRows
    }
    Close-XlsxSheet $sheet $null $null

    # ===== 2. MWアクセス_IP別 (オートフィルターで JMeter / ヘルスチェック / 通常リクエスト を絞り込み可能) =====
    $ipMap = Get-MwStatGroups $allRecs 'Ip'
    $nSt = $allStatusCodes.Length
    $ipRows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($item in @($ipMap.Values | Sort-Object Cat, @{ Expression = { $_.Stat.Total }; Descending = $true }, Container, Service, Ip)) {
        $b = $item.Stat
        $share = $null
        if ($cats[$item.Cat].Total -gt 0) { $share = 100.0 * $b.Total / $cats[$item.Cat].Total }
        $errRate = $null
        if ($b.Total -gt 0) { $errRate = 100.0 * ($b.B[2] + $b.B[3]) / $b.Total }
        $row = New-Object object[] (15 + $nSt)
        $row[0] = $script:MwAccessCatLabels[$item.Cat]
        $row[1] = $item.Container
        $row[2] = $item.Service
        $row[3] = $item.Ip
        $row[4] = $b.Total
        $row[5] = $share
        $row[6] = $b.B[0]
        $row[7] = $b.B[1]
        $row[8] = $b.B[2]
        $row[9] = $b.B[3]
        $row[10] = $b.B[4]
        $row[11] = $errRate
        $row[12] = Format-MwStatusBreakdown $b.Status
        $row[13] = Get-TaskDate $b.First
        $row[14] = Get-TaskDate $b.Last
        for ($si = 0; $si -lt $nSt; $si++) {
            $sv = [long]0
            [void]$b.Status.TryGetValue($allStatusCodes[$si], [ref]$sv)
            $row[15 + $si] = $sv
        }
        $ipRows.Add($row)
    }
    $ipCols = New-Object System.Collections.Generic.List[object]
    $ipCols.Add(@{ H = 'No'; W = 7; S = $script:S_INT; I = -1 })
    $ipCols.Add(@{ H = 'リクエスト区分'; W = 16; S = $script:S_CENTER; I = 0 })
    $ipCols.Add(@{ H = 'コンテナ'; W = 9; S = $script:S_CENTER; I = 1 })
    $ipCols.Add(@{ H = 'ECS サービス'; W = 14; S = $script:S_TEXT; I = 2 })
    $ipCols.Add(@{ H = '送信元IPアドレス'; W = 18; S = $script:S_TEXT; I = 3 })
    $ipCols.Add(@{ H = 'リクエスト数'; W = 13; S = $script:S_INT; I = 4 })
    $ipCols.Add(@{ H = ('区分内割合' + "`n" + '(%)'); W = 11; S = $script:S_DEC2; I = 5 })
    $ipCols.Add(@{ H = '2xx'; W = 10; S = $script:S_INT; I = 6 })
    $ipCols.Add(@{ H = '3xx'; W = 10; S = $script:S_INT; I = 7 })
    $ipCols.Add(@{ H = '4xx'; W = 10; S = $script:S_INT; I = 8 })
    $ipCols.Add(@{ H = '5xx'; W = 10; S = $script:S_INT; I = 9 })
    $ipCols.Add(@{ H = ('その他・' + "`n" + '不明'); W = 10; S = $script:S_INT; I = 10 })
    $ipCols.Add(@{ H = ('エラー率' + "`n" + '(4xx+5xx, %)'); W = 12; S = $script:S_DEC2; I = 11 })
    for ($si = 0; $si -lt $nSt; $si++) {
        $code = $allStatusCodes[$si]
        $lbl = 'HTTP ' + $code
        if ($code -eq '(不明)') { $lbl = 'ステータス不明' }
        $ipCols.Add(@{ H = $lbl; W = 10; S = $script:S_INT; I = (15 + $si) })
    }
    $ipCols.Add(@{ H = 'ステータスコード別内訳'; W = 32; S = $script:S_WRAP; I = 12 })
    $ipCols.Add(@{ H = '初回時刻'; W = 23; S = $script:S_DT; I = 13 })
    $ipCols.Add(@{ H = '最終時刻'; W = 23; S = $script:S_DT; I = 14 })
    $note = ('{0} ／ リクエスト区分 (JMeter / ヘルスチェック / 通常リクエスト) × コンテナ × サービス × 送信元IPアドレス別に集計 ({1:N0} 行) ／ オートフィルターで区分・IP・サービス別に絞り込めます' -f $script:scopeNote, $ipRows.Count)
    Write-TableSheet -Zip $Xlsx -Name $script:MwAccessSheetIp -Title 'MW アクセスログ：IP アドレス別集計' -Note $note -NoteIsAlert $false -Columns $ipCols.ToArray() -Rows $ipRows

    # ===== 3. MWアクセス_時間帯別 (1時間ごと) =====
    $hrMap = Get-MwStatGroups $allRecs 'Hour'
    $hrRows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($item in @($hrMap.Values | Sort-Object Cat, Hour, @{ Expression = { [Array]::IndexOf($script:KnownContainers, $_.Container) } }, Service)) {
        $b = $item.Stat
        $errRate = $null
        if ($b.Total -gt 0) { $errRate = 100.0 * ($b.B[2] + $b.B[3]) / $b.Total }
        $row = New-Object object[] (13 + $nSt)
        $row[0] = $script:MwAccessCatLabels[$item.Cat]
        $row[1] = Get-TaskDate $item.Hour
        $row[2] = $item.Container
        $row[3] = $item.Service
        $row[4] = $b.Total
        $row[5] = $b.Ips.Count
        $row[6] = $b.B[0]
        $row[7] = $b.B[1]
        $row[8] = $b.B[2]
        $row[9] = $b.B[3]
        $row[10] = $b.B[4]
        $row[11] = $errRate
        $row[12] = Format-MwStatusBreakdown $b.Status
        for ($si = 0; $si -lt $nSt; $si++) {
            $sv = [long]0
            [void]$b.Status.TryGetValue($allStatusCodes[$si], [ref]$sv)
            $row[13 + $si] = $sv
        }
        $hrRows.Add($row)
    }
    $hrCols = New-Object System.Collections.Generic.List[object]
    $hrCols.Add(@{ H = 'No'; W = 7; S = $script:S_INT; I = -1 })
    $hrCols.Add(@{ H = 'リクエスト区分'; W = 16; S = $script:S_CENTER; I = 0 })
    $hrCols.Add(@{ H = ('時間帯' + "`n" + '(1 時間ごと)'); W = 18; S = $script:S_DT_MIN; I = 1 })
    $hrCols.Add(@{ H = 'コンテナ'; W = 9; S = $script:S_CENTER; I = 2 })
    $hrCols.Add(@{ H = 'ECS サービス'; W = 14; S = $script:S_TEXT; I = 3 })
    $hrCols.Add(@{ H = 'リクエスト数'; W = 13; S = $script:S_INT; I = 4 })
    $hrCols.Add(@{ H = '送信元IP数'; W = 11; S = $script:S_INT; I = 5 })
    $hrCols.Add(@{ H = '2xx'; W = 10; S = $script:S_INT; I = 6 })
    $hrCols.Add(@{ H = '3xx'; W = 10; S = $script:S_INT; I = 7 })
    $hrCols.Add(@{ H = '4xx'; W = 10; S = $script:S_INT; I = 8 })
    $hrCols.Add(@{ H = '5xx'; W = 10; S = $script:S_INT; I = 9 })
    $hrCols.Add(@{ H = ('その他・' + "`n" + '不明'); W = 10; S = $script:S_INT; I = 10 })
    $hrCols.Add(@{ H = ('エラー率' + "`n" + '(4xx+5xx, %)'); W = 12; S = $script:S_DEC2; I = 11 })
    for ($si = 0; $si -lt $nSt; $si++) {
        $code = $allStatusCodes[$si]
        $lbl = 'HTTP ' + $code
        if ($code -eq '(不明)') { $lbl = 'ステータス不明' }
        $hrCols.Add(@{ H = $lbl; W = 10; S = $script:S_INT; I = (13 + $si) })
    }
    $hrCols.Add(@{ H = 'ステータスコード別内訳'; W = 32; S = $script:S_WRAP; I = 12 })
    $note = ('{0} ／ リクエスト区分 (JMeter / ヘルスチェック / 通常リクエスト) × 時間帯 (1 時間ごと) × コンテナ × サービス別に集計 ({1:N0} 行)' -f $script:scopeNote, $hrRows.Count)
    Write-TableSheet -Zip $Xlsx -Name $script:MwAccessSheetHourly -Title 'MW アクセスログ：時間帯別集計' -Note $note -NoteIsAlert $false -Columns $hrCols.ToArray() -Rows $hrRows

    # ===== 4. MWアクセス_詳細集計 (区分 × 時間帯 × コンテナ × サービス × タスクID × 送信元IP × ステータスコード) =====
    $detTotal = $allRecs.Length
    $sortedDet = Select-MwDetailTopRows $allRecs $script:MaxMwAccessRows
    $detRows = New-Object 'System.Collections.Generic.List[object[]]'
    $detLimit = $sortedDet.Length
    $clsCache = @{}
    $noTicks = [long]::MaxValue
    for ($di = 0; $di -lt $detLimit; $di++) {
        $rec = $sortedDet[$di]
        $st = $rec.Status
        $stStyle = $script:S_CENTER
        if ($st.StartsWith('5')) { $stStyle = $script:S_SEV_CRIT }
        elseif ($st.StartsWith('4')) { $stStyle = $script:S_ALERT_C }
        $cls = $clsCache[$st]
        if ($null -eq $cls) { $cls = Get-HttpStatusClass $st; $clsCache[$st] = $cls }
        $hourDt = $null; if ($rec.Hour -gt 0 -and $rec.Hour -ne $noTicks) { $hourDt = [datetime]::new($rec.Hour) }
        $firstDt = $null; if ($rec.First -gt 0 -and $rec.First -ne $noTicks) { $firstDt = [datetime]::new($rec.First) }
        $lastDt = $null; if ($rec.Last -gt 0 -and $rec.Last -ne $noTicks) { $lastDt = [datetime]::new($rec.Last) }
        $detRows.Add(@(
                $script:MwAccessCatLabels[$rec.Cat], $hourDt, $rec.Container, $rec.Service, $rec.Task,
                $rec.Ip, $st, $cls, $rec.Count, $firstDt, $lastDt, $stStyle
            ))
    }
    $detCols = @(
        @{ H = 'No'; W = 8; S = $script:S_INT; I = -1 },
        @{ H = 'リクエスト区分'; W = 16; S = $script:S_CENTER; I = 0 },
        @{ H = ('時間帯' + "`n" + '(1 時間ごと)'); W = 18; S = $script:S_DT_MIN; I = 1 },
        @{ H = 'コンテナ'; W = 9; S = $script:S_CENTER; I = 2 },
        @{ H = 'ECS サービス'; W = 14; S = $script:S_TEXT; I = 3 },
        @{ H = 'ECS タスクID'; W = 34; S = $script:S_TEXT; I = 4 },
        @{ H = '送信元IPアドレス'; W = 18; S = $script:S_TEXT; I = 5 },
        @{ H = 'ステータスコード'; W = 14; S = $script:S_CENTER; I = 6; SI = 11 },
        @{ H = 'ステータス分類'; W = 20; S = $script:S_TEXT; I = 7 },
        @{ H = 'リクエスト数'; W = 13; S = $script:S_INT; I = 8 },
        @{ H = '初回時刻'; W = 23; S = $script:S_DT; I = 9 },
        @{ H = '最終時刻'; W = 23; S = $script:S_DT; I = 10 }
    )
    $detNoteAlert = $false
    if ($detTotal -gt $detLimit) {
        $detNote = ('{0} ／ 注意: {1:N0} 行のうち {2:N0} 行のみ出力 (上限 -MaxMwAccessRows。集計・IP別・時間帯別は全件を反映)' -f $script:scopeNote, $detTotal, $detLimit)
        $detNoteAlert = $true
    }
    else {
        $detNote = ('{0} ／ 区分 × 時間帯 × コンテナ × サービス × タスクID × 送信元IP × ステータスコードで集約 ({1:N0} 行) ／ オートフィルターやピボットテーブルで自由に絞り込めます' -f $script:scopeNote, $detRows.Count)
    }
    Write-TableSheet -Zip $Xlsx -Name $script:MwAccessSheetDetail -Title 'MW アクセスログ：詳細集計 (区分 × 時間帯 × IP × ステータス)' -Note $detNote -NoteIsAlert $detNoteAlert -Columns $detCols -Rows $detRows
}

#endregion

#region ---------- 高速化 (件数に比例して時間のかかる処理を C# で実行する) ----------
# 次の処理を、Add-Type で実行時にコンパイルした C# で行う (Windows・PowerShell に標準で含まれる機能のみを使用。追加のインストールは不要)。
#   - 一覧シートの行の書き出し (Write-TableSheet)
#   - tracelog / accesslog の XML の 1 件の区切り (解析ループの 1 行ごとの処理と Write-AccessRecord / Write-TraceXmlRecord)
#   - tracelog / accesslog の XML の取り出し・項目への展開 (Convert-LogXmlRecord) と、再開用ファイルへの記録・読み戻し
#   - 一覧の行の集計・列の登録・列への展開 (Test-IsFlagError / Add-FlagHourCount / Register-XmlRowColumns / Expand-XmlSheetData)
#   - ミドルウェアの access_log の 1 行ごとの集計 (タスク負荷分散・MW アクセス集計)
#   - 正規表現にできない複数の検索語の判定 (Write-HitRecord を呼ぶ前の絞り込み)
# 結果は PowerShell の処理と同じ (同じ正規表現・同じ判定。文字列の比較も PowerShell の -ceq / -ieq と同じ方法)。
# コンパイルできない環境、または環境変数 LOGANALYSIS_DISABLE_FAST=1 の場合は、PowerShell の処理で解析する (処理時間だけが異なる)。
# 処理を変更する場合は、C# と PowerShell の両方を同じ内容に変更すること (回帰テストで両方の出力が一致することを確認している)。
# 名前空間にはソースのハッシュを付ける (画面から続けて実行する場合に、同じプロセスに読み込まれた変更前の C# を使わないため)。
$FastSource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Management.Automation;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace LogAnalysisFast
{
    // PowerShell の比較演算子 (-ceq / -ieq: インバリアントカルチャの言語的比較) と値の扱いに合わせる
    internal static class Ps
    {
        private static readonly CompareInfo Ci = CultureInfo.InvariantCulture.CompareInfo;
        public static bool Ceq(string a, string b) { return Ci.Compare(a, b, CompareOptions.None) == 0; }
        public static bool Ieq(string a, string b) { return Ci.Compare(a, b, CompareOptions.IgnoreCase) == 0; }
        public static object Unwrap(object v)
        {
            PSObject p = v as PSObject;
            return p != null ? p.BaseObject : v;
        }
        public static bool HasWs(string s)
        {
            return s.IndexOf('\n') >= 0 || s.IndexOf('\r') >= 0 || s.IndexOf('\t') >= 0 || s.IndexOf("  ", StringComparison.Ordinal) >= 0;
        }
    }

    // スクリプトと共通の文字列 (日本語を含むため C# のソースには書かず、スクリプトから設定する)
    public sealed class Texts
    {
        public string TruncSuffix = "";      // 省略を示す末尾 ( …(省略))
        public string NoValue = "";          // フラグの値がない場合の集計キー ((値なし))
        public string Unknown = "";          // MW アクセスログの不明な IP / ステータス ((不明))
        public string OtherIp = "";          // 集約キーの上限を超えた IP ((その他IP))
        public string XmlFallbackNote = "";  // XML として解析できない場合の備考の先頭
        public string TextName = "";         // ルート要素のテキストの項目名 ((テキスト))
    }

    // 一覧シート (Write-TableSheet) の行の XML を書き出す
    public static class Sheet
    {
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        private static object Item(IList row, int idx)
        {
            if (row == null || idx < 0 || idx >= row.Count) { return null; }
            return Ps.Unwrap(row[idx]);
        }

        private static string FitCell(string text, int maxChars, string truncSuffix)
        {
            if (text.Length <= maxChars) { return text; }
            int keep = maxChars;
            if (truncSuffix != null && truncSuffix.Length > 0 && truncSuffix.Length < maxChars)
            {
                keep = maxChars - truncSuffix.Length;
            }
            if (keep > 1 && char.IsHighSurrogate(text[keep - 1])) { keep--; }
            return text.Substring(0, keep) + truncSuffix;
        }

        public static string XmlText(string text, int maxChars, char[] xmlInv, Regex reXmlInv, string truncSuffix)
        {
            text = FitCell(text, maxChars, truncSuffix);
            if (text.IndexOfAny(xmlInv) >= 0) { text = reXmlInv.Replace(text, ""); }
            return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        private static string ToText(object v)
        {
            v = Ps.Unwrap(v);
            if (v == null) { return ""; }
            string s = v as string;
            if (s != null) { return s; }
            return (string)LanguagePrimitives.ConvertTo(v, typeof(string), Inv);
        }

        private static double ToDouble(object v)
        {
            if (v is double) { return (double)v; }
            if (v is char) { return (double)(char)v; }
            return (double)LanguagePrimitives.ConvertTo(v, typeof(double), Inv);
        }

        // 戻り値: 最後に書き出した行の番号 (Excel の行数の上限を超える場合は -1)
        public static int WriteRows(TextWriter writer, IEnumerable rows, int headerRow, int maxSheetRows,
            string[] colHead, string[] styleMid, int[] styles, int[] index, int[] styleIdx, bool hasSi,
            int maxChars, char[] xmlSpec, char[] xmlInv, Regex reXmlInv, string truncSuffix)
        {
            int n = index.Length;
            int r = headerRow;
            StringBuilder sb = new StringBuilder(65536);
            foreach (object rowObj in rows)
            {
                r++;
                if (r > maxSheetRows)
                {
                    if (sb.Length > 0) { writer.Write(sb.ToString()); }
                    return -1;
                }
                IList row = Ps.Unwrap(rowObj) as IList;
                string rStr = r.ToString(Inv);
                sb.Append("<row r=\"").Append(rStr).Append("\">");
                for (int i = 0; i < n; i++)
                {
                    bool styled = false;
                    if (hasSi && styleIdx[i] >= 0)
                    {
                        object sv = Item(row, styleIdx[i]);
                        if (sv != null)
                        {
                            int s = (int)LanguagePrimitives.ConvertTo(sv, typeof(int), Inv);
                            if (s < 0) { continue; }
                            sb.Append(colHead[i]).Append(rStr).Append("\" s=\"").Append(s.ToString(Inv)).Append('"');
                            styled = true;
                        }
                    }
                    if (!styled)
                    {
                        if (styles[i] < 0) { continue; }
                        sb.Append(colHead[i]).Append(rStr).Append(styleMid[i]);
                    }
                    int idx = index[i];
                    if (idx < 0)
                    {
                        sb.Append("><v>").Append((r - headerRow).ToString(Inv)).Append("</v></c>");
                        continue;
                    }
                    AppendValue(sb, Item(row, idx), maxChars, xmlSpec, xmlInv, reXmlInv, truncSuffix);
                }
                sb.Append("</row>");
                if (sb.Length >= 32768)
                {
                    writer.Write(sb.ToString());
                    sb.Length = 0;
                }
            }
            if (sb.Length > 0) { writer.Write(sb.ToString()); }
            return r;
        }

        private static void AppendValue(StringBuilder sb, object v, int maxChars, char[] xmlSpec, char[] xmlInv, Regex reXmlInv, string truncSuffix)
        {
            if (v == null) { sb.Append("/>"); return; }
            string str = v as string;
            if (str != null)
            {
                if (str.Length == 0) { sb.Append("/>"); return; }
                str = FitCell(str, maxChars, truncSuffix);
                if (str.IndexOfAny(xmlSpec) >= 0)
                {
                    if (str.IndexOfAny(xmlInv) >= 0) { str = reXmlInv.Replace(str, ""); }
                    str = str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
                }
                sb.Append(" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(str).Append("</t></is></c>");
                return;
            }
            if (v is int) { sb.Append("><v>").Append(((int)v).ToString(Inv)).Append("</v></c>"); return; }
            if (v is long) { sb.Append("><v>").Append(((long)v).ToString(Inv)).Append("</v></c>"); return; }
            if (v is DateTime) { sb.Append("><v>").Append(((DateTime)v).ToOADate().ToString("R", Inv)).Append("</v></c>"); return; }
            Hashtable ht = v as Hashtable;
            if (ht != null)
            {
                if (ht.ContainsKey("N"))
                {
                    sb.Append("><f>").Append(XmlText(ToText(ht["F"]), maxChars, xmlInv, reXmlInv, truncSuffix)).Append("</f>");
                    object nv = Ps.Unwrap(ht["N"]);
                    if (nv != null)
                    {
                        double dn = ToDouble(nv);
                        if (!double.IsNaN(dn) && !double.IsInfinity(dn)) { sb.Append("<v>").Append(dn.ToString("R", Inv)).Append("</v>"); }
                    }
                    sb.Append("</c>");
                }
                else
                {
                    sb.Append(" t=\"str\"><f>").Append(XmlText(ToText(ht["F"]), maxChars, xmlInv, reXmlInv, truncSuffix))
                      .Append("</f><v>").Append(XmlText(ToText(ht["V"]), maxChars, xmlInv, reXmlInv, truncSuffix)).Append("</v></c>");
                }
                return;
            }
            double dv = ToDouble(v);
            if (double.IsNaN(dv) || double.IsInfinity(dv)) { sb.Append("/>"); return; }
            sb.Append("><v>").Append(dv.ToString("R", Inv)).Append("</v></c>");
        }
    }

    // XML の 1 件 (Convert-LogXmlRecord の結果)
    public sealed class XmlRecord
    {
        public string Root = "";
        public string Note = "";
        public string Other = "";
        public string Raw = "";
        public string Flag = "";
        public int HttpStatus;
    }

    // 再開用ファイルから読み戻した XML の 1 件 (レコード 5 = accesslog / 13 = tracelog の XML)
    public sealed class StoredXmlRecord
    {
        public long Ticks;
        public int LineNo;
        public string Root;
        public string Note;
        public string Other;
        public string Raw;
        public string Flag;
        public string[] Names;
        public string[] Values;
        public int HttpStatus;
    }

    // ログの 1 件 (タイムスタンプ行 + 継続行) から XML を取り出して項目に展開する (Convert-LogXmlRecord と同じ処理)
    public sealed class XmlConverter
    {
        public Regex ReXmlTagStart, ReXmlHasClose, ReTs, ReWs, ReXmlProlog, ReXmlBareAmp, ReAccessStatusQuick, ReAccessStatus, ReXmlLeaf;
        public int MaxPairs;
        public int MaxCellChars;
        public Texts T;

        private readonly List<string> lvPath = new List<string>();
        private readonly List<bool> lvChild = new List<bool>();
        private readonly List<string> lvText = new List<string>();
        private readonly List<bool> lvFlag = new List<bool>();

        private static string Truncate(string s, int max, string suffix)
        {
            if (s.Length <= max) { return s; }
            return s.Substring(0, max) + suffix;
        }

        private void AddPair(Dictionary<string, int> axIndex, List<string> axNames, List<string> axValues, string name, string value)
        {
            if (value.Length > 8000) { value = value.Substring(0, 8000) + T.TruncSuffix; }
            int i;
            if (axIndex.TryGetValue(name, out i))
            {
                if (axValues[i].Length < 16000) { axValues[i] = axValues[i] + "\n" + value; }
            }
            else if (axNames.Count < MaxPairs)
            {
                axIndex.Add(name, axNames.Count);
                axNames.Add(name);
                axValues.Add(value);
            }
        }

        private static int StatusOf(string code, int current)
        {
            if (code.Length == 3 && code[0] >= '1' && code[0] <= '5' && code[1] >= '0' && code[1] <= '9' && code[2] >= '0' && code[2] <= '9')
            {
                int num = (code[0] - 48) * 100 + (code[1] - 48) * 10 + (code[2] - 48);
                if (current > 0 && current != num) { return -1; }
                return num;
            }
            return -1;
        }

        public static string FlagValue(string xml, Regex regex, string needle)
        {
            if (needle.Length == 0 || xml.IndexOf(needle, StringComparison.OrdinalIgnoreCase) < 0) { return ""; }
            MatchCollection ms = regex.Matches(xml);
            if (ms.Count == 0) { return ""; }
            int count = 0;
            string first = "";
            StringBuilder sb = null;
            for (int i = 0; i < ms.Count; i++)
            {
                Match m = ms[i];
                if (!m.Groups["fn"].Success) { continue; }
                string v;
                if (m.Groups["cd"].Success) { v = m.Groups["cd"].Value.Trim(); }
                else { v = WebUtility.HtmlDecode(m.Groups["v"].Value).Trim(); }
                if (count == 0) { first = v; }
                else
                {
                    if (sb == null) { sb = new StringBuilder(first); }
                    sb.Append('\n').Append(v);
                }
                count++;
            }
            if (count == 0) { return ""; }
            if (count == 1) { return first; }
            return sb.ToString();
        }

        private static string FlagFast(string xml, Regex regex, string needle)
        {
            if (xml.IndexOf("<!", StringComparison.Ordinal) >= 0 || xml.IndexOf("<?", StringComparison.Ordinal) >= 0 ||
                xml.IndexOf('"') >= 0 || xml.IndexOf('\'') >= 0)
            {
                return null;
            }
            MatchCollection ms = regex.Matches(xml);
            int count = 0;
            string first = "";
            StringBuilder sb = null;
            for (int i = 0; i < ms.Count; i++)
            {
                Match m = ms[i];
                if (!m.Groups["fn"].Success) { return null; }
                string rawV = m.Groups["v"].Value;
                if (rawV.IndexOf('&') >= 0) { return null; }
                string v = rawV.Trim();
                if (count == 0) { first = v; }
                else
                {
                    if (sb == null) { sb = new StringBuilder(first); }
                    sb.Append('\n').Append(v);
                }
                count++;
            }
            if (count == 0) { return null; }
            int occ = 0;
            int pos = 0;
            int nLen = needle.Length;
            int limit = count * 2;
            while (true)
            {
                int idx = xml.IndexOf(needle, pos, StringComparison.OrdinalIgnoreCase);
                if (idx < 0) { break; }
                occ++;
                pos = idx + nLen;
                if (occ > limit) { return null; }
            }
            if (occ != limit) { return null; }
            if (count == 1) { return first; }
            return sb.ToString();
        }

        // XML を含まない場合は null。axIndex / axNames / axValues に項目を設定する
        public XmlRecord Convert(string text, bool expand, bool checkStatus, Regex flagRegex, string flagNeedle,
            Dictionary<string, int> axIndex, List<string> axNames, List<string> axValues)
        {
            int lt = text.IndexOf('<');
            if (lt < 0) { return null; }
            Match sm = ReXmlTagStart.Match(text, lt);
            if (!sm.Success) { return null; }
            int end = text.LastIndexOf('>');
            if (end <= sm.Index) { return null; }
            string xml = text.Substring(sm.Index, end - sm.Index + 1);
            if (!ReXmlHasClose.IsMatch(xml)) { return null; }

            // XML 以外の部分 (先頭のタイムスタンプは除く。タイムスタンプ直後のカンマ区切りも整形する)
            string head = text.Substring(0, sm.Index);
            Match hm = ReTs.Match(head);
            if (hm.Success)
            {
                if (hm.Groups["plv"].Success) { head = hm.Groups["plv"].Value + " " + head.Substring(hm.Length); }
                else { head = head.Substring(hm.Length); }
            }
            string other;
            if (Ps.HasWs(head)) { other = ReWs.Replace(head, " ").Trim(); }
            else { other = head.Trim(); }
            if (other.Length > 0 && (other[0] == ',' || other[other.Length - 1] == ','))
            {
                other = other.Trim(',').Trim();
            }
            if ((end + 1) < text.Length)
            {
                string tailRaw = text.Substring(end + 1);
                string tail;
                if (Ps.HasWs(tailRaw)) { tail = ReWs.Replace(tailRaw, " ").Trim(); }
                else { tail = tailRaw.Trim(); }
                if (tail.Length > 0) { other = (other + " [XML] " + tail).Trim(); }
            }
            if (other.Length > 2000) { other = other.Substring(0, 2000) + T.TruncSuffix; }

            bool hasFlagNeedle = (flagNeedle.Length > 0 && xml.IndexOf(flagNeedle, StringComparison.OrdinalIgnoreCase) >= 0);
            string flagVal = "";
            axIndex.Clear(); axNames.Clear(); axValues.Clear();
            int axHttpStatus = 0;
            string note = "";
            string topName = "";
            int topCount = 0;

            bool needParse = expand || (checkStatus && xml.IndexOf("status", StringComparison.OrdinalIgnoreCase) >= 0 && ReAccessStatusQuick.IsMatch(xml));
            if (!needParse && hasFlagNeedle)
            {
                string fastFlag = FlagFast(xml, flagRegex, flagNeedle);
                if (fastFlag != null) { flagVal = fastFlag; }
                else { needParse = true; }
            }
            if (needParse)
            {
                int flagCount = 0;
                string flagFirst = "";
                StringBuilder flagSb = null;
                string body = xml;
                if (body.IndexOf("<?", StringComparison.Ordinal) >= 0 || body.IndexOf("<!", StringComparison.Ordinal) >= 0) { body = ReXmlProlog.Replace(body, ""); }
                if (body.IndexOf('&') >= 0) { body = ReXmlBareAmp.Replace(body, "&amp;"); }
                XmlTextReader rd = null;
                try
                {
                    rd = new XmlTextReader(new StringReader("<r>" + body + "</r>"));
                    rd.Namespaces = false;
                    rd.DtdProcessing = DtdProcessing.Ignore;
                    rd.XmlResolver = null;
                    int level = -2;
                    while (rd.Read())
                    {
                        XmlNodeType nt = rd.NodeType;
                        if (nt == XmlNodeType.Element)
                        {
                            level++;
                            if (level < 0) { continue; }
                            string name = rd.Name;
                            string path;
                            if (level == 0)
                            {
                                path = name;
                                topCount++;
                                if (topCount == 1) { topName = name; }
                            }
                            else
                            {
                                path = lvPath[level - 1] + "/" + name;
                                lvChild[level - 1] = true;
                            }
                            bool isFlagEl = false;
                            if (hasFlagNeedle)
                            {
                                int colon = name.LastIndexOf(':');
                                string local = (colon >= 0) ? name.Substring(colon + 1) : name;
                                isFlagEl = string.Equals(local, flagNeedle, StringComparison.OrdinalIgnoreCase);
                            }
                            if (lvPath.Count <= level)
                            {
                                lvPath.Add(path); lvChild.Add(false); lvText.Add(""); lvFlag.Add(isFlagEl);
                            }
                            else
                            {
                                lvPath[level] = path; lvChild[level] = false; lvText[level] = ""; lvFlag[level] = isFlagEl;
                            }
                            bool isEmpty = rd.IsEmptyElement;
                            bool hasAttr = false;
                            if (rd.HasAttributes)
                            {
                                while (rd.MoveToNextAttribute())
                                {
                                    string an = rd.Name;
                                    if (Ps.Ceq(an, "xmlns") || an.StartsWith("xmlns:", StringComparison.Ordinal)) { continue; }
                                    hasAttr = true;
                                    string pn = path + "@" + an;
                                    string pv = rd.Value;
                                    if (checkStatus && axHttpStatus >= 0 && pn.IndexOf("status", StringComparison.OrdinalIgnoreCase) >= 0 && ReAccessStatus.IsMatch(pn))
                                    {
                                        axHttpStatus = StatusOf(pv.Trim(), axHttpStatus);
                                    }
                                    if (expand)
                                    {
                                        if (pv.Length > 8000) { pv = pv.Substring(0, 8000) + T.TruncSuffix; }
                                        int pi;
                                        if (axIndex.TryGetValue(pn, out pi))
                                        {
                                            if (axValues[pi].Length < 16000) { axValues[pi] = axValues[pi] + "\n" + pv; }
                                        }
                                        else if (axNames.Count < MaxPairs)
                                        {
                                            axIndex.Add(pn, axNames.Count); axNames.Add(pn); axValues.Add(pv);
                                        }
                                    }
                                }
                                rd.MoveToElement();
                            }
                            if (isEmpty)
                            {
                                // 空要素 (<a/>): 属性がなければ空の値として記録する
                                if (!hasAttr)
                                {
                                    if (checkStatus && axHttpStatus >= 0 && path.IndexOf("status", StringComparison.OrdinalIgnoreCase) >= 0 && ReAccessStatus.IsMatch(path)) { axHttpStatus = -1; }
                                    if (expand)
                                    {
                                        int pi;
                                        if (axIndex.TryGetValue(path, out pi))
                                        {
                                            if (axValues[pi].Length < 16000) { axValues[pi] = axValues[pi] + "\n"; }
                                        }
                                        else if (axNames.Count < MaxPairs)
                                        {
                                            axIndex.Add(path, axNames.Count); axNames.Add(path); axValues.Add("");
                                        }
                                    }
                                }
                                level--;
                            }
                        }
                        else if (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA)
                        {
                            if (level >= 0)
                            {
                                if (lvText[level].Length == 0) { lvText[level] = rd.Value; }
                                else { lvText[level] = lvText[level] + rd.Value; }
                            }
                        }
                        else if (nt == XmlNodeType.EntityReference)
                        {
                            if (level >= 0 && lvFlag[level])
                            {
                                string dec = WebUtility.HtmlDecode("&" + rd.Name + ";");
                                if (lvText[level].Length == 0) { lvText[level] = dec; }
                                else { lvText[level] = lvText[level] + dec; }
                            }
                        }
                        else if (nt == XmlNodeType.EndElement)
                        {
                            if (level >= 0)
                            {
                                string tx = lvText[level];
                                if (tx.Length > 0) { tx = tx.Trim(); }
                                // 子要素を持たない要素は値として記録する。子要素を持つ要素は、テキストがある場合のみ記録する
                                if (!lvChild[level] || tx.Length > 0)
                                {
                                    if (lvFlag[level])
                                    {
                                        if (flagCount == 0) { flagFirst = tx; }
                                        else
                                        {
                                            if (flagSb == null) { flagSb = new StringBuilder(flagFirst); }
                                            flagSb.Append('\n').Append(tx);
                                        }
                                        flagCount++;
                                    }
                                    string pn = lvPath[level];
                                    if (checkStatus && axHttpStatus >= 0 && pn.IndexOf("status", StringComparison.OrdinalIgnoreCase) >= 0 && ReAccessStatus.IsMatch(pn))
                                    {
                                        axHttpStatus = StatusOf(tx, axHttpStatus);
                                    }
                                    if (expand)
                                    {
                                        if (tx.Length > 8000) { tx = tx.Substring(0, 8000) + T.TruncSuffix; }
                                        int pi;
                                        if (axIndex.TryGetValue(pn, out pi))
                                        {
                                            if (axValues[pi].Length < 16000) { axValues[pi] = axValues[pi] + "\n" + tx; }
                                        }
                                        else if (axNames.Count < MaxPairs)
                                        {
                                            axIndex.Add(pn, axNames.Count); axNames.Add(pn); axValues.Add(tx);
                                        }
                                    }
                                }
                            }
                            level--;
                        }
                    }
                    if (flagCount == 1) { flagVal = flagFirst; }
                    else if (flagCount > 1) { flagVal = flagSb.ToString(); }
                }
                catch (Exception ex)
                {
                    // XML として解析できない場合 (閉じタグの不足・途中で切れた XML など) は、コメント・CDATA・PI を除いて簡易抽出する
                    axIndex.Clear(); axNames.Clear(); axValues.Clear();
                    axHttpStatus = -1;
                    topName = "";
                    topCount = 0;
                    flagVal = hasFlagNeedle ? FlagValue(xml, flagRegex, flagNeedle) : "";
                    if (expand)
                    {
                        note = T.XmlFallbackNote + Truncate(ex.GetBaseException().Message, 200, T.TruncSuffix);
                        foreach (Match lm in ReXmlLeaf.Matches(xml))
                        {
                            AddPair(axIndex, axNames, axValues, lm.Groups["n"].Value, WebUtility.HtmlDecode(lm.Groups["v"].Value).Trim());
                        }
                    }
                }
                finally
                {
                    if (rd != null) { rd.Close(); }
                }
            }

            // 最上位の要素が 1 つで子要素を持つ場合は、その要素名をルート要素とし、項目名から省く
            string root = "";
            if (expand && topCount == 1)
            {
                string p1 = topName + "/";
                string p2 = topName + "@";
                bool hasChild = false;
                foreach (string nm in axNames)
                {
                    if (nm.StartsWith(p1, StringComparison.Ordinal)) { hasChild = true; break; }
                }
                if (hasChild)
                {
                    root = topName;
                    for (int i = 0; i < axNames.Count; i++)
                    {
                        string nm = axNames[i];
                        if (nm.StartsWith(p1, StringComparison.Ordinal)) { axNames[i] = nm.Substring(p1.Length); }
                        else if (nm.StartsWith(p2, StringComparison.Ordinal)) { axNames[i] = nm.Substring(topName.Length); }
                        else if (Ps.Ceq(nm, topName)) { axNames[i] = T.TextName; }
                    }
                }
            }

            // 専用列 (ErrorFlag / CA_ERRORFLG) と完全に同名の列は重複させない (階層付きはそのまま残し強調する)
            if (expand && flagNeedle.Length > 0 && axNames.Count > 0)
            {
                for (int i = axNames.Count - 1; i >= 0; i--)
                {
                    if (Ps.Ieq(axNames[i], flagNeedle))
                    {
                        axNames.RemoveAt(i);
                        axValues.RemoveAt(i);
                    }
                }
            }

            string raw = xml;
            if (Ps.HasWs(raw)) { raw = ReWs.Replace(raw, " "); }
            if (raw.Length > MaxCellChars) { raw = raw.Substring(0, MaxCellChars) + T.TruncSuffix; }

            XmlRecord rec = new XmlRecord();
            rec.Root = root;
            rec.Note = note;
            rec.Other = other;
            rec.Raw = raw;
            rec.Flag = flagVal;
            rec.HttpStatus = 0;
            if (checkStatus && topCount == 1 && axHttpStatus > 0) { rec.HttpStatus = axHttpStatus; }
            return rec;
        }

        // XML の 1 件を再開用ファイルに記録する (Write-AccessRecord / Write-TraceXmlRecord と同じ形式)
        public static void Write(BinaryWriter w, byte tag, long ticks, int lineNo, XmlRecord rec, List<string> names, List<string> values, bool withStatus)
        {
            w.Write(tag);
            w.Write(ticks);
            w.Write(lineNo);
            w.Write(rec.Root);
            w.Write(rec.Note);
            w.Write(rec.Other);
            w.Write(rec.Raw);
            w.Write(rec.Flag);
            w.Write(names.Count);
            for (int i = 0; i < names.Count; i++)
            {
                w.Write(names[i]);
                w.Write(values[i]);
            }
            if (withStatus) { w.Write((ushort)rec.HttpStatus); }
        }

        // 再開用ファイルから XML の 1 件を読み戻す (タグの読み込み後)
        public static StoredXmlRecord Read(BinaryReader br, bool withStatus)
        {
            StoredXmlRecord r = new StoredXmlRecord();
            r.Ticks = br.ReadInt64();
            r.LineNo = br.ReadInt32();
            r.Root = br.ReadString();
            r.Note = br.ReadString();
            r.Other = br.ReadString();
            r.Raw = br.ReadString();
            r.Flag = br.ReadString();
            int n = br.ReadInt32();
            r.Names = new string[n];
            r.Values = new string[n];
            for (int i = 0; i < n; i++)
            {
                r.Names[i] = br.ReadString();
                r.Values[i] = br.ReadString();
            }
            if (withStatus) { r.HttpStatus = br.ReadUInt16(); }
            return r;
        }
    }

    // accesslog / tracelog の XML の 1 件 (タイムスタンプ行 + 継続行) を行ごとに受け取り、XML の終わりまでを 1 件として取り出して再開用ファイルに記録する
    // (解析ループの accesslog / tracelog XML の処理と、Write-AccessRecord / Write-TraceXmlRecord と同じ処理。1 行ごとの PowerShell の処理と関数の呼び出しを省くため)
    public sealed class XmlEntryReader
    {
        // 設定 (Initialize-FastPath で設定し、ファイルごとに Clone で書き込み先を指定する)
        public bool IsAccess;              // true: accesslog (タイムスタンプ行で 1 件を始める) / false: tracelog の XML (XML の始まりを含む行で 1 件を始める)
        public XmlConverter Conv;
        public bool Expand;
        public Regex FlagRegex;
        public string FlagNeedle;
        public Regex ReXmlTagStart, ReStackFrame, ReXmlOpen, ReXmlClose, ReXmlSelfClose;
        public int MaxChars, MaxLines;
        public Dictionary<string, int> AxIndex;
        public List<string> AxNames, AxValues;
        public BinaryWriter Writer;
        // 結果: 記録した件数
        public int Written;

        private readonly StringBuilder sb = new StringBuilder();
        private bool active;
        private long entryTicks;
        private int entryLineNo, lines, depth;
        private bool seenTag;

        public XmlEntryReader Clone(BinaryWriter writer)
        {
            XmlEntryReader r = new XmlEntryReader();
            r.IsAccess = IsAccess; r.Conv = Conv; r.Expand = Expand; r.FlagRegex = FlagRegex; r.FlagNeedle = FlagNeedle;
            r.ReXmlTagStart = ReXmlTagStart; r.ReStackFrame = ReStackFrame; r.ReXmlOpen = ReXmlOpen; r.ReXmlClose = ReXmlClose; r.ReXmlSelfClose = ReXmlSelfClose;
            r.MaxChars = MaxChars; r.MaxLines = MaxLines; r.AxIndex = AxIndex; r.AxNames = AxNames; r.AxValues = AxValues;
            r.Writer = writer;
            return r;
        }

        // 1 行を受け取る (header: タイムスタンプ行か / lineNo: 行番号 / lastTicks: この行までの最後の時刻)
        public void Feed(string line, bool header, int lineNo, long lastTicks)
        {
            bool start = false;
            if (IsAccess)
            {
                if (header)
                {
                    if (active) { Emit(); }
                    start = true;
                }
                else if (!active && ReXmlTagStart.IsMatch(line)) { start = true; }
            }
            else
            {
                if (header)
                {
                    if (active) { Emit(); active = false; }
                    if (line.IndexOf('<') >= 0 && ReXmlTagStart.IsMatch(line)) { start = true; }
                }
                else if (!active && line.IndexOf('<') >= 0 && !ReStackFrame.IsMatch(line) && ReXmlTagStart.IsMatch(line)) { start = true; }
            }
            if (start)
            {
                active = true;
                entryTicks = lastTicks;
                entryLineNo = lineNo; lines = 0; depth = 0; seenTag = false;
                sb.Length = 0;
            }
            if (!active) { return; }
            if (lines > 0) { sb.Append('\n'); }
            sb.Append(line);
            lines++;
            // (accesslog の処理は文字列の '<'、tracelog の処理は文字の '<' で探している。PowerShell の処理と同じ比較にする)
            bool hasLt = IsAccess ? (line.IndexOf("<") >= 0) : (line.IndexOf('<') >= 0);
            if (hasLt)
            {
                int xo = ReXmlOpen.Matches(line).Count;
                int xc = ReXmlClose.Matches(line).Count;
                if ((xo + xc) > 0 || ReXmlSelfClose.IsMatch(line))
                {
                    seenTag = true;
                    depth += xo - xc;
                }
            }
            if ((seenTag && depth <= 0) || sb.Length > MaxChars || lines >= MaxLines)
            {
                Emit();
                active = false;
            }
        }

        // ファイルの終わり: 読み込み中の 1 件を記録する
        public void Flush()
        {
            if (active) { Emit(); active = false; }
        }

        private void Emit()
        {
            XmlRecord rec = Conv.Convert(sb.ToString(), Expand, IsAccess, FlagRegex, FlagNeedle, AxIndex, AxNames, AxValues);
            if (rec == null) { return; }
            XmlConverter.Write(Writer, IsAccess ? (byte)5 : (byte)13, entryTicks, entryLineNo, rec, AxNames, AxValues, IsAccess);
            Written++;
        }
    }

    // 複数の検索語のいずれかを含むか (Write-HitRecord と同じ IndexOf・同じ比較方法)。正規表現で検索できない場合 (大文字・小文字を区別せず、
    // 大文字・小文字のある ASCII 以外の文字を含む語) に、どの語も含まない行で Write-HitRecord を呼ばないための判定 (一致する行の記録は Write-HitRecord が行う)
    public sealed class WordMatcher
    {
        private readonly string[] words;
        private readonly StringComparison cmp;
        public WordMatcher(string[] words, StringComparison cmp) { this.words = words; this.cmp = cmp; }
        public bool IsMatch(string line)
        {
            for (int i = 0; i < words.Length; i++) { if (line.IndexOf(words[i], cmp) >= 0) { return true; } }
            return false;
        }
    }

    // <ErrorFlag> / <CA_ERRORFLG> の値の判定 (Test-IsFlagError と同じ判定。正常値の定義はスクリプトの $ReFlagZero / $FlagNormalWords から設定する)
    public sealed class FlagRule
    {
        public Regex Zero;                              // 0 を表す十進数 ($ReFlagZero)
        public string[] NormalWords = new string[0];    // 正常とみなす語 ($FlagNormalWords。-ieq と同じ比較)

        public bool IsError(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) { return false; }
            foreach (string part in value.Split('\n'))
            {
                string p = part.Trim();
                if (p.Length == 0) { continue; }
                if (Zero.IsMatch(p)) { continue; }
                bool normal = false;
                foreach (string w in NormalWords) { if (Ps.Ieq(p, w)) { normal = true; break; } }
                if (!normal) { return true; }
            }
            return false;
        }
    }

    // 一覧 (tracelog_XML一覧 / accesslog一覧) の行の集計・列の登録 (Get-FlagValueKey / Add-FlagHourCount / Register-XmlRowColumns と同じ処理)
    public static class XmlRows
    {
        public static string FlagValueKey(string value, string noValue)
        {
            if (string.IsNullOrWhiteSpace(value)) { return "N"; }
            if (value.IndexOf('\n') < 0) { return "S:" + value.Trim(); }
            List<string> parts = new List<string>();
            foreach (string p in value.Split('\n'))
            {
                string t = p.Trim();
                if (t.Length > 0) { parts.Add(t); }
            }
            if (parts.Count == 0) { return "N"; }
            if (parts.Count == 1) { return "S:" + parts[0]; }
            return "M:" + string.Join("\n", parts.ToArray());
        }

        public static void AddFlagHourCount(Dictionary<long, object> hours, Dictionary<string, long> values, long ticks, string flagVal, long hourTicks, string noValue)
        {
            string key = FlagValueKey(flagVal, noValue);
            long hk = 0;
            if (ticks > 0) { hk = ticks - (ticks % hourTicks); }
            object mo;
            Dictionary<string, long> m;
            if (hours.TryGetValue(hk, out mo)) { m = (Dictionary<string, long>)Ps.Unwrap(mo); }
            else
            {
                m = new Dictionary<string, long>(StringComparer.Ordinal);
                hours.Add(hk, m);
            }
            long c;
            m.TryGetValue(key, out c);
            m[key] = c + 1;
            c = 0;
            values.TryGetValue(key, out c);
            values[key] = c + 1;
        }

        // 戻り値: @(列位置 (int[]), 値 (string[]), 使用数, 列数の上限を超えた項目 (項目名=値))
        public static object[] RegisterColumns(string[] names, string[] values, Dictionary<string, int> colIndex, List<string> colNames, List<int> colWidth, int maxCols)
        {
            int n = names.Length;
            int[] idx = new int[n];
            string[] vals = new string[n];
            int used = 0;
            StringBuilder overSb = null;
            Encoding utf8 = Encoding.UTF8;
            for (int i = 0; i < n; i++)
            {
                string nm = names[i];
                string v = values[i];
                int ci;
                if (!colIndex.TryGetValue(nm, out ci))
                {
                    if (colNames.Count >= maxCols)
                    {
                        // 列数の上限を超えた項目は「その他の項目」列にまとめる
                        if (overSb == null) { overSb = new StringBuilder(); }
                        if (overSb.Length < 8000)
                        {
                            if (overSb.Length > 0) { overSb.Append('\n'); }
                            overSb.Append(nm).Append('=').Append(v);
                        }
                        continue;
                    }
                    ci = colNames.Count;
                    colIndex.Add(nm, ci);
                    colNames.Add(nm);
                    colWidth.Add(0);
                }
                idx[used] = ci;
                vals[used] = v;
                used++;
                // 列幅の目安 (全角文字は 2 文字分として数える)
                if (colWidth[ci] < 60)
                {
                    int wv = 40;
                    if (v.Length > 60) { wv = 60; }
                    else if (v.IndexOf('\n') < 0) { wv = (int)Math.Round((v.Length + utf8.GetByteCount(v)) / 2.0, MidpointRounding.ToEven); }
                    if (wv > colWidth[ci]) { colWidth[ci] = wv; }
                }
            }
            string over = "";
            if (overSb != null && overSb.Length > 0) { over = overSb.ToString(); }
            return new object[] { idx, vals, used, over };
        }

        // 一覧の疎な行データを、列数分の配列へその場で展開する (Expand-XmlSheetData の行の展開)
        public static void ExpandRows(object[] items, int baseIdx, int nCols, int[] flagCols, int alertStyle, int normStyle, int emptyStyle, FlagRule rule)
        {
            int rowLen = baseIdx + nCols + flagCols.Length;
            for (int ri = 0; ri < items.Length; ri++)
            {
                object[] src = (object[])Ps.Unwrap(items[ri]);
                object[] row = new object[rowLen];
                Array.Copy(src, row, baseIdx);
                int[] ix = (int[])Ps.Unwrap(src[baseIdx]);
                string[] vs = (string[])Ps.Unwrap(src[baseIdx + 1]);
                int nu = (int)LanguagePrimitives.ConvertTo(src[baseIdx + 2], typeof(int), CultureInfo.InvariantCulture);
                for (int k = 0; k < nu; k++) { row[baseIdx + ix[k]] = vs[k]; }
                for (int fi = 0; fi < flagCols.Length; fi++)
                {
                    object fo = row[baseIdx + flagCols[fi]];
                    string fv = fo == null ? "" : (string)fo;
                    if (rule.IsError(fv)) { row[baseIdx + nCols + fi] = alertStyle; }
                    else if (fv.Length > 0) { row[baseIdx + nCols + fi] = normStyle; }
                    else { row[baseIdx + nCols + fi] = emptyStyle; }
                }
                items[ri] = row;
            }
        }
    }

    // ミドルウェアの access_log の 1 行ごとの集計 (タスク負荷分散・MW アクセスログ集計。解析ループの access_log 専用の処理と同じ)
    public sealed class AccessLogScanner
    {
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static readonly Dictionary<string, int> Months = CreateMonths();

        private static Dictionary<string, int> CreateMonths()
        {
            Dictionary<string, int> d = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            string[] names = { "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec" };
            for (int i = 0; i < names.Length; i++) { d[names[i]] = i + 1; }
            return d;
        }

        // 設定
        public bool IsTaskAccess, IsMwAccess;
        public DateTime BaseDate;
        public Regex ReTaskTs, ReTs, ReTaskStatus, ReTaskStatusFallback, ReHealthPath, ReIpv4;
        public string HealthWord, JmeterWord, HealthPath;
        public long MinuteTicks, HourTicks;
        public int MaxMwKeys, IpSampleLines;
        public Texts T;

        // 結果
        public Dictionary<long, int[]> TpMin = new Dictionary<long, int[]>();
        public Dictionary<string, int> TpIps = new Dictionary<string, int>();
        public Dictionary<string, long[]> MwAgg = new Dictionary<string, long[]>(StringComparer.Ordinal);
        public List<string> Zones = new List<string>();
        public int Unparsed, NoStatus, Sampled, Req, MwReq;
        public long LastTicks = 0, FirstTicks = long.MaxValue, MaxTicks = 0;

        // 直前の時刻 (同じ秒の行が続くため、時刻の文字列が同じなら正規表現と変換を省く)
        private string prevTs = "";
        private int prevTsLen = 0;
        private long prevTicks = 0;
        private long prevMinKey = -1;
        private int[] prevMinArr = null;
        private readonly HashSet<string> lineIps = new HashSet<string>();

        // 設定 (正規表現・定数) を引き継いだ、ファイル 1 つ分の集計を作る
        public AccessLogScanner Clone(bool isTaskAccess, bool isMwAccess, DateTime baseDate)
        {
            AccessLogScanner s = new AccessLogScanner();
            s.IsTaskAccess = isTaskAccess;
            s.IsMwAccess = isMwAccess;
            s.BaseDate = baseDate;
            s.ReTaskTs = ReTaskTs; s.ReTs = ReTs; s.ReTaskStatus = ReTaskStatus; s.ReTaskStatusFallback = ReTaskStatusFallback;
            s.ReHealthPath = ReHealthPath; s.ReIpv4 = ReIpv4;
            s.HealthWord = HealthWord; s.JmeterWord = JmeterWord; s.HealthPath = HealthPath;
            s.MinuteTicks = MinuteTicks; s.HourTicks = HourTicks; s.MaxMwKeys = MaxMwKeys; s.IpSampleLines = IpSampleLines;
            s.T = T;
            return s;
        }

        // Get-MatchTime と同じ解釈 (解釈できない場合は 0)
        // 時刻のみの形式の日付またぎ (Get-MatchTime と同じ): 時刻が 12 時間以上戻ったら +1 日
        private const long TodBackTicks = TimeSpan.TicksPerHour * 12;
        private bool todSeen = false;
        private long todPrev = 0;
        private int todDay = 0;

        public long MatchTicks(Match m, DateTime baseDate)
        {
            GroupCollection g = m.Groups;
            try
            {
                int ms = 0;
                Group fg = g["f"];
                if (fg.Success) { ms = int.Parse(fg.Value.PadRight(3, '0').Substring(0, 3), Inv); }
                Group yg = g["y"];
                DateTime t;
                if (yg.Success)
                {
                    int mo;
                    if (g["mon"].Success)
                    {
                        if (!Months.TryGetValue(g["mon"].Value, out mo)) { return 0; }
                    }
                    else { mo = int.Parse(g["mo"].Value, Inv); }
                    t = new DateTime(int.Parse(yg.Value, Inv), mo, int.Parse(g["d"].Value, Inv), int.Parse(g["h"].Value, Inv), int.Parse(g["mi"].Value, Inv), int.Parse(g["s"].Value, Inv), ms);
                }
                else
                {
                    t = new DateTime(baseDate.Year, baseDate.Month, baseDate.Day, int.Parse(g["h"].Value, Inv), int.Parse(g["mi"].Value, Inv), int.Parse(g["s"].Value, Inv), ms);
                }
                if (!yg.Success)
                {
                    long tod = t.TimeOfDay.Ticks;
                    if (todSeen && (todPrev - tod) >= TodBackTicks) { todDay++; }
                    todPrev = tod;
                    todSeen = true;
                    if (todDay > 0)
                    {
                        try { t = t.AddDays(todDay); }
                        catch (ArgumentOutOfRangeException) { }
                    }
                }
                return t.Ticks;
            }
            catch (ArgumentException) { return 0; }
        }

        private static bool IsIpToken(string tok)
        {
            return tok.Length > 0 && tok != "-" && (tok.IndexOf('.') >= 0 || tok.IndexOf(':') >= 0);
        }

        // 1 行を時間帯の集計へ足す。同じ 1 時間の分ごとの件数も残す (PowerShell の Update-MwAccessFileAgg と同じ並び)
        private void AddMw(int cat, long ticks, string ip, string status, long elbAdd)
        {
            long hour = ticks - (ticks % HourTicks);
            int minIdx = (int)((ticks - hour) / MinuteTicks);
            string hourText = hour.ToString(Inv);
            string key = cat.ToString(Inv) + "\n" + hourText + "\n" + ip + "\n" + status;
            long[] arr;
            if (!MwAgg.TryGetValue(key, out arr) && MwAgg.Count >= MaxMwKeys)
            {
                key = cat.ToString(Inv) + "\n" + hourText + "\n" + T.OtherIp + "\n" + status;
                MwAgg.TryGetValue(key, out arr);
            }
            if (arr == null)
            {
                arr = new long[10];
                arr[0] = 1; arr[1] = ticks; arr[2] = ticks; arr[3] = elbAdd; arr[4] = 1;
                arr[5] = minIdx; arr[6] = 1; arr[7] = elbAdd; arr[8] = ticks; arr[9] = ticks;
                MwAgg.Add(key, arr);
                return;
            }
            arr[0]++;
            if (ticks < arr[1]) { arr[1] = ticks; }
            if (ticks > arr[2]) { arr[2] = ticks; }
            arr[3] += elbAdd;
            int nMin = (int)arr[4];
            for (int si = 0; si < nMin; si++)
            {
                int b = 5 + si * 5;
                if (arr[b] != minIdx) { continue; }
                arr[b + 1]++;
                arr[b + 2] += elbAdd;
                if (ticks < arr[b + 3]) { arr[b + 3] = ticks; }
                if (ticks > arr[b + 4]) { arr[b + 4] = ticks; }
                return;
            }
            int nb = 5 + nMin * 5;
            if (arr.Length < nb + 5)
            {
                long[] grown = new long[nb + 5];
                Array.Copy(arr, grown, arr.Length);
                arr = grown;
                MwAgg[key] = arr;
            }
            arr[nb] = minIdx;
            arr[nb + 1] = 1;
            arr[nb + 2] = elbAdd;
            arr[nb + 3] = ticks;
            arr[nb + 4] = ticks;
            arr[4] = nMin + 1;
        }

        public void Process(string line)
        {
            int len = line.Length;
            int lb = line.IndexOf('[');
            bool matched = false;
            if (lb >= 0 && prevTsLen > 0 && (lb + prevTsLen) <= len && string.CompareOrdinal(line, lb, prevTs, 0, prevTsLen) == 0)
            {
                matched = (prevTicks > 0);
            }
            else
            {
                Match tm = null;
                if (lb >= 0) { tm = ReTaskTs.Match(line, lb); }
                if (tm == null || !tm.Success) { tm = ReTs.Match(line); }
                if (tm.Success)
                {
                    if (!Ps.Ceq(tm.Value, prevTs))
                    {
                        prevTs = tm.Value;
                        prevTsLen = 0;
                        if (prevTs.Length > 0 && prevTs[0] == '[') { prevTsLen = prevTs.Length; }
                        prevTicks = MatchTicks(tm, BaseDate);
                        if (prevTicks > 0 && tm.Groups["z"].Success)
                        {
                            string zv = tm.Groups["z"].Value;
                            if (zv.Length > 0 && Zones.Count < 16 && !Zones.Contains(zv)) { Zones.Add(zv); }
                        }
                    }
                    matched = (prevTicks > 0);
                }
            }
            if (!matched)
            {
                if (len > 0 && line.Trim().Length > 0) { Unparsed++; }
                return;
            }
            long ticks = prevTicks;
            LastTicks = ticks;
            if (ticks < FirstTicks) { FirstTicks = ticks; }
            if (ticks > MaxTicks) { MaxTicks = ticks; }
            int[] cnt = null;
            if (IsTaskAccess)
            {
                long key = ticks - (ticks % MinuteTicks);
                if (key == prevMinKey) { cnt = prevMinArr; }
                else
                {
                    if (!TpMin.TryGetValue(key, out cnt)) { cnt = new int[4]; TpMin.Add(key, cnt); }
                    prevMinKey = key; prevMinArr = cnt;
                }
            }
            string ip = T.Unknown;
            if (IsMwAccess && lb > 0)
            {
                int sp0 = line.IndexOf(' ');
                if (sp0 > 0 && sp0 < lb)
                {
                    string tok = line.Substring(0, sp0).TrimEnd(',');
                    if (IsIpToken(tok)) { ip = tok; }
                }
                else if (lb > 1)
                {
                    string tok = line.Substring(0, lb).Trim().TrimEnd(',');
                    if (IsIpToken(tok)) { ip = tok; }
                }
            }
            string status = T.Unknown;
            bool statusParsed = false;
            int qPos = line.IndexOf('"');
            int reqEnd = -1;
            int tailPos = 0;
            if (qPos >= 0)
            {
                Match sm = ReTaskStatus.Match(line, qPos);
                if (sm.Success)
                {
                    status = sm.Groups["st"].Value;
                    statusParsed = true;
                    tailPos = sm.Index + sm.Length;
                    reqEnd = line.IndexOf('"', qPos + 1);
                }
                else
                {
                    reqEnd = line.IndexOf('"', qPos + 1);
                    if (reqEnd > qPos)
                    {
                        Match fb = ReTaskStatusFallback.Match(line, reqEnd + 1);
                        if (fb.Success)
                        {
                            status = fb.Groups["st"].Value;
                            statusParsed = true;
                            tailPos = fb.Index + fb.Length;
                        }
                        else { tailPos = reqEnd + 1; }
                    }
                }
            }
            bool isElbHealth = (line.IndexOf(HealthWord, StringComparison.OrdinalIgnoreCase) >= 0);
            bool isHealth = isElbHealth;
            bool isJmeter = false;
            if (!isHealth)
            {
                int uaStart = tailPos;
                if (uaStart >= len) { uaStart = 0; }
                if (line.IndexOf(JmeterWord, uaStart, StringComparison.OrdinalIgnoreCase) >= 0 || line.IndexOf("JMeter", uaStart, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    isJmeter = true;
                }
                else if (qPos >= 0 && reqEnd > qPos)
                {
                    int reqSpan = reqEnd - qPos;
                    if (line.IndexOf(HealthPath, qPos, reqSpan, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Match hp = ReHealthPath.Match(line, qPos);
                        if (hp.Success && hp.Index < reqEnd) { isHealth = true; }
                    }
                }
            }
            if (IsTaskAccess)
            {
                if (isHealth) { cnt[3]++; }
                else
                {
                    cnt[0]++;
                    Req++;
                    if (statusParsed)
                    {
                        char st = status[0];
                        if (st == '5') { cnt[2]++; } else if (st == '4') { cnt[1]++; }
                    }
                    else { NoStatus++; }
                }
            }
            if (IsMwAccess)
            {
                MwReq++;
                int cat;
                if (isHealth) { cat = 1; } else if (isJmeter) { cat = 0; } else { cat = 2; }
                AddMw(cat, ticks, ip, status, isElbHealth ? 1L : 0L);
            }
            if (IsTaskAccess && Sampled < IpSampleLines)
            {
                // 行に出現する IP アドレス (書式に %A (ローカル IP) を含む場合は、タスクの IP アドレスがすべての行に出現する)
                Sampled++;
                lineIps.Clear();
                Match im = ReIpv4.Match(line);
                while (im.Success)
                {
                    if (lineIps.Add(im.Value))
                    {
                        int ic;
                        if (TpIps.TryGetValue(im.Value, out ic)) { TpIps[im.Value] = ic + 1; }
                        else if (TpIps.Count < 256) { TpIps.Add(im.Value, 1); }
                    }
                    im = im.NextMatch();
                }
            }
        }
    }

    // MWアクセス_詳細集計の上位 K 件抽出 (Select-MwDetailTopRows と同一順序。PSObject から直接遅延読取し配列コピーを省く)
    public static class MwDetailSelector
    {
        private struct Node
        {
            public int Cat;
            public long Hour;
            public int ContOrd;
            public string Service;
            public string Task;
            public string Ip;
            public string Status;
            public int Idx;
            public object Rec;
        }

        private sealed class NodeCmp : IComparer<Node>
        {
            private readonly CompareInfo cmpInfo;
            public NodeCmp(CompareInfo cmpInfo) { this.cmpInfo = cmpInfo; }

            public int Compare(Node a, Node b)
            {
                int d = a.Cat - b.Cat;
                if (d != 0) { return d; }
                if (a.Hour < b.Hour) { return -1; }
                if (a.Hour > b.Hour) { return 1; }
                d = a.ContOrd - b.ContOrd;
                if (d != 0) { return d; }
                d = cmpInfo.Compare(a.Service, b.Service, CompareOptions.IgnoreCase);
                if (d != 0) { return d; }
                d = cmpInfo.Compare(a.Task, b.Task, CompareOptions.IgnoreCase);
                if (d != 0) { return d; }
                d = cmpInfo.Compare(a.Ip, b.Ip, CompareOptions.IgnoreCase);
                if (d != 0) { return d; }
                d = cmpInfo.Compare(a.Status, b.Status, CompareOptions.IgnoreCase);
                if (d != 0) { return d; }
                return a.Idx.CompareTo(b.Idx);
            }
        }

        private static int ContOrder(Dictionary<string, int> contMap, string cont)
        {
            int co;
            if (cont != null && contMap.TryGetValue(cont, out co)) { return co; }
            return -1;
        }

        private static Node ReadFull(object rec, int idx, Dictionary<string, int> contMap)
        {
            PSObject po = PSObject.AsPSObject(rec);
            PSMemberInfoCollection<PSPropertyInfo> props = po.Properties;
            Node n = new Node();
            n.Cat = Convert.ToInt32(props["Cat"].Value, CultureInfo.InvariantCulture);
            n.Hour = Convert.ToInt64(props["Hour"].Value, CultureInfo.InvariantCulture);
            n.ContOrd = ContOrder(contMap, Convert.ToString(props["Container"].Value, CultureInfo.InvariantCulture));
            n.Service = Convert.ToString(props["Service"].Value, CultureInfo.InvariantCulture) ?? "";
            n.Task = Convert.ToString(props["Task"].Value, CultureInfo.InvariantCulture) ?? "";
            n.Ip = Convert.ToString(props["Ip"].Value, CultureInfo.InvariantCulture) ?? "";
            n.Status = Convert.ToString(props["Status"].Value, CultureInfo.InvariantCulture) ?? "";
            n.Idx = idx;
            n.Rec = rec;
            return n;
        }

        private static void SiftDown(Node[] heap, int k, int cur, NodeCmp cmp)
        {
            while (true)
            {
                int l = cur * 2 + 1;
                if (l >= k) { break; }
                int big = l;
                int rt = l + 1;
                if (rt < k && cmp.Compare(heap[rt], heap[big]) > 0) { big = rt; }
                if (cmp.Compare(heap[big], heap[cur]) > 0)
                {
                    Node tmp = heap[cur];
                    heap[cur] = heap[big];
                    heap[big] = tmp;
                    cur = big;
                }
                else { break; }
            }
        }

        public static object[] SelectTop(object[] records, string[] knownContainers, int limit)
        {
            int n = records.Length;
            if (n == 0 || limit <= 0) { return new object[0]; }
            int k = (limit < n) ? limit : n;
            Dictionary<string, int> contMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (knownContainers != null)
            {
                for (int ci = 0; ci < knownContainers.Length; ci++) { contMap[knownContainers[ci]] = ci; }
            }
            NodeCmp cmp = new NodeCmp(CultureInfo.CurrentCulture.CompareInfo);
            if ((long)k * 4L < (long)n)
            {
                Node[] heap = new Node[k];
                for (int i = 0; i < k; i++) { heap[i] = ReadFull(records[i], i, contMap); }
                for (int s = (k / 2) - 1; s >= 0; s--) { SiftDown(heap, k, s, cmp); }
                for (int i = k; i < n; i++)
                {
                    object rec = records[i];
                    PSMemberInfoCollection<PSPropertyInfo> props = PSObject.AsPSObject(rec).Properties;
                    Node top = heap[0];
                    int rc = Convert.ToInt32(props["Cat"].Value, CultureInfo.InvariantCulture);
                    if (rc > top.Cat) { continue; }
                    long rh = Convert.ToInt64(props["Hour"].Value, CultureInfo.InvariantCulture);
                    if (rc == top.Cat && rh > top.Hour) { continue; }
                    int co = ContOrder(contMap, Convert.ToString(props["Container"].Value, CultureInfo.InvariantCulture));
                    if (rc == top.Cat && rh == top.Hour && co > top.ContOrd) { continue; }
                    Node cand = new Node();
                    cand.Cat = rc;
                    cand.Hour = rh;
                    cand.ContOrd = co;
                    cand.Service = Convert.ToString(props["Service"].Value, CultureInfo.InvariantCulture) ?? "";
                    cand.Task = Convert.ToString(props["Task"].Value, CultureInfo.InvariantCulture) ?? "";
                    cand.Ip = Convert.ToString(props["Ip"].Value, CultureInfo.InvariantCulture) ?? "";
                    cand.Status = Convert.ToString(props["Status"].Value, CultureInfo.InvariantCulture) ?? "";
                    cand.Idx = i;
                    cand.Rec = rec;
                    if (cmp.Compare(cand, top) < 0)
                    {
                        heap[0] = cand;
                        SiftDown(heap, k, 0, cmp);
                    }
                }
                Array.Sort(heap, cmp);
                object[] res = new object[k];
                for (int i = 0; i < k; i++) { res[i] = heap[i].Rec; }
                return res;
            }
            Node[] nodes = new Node[n];
            for (int i = 0; i < n; i++) { nodes[i] = ReadFull(records[i], i, contMap); }
            Array.Sort(nodes, cmp);
            object[] outArr = new object[k];
            for (int i = 0; i < k; i++) { outArr[i] = nodes[i].Rec; }
            return outArr;
        }
    }

    // GC ログ (JDK 9 以降の統合ログ -Xlog:gc*) の 1 行ずつの解析 (Read-GcLine の統合ログの部分・Read-GcUnifiedInfo / Pause / Concurrent・
    // Set-GcPauseKind・Complete-GcPending・Write-GcRecord / Write-GcInfoRecord / Write-GcSafepointRecord / Write-GcConcRecord と同じ処理)。
    // 統合ログでない行 (JDK 8 以前の形式) は false を返し、スクリプトの Read-GcLine で解析する。数値項目の位置・区分・フラグはスクリプトの GN_* / GcCat* / GF_* と同じ
    public sealed class GcUnifiedParser
    {
        // GN_*
        const int PAUSE = 0, DUR = 1, HB = 2, HA = 3, HC = 4, YB = 5, YA = 6, YC = 7, OB = 8, OA = 9, OC = 10, HUB = 11, HUA = 12;
        const int EB = 13, EA = 14, EC = 15, SB = 16, SA = 17, MB = 18, MA = 19, MC = 20, USER = 21, SYS = 22, REAL = 23, WORK = 24;
        const int PPRE = 25, PEVAC = 26, PPOST = 27, POTHER = 28, CMARK = 29, CREBUILD = 30, FP1 = 31;
        public int NumCount = 35;
        // GcCat*
        const int CatYoung = 0, CatMixed = 1, CatFull = 2, CatConcPause = 3, CatOther = 4, CatConc = 5, CatStart = 6, CatExit = 7;
        // GF_*
        const int FEvacFail = 1, FConcStart = 8, FMarkAbort = 16, FConcEnd = 32;

        public Regex ReDeco, RePauseSum, ReKind, ReParen, ReSubKind, ReConcPauseKind, ReRegion, ReGen, ReMeta, ReCpu, RePhase, ReWorkers;
        public Regex ReConc, ReConcStart, ReConcPhase, ReFullPhase, ReZgc, ReUsing, ReInfo, ReSafepoint, ReStopped, ReSize, ReYoungName;
        public Regex ReLegFlags, ReFlagRegion;
        public string TypeJvmStart = "", TypeJvmStop = "", RawHeapExit = "", RegionNoteFormat = "{0}", TruncSuffix = "";
        public string GenInfoKey = "";    // ヒープの世代の名前から推定した GC 方式を記録する JVM の設定の項目名 (スクリプトの $GcGenInfoKey)

        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private const StringComparison Ord = StringComparison.Ordinal;
        private const long EpochTicks = 621355968000000000L;

        // timemillis / timenanos (1970/01/01 からの UTC の経過時間) を、実行環境のローカル時刻の Ticks に変換する (スクリプトの Convert-GcEpochTicks と同じ)
        private static long EpochToLocal(long utcTicks)
        {
            try { return new DateTime(utcTicks, DateTimeKind.Utc).ToLocalTime().Ticks; }
            catch (ArgumentException) { return utcTicks; }
        }

        private sealed class Rec
        {
            public long Ticks; public double Uptime; public int Line; public int Id; public int Cat = CatOther;
            public string Type = "", Cause = "", Note = "", Raw = "", Body = "";
            public int Flags; public double[] N; public bool Sum; public double[] Reg;
        }

        private BinaryWriter W;
        private readonly SortedDictionary<int, Rec> pend = new SortedDictionary<int, Rec>();
        private readonly Dictionary<int, object[]> cycleStart = new Dictionary<int, object[]>();
        private readonly Dictionary<int, double[]> cycleMark = new Dictionary<int, double[]>();
        private readonly HashSet<string> infoSeen = new HashSet<string>(StringComparer.Ordinal);
        private double regionMb;
        private string genKind = "";      // ヒープの世代の名前から推定した GC 方式 (ファイルごとに最初の 1 回だけ記録する。Set-GcGenKind と同じ)
        private string tsT, tsMs = "", tsNs = "", tsUp = "";
        private long tsVal; private double upVal = -1;

        public long LineTicks;            // 直前に ParseLine で解析した行の時刻 (Ticks。不明は 0)
        public long LastTicks;            // 最後の時刻
        public double LastUptime = -1;    // 最後の稼働時間 (ms)
        public bool NeedAnchor;           // 時刻がなく稼働時間だけのイベントを記録したか
        public int GcCount;               // 記録した GC のイベント数 (区分が並行サイクル以下)
        public int Lines;                 // 統合ログとして解析した行数

        public GcUnifiedParser Clone(BinaryWriter writer)
        {
            GcUnifiedParser p = new GcUnifiedParser();
            p.W = writer; p.NumCount = NumCount;
            p.ReDeco = ReDeco; p.RePauseSum = RePauseSum; p.ReKind = ReKind; p.ReParen = ReParen; p.ReSubKind = ReSubKind; p.ReConcPauseKind = ReConcPauseKind;
            p.ReRegion = ReRegion; p.ReGen = ReGen; p.ReMeta = ReMeta; p.ReCpu = ReCpu; p.RePhase = RePhase; p.ReWorkers = ReWorkers;
            p.ReConc = ReConc; p.ReConcStart = ReConcStart; p.ReConcPhase = ReConcPhase; p.ReFullPhase = ReFullPhase; p.ReZgc = ReZgc; p.ReUsing = ReUsing;
            p.ReInfo = ReInfo; p.ReSafepoint = ReSafepoint; p.ReStopped = ReStopped; p.ReSize = ReSize; p.ReYoungName = ReYoungName;
            p.ReLegFlags = ReLegFlags; p.ReFlagRegion = ReFlagRegion;
            p.TypeJvmStart = TypeJvmStart; p.TypeJvmStop = TypeJvmStop; p.RawHeapExit = RawHeapExit; p.RegionNoteFormat = RegionNoteFormat; p.TruncSuffix = TruncSuffix;
            p.GenInfoKey = GenInfoKey;
            return p;
        }

        // ヒープの世代の名前から GC 方式を推定する (スクリプトの Get-GcGenKind と同じ。該当しない場合は空文字)
        private static string GenKind(string name)
        {
            if (name.StartsWith("PSYoungGen", Ord) || name.StartsWith("ParOldGen", Ord) || name.StartsWith("PSOldGen", Ord)) return "Parallel";
            if (name.StartsWith("DefNew", Ord) || name.StartsWith("Tenured", Ord)) return "Serial";
            if (name.StartsWith("ParNew", Ord) || name.StartsWith("CMS", Ord) || name.StartsWith("ASParNew", Ord) || name.StartsWith("ASCMS", Ord)) return "Concurrent Mark Sweep";
            return "";
        }

        // 推定した GC 方式を JVM の設定として記録する (スクリプトの Set-GcGenKind と同じ。ファイルごとに最初の 1 回だけ)
        private void SetGenKind(string name, long ticks)
        {
            if (genKind.Length > 0) return;
            string k = GenKind(name);
            if (k.Length == 0) return;
            genKind = k;
            WriteInfo(ticks, GenInfoKey, k);
        }

        private static double P(string s) { return double.Parse(s, Inv); }

        // グループのすべての取り出し値を | でつなぐ (スクリプトの -join '|' と同じ)
        private static string JoinCaptures(Group g)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < g.Captures.Count; i++) { if (i > 0) sb.Append('|'); sb.Append(g.Captures[i].Value); }
            return sb.ToString();
        }

        private static double UnitMb(string u)
        {
            // 単位 (B / K / M / G / T) → MB への倍率 (スクリプトの $GcUnitMb と同じ)。
            // T を明示し、未知の単位は NaN (読み取れない) にする。以前は default が TB の係数で、
            // 未知の単位も TB として換算され、容量が最大で約 100 万倍になっていた
            switch (u)
            {
                case "B": return 1.0 / 1048576;
                case "K": return 1.0 / 1024;
                case "M": return 1.0;
                case "G": return 1024.0;
                case "T": return 1048576.0;
                default: return double.NaN;
            }
        }

        private double SizeMb(string text)
        {
            Match m = ReSize.Match(text);
            if (!m.Success) return double.NaN;
            return P(m.Groups["v"].Value) * UnitMb(m.Groups["u"].Value);
        }

        // Get-GcFlagSizeMb と同じ。単位なしと b だけはバイト。k/m/g/t と、その後ろの b (2gb など) はログの容量と同じ倍率。
        private static double FlagSizeMb(string flags, Regex pattern)
        {
            if (string.IsNullOrEmpty(flags) || pattern == null) return double.NaN;
            Match m = pattern.Match(flags);
            if (!m.Success) return double.NaN;
            string unit = m.Groups["u"].Value.ToUpperInvariant();
            if (unit.Length == 0) unit = "B";
            return P(m.Groups["v"].Value) * UnitMb(unit);
        }

        private Rec NewRec(long ticks, double up, int line, int id)
        {
            Rec r = new Rec();
            r.Ticks = ticks; r.Uptime = up; r.Line = line; r.Id = id;
            r.N = new double[NumCount];
            for (int i = 0; i < r.N.Length; i++) r.N[i] = double.NaN;
            return r;
        }

        private Rec GetPending(int id, long ticks, double up, int line)
        {
            Rec p;
            if (pend.TryGetValue(id, out p)) return p;
            p = NewRec(ticks, up, line, id);
            pend[id] = p;
            return p;
        }

        private static double[] NewReg()
        {
            double[] r = new double[10];
            for (int i = 0; i < 10; i++) r[i] = double.NaN;
            return r;
        }

        private void ConvertRegions(Rec e)
        {
            double[] r = e.Reg; double[] n = e.N;
            double rs = regionMb;
            if (rs <= 0)
            {
                double cnt = 0.0;
                foreach (int k in new int[] { 1, 4, 7, 9 }) if (!double.IsNaN(r[k])) cnt += r[k];
                double ha = n[HA];
                if (cnt >= 4 && !double.IsNaN(ha) && ha > 0)
                {
                    rs = Math.Pow(2, Math.Round(Math.Log(ha / cnt, 2)));
                    if (rs < 1) rs = 1; else if (rs > 512) rs = 512;
                    if (cnt >= 16) regionMb = rs;
                }
            }
            if (rs <= 0) return;
            if (!double.IsNaN(r[0])) n[EB] = r[0] * rs;
            if (!double.IsNaN(r[1])) n[EA] = r[1] * rs;
            if (!double.IsNaN(r[2])) n[EC] = r[2] * rs;
            if (!double.IsNaN(r[3])) n[SB] = r[3] * rs;
            if (!double.IsNaN(r[4])) n[SA] = r[4] * rs;
            if (!double.IsNaN(r[0]) && !double.IsNaN(r[3])) n[YB] = (r[0] + r[3]) * rs;
            if (!double.IsNaN(r[1]) && !double.IsNaN(r[4])) n[YA] = (r[1] + r[4]) * rs;
            if (!double.IsNaN(r[2]) && !double.IsNaN(r[5])) n[YC] = (r[2] + r[5]) * rs;
            if (!double.IsNaN(r[6])) n[OB] = r[6] * rs;
            if (!double.IsNaN(r[7])) n[OA] = r[7] * rs;
            if (!double.IsNaN(r[8])) n[HUB] = r[8] * rs;
            if (!double.IsNaN(r[9])) n[HUA] = r[9] * rs;
            if (e.Note.Length == 0) e.Note = string.Format(CultureInfo.CurrentCulture, RegionNoteFormat, rs);
        }

        private void WriteRecord(Rec e)
        {
            if (e.Reg != null) ConvertRegions(e);
            string raw = e.Raw ?? "";
            if (raw.Length > 500) raw = raw.Substring(0, 500) + TruncSuffix;
            BinaryWriter w = W;
            w.Write((byte)6);
            w.Write(e.Ticks);
            w.Write(e.Uptime);
            w.Write(e.Line);
            w.Write(e.Id);
            w.Write((byte)e.Cat);
            w.Write(e.Type ?? "");
            w.Write(e.Cause ?? "");
            w.Write(e.Flags);
            w.Write(e.Note ?? "");
            w.Write(raw);
            w.Write((byte)e.N.Length);
            for (int i = 0; i < e.N.Length; i++) w.Write(e.N[i]);
            if (e.Ticks <= 0 && e.Uptime >= 0) NeedAnchor = true;
            if (e.Cat <= CatConc) GcCount++;
        }

        private void WriteInfo(long ticks, string key, string value)
        {
            if (value.Length > 4000) value = value.Substring(0, 4000) + TruncSuffix;
            if (!infoSeen.Add(key + "\n" + value)) return;
            W.Write((byte)7); W.Write(ticks); W.Write(key); W.Write(value);
        }

        private void WriteSafepoint(long ticks, double up, double totalMs, double reachMs, string op)
        {
            W.Write((byte)8); W.Write(ticks); W.Write(up); W.Write(totalMs); W.Write(reachMs); W.Write(op);
            if (ticks <= 0 && up >= 0) NeedAnchor = true;
        }

        private void WriteConc(long ticks, double up, int line, int id, string type, double durMs, int flags, string raw)
        {
            Rec e = NewRec(ticks, up, line, id);
            e.Cat = CatConc; e.Type = type; e.Flags = flags; e.Raw = raw;
            e.N[DUR] = durMs;
            double[] ph;
            if (cycleMark.TryGetValue(id, out ph))
            {
                e.N[CMARK] = ph[0]; e.N[CREBUILD] = ph[1];
                cycleMark.Remove(id);
            }
            WriteRecord(e);
        }

        private void CompletePending(bool drop)
        {
            if (pend.Count == 0) return;
            List<Rec> done = new List<Rec>();
            foreach (KeyValuePair<int, Rec> kv in pend) if (kv.Value.Sum) done.Add(kv.Value);
            if (done.Count > 1)
            {
                // (Sort-Object { $_.Line } と同じ安定な並べ替え)
                Rec[] arr = done.ToArray();
                int[] keys = new int[arr.Length];
                for (int i = 0; i < arr.Length; i++) keys[i] = i;
                Array.Sort(keys, (a, b) => { int c = arr[a].Line.CompareTo(arr[b].Line); return c != 0 ? c : a.CompareTo(b); });
                foreach (int i in keys) WriteRecord(arr[i]);
            }
            else if (done.Count == 1) WriteRecord(done[0]);
            if (drop) pend.Clear();
            else foreach (Rec e in done) pend.Remove(e.Id);
        }

        // ファイルの終わり: 要約行のない停止は破棄する (Complete-GcFile の Complete-GcPending -Drop)
        public void Finish() { CompletePending(true); }

        private void SetPauseKind(Rec e, string body)
        {
            string kind = body.Trim();
            MatchCollection parens = null;
            Match km = ReKind.Match(kind);
            if (km.Success)
            {
                kind = km.Groups["k"].Value.Trim();
                parens = ReParen.Matches(km.Groups["p"].Value);
            }
            string sub = "";
            List<string> causes = new List<string>();
            if (parens != null)
            {
                foreach (Match pm in parens)
                {
                    string v = pm.Groups["v"].Value.Trim();
                    if (sub.Length == 0 && ReSubKind.IsMatch(v)) sub = v;
                    else if (v.IndexOf("Evacuation Failure", StringComparison.OrdinalIgnoreCase) >= 0 || v.StartsWith("To-space", StringComparison.OrdinalIgnoreCase)) e.Flags |= FEvacFail;
                    else if (v.Length > 0) causes.Add(v);
                }
            }
            int cat = CatOther;
            if (kind == "Young")
            {
                cat = sub == "Mixed" ? CatMixed : CatYoung;
                if (sub == "Concurrent Start" || sub == "Initial Mark") e.Flags |= FConcStart;
            }
            else if (kind == "Mixed") cat = CatMixed;
            else if (kind == "Initial Mark") { cat = CatYoung; e.Flags |= FConcStart; }
            else if (kind == "Full" || kind == "Degenerated GC") cat = CatFull;
            else if (ReConcPauseKind.IsMatch(kind)) cat = CatConcPause;
            e.Cat = cat;
            string t = "Pause " + kind;
            if (sub.Length > 0) t += " (" + sub + ")";
            e.Type = t;
            if (causes.Count > 0) e.Cause = string.Join(" / ", causes.ToArray());
        }

        private void ReadInfo(string msg, long ticks, double up, int line)
        {
            Match x = ReUsing.Match(msg);
            if (x.Success)
            {
                CompletePending(true);
                cycleStart.Clear();
                cycleMark.Clear();
                regionMb = 0.0;
                WriteInfo(ticks, "GC", x.Groups["gc"].Value);
                Rec e = NewRec(ticks, up, line, -1);
                e.Cat = CatStart; e.Type = TypeJvmStart; e.Raw = msg;
                WriteRecord(e);
                return;
            }
            if (ReLegFlags != null)
            {
                x = ReLegFlags.Match(msg);
                if (x.Success)
                {
                    string flags = x.Groups["v"].Value;
                    WriteInfo(ticks, "CommandLine flags", flags);
                    if (regionMb <= 0)
                    {
                        double rsFlag = FlagSizeMb(flags, ReFlagRegion);
                        if (!double.IsNaN(rsFlag) && rsFlag > 0) regionMb = rsFlag;
                    }
                    return;
                }
            }
            x = ReInfo.Match(msg);
            if (x.Success)
            {
                string k = x.Groups["k"].Value;
                string v = x.Groups["v"].Value.Trim();
                WriteInfo(ticks, k, v);
                if (k == "Heap Region Size" || k == "Heap region size")
                {
                    double rs = SizeMb(v);
                    if (!double.IsNaN(rs) && rs > 0) regionMb = rs;
                }
                return;
            }
            x = ReSafepoint.Match(msg);
            if (x.Success)
            {
                WriteSafepoint(ticks, up, P(x.Groups["t"].Value) / 1000000, P(x.Groups["r"].Value) / 1000000, x.Groups["op"].Value);
                return;
            }
            x = ReStopped.Match(msg);
            if (x.Success)
            {
                WriteSafepoint(ticks, up, P(x.Groups["s"].Value) * 1000, P(x.Groups["r"].Value) * 1000, "");
                return;
            }
            if (msg == "Heap")
            {
                CompletePending(true);
                Rec e = NewRec(ticks, up, line, -1);
                e.Cat = CatExit; e.Type = TypeJvmStop; e.Raw = RawHeapExit;
                WriteRecord(e);
            }
        }

        private void ReadPause(int id, string m, long ticks, double up, int line)
        {
            Match sm = RePauseSum.Match(m);
            Rec p;
            if (sm.Success)
            {
                if (pend.Count > 0) CompletePending(false);
                if (!pend.TryGetValue(id, out p))
                {
                    p = NewRec(ticks, up, line, id);
                    pend[id] = p;
                }
                string body = sm.Groups["body"].Value;
                if (p.Body != body) { SetPauseKind(p, body); p.Body = body; }
                p.N[PAUSE] = P(sm.Groups["ms"].Value);
                if (sm.Groups["b"].Success)
                {
                    p.N[HB] = P(sm.Groups["b"].Value) * UnitMb(sm.Groups["bu"].Value);
                    p.N[HA] = P(sm.Groups["a"].Value) * UnitMb(sm.Groups["au"].Value);
                    p.N[HC] = P(sm.Groups["c"].Value) * UnitMb(sm.Groups["cu"].Value);
                }
                if (p.Ticks <= 0) p.Ticks = ticks;
                if (p.Uptime < 0) p.Uptime = up;
                p.Sum = true;
                p.Raw = m;
                return;
            }
            if (pend.Count > 0) CompletePending(false);
            if (pend.TryGetValue(id, out p)) { p.Ticks = ticks; p.Uptime = up; p.Line = line; }
            else { p = NewRec(ticks, up, line, id); pend[id] = p; }
            p.Body = m.Substring(6);
            SetPauseKind(p, p.Body);
        }

        private void ReadConcurrent(int id, string m, long ticks, double up, int line)
        {
            if (ReConcStart.IsMatch(m)) { cycleStart[id] = new object[] { ticks, up, line }; return; }
            if (m.Length > 0 && m[m.Length - 1] == 's' && (m.StartsWith("Concurrent Mark", Ord) || m.StartsWith("Concurrent Rebuild", Ord)))
            {
                Match px = ReConcPhase.Match(m);
                if (px.Success)
                {
                    double[] ph;
                    if (!cycleMark.TryGetValue(id, out ph)) { ph = new double[] { double.NaN, double.NaN }; cycleMark[id] = ph; }
                    ph[px.Groups["ph"].Value == "Mark" ? 0 : 1] = P(px.Groups["ms"].Value);
                    return;
                }
            }
            Match x = ReConc.Match(m);
            if (x.Success)
            {
                object[] st;
                long t0 = ticks; double u0 = up; int l0 = line; int flags = FConcEnd;
                if (cycleStart.TryGetValue(id, out st))
                {
                    flags = 0;
                    t0 = (long)st[0]; u0 = (double)st[1]; l0 = (int)st[2];
                    cycleStart.Remove(id);
                }
                WriteConc(t0, u0, l0, id, x.Groups["name"].Value, P(x.Groups["ms"].Value), flags, m);
                return;
            }
            if (m.StartsWith("Concurrent Mark Abort", Ord)) { WriteConc(ticks, up, line, id, "Concurrent Mark Abort", double.NaN, FMarkAbort, m); return; }
            x = ReZgc.Match(m);
            if (x.Success)
            {
                Rec e = NewRec(ticks, up, line, id);
                e.Cat = CatConc; e.Type = "Garbage Collection"; e.Cause = x.Groups["cause"].Value;
                e.N[HB] = P(x.Groups["b"].Value);
                e.N[HA] = P(x.Groups["a"].Value);
                e.Raw = m;
                WriteRecord(e);
            }
        }

        private void SetGen(Rec p, Match x, bool youngOnly)
        {
            double[] n = p.N;
            double b = P(x.Groups["b"].Value) / 1024, a = P(x.Groups["a"].Value) / 1024, c = P(x.Groups["c"].Value) / 1024;
            if (youngOnly || ReYoungName.IsMatch(x.Groups["g"].Value))
            {
                n[YB] = b; n[YA] = a; n[YC] = c;
                if (x.Groups["eb"].Success)
                {
                    n[EB] = P(x.Groups["eb"].Value) / 1024; n[EA] = P(x.Groups["ea"].Value) / 1024; n[EC] = P(x.Groups["ec"].Value) / 1024;
                    n[SB] = P(x.Groups["sb"].Value) / 1024; n[SA] = P(x.Groups["sa"].Value) / 1024;
                }
            }
            else { n[OB] = b; n[OA] = a; n[OC] = c; }
        }

        private void AddPhase(Rec p, int k, Match x)
        {
            double v = P(x.Groups["v"].Value);
            if (double.IsNaN(p.N[k])) p.N[k] = v; else p.N[k] += v;
        }

        // 1 行を解析する。統合ログの行 (行頭のデコレーターに時刻・稼働時間がある) なら true
        public bool ParseLine(string line, int lineNo)
        {
            LineTicks = 0;
            if (line.Length == 0 || line[0] != '[') return false;
            Match dm = ReDeco.Match(line);
            if (!dm.Success) return false;
            GroupCollection g = dm.Groups;
            Group gt = g["t"], gms = g["ums"], gns = g["uns"], gup = g["up"];
            if (!(gt.Success || gup.Success || gms.Success || gns.Success)) return false;
            Lines++;
            string tVal = gt.Value, msVal = gms.Value, nsVal = gns.Value, upStr = gup.Value;
            // (timemillis と uptimemillis (timenanos と uptimenanos) の両方がある場合は、すべての値で比べる。スクリプトの Read-GcLine と同じ)
            if (gms.Captures.Count > 1) msVal = JoinCaptures(gms);
            if (gns.Captures.Count > 1) nsVal = JoinCaptures(gns);
            long ticks; double up;
            if (tVal == tsT && upStr == tsUp && msVal == tsMs && nsVal == tsNs) { ticks = tsVal; up = upVal; }
            else
            {
                ticks = 0;
                if (gt.Success)
                {
                    try
                    {
                        int ms = 0;
                        if (tVal.Length > 20) ms = int.Parse(tVal.Substring(20).PadRight(3, '0').Substring(0, 3), Inv);
                        ticks = new DateTime(int.Parse(tVal.Substring(0, 4), Inv), int.Parse(tVal.Substring(5, 2), Inv), int.Parse(tVal.Substring(8, 2), Inv),
                            int.Parse(tVal.Substring(11, 2), Inv), int.Parse(tVal.Substring(14, 2), Inv), int.Parse(tVal.Substring(17, 2), Inv), ms).Ticks;
                    }
                    catch (Exception) { ticks = 0; }
                }
                up = -1;
                if (gms.Success)
                {
                    foreach (Capture cap in gms.Captures)
                    {
                        long lv;
                        if (long.TryParse(cap.Value, NumberStyles.Integer, Inv, out lv))
                        {
                            if (lv >= 100000000000L) { if (ticks <= 0 && lv <= 253402300799999L) ticks = EpochToLocal(EpochTicks + lv * 10000L); }
                            else if (up < 0) up = (double)lv;
                        }
                        else
                        {
                            double v = P(cap.Value);
                            if (v >= 100000000000) { if (ticks <= 0) ticks = EpochToLocal(EpochTicks + (long)Math.Round(v, MidpointRounding.ToEven) * 10000L); }
                            else if (up < 0) up = v;
                        }
                    }
                }
                if (gns.Success)
                {
                    foreach (Capture cap in gns.Captures)
                    {
                        long lv;
                        if (long.TryParse(cap.Value, NumberStyles.Integer, Inv, out lv))
                        {
                            if (lv >= 100000000000000000L) { if (ticks <= 0) ticks = EpochToLocal(EpochTicks + (lv / 100L)); }
                            else if (up < 0) up = lv / 1000000.0;
                        }
                        else
                        {
                            double v = P(cap.Value);
                            if (v >= 1e17) { if (ticks <= 0) ticks = EpochToLocal(EpochTicks + (long)Math.Round(v / 100, MidpointRounding.ToEven)); }
                            else if (up < 0) up = v / 1000000;
                        }
                    }
                }
                if (gup.Success && up < 0) up = P(upStr.Replace(',', '.')) * 1000;
                tsT = tVal; tsMs = msVal; tsNs = nsVal; tsUp = upStr; tsVal = ticks; upVal = up;
                if (ticks > 0) LastTicks = ticks;
                if (up >= 0) LastUptime = up;
            }
            LineTicks = ticks;

            Group gid = g["id"];
            if (!gid.Success)
            {
                string msg = line.Substring(dm.Length).Trim();
                if (msg.Length > 0) ReadInfo(msg, ticks, up, lineNo);
                return true;
            }
            string m = line.Substring(dm.Length).Trim();
            if (m.Length == 0) return true;
            int id = int.Parse(gid.Value, Inv);
            char ch0 = m[0];
            Rec p;
            Match x;
            switch (ch0)
            {
                case 'P':
                    if (m.StartsWith("Pause ", Ord)) { ReadPause(id, m, ticks, up, lineNo); return true; }
                    if (m.StartsWith("Pre Evacuate ", Ord) || m.StartsWith("Post Evacuate ", Ord))
                    {
                        x = RePhase.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            AddPhase(p, m[1] == 'r' ? PPRE : PPOST, x);
                        }
                        return true;
                    }
                    if (m.StartsWith("Phase ", Ord))
                    {
                        x = ReFullPhase.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            int k = FP1 + int.Parse(x.Groups["n"].Value, Inv) - 1;
                            double v = P(x.Groups["ms"].Value);
                            if (double.IsNaN(p.N[k])) p.N[k] = v; else p.N[k] += v;
                        }
                        return true;
                    }
                    if (m.StartsWith("PS", Ord) || m.StartsWith("Par", Ord))
                    {
                        x = ReGen.Match(m);
                        if (x.Success)
                        {
                            if (genKind.Length == 0) SetGenKind(x.Groups["g"].Value, ticks);
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            SetGen(p, x, false);
                        }
                    }
                    return true;
                case 'U':
                    if (m.StartsWith("User=", Ord))
                    {
                        x = ReCpu.Match(m);
                        if (x.Success && pend.TryGetValue(id, out p))
                        {
                            p.N[USER] = P(x.Groups["u"].Value); p.N[SYS] = P(x.Groups["s"].Value); p.N[REAL] = P(x.Groups["r"].Value);
                            if (p.Sum) { WriteRecord(p); pend.Remove(id); }
                        }
                        return true;
                    }
                    if (m.StartsWith("Using ", Ord))
                    {
                        x = ReWorkers.Match(m);
                        if (x.Success) { if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo); p.N[WORK] = P(x.Groups["n"].Value); }
                    }
                    return true;
                case 'E':
                    if (m.StartsWith("Eden regions:", Ord))
                    {
                        x = ReRegion.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            if (p.Reg == null) p.Reg = NewReg();
                            p.Reg[0] = P(x.Groups["b"].Value); p.Reg[1] = P(x.Groups["a"].Value);
                            p.Reg[2] = x.Groups["c"].Success ? P(x.Groups["c"].Value) : double.NaN;
                        }
                        return true;
                    }
                    if (m.StartsWith("Evacuate Collection Set:", Ord))
                    {
                        x = RePhase.Match(m);
                        if (x.Success) { if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo); AddPhase(p, PEVAC, x); }
                        return true;
                    }
                    if (m.StartsWith("Evacuation Failure", Ord))
                    {
                        if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                        p.Flags |= FEvacFail;
                    }
                    return true;
                case 'O':
                    if (m.StartsWith("Old regions:", Ord))
                    {
                        x = ReRegion.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            if (p.Reg == null) p.Reg = NewReg();
                            double b = P(x.Groups["b"].Value), a = P(x.Groups["a"].Value);
                            if (double.IsNaN(p.Reg[6])) { p.Reg[6] = b; p.Reg[7] = a; } else { p.Reg[6] += b; p.Reg[7] += a; }
                        }
                        return true;
                    }
                    if (m.StartsWith("Other:", Ord))
                    {
                        x = RePhase.Match(m);
                        if (x.Success) { if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo); AddPhase(p, POTHER, x); }
                    }
                    return true;
                case 'M':
                    if (m.StartsWith("Metaspace: ", Ord))
                    {
                        x = ReMeta.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            p.N[MB] = P(x.Groups["b"].Value) / 1024;
                            p.N[MA] = P(x.Groups["a"].Value) / 1024;
                            if (x.Groups["bc"].Success) p.N[MC] = P(x.Groups["c"].Value) / 1024;
                        }
                        return true;
                    }
                    if (m.StartsWith("Merge Heap Roots:", Ord))
                    {
                        x = RePhase.Match(m);
                        if (x.Success) { if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo); AddPhase(p, PPRE, x); }
                    }
                    return true;
                case 'S':
                    if (m.StartsWith("Survivor regions:", Ord))
                    {
                        x = ReRegion.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            if (p.Reg == null) p.Reg = NewReg();
                            p.Reg[3] = P(x.Groups["b"].Value); p.Reg[4] = P(x.Groups["a"].Value);
                            p.Reg[5] = x.Groups["c"].Success ? P(x.Groups["c"].Value) : double.NaN;
                        }
                    }
                    return true;
                case 'H':
                    if (m.StartsWith("Humongous regions:", Ord))
                    {
                        x = ReRegion.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            if (p.Reg == null) p.Reg = NewReg();
                            p.Reg[8] = P(x.Groups["b"].Value); p.Reg[9] = P(x.Groups["a"].Value);
                        }
                    }
                    return true;
                case 'A':
                    if (m.StartsWith("Archive regions:", Ord))
                    {
                        x = ReRegion.Match(m);
                        if (x.Success)
                        {
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            if (p.Reg == null) p.Reg = NewReg();
                            double b = P(x.Groups["b"].Value), a = P(x.Groups["a"].Value);
                            if (double.IsNaN(p.Reg[6])) { p.Reg[6] = b; p.Reg[7] = a; } else { p.Reg[6] += b; p.Reg[7] += a; }
                        }
                    }
                    return true;
                case 'C':
                    if (m.StartsWith("Concurrent", Ord)) { ReadConcurrent(id, m, ticks, up, lineNo); return true; }
                    if (m.StartsWith("CMS:", Ord))
                    {
                        x = ReGen.Match(m);
                        if (x.Success)
                        {
                            if (genKind.Length == 0) SetGenKind("CMS", ticks);
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            p.N[OB] = P(x.Groups["b"].Value) / 1024; p.N[OA] = P(x.Groups["a"].Value) / 1024; p.N[OC] = P(x.Groups["c"].Value) / 1024;
                        }
                    }
                    return true;
                case 'G':
                    if (m.StartsWith("Garbage Collection", Ord)) ReadConcurrent(id, m, ticks, up, lineNo);
                    return true;
                case 'T':
                    if (m.StartsWith("To-space exhausted", Ord))
                    {
                        if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                        p.Flags |= FEvacFail;
                        return true;
                    }
                    if (m.StartsWith("Tenured:", Ord))
                    {
                        x = ReGen.Match(m);
                        if (x.Success)
                        {
                            if (genKind.Length == 0) SetGenKind("Tenured", ticks);
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            p.N[OB] = P(x.Groups["b"].Value) / 1024; p.N[OA] = P(x.Groups["a"].Value) / 1024; p.N[OC] = P(x.Groups["c"].Value) / 1024;
                        }
                    }
                    return true;
                case 'D':
                    if (m.StartsWith("DefNew:", Ord))
                    {
                        x = ReGen.Match(m);
                        if (x.Success)
                        {
                            if (genKind.Length == 0) SetGenKind("DefNew", ticks);
                            if (!pend.TryGetValue(id, out p)) p = GetPending(id, ticks, up, lineNo);
                            SetGen(p, x, true);
                        }
                    }
                    return true;
                default:
                    return true;
            }
        }
    }

    // 一覧・GC一覧の行の処理 (Get-TimeSortedRows / Complete-GcJvm の GC一覧の数値列と同じ結果)
    public static class Rows
    {
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        // 行 (先頭要素が DateTime、時刻不明は null) を時刻順に並べ替える。同時刻の行は登録順、または tieIndex の位置の番号 (重複しない long) の順。
        // 時刻不明の行は末尾 (登録順)。想定外の値 (先頭要素が DateTime でも null でもない行) がある場合は null を返す (スクリプトの処理で並べ替える)
        public static object[] TimeSorted(IList list, int tieIndex)
        {
            int n = list.Count;
            object[] items = new object[n];
            for (int i = 0; i < n; i++) { items[i] = Ps.Unwrap(list[i]); }
            if (n < 2) { return items; }
            long[] keys = new long[n];
            int[] order = new int[n];
            for (int i = 0; i < n; i++)
            {
                object[] row = items[i] as object[];
                if (row == null || row.Length == 0) { return null; }
                object t = Ps.Unwrap(row[0]);
                if (t == null) { keys[i] = long.MaxValue; }
                else if (t is DateTime) { keys[i] = ((DateTime)t).Ticks; }
                else { return null; }
                order[i] = i;
            }
            Array.Sort(keys, order);
            int a = 0;
            while (a < n)
            {
                int b = a + 1;
                long k = keys[a];
                while (b < n && keys[b] == k) { b++; }
                if (b - a > 1)
                {
                    if (tieIndex >= 0)
                    {
                        int m = b - a;
                        long[] tie = new long[m];
                        int[] sub = new int[m];
                        for (int x = 0; x < m; x++)
                        {
                            sub[x] = order[a + x];
                            object[] row = (object[])items[sub[x]];
                            object v = tieIndex < row.Length ? Ps.Unwrap(row[tieIndex]) : null;
                            tie[x] = v == null ? 0L : (long)LanguagePrimitives.ConvertTo(v, typeof(long), Inv);
                        }
                        Array.Sort(tie, sub);
                        Array.Copy(sub, 0, order, a, m);
                    }
                    else
                    {
                        Array.Sort(order, a, b - a);
                    }
                }
                a = b;
            }
            object[] sorted = new object[n];
            for (int i = 0; i < n; i++) { sorted[i] = items[order[i]]; }
            return sorted;
        }

        // GC一覧の行に、GC イベントの数値項目 (NaN 以外) を写す (dst[i] 列 ← nums[src[i]]。値のある列は used に記録する)
        public static void CopyGcNums(object[] row, bool[] used, double[] nums, int[] dst, int[] src)
        {
            for (int i = 0; i < dst.Length; i++)
            {
                double v = nums[src[i]];
                if (!double.IsNaN(v)) { row[dst[i]] = v; used[dst[i]] = true; }
            }
        }
    }
}
'@

function Initialize-FastPath {
    # 高速化の処理 (C#) を読み込む。使用できない場合は $false (PowerShell の処理で解析する)
    if ($env:LOGANALYSIS_DISABLE_FAST -eq '1') {
        Write-Verbose 'FastPath: disabled (LOGANALYSIS_DISABLE_FAST=1)'
        return $false
    }
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { $hash = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($script:FastSource)) } finally { $sha.Dispose() }
        $ns = 'LogAnalysisFast_' + [System.BitConverter]::ToString($hash, 0, 6).Replace('-', '')
        if ($null -eq (($ns + '.Sheet') -as [type])) {
            $src = $script:FastSource.Replace('namespace LogAnalysisFast', ('namespace ' + $ns))
            # (コンパイラーの警告はエラーとして扱わない。Windows PowerShell 5.1 は System.Xml の参照を明示する (PowerShell 7 は既定で参照済み))
            if ($PSVersionTable.PSVersion.Major -lt 6) { Add-Type -TypeDefinition $src -Language CSharp -ReferencedAssemblies 'System.Xml' -IgnoreWarnings -ErrorAction Stop }
            else { Add-Type -TypeDefinition $src -Language CSharp -IgnoreWarnings -ErrorAction Stop }
        }
        $script:FastSheet = [type]($ns + '.Sheet')
        $script:FastXml = [type]($ns + '.XmlConverter')
        $script:FastXmlRows = [type]($ns + '.XmlRows')
        $script:FastWordMatcher = [type]($ns + '.WordMatcher')
        $script:FastMwSelector = [type]($ns + '.MwDetailSelector')
        $script:FastRows = [type]($ns + '.Rows')
        $texts = New-Object ($ns + '.Texts')
        $texts.TruncSuffix = $script:TruncSuffix
        $texts.NoValue = $script:FlagNoValue
        $texts.Unknown = $script:MwUnknownText
        $texts.OtherIp = $script:MwOtherIpText
        $texts.XmlFallbackNote = $script:XmlFallbackNote
        $texts.TextName = $script:AccessTextName
        $flagRule = New-Object ($ns + '.FlagRule')
        $flagRule.Zero = $script:ReFlagZero
        $flagRule.NormalWords = [string[]]$script:FlagNormalWords
        $script:FastFlagRule = $flagRule
        $conv = New-Object ($ns + '.XmlConverter')
        $conv.ReXmlTagStart = $script:ReXmlTagStart
        $conv.ReXmlHasClose = $script:ReXmlHasClose
        $conv.ReTs = $script:ReTs
        $conv.ReWs = $script:ReWs
        $conv.ReXmlProlog = $script:ReXmlProlog
        $conv.ReXmlBareAmp = $script:ReXmlBareAmp
        $conv.ReAccessStatusQuick = $script:ReAccessStatusQuick
        $conv.ReAccessStatus = $script:ReAccessStatus
        $conv.ReXmlLeaf = $script:ReXmlLeaf
        $conv.MaxPairs = $script:MaxAccessPairs
        $conv.MaxCellChars = $script:MaxCellChars
        $conv.T = $texts
        $script:FastConv = $conv
        # accesslog / tracelog XML の 1 件の取り出し (解析ループの処理と Write-AccessRecord / Write-TraceXmlRecord と同じ)。ファイルごとに Clone で書き込み先を指定する
        foreach ($isAccessEntry in @($true, $false)) {
            $er = New-Object ($ns + '.XmlEntryReader')
            $er.IsAccess = $isAccessEntry
            $er.Conv = $conv
            if ($isAccessEntry) { $er.Expand = $script:AccessXmlExpand; $er.FlagRegex = $script:ReXmlCaErrorFlg; $er.FlagNeedle = $script:AccessFlagTag }
            else { $er.Expand = $script:TraceXmlExpand; $er.FlagRegex = $script:ReXmlErrorFlag; $er.FlagNeedle = $script:TraceXmlFlagTag }
            $er.ReXmlTagStart = $script:ReXmlTagStart
            $er.ReStackFrame = $script:ReStackFrame
            $er.ReXmlOpen = $script:ReXmlOpen
            $er.ReXmlClose = $script:ReXmlClose
            $er.ReXmlSelfClose = $script:ReXmlSelfClose
            $er.MaxChars = $script:MaxAccessEntryChars
            $er.MaxLines = $script:MaxAccessEntryLines
            $er.AxIndex = $script:AxIndex
            $er.AxNames = $script:AxNames
            $er.AxValues = $script:AxValues
            if ($isAccessEntry) { $script:FastAccessEntry = $er } else { $script:FastTraceEntry = $er }
        }
        $scan = New-Object ($ns + '.AccessLogScanner')
        $scan.ReTaskTs = $script:ReTaskTs
        $scan.ReTs = $script:ReTs
        $scan.ReTaskStatus = $script:ReTaskStatus
        $scan.ReTaskStatusFallback = $script:ReTaskStatusFallback
        $scan.ReHealthPath = $script:ReHealthPath
        $scan.ReIpv4 = $script:ReIpv4
        $scan.HealthWord = $script:TaskHealthWord
        $scan.JmeterWord = $script:MwAccessJmeterWord
        $scan.HealthPath = $script:MwAccessHealthPath
        $scan.MinuteTicks = $script:MinuteTicks
        $scan.HourTicks = $script:HourTicks
        $scan.MaxMwKeys = $script:MaxMwAccessFileKeys
        $scan.IpSampleLines = $script:TaskIpSampleLines
        $scan.T = $texts
        $script:FastScanTemplate = $scan
        # GC ログ (統合ログ) の 1 行ずつの解析 (Read-GcLine の統合ログの部分と同じ)。ファイルごとに Clone で書き込み先を指定する
        $gcp = New-Object ($ns + '.GcUnifiedParser')
        $gcp.NumCount = $script:GcNumCount
        $gcp.ReDeco = $script:ReGcDeco; $gcp.RePauseSum = $script:ReGcPauseSum; $gcp.ReKind = $script:ReGcKind; $gcp.ReParen = $script:ReGcParen
        $gcp.ReSubKind = $script:ReGcSubKind; $gcp.ReConcPauseKind = $script:ReGcConcPauseKind; $gcp.ReRegion = $script:ReGcRegion; $gcp.ReGen = $script:ReGcGen
        $gcp.ReMeta = $script:ReGcMeta; $gcp.ReCpu = $script:ReGcCpu; $gcp.RePhase = $script:ReGcPhase; $gcp.ReWorkers = $script:ReGcWorkers
        $gcp.ReConc = $script:ReGcConc; $gcp.ReConcStart = $script:ReGcConcStart; $gcp.ReConcPhase = $script:ReGcConcPhase; $gcp.ReFullPhase = $script:ReGcFullPhase
        $gcp.ReZgc = $script:ReGcZgc; $gcp.ReUsing = $script:ReGcUsing; $gcp.ReInfo = $script:ReGcInfo; $gcp.ReSafepoint = $script:ReGcSafepoint
        $gcp.ReStopped = $script:ReGcStopped; $gcp.ReSize = $script:ReGcSize; $gcp.ReYoungName = $script:ReGcYoungName
        $gcp.ReLegFlags = $script:ReGcLegFlags; $gcp.ReFlagRegion = $script:ReGcFlagRegion
        $gcp.TypeJvmStart = 'JVM 起動'
        $gcp.TypeJvmStop = 'JVM 停止'
        $gcp.RawHeapExit = 'Heap (JVM の終了時のヒープの状態)'
        $gcp.RegionNoteFormat = 'リージョンサイズ {0} MB'
        $gcp.TruncSuffix = $script:TruncSuffix
        $gcp.GenInfoKey = $script:GcGenInfoKey
        $script:FastGcTemplate = $gcp
        Write-Verbose ('FastPath: enabled ({0})' -f $ns)
        return $true
    }
    catch {
        Write-Host ('      (高速化の処理 (C#) を使用できないため、標準の処理で解析します: {0})' -f $_.Exception.GetBaseException().Message)
        Write-Verbose ('FastPath: fallback ({0})' -f $_.Exception.GetBaseException().Message)
        return $false
    }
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

# 出力カテゴリ (-Section): 省略時は DefaultCli のカテゴリ (-GcLog 指定時は gc も含む)。指定時は選択したカテゴリのみ解析・出力する
$enabledSectionMap = @{}
if ($PSBoundParameters.ContainsKey('Section')) {
    $selSections = Expand-ListArgument $Section
    if ($selSections.Length -eq 0) {
        throw ('-Section には all / {0} のいずれかを 1 つ以上指定してください。' -f ($KnownSections -join ' / '))
    }
    foreach ($sc in $selSections) {
        if ($sc -ne 'all' -and -not $SectionById.ContainsKey($sc)) {
            throw ('-Section には all / {0} のいずれかを指定してください (指定値: {1})' -f ($KnownSections -join ' / '), $sc)
        }
    }
    $allSec = ($selSections -contains 'all')
    foreach ($sec in $OutputSections) {
        $enabledSectionMap[$sec.Id] = ($allSec -or $selSections -contains $sec.Id)
    }
}
else {
    foreach ($sec in $OutputSections) {
        $enabledSectionMap[$sec.Id] = [bool]$sec.DefaultCli
    }
}
if ($PSBoundParameters.ContainsKey('GcLog')) {
    $enabledSectionMap['gc'] = [bool]$GcLog
}
$selectedSectionIds = @($KnownSections | Where-Object { $enabledSectionMap[$_] })
if ($selectedSectionIds.Length -eq 0) {
    throw '出力するカテゴリが 1 つも選択されていません。-Section または -GcLog の指定を確認してください。'
}
$script:optCore = $enabledSectionMap['core']
$script:optGc = $enabledSectionMap['gc']
$script:optTask = $enabledSectionMap['task']
$script:optMwAccess = $enabledSectionMap['mwaccess']
$script:optSql = $enabledSectionMap['sql']
$script:optTrace = $enabledSectionMap['trace']
$script:optAccess = $enabledSectionMap['access']
$sigSections = (@($selectedSectionIds | Sort-Object) -join ',')
$selectedSectionLabels = @($selectedSectionIds | ForEach-Object { $SectionById[$_].Label })
$selectedSectionText = ($selectedSectionLabels -join '、')
if ($selectedSectionIds.Length -eq $KnownSections.Length) {
    $selectedSectionText = ('すべて ({0})' -f $selectedSectionText)
}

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
        if (Test-SameFilePath $outFull $zipFull) {
            throw "入力アーカイブと出力レポートに同じファイルが指定されています: $outFull"
        }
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
$searchWord0 = ''
$reSearchAny = $null
if ($nSearch -eq 1) {
    $searchWord0 = $searchWords[0]
}
elseif ($nSearch -gt 1) {
    $useReSearch = $true
    if (-not $SearchCaseSensitive) {
        foreach ($w in $searchWords) {
            for ($ci = 0; $ci -lt $w.Length; $ci++) {
                $ch = $w[$ci]
                if ([int]$ch -gt 127 -and [char]::ToUpperInvariant($ch) -cne [char]::ToLowerInvariant($ch)) { $useReSearch = $false; break }
            }
            if (-not $useReSearch) { break }
        }
    }
    if ($useReSearch) {
        $sOpts = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant, Compiled'
        if ($SearchCaseSensitive) { $sOpts = [System.Text.RegularExpressions.RegexOptions]'CultureInvariant, Compiled' }
        $escapedWords = New-Object string[] $nSearch
        for ($k = 0; $k -lt $nSearch; $k++) { $escapedWords[$k] = [regex]::Escape($searchWords[$k]) }
        $reSearchAny = New-Object regex(([string]::Join('|', $escapedWords)), $sOpts)
    }
}

if (-not $WorkPath) { $WorkPath = $zipFull + '.work' }
$workDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkPath)

function Assert-SafeCalibrationPath {
    param([string]$CalPath, [string]$ZipPath, [string]$OutPath, [string]$WorkDir)
    if (Test-Path -LiteralPath $CalPath -PathType Container) {
        throw "-CalibrationPath にはフォルダーではなくファイルパスを指定してください: $CalPath"
    }
    $lockFile = $CalPath + '.lock'
    if ((Test-SameFilePath $CalPath $ZipPath) -or (Test-SameFilePath $lockFile $ZipPath)) {
        throw "-CalibrationPath (またはロックファイル) に入力 zip と同じファイルが指定されています: $CalPath"
    }
    if ($OutPath -and ((Test-SameFilePath $CalPath $OutPath) -or (Test-SameFilePath $lockFile $OutPath))) {
        throw "-CalibrationPath (またはロックファイル) に出力レポートと同じファイルが指定されています: $CalPath"
    }
    if ($WorkDir) {
        if ((Test-SameFilePath $CalPath $WorkDir) -or (Test-SameFilePath $lockFile $WorkDir)) {
            throw "-CalibrationPath に作業フォルダーと同じパスが指定されています: $CalPath"
        }
        foreach ($cand in @($CalPath, $lockFile)) {
            $calParent = Split-Path -Parent $cand
            if ($calParent -and (Test-SameFilePath $calParent $WorkDir)) {
                $calName = [System.IO.Path]::GetFileName($cand)
                if ($calName -ieq 'signature.txt' -or $calName -ieq '.loganalysis.lock' -or $calName -imatch '^[0-9]{6,}\.(?:ckpt(?:\.tmp)?|span)$') {
                    throw "-CalibrationPath に作業フォルダー内の管理ファイルと同じパスが指定されています: $CalPath"
                }
            }
        }
    }
}

$calRaw = Get-ListCalibrationPath $PSScriptRoot $CalibrationPath
$calFull = Get-NormalizedFilePath ($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($calRaw))
if (-not $EstimateListTime) {
    Assert-SafeCalibrationPath $calFull $zipFull $outFull $workDir
}

# 再開データの照合からレポートの公開まで、同じ作業フォルダーを排他的に使う。
$workLock = $null
$removeEmptyWorkDir = $false
try {
Write-Host ('[1/4] zip を読み込んでいます: {0}' -f $zipFull)
$zip = [System.IO.Compression.ZipFile]::OpenRead($zipFull)
try {
    $files = New-Object System.Collections.Generic.List[object]          # 解析対象 (エラー・警告・SQL の抽出 + 検索)
    $searchFiles = New-Object System.Collections.Generic.List[object]    # 検索のみ (出力対象外のログ)
    $excludedFiles = New-Object System.Collections.Generic.List[object]  # 調査対象外 (mid 配下の perf フォルダー内)
    $foundServices = New-Object 'System.Collections.Generic.SortedDictionary[string,int]'
    # ECS サービス名の表記 (大文字・小文字だけが違うフォルダー (API / api) は、zip 内で最初に現れた表記にそろえる。
    # サマリー・グラフと同じく、分析・一覧シートでも同じサービスとして集計するため)
    $serviceNames = [System.Collections.Generic.Dictionary[string,string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($entry in $zip.Entries) {
        $logEntry = Get-LogArchiveEntry $entry
        if ($null -eq $logEntry) { continue }
        if ($logEntry.Excluded) {
            $excludedFiles.Add($logEntry)
            continue
        }
        $cont = $logEntry.Container
        $svc = $logEntry.Service
        $kind = $logEntry.Kind
        if ($svc -cne '-') {
            $svcName = $null
            if ($serviceNames.TryGetValue($svc, [ref]$svcName)) { $svc = $svcName } else { $serviceNames.Add($svc, $svc) }
        }

        $analyze = $false
        if ($kind -ne 'OT') {
            $foundServices[$svc.ToLowerInvariant()] = 1
            $analyze = ($allContainers -or $selContainers -contains $cont) -and ($allServices -or $selServices -contains $svc.ToLowerInvariant())
        }
        if (-not $analyze -and -not $searchAll) { continue }

        # 時刻のみのログ用の基準日: ファイル名の日付 → zip エントリの更新日
        $baseDate = $entry.LastWriteTime.DateTime.Date
        $baseFromFileName = $false
        $dm = $ReFileDate.Match($logEntry.Name)
        if ($dm.Success) {
            try { $baseDate = [datetime]::new([int]$dm.Groups['y'].Value, [int]$dm.Groups['m'].Value, [int]$dm.Groups['d'].Value); $baseFromFileName = $true } catch { }
        }

        # タスク負荷分散・MW アクセスログ集計・各種カテゴリの対象判定 (未選択のカテゴリは解析も省略する)
        $isMwAccessFile = ($kind -eq 'MW' -and $logEntry.Name.StartsWith($TaskAccessPrefix, [StringComparison]::OrdinalIgnoreCase))
        $isTraceFile = (-not $isMwAccessFile -and $logEntry.Name.IndexOf($TraceFileWord, $TraceCmp) -ge 0)
        $isAccessFile = ($kind -eq 'AP' -and $logEntry.Name.IndexOf($AccessFileWord, $TraceCmp) -ge 0)
        $taskSrc = ''; $taskKey = ''; $taskIp = ''
        if ($analyze -and $isMwAccessFile -and ($script:optTask -or $script:optMwAccess)) {
            $taskKey = $logEntry.Task
            if ($taskKey -eq '-') { $taskKey = '(mid 直下)' }
            if ($script:optTask) { $taskSrc = 'ACCESS' }
        }
        elseif ($analyze -and $isTraceFile -and ($script:optTask -or $script:optTrace)) {
            $taskIp = Get-TaskIpFromName $logEntry.Name
            if ($script:optTask) {
                $taskSrc = 'TRACE'
                if ($kind -eq 'MW' -and $logEntry.Task -ne '-') { $taskKey = $logEntry.Task }
                elseif ($taskIp.Length -gt 0) { $taskKey = $taskIp }
                else { $taskKey = '(IP なし) ' + (Get-FormatKey '' $logEntry.Name).Substring(1) }
            }
        }
        $fNeedEvents = ($analyze -and $script:optCore -and -not $isMwAccessFile)
        $fNeedSql = ($analyze -and $script:optSql -and -not $isMwAccessFile)
        $fTrace = ($analyze -and $script:optTrace -and $isTraceFile)
        $fTraceXml = ($fTrace -and $kind -eq 'AP')
        $fAccess = ($analyze -and $script:optAccess -and $isAccessFile)
        $fGc = ($analyze -and $script:optGc -and $logEntry.Gc)
        $fMwAccess = ($analyze -and $script:optMwAccess -and $isMwAccessFile)
        $fNeedRead = ($fNeedEvents -or $fNeedSql -or $fGc -or $fTrace -or $fAccess -or ($taskSrc.Length -gt 0) -or $fMwAccess -or $hasSearch)

        $fileObj = [pscustomobject]@{
            Entry = $entry; ZipPath = $logEntry.ZipPath; Container = $cont; Service = $svc; Kind = $kind; Task = $logEntry.Task
            RelPath = $logEntry.RelPath; Size = $logEntry.Size; BaseDate = $baseDate; BaseFromFileName = $baseFromFileName
            Analyze = $analyze; NeedRead = $fNeedRead; NeedEvents = $fNeedEvents; NeedSql = $fNeedSql
            FormatKey = (Get-FormatKey $kind $logEntry.Name); Format = '-'; FormatBy = '-'; CkName = ''
            Lines = 0; First = $null; Last = $null; Err = 0; Warn = 0; Sql = 0; Hits = 0; Note = ''; Seq = 0
            WinOut = [long]0             # 対象期間の外として集計から除いた件数
            SpanFirst = [long]0; SpanLast = [long]0    # タイムスタンプの最初・最後 (Ticks。0 = なし)。対象期間 (ログの終了日の 0:00 ～ 終了時刻) の決定に使う
            RawErr = 0                    # MW エラーの 1 行マージ前の行数
            # tracelog 抽出の対象か (出力対象のログのうち、ファイル名に tracelog を含むもの)
            Trace = $fTrace; TraceHits = 0
            # tracelog XML 一覧の対象か (出力対象のアプリケーションログのうち、ファイル名に tracelog を含むもの)
            TraceXml = $fTraceXml; TraceXmlRows = 0; TraceXmlFlagErr = 0
            # accesslog 一覧の対象か (出力対象のアプリケーションログのうち、ファイル名に accesslog を含むもの)
            Access = $fAccess; AccessRows = 0; AccessFlagErr = 0
            HttpKnown = 0; Http4xx = 0; Http5xx = 0
            # GC ログの解析の対象か (出力対象のミドルウェアログのうち、ファイル名が gc.log で始まるもの)
            Gc = $fGc; GcEvents = 0
            # タスク負荷分散・MW アクセスログ集計
            TaskSrc = $taskSrc; TaskKey = $taskKey; TaskIp = $taskIp; TaskLoad = $null; TaskCounts = $null; TaskReq = $null
            MwAccess = $fMwAccess; MwAccessCounts = [long[]]@(0L, 0L, 0L)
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
    for ($i = 0; $i -lt $allFiles.Length; $i++) {
        $allFiles[$i].CkName = ('{0:D6}.ckpt' -f ($i + 1))
        $allFiles[$i].Seq = $i + 1
    }

    # 出力対象の コンテナ / サービス (表示順)
    $containerSeen = @{}
    $fileCounts = @{}
    $traceList = New-Object System.Collections.Generic.List[object]
    $traceXmlList = New-Object System.Collections.Generic.List[object]
    $accessList = New-Object System.Collections.Generic.List[object]
    $gcList = New-Object System.Collections.Generic.List[object]
    $taskAccessList = New-Object System.Collections.Generic.List[object]
    $taskTraceList = New-Object System.Collections.Generic.List[object]
    $mwAccessList = New-Object System.Collections.Generic.List[object]
    foreach ($f in $files) {
        $containerSeen[$f.Container] = $true
        $fcKey = $f.Container + '|' + $f.Service
        $fileCounts[$fcKey] = [int]$fileCounts[$fcKey] + 1
        if ($f.Trace) { $traceList.Add($f) }
        if ($f.TraceXml) { $traceXmlList.Add($f) }
        if ($f.Access) { $accessList.Add($f) }
        if ($f.Gc) { $gcList.Add($f) }
        if ($f.TaskSrc -eq 'ACCESS') { $taskAccessList.Add($f) }
        elseif ($f.TaskSrc -eq 'TRACE') { $taskTraceList.Add($f) }
        if ($f.MwAccess) { $mwAccessList.Add($f) }
    }
    $scopeContainers = @($KnownContainers | Where-Object { $containerSeen.ContainsKey($_) })
    $scopeServices = @($files | ForEach-Object { $_.Service } | Sort-Object -Unique)
    $traceFiles = $traceList.ToArray()
    $traceXmlFiles = $traceXmlList.ToArray()
    $accessFiles = $accessList.ToArray()
    $gcFiles = $gcList.ToArray()
    $taskAccessFiles = $taskAccessList.ToArray()
    $taskTraceFiles = $taskTraceList.ToArray()
    $mwAccessFiles = $mwAccessList.ToArray()

    # -EstimateListTime: 一覧の推定行数と、出力上限ごとの処理時間の目安を表示して終了する (GUI と同じ推定。LogArchive.ps1 を参照)
    if ($EstimateListTime) {
        $cal = Read-ListCalibration $calFull
        Write-Host '===== 一覧の出力上限ごとの処理時間の目安 ====='
        Write-Host '  (対象ファイル (tracelog / accesslog) の読み込み・解析と一覧の出力にかかる時間。その他のログ・カテゴリの処理時間は含みません)'
        $estTargets = @(
            @{ On = $script:optTrace; Kind = 'trace'; Files = $traceXmlFiles; Mode = $TraceXmlMode; Sheet = $TraceXmlSheetName; Param = '-MaxTraceXmlRows'; Cur = $MaxTraceXmlRows },
            @{ On = $script:optAccess; Kind = 'access'; Files = $accessFiles; Mode = $AccessXmlMode; Sheet = $AccessSheetName; Param = '-MaxAccessRows'; Cur = $MaxAccessRows }
        )
        foreach ($et in $estTargets) {
            if (-not $et.On) { continue }
            $entries = @($et.Files | ForEach-Object { $_.Entry })
            $stats = Get-ListSampleStats $entries -FlagTag $ListFlagTags[$et.Kind]
            $cands = @($ListLimitCandidates)
            if ($cands -notcontains $et.Cur) { $cands = @(@($cands) + $et.Cur | Sort-Object { if ($_ -eq 0) { [long]::MaxValue } else { $_ } } -Descending) }
            $est = Get-ListTimeEstimate $et.Kind $et.Mode $stats.Rows $cal $cands $stats.FlagRows
            $basis = Format-ListRowBasis $stats
            Write-Host ''
            Write-Host ('{0} ({1} ファイル / {2:N0} バイト / 形式 {3}): 候補 約 {4:N0} 行のうち一覧に出力 (フラグが 0 以外) 約 {6:N0} 行 ({5})' -f $et.Sheet, $stats.Files, $stats.Bytes, $et.Mode, $stats.Rows, $basis.Label, $stats.FlagRows)
            Write-Host ('  行数の根拠: {0}' -f $basis.Detail)
            Write-Host ('  時間の根拠: {0}' -f $est.Basis)
            foreach ($it in $est.Items) {
                $mark = ' '
                if ($it.Limit -eq $et.Cur) { $mark = '*' }
                Write-Host ('  {0} {1,-9} {2}' -f $mark, ('{0} {1}' -f $et.Param, $it.Limit), $it.Text)
            }
        }
        Write-Host ''
        Write-Host '  * = 今回の指定 (0 = 全件)。候補行数は簡易カウントであり、本解析の最終出力行数とは異なり得ます。'
        return
    }

    # 高速化の処理 (C#) を読み込む (使用できない場合は PowerShell の処理で解析する。結果は同じ)
    $script:Fast = Initialize-FastPath
    # 複数の検索語を正規表現にできない場合 ($reSearchAny がない場合) は、どの語も含まない行で Write-HitRecord を呼ばないよう、
    # 同じ IndexOf の判定 (C#) を先に行う (一致した行の記録・一致した文字列は Write-HitRecord が決めるため、結果は同じ)
    if ($nSearch -gt 1 -and $null -eq $reSearchAny -and $script:Fast) {
        $reSearchAny = $script:FastWordMatcher::new([string[]]$searchWords, $searchCmp)
    }

    # 出力ファイル名 (自動): LogReport_<ECSサービス名>_<コンテナ名>_<実行日時>.xlsx
    $autoReportName = $null -eq $outFull
    if ($autoReportName) {
        $outFull = Join-Path $outDir ('LogReport_{0}_{1}_{2}.xlsx' -f (Get-FileNamePart $scopeServices), (Get-FileNamePart $scopeContainers), $startedAt.ToString('yyyyMMdd_HHmmss'))
        if (Test-SameFilePath $outFull $zipFull) {
            throw "入力アーカイブと出力レポートに同じファイルが指定されています: $outFull"
        }
    }
    Assert-SafeCalibrationPath $calFull $zipFull $outFull $workDir
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }

    # ----- 作業フォルダー (再開用) -----
    # 解析結果に影響する条件 (および zip の内容ハッシュ) が前回と同じ場合のみ、前回の途中結果を引き継ぐ
    $zipInfo = New-Object System.IO.FileInfo($zipFull)
    $zipSha256 = ''
    $shaFs = [System.IO.FileStream]::new($zipFull, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read, 1048576)
    try {
        $shaAlg = [System.Security.Cryptography.SHA256]::Create()
        try { $zipSha256 = [System.BitConverter]::ToString($shaAlg.ComputeHash($shaFs)).Replace('-', '').ToLowerInvariant() }
        finally { $shaAlg.Dispose() }
    }
    finally { $shaFs.Dispose() }
    $sigContainers = 'all'
    if (-not $allContainers) { $sigContainers = (@($selContainers | Sort-Object -Unique) -join ',') }
    $sigServices = 'all'
    if (-not $allServices) { $sigServices = (@($selServices | Sort-Object -Unique) -join ',') }
    $sigTraceXml = $(if ($script:optTrace) { $TraceXmlMode } else { '-' })
    $sigAccessXml = $(if ($script:optAccess) { $AccessXmlMode } else { '-' })
    $signature = [string]::Join("`n", @(
            $CkptMagic, $zipFull.ToLowerInvariant(), [string]$zipInfo.Length, [string]$zipInfo.LastWriteTimeUtc.Ticks,
            $encoding.WebName, ('container=' + $sigContainers), ('service=' + $sigServices),
            ('search=' + [string]::Join([string][char]1, $searchWords)),
            ('caseSensitive=' + [bool]$SearchCaseSensitive), ('searchAll=' + $searchAll),
            ('traceXmlMode=' + $sigTraceXml), ('accessXmlMode=' + $sigAccessXml), ('sections=' + $sigSections),
            ('zipSha256=' + $zipSha256)
        ))
    [void][IO.Directory]::CreateDirectory($workDir)
    $lockPath = Join-Path $workDir '.loganalysis.lock'
    try {
        $workLock = [IO.FileStream]::new($lockPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write,
            [IO.FileShare]::None, 1, [IO.FileOptions]::DeleteOnClose)
    }
    catch [IO.IOException] {
        throw "作業フォルダーを確保できません: $workDir。同じフォルダーで別の解析が実行中か、ロックファイルが既に存在します。$($_.Exception.GetBaseException().Message)"
    }
    $sigFile = Join-Path $workDir 'signature.txt'
    $prevSig = $null
    if ([IO.File]::Exists($sigFile)) {
        $prevSig = [IO.File]::ReadAllText($sigFile, $script:Utf8NoBom)
        if ($prevSig -cnotmatch '^LGCK[0-9]+\r?\n[^\r\n]+\r?\n[0-9]+\r?\n[0-9]+\r?\n[^\r\n]+\r?\ncontainer=') {
            throw "作業フォルダーに別用途の signature.txt があります。別の -WorkPath を指定してください: $workDir"
        }
    }
    $checkpoints = @([IO.DirectoryInfo]::new($workDir).GetFiles() | Where-Object { $_.Name -imatch '^[0-9]{6,}\.(?:ckpt(?:\.tmp)?|span)$' })
    if ($checkpoints.Count -gt 0 -and $null -eq $prevSig) {
        throw "識別情報のないチェックポイントと名前が重複します。別の -WorkPath を指定してください: $workDir"
    }
    $resumable = -not $Restart -and $prevSig -ceq $signature
    if (-not $resumable -and $checkpoints.Count -gt 0) { Write-Host '      解析条件の変更または -Restart の指定により、最初から解析します。' }
    foreach ($ck in $checkpoints) {
        if (-not $resumable -or $ck.Name.EndsWith('.tmp', [StringComparison]::OrdinalIgnoreCase)) { $ck.Delete() }
    }
    if (-not $resumable) {
        $sigTmp = Join-Path $workDir ([IO.Path]::GetRandomFileName())
        try {
            [IO.File]::WriteAllText($sigTmp, $signature, $script:Utf8NoBom)
            Move-CompletedFile $sigTmp $sigFile
        }
        finally { [IO.File]::Delete($sigTmp) }
    }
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
    foreach ($f in $allFiles) {
        if (-not $f.Analyze -or $f.NeedRead) { $totalBytes += [long]$f.Size }
    }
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
    $txSb = New-Object System.Text.StringBuilder         # tracelog XML: 読み込み中の 1 件 (タイムスタンプ行 + 継続行)
    # タスク負荷分散・MW アクセスログ集計: 解析中のファイルの分ごとの件数・行に出現する IP アドレス・(区分×時間×IP×ステータス) 集約
    $tpMin = New-Object 'System.Collections.Generic.Dictionary[long,int[]]'
    $tpIps = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $tpLineIps = New-Object 'System.Collections.Generic.HashSet[string]'
    $mwAgg = New-Object 'System.Collections.Generic.Dictionary[string,long[]]' ([System.StringComparer]::Ordinal)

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

        # 選択された出力カテゴリに関係しないファイルは読み込み・解析を省略する
        if ($f.Analyze -and -not $f.NeedRead) {
            $f.Note = '選択対象外のカテゴリのため解析スキップ'
            Write-Host ($label + '  … 対象外カテゴリ (スキップ)')
            continue
        }

        # ----- 前回の実行で解析済みのファイルは読み飛ばす -----
        if (Test-Path -LiteralPath $ckFinal) {
            $hd = Read-CheckpointHeader $ckFinal
            $span = Read-CheckpointSpan $ckFinal
            if ($null -ne $hd -and $null -ne $span -and $hd.ZipPath -ceq $f.ZipPath -and $hd.Size -eq $f.Size -and $hd.Analyze -eq $f.Analyze) {
                $f.SpanFirst = $span[0]; $f.SpanLast = $span[1]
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
        $stream = $null
        $reader = $null
        $readError = $null
        $script:Ckpt = $null
        $script:CkErr = 0; $script:CkWarn = 0; $script:CkSql = 0; $script:CkHit = 0; $script:CkTrace = 0; $script:CkTraceXml = 0; $script:CkAccess = 0; $script:CkGc = 0
        $needEvents = $f.NeedEvents
        $needSql = $f.NeedSql
        $isTrace = $f.Trace
        $isTraceXml = $f.TraceXml
        $isAp = ($f.Kind -eq 'AP')
        $isAccess = $f.Access
        $isGc = $f.Gc
        if ($isGc) { Reset-GcParser }
        $gcFast = $null
        # タスク負荷分散・MW アクセスログ集計: access_log / tracelog
        $isTaskAccess = ($f.TaskSrc -eq 'ACCESS')
        $isTaskTrace = ($f.TaskSrc -eq 'TRACE')
        $isMwAccess = $f.MwAccess
        $isAccessLogLoop = ($isTaskAccess -or $isMwAccess)
        $isSearchOnly = (-not $f.Analyze) -or (-not $needEvents -and -not $needSql -and -not $isGc -and -not $isTrace -and -not $isTaskTrace -and -not $isTraceXml -and -not $isAccess -and -not $isAccessLogLoop)
        $tpPrevTsLen = 0
        $tpPrevMinKey = [long]-1
        $tpPrevMinArr = $null
        $tpZones = [System.Collections.Generic.List[string]]::new(); $tpUnparsed = 0; $tpNoStatus = 0; $tpSampled = 0; $tpPrevTs = ''; $tpPrevTicks = [long]0; $tpReq = 0; $mwReq = 0
        if ($isTaskAccess -or $isTaskTrace) { $tpMin.Clear(); $tpIps.Clear() }
        if ($isMwAccess) { $mwAgg.Clear() }
        $baseDate = $f.BaseDate
        Reset-TimeOnlyState
        if (-not $f.BaseFromFileName) {
            $script:TodTrack = $false
            $timeOnlyRollCount = Get-TimeOnlyRolloverCount $f $isAccessLogLoop $isSearchOnly $encoding
            Reset-TimeOnlyState
            if ($timeOnlyRollCount -gt 0) {
                try { $baseDate = $baseDate.AddDays(-$timeOnlyRollCount) } catch [System.ArgumentOutOfRangeException] { }
            }
        }
        # access_log の 1 行ごとの集計: 高速化の処理 (C#) を使用する場合は、下の access_log 専用の処理と同じ集計を C# で行う
        $accScan = $null
        if ($isAccessLogLoop -and $script:Fast) { $accScan = $script:FastScanTemplate.Clone($isTaskAccess, $isMwAccess, $baseDate) }
        # accesslog / tracelog XML の 1 件の取り出し: 高速化の処理 (C#) を使用する場合は、下の accesslog / tracelog XML の処理と同じ取り出し・記録を C# で行う
        $axEntry = $null
        $txEntry = $null
        $lineNo = 0
        $chars = [long]0
        $lastTime = $null
        $lastTicks = [long]0
        $firstTicks = [long]::MaxValue
        $maxTicks = [long]0
        $script:GcAnchorTicks = [long]0
        $parsedTime = [datetime]::MinValue
        $prevTs23 = ''; $prevTime23 = [datetime]::MinValue
        $prevTs19 = ''; $prevTime19 = [datetime]::MinValue
        $matchEmpty = [System.Text.RegularExpressions.Match]::Empty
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
            }
            catch [IO.InvalidDataException], [IO.IOException] {
                $readError = $_.Exception.GetBaseException()
            }

            if ($null -eq $readError) {
                if ($isSearchOnly) {
                    # ----- 検索のみのファイル -----
                    $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' ''
                    while ($true) {
                        try { $line = $reader.ReadLine() }
                        catch [IO.InvalidDataException], [IO.IOException], [Text.DecoderFallbackException] {
                            $readError = $_.Exception.GetBaseException()
                            break
                        }
                        if ($null -eq $line) { break }
                        $lineNo++
                        $len = $line.Length
                        $chars += $len + 1
                        $time = $null
                        if ($len -ge 19 -and $line[4] -eq '-' -and $line[7] -eq '-') {
                            if ($len -ge 23 -and ($line[19] -eq '.' -or $line[19] -eq ',')) {
                                $tsStr = $line.Substring(0, 23)
                                if ($tsStr -ceq $prevTs23) { $time = $prevTime23 }
                                elseif ([datetime]::TryParseExact($tsStr, $fixedTimeFormats, $script:Inv, $DtStyleNone, [ref]$parsedTime)) {
                                    $prevTs23 = $tsStr; $prevTime23 = $parsedTime; $time = $parsedTime
                                }
                            }
                            elseif ($len -eq 19 -or ($line[19] -ne '.' -and $line[19] -ne ',')) {
                                $tsStr = $line.Substring(0, 19)
                                if ($tsStr -ceq $prevTs19) { $time = $prevTime19 }
                                elseif ([datetime]::TryParseExact($tsStr, $fixedTimeFormats19, $script:Inv, $DtStyleNone, [ref]$parsedTime)) {
                                    $prevTs19 = $tsStr; $prevTime19 = $parsedTime; $time = $parsedTime
                                }
                            }
                        }
                        if ($null -eq $time -and $len -ge 8) {
                            $ch0 = $line[0]
                            $m = $matchEmpty
                            if ($ch0 -eq '{') {
                                $jt = $ReJsonTs.Match($line)
                                if ($jt.Success) { $m = $ReTs.Match($jt.Groups['v'].Value) }
                            }
                            elseif ($ch0 -ne '<' -and -not ([int]$ch0 -ge 97 -and [int]$ch0 -le 122)) {
                                $m = $ReTs.Match($line)
                            }
                            if ($m.Success) { $time = Get-MatchTime $m $baseDate }
                        }
                        if ($null -ne $time) {
                            $lastTicks = $time.Ticks
                            if ($lastTicks -lt $firstTicks) { $firstTicks = $lastTicks }
                            if ($lastTicks -gt $maxTicks) { $maxTicks = $lastTicks }
                        }
                        if ($nSearch -eq 1) {
                            if ($line.IndexOf($searchWord0, $searchCmp) -ge 0) { Write-HitRecord $line $lineNo $lastTicks }
                        }
                        elseif ($null -eq $reSearchAny -or $reSearchAny.IsMatch($line)) {
                            Write-HitRecord $line $lineNo $lastTicks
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
                    if ($isAccessLogLoop -or (-not $needEvents -and -not $needSql)) {
                        # access_log 専用ループ、またはエラー・警告・SQL を解析しない場合は汎用ログ形式のサンプリング判定を省く
                        $fmt = $FmtGeneric; $fmtBy = 'none'; $fmtRegex = $null; $fmtName = ''
                        $sampleCount = 0
                    }
                    else {
                        # 先頭行を読み込み、ログ形式を決定する (同名ファイルで判定済みの場合はその形式を適用)
                        $sample.Clear()
                        try {
                            while ($sample.Count -lt $FormatSampleLines -and $null -ne ($line = $reader.ReadLine())) { $sample.Add($line) }
                        }
                        catch [IO.InvalidDataException], [IO.IOException], [Text.DecoderFallbackException] {
                            $readError = $_.Exception.GetBaseException()
                        }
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
                        $sampleCount = $sample.Count
                    }
                    $script:Ckpt = Open-CheckpointWriter $ckTmp $f $fmt.Id $fmtBy
                    if ($script:Fast) {
                        if ($isAccess) { $axEntry = $script:FastAccessEntry.Clone($script:Ckpt) }
                        if ($isTraceXml) { $txEntry = $script:FastTraceEntry.Clone($script:Ckpt) }
                        if ($isGc -and $null -ne $script:FastGcTemplate) { $gcFast = $script:FastGcTemplate.Clone($script:Ckpt) }
                    }

                    $pActive = $false
                    $pTime = $baseDate; $pLevel = ''; $pClass = $null; $pLineNo = 0; $pLogger = $null; $pThread = $null; $pRest = ''; $pMax = 0
                    $aActive = $false
                    $aTicks = [long]0; $aLineNo = 0; $aLines = 0; $aDepth = 0; $aSeenTag = $false
                    $txActive = $false
                    $txTicks = [long]0; $txLineNo = 0; $txLines = 0; $txDepth = 0; $txSeenTag = $false
                    $si = 0

                    while ($true) {
                        if ($si -lt $sampleCount) {
                            $line = $sample[$si]
                            $si++
                        }
                        else {
                            if ($null -ne $readError) { break }
                            try { $line = $reader.ReadLine() }
                            catch [IO.InvalidDataException], [IO.IOException], [Text.DecoderFallbackException] {
                                $readError = $_.Exception.GetBaseException()
                                break
                            }
                            if ($null -eq $line) { break }
                        }
                        $lineNo++
                        $len = $line.Length
                        $chars += $len + 1

                        # GC ログ (gc.log*): GC の停止・並行サイクル・JVM の設定を解析する (エラー・警告の解析とは別に行う)
                        if ($isGc) {
                            # (統合ログの行は C# で解析する。JDK 8 以前の形式の行と、C# を使用できない場合は Read-GcLine)
                            if ($null -ne $gcFast -and $gcFast.ParseLine($line, $lineNo)) { $script:GcLineUnified = $true; $script:GcLineTicks = $gcFast.LineTicks }
                            else { Read-GcLine $line $lineNo }
                            if ($script:GcLineUnified -and $null -eq $fmtRegex -and -not $pActive -and -not $isTrace -and -not $isTaskTrace -and (-not ($needEvents -or $needSql) -or -not $ReGcLevelWord.IsMatch($line))) {
                                if ($script:GcLineTicks -gt 0 -and $script:GcLineTicks -ne $lastTicks) {
                                    $lastTicks = $script:GcLineTicks
                                    $lastTime = [datetime]::new($lastTicks)
                                    if ($lastTicks -lt $firstTicks) { $firstTicks = $lastTicks }
                                    if ($lastTicks -gt $maxTicks) { $maxTicks = $lastTicks }
                                }
                                if ($hasSearch) {
                                    if ($nSearch -eq 1) { if ($line.IndexOf($searchWord0, $searchCmp) -ge 0) { Write-HitRecord $line $lineNo $lastTicks } }
                                    elseif ($null -eq $reSearchAny -or $reSearchAny.IsMatch($line)) { Write-HitRecord $line $lineNo $lastTicks }
                                }
                                if (($lineNo % 200000) -eq 0) {
                                    $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                                    if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                                    Write-Progress @progress
                                }
                                continue
                            }
                        }

                        # access_log (タスク負荷分散・MW アクセス集計): [日/月/年:時:分:秒 タイムゾーン] の時刻を持つ 1 行を 1 リクエストとして集計する
                        # (ログレベルのない形式のため、エラー・警告・SQL の解析は行わない。文字列検索は行う)
                        if ($isAccessLogLoop) {
                            if ($null -ne $accScan) {
                                $accScan.Process($line)
                                if ($hasSearch) {
                                    $lastTicks = $accScan.LastTicks
                                    if ($nSearch -eq 1) { if ($line.IndexOf($searchWord0, $searchCmp) -ge 0) { Write-HitRecord $line $lineNo $lastTicks } }
                                    elseif ($null -eq $reSearchAny -or $reSearchAny.IsMatch($line)) { Write-HitRecord $line $lineNo $lastTicks }
                                }
                                if (($lineNo % 200000) -eq 0) {
                                    $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                                    if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                                    Write-Progress @progress
                                }
                                continue
                            }
                            $lb = $line.IndexOf([char]'[')
                            $tpMatched = $false
                            if ($lb -ge 0 -and $tpPrevTsLen -gt 0 -and ($lb + $tpPrevTsLen) -le $len -and [string]::CompareOrdinal($line, $lb, $tpPrevTs, 0, $tpPrevTsLen) -eq 0) {
                                # 同じ秒の行が続くため、直前の時刻文字列と一致する場合は正規表現と変換を省く
                                $tpMatched = ($tpPrevTicks -gt 0)
                            }
                            else {
                                $tpM = $null
                                if ($lb -ge 0) { $tpM = $ReTaskTs.Match($line, $lb) }
                                if ($null -eq $tpM -or -not $tpM.Success) { $tpM = $ReTs.Match($line) }    # 行頭の日時 (2026-11-28 10:00:00 など) で始まる書式
                                if ($tpM.Success) {
                                    if ($tpM.Value -cne $tpPrevTs) {
                                        $tpPrevTs = $tpM.Value
                                        $tpPrevTsLen = 0
                                        if ($tpPrevTs.Length -gt 0 -and $tpPrevTs[0] -eq '[') { $tpPrevTsLen = $tpPrevTs.Length }
                                        $tpPrevTicks = [long]0
                                        $tpT = Get-MatchTime $tpM $baseDate
                                        if ($null -ne $tpT) { $tpPrevTicks = $tpT.Ticks }
                                        if ($tpPrevTicks -gt 0 -and $tpM.Groups['z'].Success) {
                                            $zv = $tpM.Groups['z'].Value
                                            if ($zv.Length -gt 0 -and $tpZones.Count -lt 16 -and -not $tpZones.Contains($zv)) { $tpZones.Add($zv) }
                                        }
                                    }
                                    $tpMatched = ($tpPrevTicks -gt 0)
                                }
                            }
                            if ($tpMatched) {
                                $lastTicks = $tpPrevTicks
                                if ($lastTicks -lt $firstTicks) { $firstTicks = $lastTicks }
                                if ($lastTicks -gt $maxTicks) { $maxTicks = $lastTicks }
                                $tpCnt = $null
                                if ($isTaskAccess) {
                                    $tpKey = $lastTicks - ($lastTicks % $MinuteTicks)
                                    if ($tpKey -eq $tpPrevMinKey) {
                                        $tpCnt = $tpPrevMinArr
                                    }
                                    else {
                                        if (-not $tpMin.TryGetValue($tpKey, [ref]$tpCnt)) { $tpCnt = New-Object int[] 4; $tpMin.Add($tpKey, $tpCnt) }
                                        $tpPrevMinKey = $tpKey; $tpPrevMinArr = $tpCnt
                                    }
                                }
                                $mwIp = $MwUnknownText
                                if ($isMwAccess -and $lb -gt 0) {
                                    $sp0 = $line.IndexOf([char]' ')
                                    if ($sp0 -gt 0 -and $sp0 -lt $lb) {
                                        $tok = $line.Substring(0, $sp0).TrimEnd([char]',')
                                        if ($tok.Length -gt 0 -and $tok -ne '-' -and ($tok.IndexOf([char]'.') -ge 0 -or $tok.IndexOf([char]':') -ge 0)) { $mwIp = $tok }
                                    }
                                    elseif ($lb -gt 1) {
                                        $tok = $line.Substring(0, $lb).Trim().TrimEnd([char]',')
                                        if ($tok.Length -gt 0 -and $tok -ne '-' -and ($tok.IndexOf([char]'.') -ge 0 -or $tok.IndexOf([char]':') -ge 0)) { $mwIp = $tok }
                                    }
                                }
                                $mwStatus = $MwUnknownText
                                $tpStatusParsed = $false
                                $qPos = $line.IndexOf([char]'"')
                                $reqEnd = -1
                                $tailPos = 0
                                if ($qPos -ge 0) {
                                    $tpS = $ReTaskStatus.Match($line, $qPos)
                                    if ($tpS.Success) {
                                        $mwStatus = $tpS.Groups['st'].Value
                                        $tpStatusParsed = $true
                                        $tailPos = $tpS.Index + $tpS.Length
                                        $reqEnd = $line.IndexOf([char]'"', $qPos + 1)
                                    }
                                    else {
                                        $reqEnd = $line.IndexOf([char]'"', $qPos + 1)
                                        if ($reqEnd -gt $qPos) {
                                            $fbS = $ReTaskStatusFallback.Match($line, $reqEnd + 1)
                                            if ($fbS.Success) {
                                                $mwStatus = $fbS.Groups['st'].Value
                                                $tpStatusParsed = $true
                                                $tailPos = $fbS.Index + $fbS.Length
                                            }
                                            else { $tailPos = $reqEnd + 1 }
                                        }
                                    }
                                }
                                $isElbHealth = ($line.IndexOf($TaskHealthWord, $TraceCmp) -ge 0)
                                $isHealth = $isElbHealth
                                $isJmeter = $false
                                if (-not $isHealth) {
                                    $uaStart = $tailPos
                                    if ($uaStart -ge $len) { $uaStart = 0 }
                                    # (JMeter のリクエストは、/healthcheck へのリクエストでもヘルスチェックとはみなさない。タスク負荷分散・MW アクセス集計で共通)
                                    if ($line.IndexOf($MwAccessJmeterWord, $uaStart, $TraceCmp) -ge 0 -or $line.IndexOf('JMeter', $uaStart, $TraceCmp) -ge 0) {
                                        $isJmeter = $true
                                    }
                                    elseif ($qPos -ge 0 -and $reqEnd -gt $qPos) {
                                        $reqSpan = $reqEnd - $qPos
                                        if ($line.IndexOf($MwAccessHealthPath, $qPos, $reqSpan, $TraceCmp) -ge 0) {
                                            $hmPath = $ReHealthPath.Match($line, $qPos)
                                            if ($hmPath.Success -and $hmPath.Index -lt $reqEnd) { $isHealth = $true }
                                        }
                                    }
                                }
                                if ($isTaskAccess) {
                                    if ($isHealth) {
                                        $tpCnt[3]++
                                    }
                                    else {
                                        $tpCnt[0]++
                                        $tpReq++
                                        if ($tpStatusParsed) {
                                            $tpSt = $mwStatus[0]
                                            if ($tpSt -eq '5') { $tpCnt[2]++ } elseif ($tpSt -eq '4') { $tpCnt[1]++ }
                                        }
                                        else { $tpNoStatus++ }
                                    }
                                }
                                if ($isMwAccess) {
                                    $mwReq++
                                    if ($isHealth) { $mwCat = 1 }
                                    elseif ($isJmeter) { $mwCat = 0 }
                                    else { $mwCat = 2 }
                                    $elbAdd = if ($isElbHealth) { 1L } else { 0L }
                                    $mwHour = $lastTicks - ($lastTicks % $HourTicks)
                                    # [int] への変換は四捨五入する。余りを引いてから割ると、30 秒以降が次の分にならない
                                    $mwDelta = $lastTicks - $mwHour
                                    $mwMinIdx = [int](($mwDelta - ($mwDelta % $MinuteTicks)) / $MinuteTicks)
                                    $mwKey = ([string]$mwCat) + "`n" + $mwHour + "`n" + $mwIp + "`n" + $mwStatus
                                    $mwOther = ([string]$mwCat) + "`n" + $mwHour + "`n" + $MwOtherIpText + "`n" + $mwStatus
                                    Update-MwAccessFileAgg $mwAgg $mwKey $mwOther $MaxMwAccessFileKeys $lastTicks $mwMinIdx $elbAdd
                                }
                                if ($isTaskAccess -and $tpSampled -lt $TaskIpSampleLines) {
                                    # 行に出現する IP アドレス (書式に %A (ローカル IP) を含む場合は、タスクの IP アドレスがすべての行に出現する)
                                    $tpSampled++
                                    $tpLineIps.Clear()
                                    $tpIp = $ReIpv4.Match($line)
                                    while ($tpIp.Success) {
                                        if ($tpLineIps.Add($tpIp.Value)) {
                                            $tpIc = 0
                                            if ($tpIps.TryGetValue($tpIp.Value, [ref]$tpIc)) { $tpIps[$tpIp.Value] = $tpIc + 1 }
                                            elseif ($tpIps.Count -lt 256) { $tpIps.Add($tpIp.Value, 1) }
                                        }
                                        $tpIp = $tpIp.NextMatch()
                                    }
                                }
                            }
                            elseif ($len -gt 0 -and $line.Trim().Length -gt 0) { $tpUnparsed++ }
                            if ($hasSearch) {
                                if ($nSearch -eq 1) { if ($line.IndexOf($searchWord0, $searchCmp) -ge 0) { Write-HitRecord $line $lineNo $lastTicks } }
                                elseif ($null -eq $reSearchAny -or $reSearchAny.IsMatch($line)) { Write-HitRecord $line $lineNo $lastTicks }
                            }
                            if (($lineNo % 200000) -eq 0) {
                                $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                                if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                                Write-Progress @progress
                            }
                            continue
                        }

                        $m = $null
                        if ($null -ne $fmtRegex) { $m = $fmtRegex.Match($line) }
                        $knownHeader = $null -ne $m -and $m.Success
                        if (-not $knownHeader) {
                            if ($len -lt 8) {
                                $m = $matchEmpty
                            }
                            else {
                                $ch0 = $line[0]
                                if ($ch0 -eq '{') {
                                    $jt = $ReJsonTs.Match($line)
                                    if ($jt.Success) { $m = $ReTs.Match($jt.Groups['v'].Value) } else { $m = $matchEmpty }
                                }
                                elseif ($ch0 -eq '<' -or ([int]$ch0 -ge 97 -and [int]$ch0 -le 122)) {
                                    $m = $matchEmpty
                                }
                                else {
                                    $m = $ReTs.Match($line)
                                }
                            }
                        }
                        $lineTime = $null
                        if ($m.Success) {
                            # 通常の固定幅ヘッダーは .NET で直接変換し、大量の INFO 行ごとのグループ参照と同一時刻の再変換を省く。
                            if ($len -ge 19 -and $line[4] -eq '-' -and $line[7] -eq '-') {
                                if ($len -ge 23 -and ($line[19] -eq '.' -or $line[19] -eq ',')) {
                                    $tsStr = $line.Substring(0, 23)
                                    if ($tsStr -ceq $prevTs23) { $lineTime = $prevTime23 }
                                    elseif ([datetime]::TryParseExact($tsStr, $fixedTimeFormats, $script:Inv, $DtStyleNone, [ref]$parsedTime)) {
                                        $prevTs23 = $tsStr; $prevTime23 = $parsedTime; $lineTime = $parsedTime
                                    }
                                }
                                elseif ($len -eq 19 -or ($line[19] -ne '.' -and $line[19] -ne ',')) {
                                    $tsStr = $line.Substring(0, 19)
                                    if ($tsStr -ceq $prevTs19) { $lineTime = $prevTime19 }
                                    elseif ([datetime]::TryParseExact($tsStr, $fixedTimeFormats19, $script:Inv, $DtStyleNone, [ref]$parsedTime)) {
                                        $prevTs19 = $tsStr; $prevTime19 = $parsedTime; $lineTime = $parsedTime
                                    }
                                }
                            }
                            if ($null -eq $lineTime) { $lineTime = Get-MatchTime $m $baseDate }
                            if ($null -ne $lineTime) {
                                $lastTime = $lineTime; $lastTicks = $lineTime.Ticks
                                if ($lastTicks -lt $firstTicks) { $firstTicks = $lastTicks }
                                if ($lastTicks -gt $maxTicks) { $maxTicks = $lastTicks }
                                # tracelog (タスク負荷分散): タイムスタンプ付きの行を分ごとに数える (抽出条件に一致する行がない場合の計数の基準)
                                if ($isTaskTrace) {
                                    $tpKey = $lastTicks - ($lastTicks % $MinuteTicks)
                                    if ($tpKey -eq $tpPrevMinKey) {
                                        $tpCnt = $tpPrevMinArr
                                    }
                                    else {
                                        $tpCnt = $null
                                        if (-not $tpMin.TryGetValue($tpKey, [ref]$tpCnt)) { $tpCnt = New-Object int[] 1; $tpMin.Add($tpKey, $tpCnt) }
                                        $tpPrevMinKey = $tpKey; $tpPrevMinArr = $tpCnt
                                    }
                                    $tpCnt[0]++
                                }
                            }
                        }
                        if ($hasSearch) {
                            if ($nSearch -eq 1) { if ($line.IndexOf($searchWord0, $searchCmp) -ge 0) { Write-HitRecord $line $lineNo $lastTicks } }
                            elseif ($null -eq $reSearchAny -or $reSearchAny.IsMatch($line)) { Write-HitRecord $line $lineNo $lastTicks }
                        }

                        # tracelog: ApiAuthInterceptor を含み、かつ RequestHeaders / 入力情報 を含む行を抽出する (タスク負荷分散でも使用)
                        if (($isTrace -or $isTaskTrace) -and $line.IndexOf($TraceRequired, $TraceCmp) -ge 0) {
                            Write-TraceRecord $line $lineNo $lastTicks $isTrace
                        }

                        # tracelog (アプリケーションログ): XML (CA Dump!! の <CA><InfraHeader>... 等) を読み込み記録する
                        if ($null -ne $txEntry) { $txEntry.Feed($line, $m.Success, $lineNo, $lastTicks) }
                        elseif ($isTraceXml) {
                            $txStart = $false
                            if ($m.Success) {
                                if ($txActive) {
                                    Write-TraceXmlRecord ($txSb.ToString()) $txLineNo $txTicks
                                    $txActive = $false
                                }
                                if ($line.IndexOf([char]'<') -ge 0 -and $ReXmlTagStart.IsMatch($line)) {
                                    $txStart = $true
                                }
                            }
                            elseif (-not $txActive -and $line.IndexOf([char]'<') -ge 0 -and -not $ReStackFrame.IsMatch($line) -and $ReXmlTagStart.IsMatch($line)) {
                                $txStart = $true
                            }
                            if ($txStart) {
                                $txActive = $true
                                $txTicks = $lastTicks
                                $txLineNo = $lineNo; $txLines = 0; $txDepth = 0; $txSeenTag = $false
                                [void]$txSb.Clear()
                            }
                            if ($txActive) {
                                if ($txLines -gt 0) { [void]$txSb.Append("`n") }
                                [void]$txSb.Append($line)
                                $txLines++
                                if ($line.IndexOf([char]'<') -ge 0) {
                                    $xo = $ReXmlOpen.Matches($line).Count
                                    $xc = $ReXmlClose.Matches($line).Count
                                    if (($xo + $xc) -gt 0 -or $ReXmlSelfClose.IsMatch($line)) {
                                        $txSeenTag = $true
                                        $txDepth += $xo - $xc
                                    }
                                }
                                if (($txSeenTag -and $txDepth -le 0) -or $txSb.Length -gt $MaxAccessEntryChars -or $txLines -ge $MaxAccessEntryLines) {
                                    Write-TraceXmlRecord ($txSb.ToString()) $txLineNo $txTicks
                                    $txActive = $false
                                }
                            }
                        }

                        # accesslog: タイムスタンプ行から XML の終わりまでを 1 件として読み込み、XML の内容を記録する
                        if ($null -ne $axEntry) { $axEntry.Feed($line, $m.Success, $lineNo, $lastTicks) }
                        elseif ($isAccess) {
                            $aStart = $false
                            if ($m.Success) {
                                if ($aActive) { Write-AccessRecord ($aSb.ToString()) $aLineNo $aTicks }
                                $aStart = $true
                            }
                            elseif (-not $aActive -and $ReXmlTagStart.IsMatch($line)) {
                                $aStart = $true
                            }
                            if ($aStart) {
                                $aActive = $true
                                $aTicks = $lastTicks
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
                                    Write-AccessRecord ($aSb.ToString()) $aLineNo $aTicks
                                    $aActive = $false
                                }
                            }
                        }

                        if (-not $needEvents -and -not $needSql) {
                            if (($lineNo % 200000) -eq 0) {
                                $progress['Status'] = ('{0}/{1}  {2}  ({3:N0} 行)' -f $fileNo, $nAll, $f.ZipPath, $lineNo)
                                if (-not $isGz) { $progress['PercentComplete'] = [int][Math]::Min(100, [Math]::Floor((($doneBytes + [Math]::Min($chars, [long]$f.Size)) * 100) / $totalBytes)) }
                                Write-Progress @progress
                            }
                            continue
                        }

                        if ($len -lt 8) {
                            if ($pActive -and $pCont.Count -lt $pMax) { $pCont.Add($line) }
                            continue
                        }

                        # ----- 判定済みのログ形式 -----
                        if ($knownHeader) {
                            if ($pActive) {
                                Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont ($lineNo - 1) $pThread
                                $pActive = $false
                            }
                            $g = $m.Groups
                            $lv = $g['lv'].Value
                            $cls = $null
                            if ($needEvents) {
                                $cls = $LevelClass[$lv]
                                # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                                if ($isAp -and $cls -ne 'ERROR' -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) { $cls = 'ERROR' }
                            }
                            if ($null -ne $cls) {
                                $pActive = $true; $pMax = $MaxContLinesEvent
                                if ($cls -eq 'WARN') { $pMax = [int]::MaxValue }
                            }
                            elseif ($needSql -and $ReSqlHint.IsMatch($line)) {
                                $pActive = $true; $pMax = $MaxContLinesSql
                            }
                            if ($pActive) {
                                $pTime = $lineTime
                                if ($null -eq $pTime) { $pTime = $baseDate }
                                $pLevel = $lv.ToUpperInvariant(); $pClass = $cls; $pLineNo = $lineNo
                                $pLogger = $g['lg'].Value.Trim()
                                $pThread = $g['th'].Value.Trim()
                                $pRest = $g['msg'].Value
                                $pCont.Clear()
                            }
                            continue
                        }

                        # ----- 汎用: JSON 形式 (1 行 1 エントリ) -----
                        # 判定済みの形式に一致しない行も、ここ以降の汎用処理で解釈を試みる
                        if ($line[0] -eq '{') {
                            $jm = $ReJsonLevel.Match($line)
                            if ($jm.Success) {
                                if ($pActive) {
                                    Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont ($lineNo - 1) $pThread
                                    $pActive = $false
                                }
                                $lv = $jm.Groups['lv'].Value.ToUpperInvariant()
                                $cls = $null
                                if ($needEvents) {
                                    $cls = $LevelClass[$lv]
                                    # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                                    if ($isAp -and $cls -ne 'ERROR') {
                                        $kwHit = ($line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0)
                                        if (-not $kwHit -and $line.IndexOf('\u', $OrdinalCmp) -ge 0) {
                                            # 日本語が \uXXXX 形式でエスケープされている場合
                                            $kwHit = ((ConvertFrom-JsonEscaped $line).IndexOf($ApErrorText, $OrdinalCmp) -ge 0)
                                        }
                                        if ($kwHit) { $cls = 'ERROR' }
                                    }
                                }
                                $sqlHint = ($needSql -and $ReSqlHint.IsMatch($line))
                                if ($null -ne $cls -or $sqlHint) {
                                    $time = $lineTime
                                    if ($null -eq $time) { $time = $baseDate }
                                    $jmsg = ''
                                    $x = $ReJsonMsg.Match($line)
                                    if ($x.Success) { $jmsg = ConvertFrom-JsonEscaped $x.Groups['v'].Value }
                                    $jlogger = ''
                                    $x = $ReJsonLogger.Match($line)
                                    if ($x.Success) { $jlogger = $x.Groups['v'].Value }
                                    $jthread = ''
                                    $x = $ReJsonThread.Match($line)
                                    if ($x.Success) { $jthread = $x.Groups['v'].Value }
                                    if ($null -ne $cls) {
                                        $jstack = ''
                                        $x = $ReJsonStack.Match($line)
                                        if ($x.Success) { $jstack = (ConvertFrom-JsonEscaped $x.Groups['v'].Value).Replace("`r", '') }
                                        if ($cls -eq 'WARN') {
                                            # 警告は message の全文 (改行を含む) を本文にする。前後の空白・空行はテキスト形式と同じく除く
                                            $jhead = $jmsg.Replace("`r`n", "`n").Replace("`r", "`n").Trim()
                                        }
                                        else {
                                            $jlines = $jmsg.Replace("`r", '').Split("`n")
                                            $jhead = $jlines[0].Trim()
                                            if ($jlines.Length -gt 1) {
                                                $jrest = [string]::Join("`n", $jlines, 1, $jlines.Length - 1)
                                                if ($jstack.Length -gt 0) { $jstack = $jrest + "`n" + $jstack } else { $jstack = $jrest }
                                            }
                                        }
                                        Write-EventRecord $time $lv $cls $lineNo $jlogger $jhead $jstack $lineNo $jthread ''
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
                        if ($m.Success -and $line[0] -ne '{') {
                            # ヘッダー行: 直前のエントリを確定する
                            if ($pActive) {
                                Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont ($lineNo - 1) $pThread
                                $pActive = $false
                            }
                            $start = $m.Length
                            $lv = $null
                            $cls = $null
                            if ($needEvents) {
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
                                if ($null -ne $lv) { $cls = $LevelClass[$lv] }
                                # アプリケーションログ: 「例外が発生しました」を含む行は、レベルにかかわらずエラーとする
                                if ($isAp -and $cls -ne 'ERROR' -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) { $cls = 'ERROR' }
                            }

                            if ($null -ne $cls) {
                                $pActive = $true; $pMax = $MaxContLinesEvent
                                if ($cls -eq 'WARN') { $pMax = [int]::MaxValue }
                            }
                            elseif ($needSql -and $ReSqlHint.IsMatch($line)) {
                                $pActive = $true; $pMax = $MaxContLinesSql
                            }
                            if ($pActive) {
                                $pTime = $lineTime
                                if ($null -eq $pTime) { $pTime = $baseDate }
                                $pLevel = $lv; $pClass = $cls; $pLineNo = $lineNo; $pLogger = $null; $pThread = $null
                                $pRest = $line.Substring($start)
                                $pCont.Clear()
                            }
                        }
                        else {
                            # 継続行 (スタックトレース、複数行 SQL など)
                            if ($needEvents -and $isAp -and -not ($pActive -and $pClass -eq 'ERROR') -and $line.IndexOf($ApErrorText, $OrdinalCmp) -ge 0) {
                                # アプリケーションログ: 継続行に「例外が発生しました」を含む場合もエラーとする
                                if ($pActive) {
                                    # 警告 / SQL 抽出のみのエントリの継続行: そのエントリをエラーに変更する
                                    # (警告の本文として行数の上限なしに集めていた場合は、エラーの保持行数に戻す。この行は必ず残す)
                                    if ($pMax -eq [int]::MaxValue) { $pMax = [Math]::Max($MaxContLinesEvent, $pCont.Count + 1) }
                                    $pClass = 'ERROR'
                                    if ($pCont.Count -lt $pMax) { $pCont.Add($line) }
                                }
                                else {
                                    # 集計対象外のレベル (INFO など) のエントリの継続行: この行を先頭とするエラーとして扱う
                                    $pActive = $true; $pMax = $MaxContLinesEvent
                                    $pTime = $lastTime
                                    if ($null -eq $pTime) { $pTime = $baseDate }
                                    $pLevel = ''; $pClass = 'ERROR'; $pLineNo = $lineNo; $pLogger = $null; $pThread = $null; $pRest = $line
                                    $pCont.Clear()
                                }
                            }
                            elseif ($needSql -and $line.StartsWith('Hibernate:', [System.StringComparison]::Ordinal)) {
                                if ($pActive) {
                                    Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont ($lineNo - 1) $pThread
                                }
                                $pActive = $true; $pMax = $MaxContLinesSql
                                $pTime = $lastTime
                                if ($null -eq $pTime) { $pTime = $baseDate }
                                $pLevel = ''; $pClass = $null; $pLineNo = $lineNo; $pLogger = $null; $pThread = $null; $pRest = $line
                                $pCont.Clear()
                            }
                            elseif ($pActive) {
                                if ($pClass -eq 'WARN' -and $pMax -eq [int]::MaxValue -and $ReStackCont.IsMatch($line)) {
                                    $pMax = $pCont.Count + $MaxContLinesEvent
                                }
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
                    if ($null -ne $accScan) {
                        $lastTicks = $accScan.LastTicks; $firstTicks = $accScan.FirstTicks; $maxTicks = $accScan.MaxTicks
                        $tpZones = $accScan.Zones; $tpUnparsed = $accScan.Unparsed; $tpNoStatus = $accScan.NoStatus; $tpSampled = $accScan.Sampled
                        $tpReq = $accScan.Req; $mwReq = $accScan.MwReq
                    }
                    if ($pActive) {
                        Complete-TextEntry $pTime $pLevel $pClass $pLineNo $pLogger $pRest $pCont $lineNo $pThread
                    }
                    if ($aActive) {
                        Write-AccessRecord ($aSb.ToString()) $aLineNo $aTicks
                    }
                    if ($null -ne $axEntry) { $axEntry.Flush(); $script:CkAccess += $axEntry.Written }
                    if ($txActive) {
                        Write-TraceXmlRecord ($txSb.ToString()) $txLineNo $txTicks
                    }
                    if ($null -ne $txEntry) { $txEntry.Flush(); $script:CkTraceXml += $txEntry.Written }
                    if ($isGc) { Complete-GcFile $f $gcFast }
                    if ($lineNo -gt 0 -and $maxTicks -eq 0 -and -not ($isGc -and ($script:GcNeedAnchor -or $script:CkGc -gt 0))) { $note = 'タイムスタンプ付きの行なし (解析対象外の形式)' }
                    if ($isAccessLogLoop) {
                        if ($lineNo -gt 0 -and $maxTicks -eq 0) {
                            $accTarget = $(if ($isTaskAccess -and $isMwAccess) { 'タスク負荷分散・MWアクセス集計' } elseif ($isMwAccess) { 'MWアクセス集計' } else { 'タスク負荷分散' })
                            $note = ('access_log の時刻 ([日/月/年:時:分:秒 …]) を認識できる行なし ({0}の対象外)' -f $accTarget)
                        }
                        elseif ($tpUnparsed -gt 0) { $note = ('access_log の時刻を認識できない行: {0:N0} 行 (リクエスト数に含めていません)' -f $tpUnparsed) }
                    }
                }
            }
            if ($null -ne $readError) {
                # 入力を読めた範囲は集計する。解析処理とチェックポイント出力の例外は呼び出し元へ返す。
                $note = '読み込みエラー: ' + $readError.Message
                Write-Warning ('{0} の解析中にエラーが発生しました: {1}' -f $f.ZipPath, $readError.Message)
                if ($null -eq $script:Ckpt) { $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' '' }
            }

            # タスク負荷分散・MW アクセスログ集計
            if ($isTaskAccess -or $isTaskTrace) {
                if ($null -eq $script:Ckpt) { $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' '' }
                if ($null -ne $accScan) { Write-TaskLoadRecord $isTaskAccess $accScan.TpMin $accScan.TpIps $tpZones $tpUnparsed $tpNoStatus $tpSampled }
                else { Write-TaskLoadRecord $isTaskAccess $tpMin $tpIps $tpZones $tpUnparsed $tpNoStatus $tpSampled }
            }
            if ($isMwAccess) {
                if ($null -eq $script:Ckpt) { $script:Ckpt = Open-CheckpointWriter $ckTmp $f '' '' }
                if ($null -ne $accScan) { Write-MwAccessRecord $accScan.MwAgg } else { Write-MwAccessRecord $mwAgg }
            }

            # 終端レコード
            if ($firstTicks -eq [long]::MaxValue) { $firstTicks = [long]0 }
            $script:Ckpt.Write([byte]9)
            $script:Ckpt.Write([int]$lineNo)
            $script:Ckpt.Write([long]$firstTicks)
            $script:Ckpt.Write([long]$maxTicks)
            $script:Ckpt.Write([string]$note)
        }
        finally {
            if ($null -ne $reader) { $reader.Dispose() }
            elseif ($null -ne $stream) { $stream.Dispose() }
            if ($null -ne $script:Ckpt) {
                $script:Ckpt.Dispose()
                $script:Ckpt = $null
            }
        }
        # 最後まで書き出せたファイルのみ「解析済み」として確定する (タイムスタンプの範囲を先に保存する。範囲のない再開用ファイルは再解析する)
        # 稼働時間だけの GC ログは、最後の行の時刻 = zip エントリの更新日時 (時刻の基準) を最終時刻に含める
        $spanLast = $maxTicks
        if ($script:GcAnchorTicks -gt $spanLast) { $spanLast = $script:GcAnchorTicks }
        $spanFirst = $firstTicks
        if ($spanFirst -le 0) { $spanFirst = $spanLast }
        $f.SpanFirst = $spanFirst; $f.SpanLast = $spanLast
        Write-CheckpointSpan $ckFinal $spanFirst $spanLast
        Move-CompletedFile $ckTmp $ckFinal

        $doneBytes += [long]$f.Size
        $runBytes += [long]$f.Size
        $resultText = ('{0:N0} 行' -f $lineNo)
        if ($needEvents) { $resultText += (' / エラー {0:N0} / 警告 {1:N0}' -f $script:CkErr, $script:CkWarn) }
        if ($needSql) { $resultText += (' / SQL {0:N0}' -f $script:CkSql) }
        if ($isTrace) { $resultText += (' / tracelog 抽出 {0:N0}' -f $script:CkTrace) }
        if ($isTraceXml -and $script:CkTraceXml -gt 0) { $resultText += (' / tracelog XML {0:N0}' -f $script:CkTraceXml) }
        if ($isAccess) { $resultText += (' / accesslog {0:N0}' -f $script:CkAccess) }
        if ($isTaskAccess) { $resultText += (' / access_log リクエスト {0:N0}' -f $tpReq) }
        elseif ($isMwAccess) { $resultText += (' / access_log {0:N0}' -f $mwReq) }
        if ($isGc) { $resultText += (' / GC {0:N0}' -f $script:CkGc) }
        if ($hasSearch) { $resultText += (' / 検索一致 {0:N0}' -f $script:CkHit) }
        $resultText += (' ({0:N1} 秒)' -f $fileWatch.Elapsed.TotalSeconds)
        # 一覧の処理時間の実測: tracelog / accesslog のファイルの読み込み・解析時間 (このファイルの全処理) を一覧の行数で割って使う
        if ($isTraceXml) { $script:CalTraceParse += $fileWatch.ElapsedTicks; $script:CalTraceParseN += $script:CkTraceXml }
        elseif ($isAccess) { $script:CalAccessParse += $fileWatch.ElapsedTicks; $script:CalAccessParseN += $script:CkAccess }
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
# tracelog_XML一覧 / accesslog一覧: 0 (既定値) は全件。Excel の行数の上限 ($ListExcelMaxRows) を超える分は出力しない
$script:MaxTraceXmlRows = $MaxTraceXmlRows
$traceXmlLimitText = '上限 -MaxTraceXmlRows'
if ($MaxTraceXmlRows -le 0) { $script:MaxTraceXmlRows = $ListExcelMaxRows; $traceXmlLimitText = ('Excel の行数の上限 {0:N0} 行' -f $ListExcelMaxRows) }
$script:MaxAccessRows = $MaxAccessRows
$accessLimitText = '上限 -MaxAccessRows'
if ($MaxAccessRows -le 0) { $script:MaxAccessRows = $ListExcelMaxRows; $accessLimitText = ('Excel の行数の上限 {0:N0} 行' -f $ListExcelMaxRows) }
$script:MaxMwAccessRows = $MaxMwAccessRows
$script:Groups = New-Object 'System.Collections.Generic.Dictionary[string,object]'
$script:SeriesMap = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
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
$script:SearchIdxCache = @{}       # 一致した文字列の番号 ("0,1" など) → @(番号の配列, 表示名)
$script:TraceIdxCache = @{}        # (tracelog 抽出の抽出区分)
$script:SearchCounts = New-Object int[] ([Math]::Max(1, $nSearch))
$script:SearchTotal = 0
$script:TraceRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:TraceCounts = New-Object int[] ($TraceKeywords.Length)
$script:TraceTotal = 0
$script:TraceXmlRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:TraceXmlColIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
$script:TraceXmlColNames = New-Object System.Collections.Generic.List[string]
$script:TraceXmlColWidth = New-Object System.Collections.Generic.List[int]
$script:TraceXmlTotal = 0
$script:TraceXmlFlagErr = 0
$script:TraceXmlHasOver = $false
$script:TraceXmlHasNote = $false
$script:TraceXmlFlagHours = New-Object 'System.Collections.Generic.Dictionary[long,object]'     # 1 時間ごと (0 = 時刻不明) → [ErrorFlag の値] = 件数 (全件)
$script:TraceXmlFlagValues = New-Object 'System.Collections.Generic.Dictionary[string,long]' ([System.StringComparer]::Ordinal)
$script:AccessRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:AccessColIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
$script:AccessColNames = New-Object System.Collections.Generic.List[string]     # XML の項目名 (シートの列。出現順)
$script:AccessColWidth = New-Object System.Collections.Generic.List[int]        # 列幅の目安
$script:AccessTotal = 0
$script:AccessFlagErr = 0
$script:AccessHasOver = $false
$script:AccessHasNote = $false
$script:AccessFlagHours = New-Object 'System.Collections.Generic.Dictionary[long,object]'       # 1 時間ごと (0 = 時刻不明) → [CA_ERRORFLG の値] = 件数 (全件)
$script:AccessFlagValues = New-Object 'System.Collections.Generic.Dictionary[string,long]' ([System.StringComparer]::Ordinal)
# MW アクセスログ集計 (access_log: JMeter / ヘルスチェック / 通常リクエスト)
$script:MwAccessAgg = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
$script:MwAccessCatTotals = [long[]]@(0L, 0L, 0L)
$script:MwCatSummary = $null       # 区分別の統計 (Get-MwAccessCategorySummary。集計の後に 1 回だけ求める)
$script:MwAccessTotal = [long]0
# MW エラーの 1 行マージ: マージ前の行の分析・一覧と、ファイルごとのマージの状態
$script:RawGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]'
$script:RawDetails = New-Object 'System.Collections.Generic.List[object[]]'
$script:RawErrTotal = 0
$script:MgOpen = New-Object 'System.Collections.Generic.Dictionary[string,object]'
$script:MgRunStart = -1
$script:MgLastEnd = -1
# GC ログ: JVM ごとの集計 (Complete-GcJvm で確定する) と GC一覧の行
$script:MaxGcRows = $MaxGcRows
$script:GcJvms = New-Object System.Collections.Generic.List[object]
$script:GcJvmMap = @{}
$script:GcCur = $null
$script:GcEventTotal = 0
$script:GcListTotal = 0
$script:GcListRows = New-Object 'System.Collections.Generic.List[object[]]'
$script:GcListUsed = New-Object bool[] $GcListWidth
$script:GcListSeq = [long]0
$script:GcFileFirst = -1
$script:GcFileSpFirst = -1
# タスク負荷分散: 集計元・コンテナ・サービス・タスクごとの分ごとの件数 (Get-TaskLoad)
$script:TaskLoads = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)

# ----- 対象期間: ログの終了日の 0:00 ～ 終了時刻 -----
#   終了時刻 = 読み込んだ出力対象のログ (検索のみのファイルは除く) のタイムスタンプの最大値 (各ファイルの最終時刻の最大)。
#   グラフと同じく、すべての分析・一覧シートとサマリーの件数は、この期間の記録だけを集計する (時刻不明の記録は残す)
$script:WinOn = $false
$script:WinStart = [long]0
$script:WinEnd = [long]0
$script:WinOut = @{}
$winEndFile = $null
foreach ($f in $files) {
    if ($f.Analyze -and $f.NeedRead -and $f.SpanLast -gt $script:WinEnd) { $script:WinEnd = $f.SpanLast; $winEndFile = $f }
}
# 対象期間の開始時刻: 既定は終了日の 0:00。-AnalysisStart、または画面のダイアログ (-StartTimeSelector) で変更できる (終了時刻は変更できない)
$script:WinStartCustom = $false
$script:WinStartPhrase = 'ログの終了日の 0:00'
$winStartText = ''
$winDefaultStart = [long]0
$winEarliest = [long]0
foreach ($f in $files) {
    if ($f.Analyze -and $f.NeedRead -and $f.SpanFirst -gt 0 -and ($winEarliest -eq 0 -or $f.SpanFirst -lt $winEarliest)) { $winEarliest = $f.SpanFirst }
}
if ($script:WinEnd -gt 0) {
    $script:WinOn = $true
    $winDefaultStart = ([datetime]::new($script:WinEnd)).Date.Ticks
    $script:WinStart = $winDefaultStart
    $winChosen = $null
    $winStartSource = ''
    if ($PSBoundParameters.ContainsKey('AnalysisStart')) {
        $winChosen = $AnalysisStart
        $winStartSource = 'パラメーター -AnalysisStart'
    }
    elseif ($null -ne $StartTimeSelector) {
        $winEarliestDt = $null
        if ($winEarliest -gt 0) { $winEarliestDt = [datetime]::new($winEarliest) }
        $winAnswer = @(& $StartTimeSelector ([datetime]::new($winDefaultStart)) ([datetime]::new($script:WinEnd)) $winEarliestDt) | Where-Object { $null -ne $_ } | Select-Object -Last 1
        if ($null -eq $winAnswer) { throw '解析を中止しました (対象期間の開始時刻の確認で中止されました)。' }
        $winChosen = [datetime]$winAnswer
        $winStartSource = '画面で指定'
    }
    if ($null -ne $winChosen) {
        $winChosenTicks = $winChosen.Ticks - ($winChosen.Ticks % $MinuteTicks)     # 開始時刻は分単位に切り捨てる
        if ($winChosenTicks -ge $script:WinEnd) {
            throw ('対象期間の開始時刻 ({0}) は、終了時刻 ({1}) より前の時刻を指定してください。終了時刻は読み込んだ出力対象のログのタイムスタンプの最大値で、変更できません。' -f ([datetime]::new($winChosenTicks)).ToString('yyyy/MM/dd HH:mm'), ([datetime]::new($script:WinEnd)).ToString('yyyy/MM/dd HH:mm:ss'))
        }
        if ($winChosenTicks -ne $winDefaultStart) {
            $script:WinStartCustom = $true
            $script:WinStart = $winChosenTicks
            $script:WinStartPhrase = ('指定した開始時刻 ({0})' -f ([datetime]::new($winChosenTicks)).ToString('yyyy/MM/dd HH:mm'))
            $winStartText = ('開始時刻 = 指定 ({0}。既定のログの終了日の 0:00 = {1} から変更)' -f $winStartSource, ([datetime]::new($winDefaultStart)).ToString('yyyy/MM/dd HH:mm'))
        }
    }
    if (-not $script:WinStartCustom) { $winStartText = '開始時刻 = ログの終了日の 0:00 (既定)' }
}
elseif ($PSBoundParameters.ContainsKey('AnalysisStart')) {
    Write-Warning '-AnalysisStart は使用しません。時刻を特定できるログがないため、期間で絞り込んでいません。'
}

Write-Host '[3/4] 解析結果を集計しています'
$fileNo = 0
foreach ($f in $allFiles) {
    $fileNo++
    if ($f.Analyze -and -not $f.NeedRead) { continue }
    if (($fileNo % 10) -eq 1) {
        Write-Progress -Activity '集計中' -Status ('{0}/{1}  {2}' -f $fileNo, $nAll, $f.ZipPath) -PercentComplete ([int](($fileNo - 1) * 100 / $nAll))
    }
    Read-Checkpoint $f (Join-Path $workDir $f.CkName)
}
# 最後の JVM の GC イベントを確定する
if ($null -ne $script:GcCur -and -not $script:GcCur.Done) { Complete-GcJvm $script:GcCur }
Write-Progress -Activity '集計中' -Completed
$partialFiles = @($allFiles | Where-Object { $_.Note.StartsWith('読み込みエラー:', [StringComparison]::Ordinal) })
if ($partialFiles.Length -gt 0) {
    Write-Warning ('読み込みエラーが {0:N0} ファイルあります。件数は途中までの値です。「対象ファイル」の備考を確認してください。' -f $partialFiles.Length)
}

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
$readFileCount = 0
foreach ($f in $files) {
    $totalLines += [long]$f.Lines
    if ($f.NeedRead) { $readFileCount++ }
    if ($null -ne $f.First -and ($null -eq $periodFirst -or $f.First -lt $periodFirst)) { $periodFirst = $f.First }
    if ($null -ne $f.Last -and ($null -eq $periodLast -or $f.Last -gt $periodLast)) { $periodLast = $f.Last }
}
# 出力対象のファイル数と、そのうち読み込んだファイル数・行数 (選択したカテゴリの対象外で読み込みを省略したファイル (処理区分「スキップ」) は行数 0)
$skipFileCount = $files.Count - $readFileCount
$fileCountText = ('{0:N0} ファイル (読み込み {1:N0} ファイル・{2:N0} 行' -f $files.Count, $readFileCount, $totalLines)
if ($skipFileCount -gt 0) { $fileCountText += ('、選択したカテゴリの対象外のため読み込みを省略 {0:N0} ファイル (処理区分「スキップ」)' -f $skipFileCount) }
$fileCountText += ')'
$hasLogPeriod = $null -ne $periodFirst
$logPeriodText = '不明 (時刻を特定できるログなし)'
if ($hasLogPeriod) {
    $logPeriodText = '{0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss')
}
# 対象期間 (開始時刻 ～ 終了時刻。開始時刻の既定はログの終了日の 0:00)。ファイル全体の期間は「ログの全期間 (参考)」として残す
$logFullText = $logPeriodText
$winRangeText = '全期間 (時刻を特定できるログがないため、期間で絞り込んでいません)'
$winEndText = '-'
if ($script:WinOn) {
    $winRangeText = '{0} ～ {1}' -f ([datetime]::new($script:WinStart)).ToString('yyyy/MM/dd HH:mm:ss'), ([datetime]::new($script:WinEnd)).ToString('yyyy/MM/dd HH:mm:ss')
    $winEndText = ('{0} ／ 終了時刻 = 読み込んだ出力対象のログのタイムスタンプの最大値 ({1} の {2})' -f $winStartText, $winEndFile.ZipPath, ([datetime]::new($script:WinEnd)).ToString('yyyy/MM/dd HH:mm:ss'))
    if ($hasLogPeriod) {
        if ($periodFirst.Ticks -lt $script:WinStart) { $periodFirst = [datetime]::new($script:WinStart) }
        if ($periodLast.Ticks -gt $script:WinEnd) { $periodLast = [datetime]::new($script:WinEnd) }
        $logPeriodText = '{0} ～ {1}' -f $periodFirst.ToString('yyyy/MM/dd HH:mm:ss'), $periodLast.ToString('yyyy/MM/dd HH:mm:ss')
    }
}
# 対象期間の外として集計から除いた件数 (種類ごと)
$winOutLabels = [ordered]@{
    'AP|ERROR' = 'AP エラー'; 'AP|WARN' = 'AP 警告'; 'MW|ERROR' = 'MW エラー (マージ前の行)'; 'MW|WARN' = 'MW 警告'
    'SQL' = 'SQL'; 'SEARCH' = '検索結果'; 'TRACE' = 'tracelog 抽出'; 'TRACEXML' = 'tracelog XML'; 'ACCESS' = 'accesslog'
    'TASK' = 'タスク負荷 (行・リクエスト)'; 'MWACCESS' = 'MW アクセス (リクエスト)'; 'GC' = 'GC'
}
$winOutParts = New-Object System.Collections.Generic.List[string]
$winOutTotal = [long]0
foreach ($wk in $winOutLabels.Keys) {
    $wn = [long]$script:WinOut[$wk]
    if ($wn -gt 0) { $winOutParts.Add(('{0} {1:N0} 件' -f $winOutLabels[$wk], $wn)); $winOutTotal += $wn }
}
$winOutText = 'なし'
if ($winOutParts.Count -gt 0) { $winOutText = ($winOutParts.ToArray() -join ' / ') }
# 時刻不明のイベントに補った日付は、グラフに件数を残すための軸範囲だけに使う。
foreach ($group in $script:Groups.Values) {
    if ($null -eq $periodFirst -or $group.First -lt $periodFirst) { $periodFirst = $group.First }
    if ($null -eq $periodLast -or $group.Last -gt $periodLast) { $periodLast = $group.Last }
}
if ($null -eq $periodFirst) {
    # 空のグラフに必要な区間だけを入力ファイルの日付で作る。
    $periodFirst = $files[0].BaseDate; $periodLast = $periodFirst
}
$lastDayText = '不明'
$firstDayText = '不明'
if ($hasLogPeriod) { $lastDayText = $periodLast.ToString('yyyy/MM/dd'); $firstDayText = $periodFirst.ToString('yyyy/MM/dd') }
# 表示期間の決め方 (グラフ・グラフデータ・タスク負荷グラフ・タスク負荷データ・サマリーの注記で共通)
$periodRuleText = ('時間軸は、ログの終了日 ({0}) の 0:00 から、ログの最終時刻を含む区間までです (すべての分析・一覧シートも同じ対象期間で集計しています)' -f $lastDayText)
if ($script:WinStartCustom) {
    $periodRuleText = ('時間軸は、{0} から、ログの最終時刻を含む区間までです (すべての分析・一覧シートも同じ対象期間で集計しています。区間の区切りは 0:00 起点で、最初の区間は開始時刻を含む区間 (開始時刻より前の記録は集計しません))' -f $script:WinStartPhrase)
}

# グラフ (時間帯別の推移) の集計単位
#   1 時間 / 30 分 / 10 分 (-BucketMinutes などで標準以外の単位を指定した場合はその単位も) ごとに集計して「グラフデータ」シートに表を出力し、
#   「グラフ」シートのプルダウンで、グラフに表示する集計単位を切り替えられるようにする
#   時間軸 (グラフ・グラフデータ・タスク負荷グラフ・タスク負荷データで共通):
#     開始 = ログの終了日 (最終時刻の日付) の 0:00 ($graphDayFirst)。終了 = ログの最終時刻を含む区間
#     (対象期間の外の記録は集計の時点で除いているため、$graphOutside は通常 0。残った場合はグラフシートに注記する)
$firstMinute = $periodFirst.Ticks - ($periodFirst.Ticks % $MinuteTicks)
$lastMinute = $periodLast.Ticks - ($periodLast.Ticks % $MinuteTicks)
#   開始時刻 ($graphStart) は対象期間の開始時刻 (既定は終了日の 0:00)。区間の区切りの起点 ($graphDayFirst) は開始時刻の日付の 0:00 で、
#   集計単位ごとに、開始時刻を含む区間の先頭 (起点から単位ごとに切り下げた時刻) から表示する
$graphStart = $periodLast.Date.Ticks
if ($script:WinOn) { $graphStart = $script:WinStart - ($script:WinStart % $MinuteTicks) }
$graphDayFirst = ([datetime]::new($graphStart)).Date.Ticks
if ($lastMinute -lt $graphStart) { $lastMinute = $graphStart }
$spanMinutes = [long](($lastMinute - $graphStart) / $MinuteTicks) + 1
$sameDay = ($graphDayFirst -eq $periodLast.Date.Ticks)
$graphOutside = 0

function Get-UnitText {
    # 集計単位 (分) の表示 (例: 1 時間 / 30 分 / 1 日)
    param([long]$Minutes)
    if (($Minutes % 1440) -eq 0) { return ('{0} 日' -f ($Minutes / 1440)) }
    if (($Minutes % 60) -eq 0) { return ('{0} 時間' -f ($Minutes / 60)) }
    return ('{0} 分' -f $Minutes)
}

function New-GraphUnit {
    # 集計単位 (分) の区間の定義。区間は開始時刻の日付の 0:00 から単位ごとに区切り、開始時刻を含む区間から始める
    param([int]$Minutes)
    $ticks = [long]$Minutes * $script:MinuteTicks
    $off = $script:graphStart - $script:graphDayFirst
    $first = $script:graphDayFirst + ($off - ($off % $ticks))
    $buckets = [long][Math]::Floor(($script:lastMinute - $first) / [double]$ticks) + 1
    $text = Get-UnitText $Minutes
    if ($Minutes -ge 1440) { $fmt = 'yyyy/MM/dd' }
    elseif ($script:sameDay) { $fmt = 'HH:mm' }
    else { $fmt = 'MM/dd HH:mm' }
    # Col: 「グラフデータ」シートでの表の先頭列 (0 起点) / Data: 区分 × コンテナの列ごとの時間帯別件数 (int[区間数])
    # Starts: 表示期間ごとの、表示を始める区間の位置 (0 起点)
    return [pscustomobject]@{ Minutes = $Minutes; Ticks = $ticks; First = $first; Buckets = $buckets; Text = $text; Format = $fmt; Col = 0; Data = $null; Starts = $null }
}

$graphUnits = New-Object System.Collections.Generic.List[object]
$droppedUnits = New-Object System.Collections.Generic.List[string]
$graphPeriods = New-Object System.Collections.Generic.List[object]
$graphInit = 0
$unitTexts = @()
$graphSwitchable = $false
$graphRequest = $BucketHours * 60
if ($BucketMinutes -gt 0) { $graphRequest = $BucketMinutes }
$bucket = $graphRequest
$bucketTicks = [long]$bucket * $MinuteTicks
$bucketText = ''
$periodInit = 0
$periodTexts = @()

if ($script:optCore) {
$graphCandidates = @($GraphUnitMinutes)
if ($graphCandidates -notcontains $graphRequest) {
    # 標準以外の単位を指定した場合は選択肢に加える (選択肢は長い単位から順に並べる)
    $graphCandidates = @(@($graphCandidates) + $graphRequest | Sort-Object -Descending)
}
foreach ($m in $graphCandidates) {
    $u = New-GraphUnit $m
    if ($u.Buckets -le $MaxGraphBuckets) { $graphUnits.Add($u) } else { $droppedUnits.Add($u.Text) }
}
if ($graphUnits.Count -eq 0) {
    # 極端に離れた日付のログが混在している場合の保護 (区間数が 2,000 程度に収まる日数単位で集計し、切り替えはできない)
    $graphUnits.Add((New-GraphUnit (1440 * [int][Math]::Ceiling($spanMinutes / 1440.0 / 2000))))
}
# 初期表示の集計単位: 指定した単位 (区間数が多すぎて使用できない場合は、それより大きい単位のうち最小のもの。なければ最大の単位)
$graphInit = -1
$bestMin = [long]0
$largest = 0
for ($i = 0; $i -lt $graphUnits.Count; $i++) {
    $um = [long]$graphUnits[$i].Minutes
    if ($um -gt [long]$graphUnits[$largest].Minutes) { $largest = $i }
    if ($um -ge $graphRequest -and ($graphInit -lt 0 -or $um -lt $bestMin)) { $graphInit = $i; $bestMin = $um }
}
if ($graphInit -lt 0) { $graphInit = $largest }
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
            $off = $mp.Key - $uf
            if ($off -lt 0) { continue }
            $idx = [int](($off - ($off % $ut)) / $ut)
            if ($idx -lt $un) { $arr[$idx] += $mp.Value }
        }
    }
    $u.Data = $unitData
}

# グラフの表示期間: 終了日 (ログの最終時刻の日付の 0:00 ～ 最終時刻を含む区間) の 1 つだけ (切り替えなし)
#   開始を対象期間の開始時刻 (既定は終了日の 0:00) に固定したため、以前の すべて / 直近 N 日間 は廃止した (-PeriodDays は互換のため受け付けるが無視する)
#   Start: 期間の開始時刻 (Ticks) / Counts: [区分|コンテナ|サービス] = 期間内の件数
if ($PeriodDays -gt 1) { Write-Warning ('-PeriodDays {0} は使用しません。グラフの表示期間は、対象期間の開始時刻 (既定: ログの終了日の 0:00) から最終時刻までに固定です。' -f $PeriodDays) }
$graphPeriodText = '終了日'
if ($script:WinStartCustom) { $graphPeriodText = '指定開始' }
$graphPeriods.Add([pscustomobject]@{ Days = 1; Text = $graphPeriodText; Start = [long]$graphStart; Counts = @{} })
foreach ($pair in $script:SeriesMap.GetEnumerator()) {
    foreach ($gp in $graphPeriods) {
        $n = 0
        foreach ($mp in $pair.Value.GetEnumerator()) {
            if ($mp.Key -ge $gp.Start) { $n += $mp.Value }
            else {
                $kp = $pair.Key.Split('|')
                if ($scopeContainers -contains $kp[2] -and $scopeServices -contains $kp[3]) { $graphOutside += $mp.Value }
            }
        }
        $gp.Counts[$pair.Key] = [int]$gp.Counts[$pair.Key] + $n
    }
}
$periodInit = 0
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
}

function Get-PeriodTotal {
    # 表示期間内の、区分ごとの件数の合計 (出力対象のコンテナ・サービス)
    param($Period, [string]$KindClass)
    $t = 0
    foreach ($c in $script:scopeContainers) { foreach ($s in $script:scopeServices) { $t += [int]$Period.Counts[$KindClass + '|' + $c + '|' + $s] } }
    return $t
}

function Get-PeakText {
    # 集約グループ内で最も件数の多い時間帯 (グラフと同じくログ終了日の 0:00 起点で区切る)
    param($Minutes)
    $agg = @{}
    $bt = $script:bucketTicks
    $origin = $script:graphDayFirst
    foreach ($mp in $Minutes.GetEnumerator()) {
        $off = $mp.Key - $origin
        $rem = $off % $bt
        if ($rem -lt 0) { $rem += $bt }
        $b = $mp.Key - $rem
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
    return ('{0} ({1:N0}件)' -f ([datetime]::new($bestKey)).ToString($fmt), $bestVal)
}

# ----- GC ログ: GC時系列の集計単位と、JVM ごとの区間別の行 -----
#   集計単位: -GcBucketMinutes の指定値。0 (既定) の場合は、最も長い JVM のログの期間の区間数が $GcMaxBuckets 以下になる最小の単位
$gcUnit = 0
$gcUnitText = '-'                # (GC のイベントがない場合の表示)
$gcUnitPhrase = ''               # 「1 分ごと」などの表示 (GC のイベントがない場合は空)
$gcSeriesRows = New-Object 'System.Collections.Generic.List[object[]]'
$gcJvmsTimed = @()               # 時刻の分かる GC イベントがある JVM (GC時系列・GCグラフの対象)
if ($script:optGc -and $script:GcJvms.Count -gt 0) {
    $gcUnit = $GcBucketMinutes
    if ($gcUnit -eq 0) {
        foreach ($candidate in $GcUnitCandidates) {
            $gcUnit = $candidate
            $bucketCounts = Get-GcBucketCounts $gcUnit
            if ($bucketCounts.Largest -le $GcMaxBuckets -and $bucketCounts.Total -le ($MaxSheetRows - 4)) { break }
        }
    }
    else { $bucketCounts = Get-GcBucketCounts $gcUnit }
    if ($bucketCounts.Total -gt ($MaxSheetRows - 4)) {
        throw ('GC時系列は {0:N0} データ行になり、Excel の上限を超えます。-GcBucketMinutes を大きくするか、対象サービス・コンテナを絞り込んでください。' -f $bucketCounts.Total)
    }
    if (($gcUnit % 1440) -eq 0) { $gcUnitText = ('{0} 日' -f ($gcUnit / 1440)) }
    elseif (($gcUnit % 60) -eq 0) { $gcUnitText = ('{0} 時間' -f ($gcUnit / 60)) }
    else { $gcUnitText = ('{0} 分' -f $gcUnit) }
    $gcUnitPhrase = $gcUnitText + 'ごと'
    if ($bucketCounts.Largest -gt 5000) {
        Write-Warning ('GC ログの期間に対して集計単位 ({0}) が小さく、1 JVM あたり最大 {1:N0} 区間になります。GC時系列シート・GCグラフの表示に時間がかかる場合は、-GcBucketMinutes を大きくしてください。' -f $gcUnitText, $bucketCounts.Largest)
    }
    $gcSeriesRows = Get-GcSeriesRows $gcUnit
    $gcJvmsTimed = @($script:GcJvms | Where-Object { $_.SeriesCount -gt 0 })
}

# ----- タスク負荷分散: 集計元 (access_log / tracelog)・コンテナ・サービスごとのタスク別のリクエスト数 -----
#   時系列グラフの集計単位: -TaskBucketMinutes の指定値。0 (既定) の場合は、グラフの初期表示の集計単位 (既定 1 時間)
#   時系列の期間: グラフと同じ (ログの終了日の 0:00 から、ログの最終時刻を含む区間まで)。全サービスで共通
$taskGroups = @()
$taskUnit = 0
$taskUnitText = '-'
$taskHourTicks = 60 * $MinuteTicks          # タスク負荷時間帯シートの単位 (期間が長い場合は 1 日)
$taskHourText = '1 時間'
$taskLayout = $null
if ($script:optTask -and $script:TaskLoads.Count -gt 0) {
    $taskGroups = Get-TaskGroups
    # 対象ファイルシートの「リクエスト数」: ファイルごとの、計数の基準の件数
    foreach ($f in $files) {
        if ($null -eq $f.TaskLoad -or $null -eq $f.TaskCounts) { continue }
        $basisIdx = $f.TaskLoad['Basis']
        if ($null -ne $basisIdx) { $f.TaskReq = $f.TaskCounts[[int]$basisIdx] }
    }
}
if ($taskGroups.Length -gt 0) {
    $longest = [long]0
    foreach ($g in $taskGroups) { if ($g.WinMinutes -gt $longest) { $longest = $g.WinMinutes } }
    $taskUnit = $TaskBucketMinutes
    if ($taskUnit -le 0) { $taskUnit = [int]$bucket }
    $taskUnitText = Get-UnitText $taskUnit
    # 時系列の期間 (全サービス共通。グラフと同じ): ログの終了日の 0:00 ～ ログの最終時刻を含む区間
    #   (サービスの最終時刻がログの最終時刻より後の場合は、その時刻まで広げ、開始はその日付の 0:00)
    $taskDispLast = $periodLast.Ticks
    foreach ($g in $taskGroups) { if ($g.WinLast -gt $taskDispLast) { $taskDispLast = $g.WinLast } }
    $taskDispFirst = ([datetime]::new($taskDispLast)).Date.Ticks
    if ($script:WinOn -and $script:WinStart -le $taskDispLast) {
        # 対象期間の開始時刻を含む区間の先頭 (0:00 起点で単位ごとに切り下げ)。既定 (終了日の 0:00) は従来と同じ
        $tdOrigin = ([datetime]::new($script:WinStart)).Date.Ticks
        $tdOff = $script:WinStart - $tdOrigin
        $tdUnit = [long]$taskUnit * $MinuteTicks
        $taskDispFirst = $tdOrigin + ($tdOff - ($tdOff % $tdUnit))
    }
    foreach ($g in $taskGroups) { $g.DispFirst = $taskDispFirst; $g.DispLast = $taskDispLast }
    $taskSpanMin = [long](($taskDispLast - $taskDispFirst) / $MinuteTicks) + 1
    if ([Math]::Ceiling($taskSpanMin / [double]$taskUnit) -gt 5000) {
        Write-Warning ('タスク負荷分散: ログの期間に対して集計単位 ({0}) が小さく、1 サービスあたり最大 {1:N0} 区間になります。グラフの表示に時間がかかる場合は、-TaskBucketMinutes を大きくしてください。' -f $taskUnitText, [Math]::Ceiling($taskSpanMin / [double]$taskUnit))
    }
    if ($longest -gt 62 * 1440) {
        # 期間が 2 か月を超える場合は、時間帯別の表を 1 日ごとにする (行数を抑えるため)
        $taskHourTicks = 1440 * $MinuteTicks
        $taskHourText = '1 日'
    }
    $taskUnitTicks = [long]$taskUnit * $MinuteTicks
    $estRow = [long](6 + $taskGroups.Length + 2)
    $estMaxRow = [long]0
    foreach ($g in $taskGroups) {
        $tspan = $g.DispLast - $g.DispFirst
        $bc = [long](($tspan - ($tspan % $taskUnitTicks)) / $taskUnitTicks) + 1
        $estLast = $estRow + 1 + $bc
        if ($estLast -gt $estMaxRow) { $estMaxRow = $estLast }
        $estRow = $estRow + 2 + $bc + 2
    }
    if ($estMaxRow -gt $MaxSheetRows) {
        throw ('タスク負荷データシートが Excel の行数の上限を超えます ({0:N0} 行)。-TaskBucketMinutes を大きくしてください。' -f $estMaxRow)
    }
    $taskLayout = Get-TaskLayout $taskGroups $taskUnitTicks
    $taskRows = 0
    foreach ($gl in $taskLayout.Groups) { $taskRows = [Math]::Max($taskRows, $gl.Last) }
    if ($taskRows -gt $MaxSheetRows) {
        throw ('タスク負荷データシートが Excel の行数の上限を超えます ({0:N0} 行)。-TaskBucketMinutes を大きくしてください。' -f $taskRows)
    }
}
$script:MwAccessDetailTotalRows = $script:MwAccessAgg.Count
$script:MwAccessDetailTruncated = ($script:MwAccessAgg.Count -gt $MaxMwAccessRows)

#endregion

#region ---------- 4. Excel 出力 ----------

Write-Host ('[4/4] レポートを出力しています: {0}' -f $outFull)

$scopeContainerText = (($scopeContainers | ForEach-Object { $ContainerLabel[$_] }) -join '、')
$scopeServiceText = ($scopeServices -join '、')
$scopeNote = ('対象: {0} ／ {1} ／ 対象期間: {2}' -f $scopeContainerText, $scopeServiceText, $winRangeText)
$generatedAt = Get-Date
$traceXmlModeText = 'XML を Excel 表に展開 (ErrorFlag は専用列に強調表示)'
if (-not $script:TraceXmlExpand) { $traceXmlModeText = 'XML は文字列のまま (ErrorFlag のみ専用列に強調表示)' }
$accessXmlModeText = 'XML を Excel 表に展開 (CA_ERRORFLG は専用列に展開)'
if (-not $script:AccessXmlExpand) { $accessXmlModeText = 'XML は文字列のまま (CA_ERRORFLG のみ Excel 表の列に展開)' }
$traceXmlCondText = ('ファイル名に {0} を含むアプリケーションログ ({1:N0} ファイル) ／ 出力形式: {2} ／ {3:N0} 行のうち ErrorFlag が 0 以外 (異常) の {4:N0} 件のみ一覧に出力' -f $TraceFileWord, $traceXmlFiles.Length, $traceXmlModeText, $script:TraceXmlTotal, $script:TraceXmlFlagErr)
$accessCondText = ('ファイル名に {0} を含むアプリケーションログ ({1:N0} ファイル) ／ 出力形式: {2} ／ {3:N0} 行のうち CA_ERRORFLG が 0 以外 (異常) の {5:N0} 件のみ一覧に出力 (XML の項目 {4:N0} 列)' -f $AccessFileWord, $accessFiles.Length, $accessXmlModeText, $script:AccessTotal, $script:AccessColNames.Count, $script:AccessFlagErr)
$traceCondText = ('ファイル名に {0} を含むログ ({1:N0} ファイル) のうち、{2} を含み、かつ {3} のいずれかを含む行' -f $TraceFileWord, $traceFiles.Length, $TraceRequired, ($TraceKeywords -join ' / '))
$mwAccessCondText = ('mid/<ECSタスクID>/access_log* ({0:N0} ファイル) ／ 合計 {1:N0} 件 (JMeter {2:N0} / ヘルスチェック {3:N0} / 通常リクエスト {4:N0}) ／ IP別・時間帯別・ステータス別・詳細集計で出力' -f $mwAccessFiles.Length, $script:MwAccessTotal, $script:MwAccessCatTotals[0], $script:MwAccessCatTotals[1], $script:MwAccessCatTotals[2])
$taskCondText = ('tracelog {0:N0} ファイル (ファイル名の IP アドレスをタスクとし、{1} と {2} を含む行を 1 リクエストとして数える。ない場合は {3}) ／ access_log {4:N0} ファイル (mid/<ECSタスクID>/ 配下のファイル名が {5} で始まるログの 1 行を 1 リクエストとして数える。{6} を含む行と、パスが {7} の行 (JMeter の User-Agent の行を除く) は、リクエスト数・4xx・5xx から除く) ／ 時系列グラフの集計単位: {8} (-TaskBucketMinutes。省略時はグラフの初期表示の単位)・期間: {9} ～ ログの最終時刻 (グラフと同じ)' -f $taskTraceFiles.Length, $TraceRequired, $TraceKeywords[0], (($TraceKeywords | Select-Object -Skip 1) -join ' / '), $taskAccessFiles.Length, $TaskAccessPrefix, $TaskHealthWord, $MwAccessHealthPath, $taskUnitText, $script:WinStartPhrase)
$script:TaskDrawing = $null

function Get-NoteHeight {
    # 折り返す説明文が 1 行に潰れないよう、表示幅 (半角/全角・太字) と明示改行から行の高さを決める
    # (サマリー B:H 結合セルの幅 ≈ 701.4 pt / Meiryo UI 10 pt で Excel AutoFit 実測値に較正済み)
    param([string]$Text, [double]$Width = 112.0, [bool]$Bold = $false)
    if ([string]::IsNullOrEmpty($Text)) { return 18.0 }
    $cap = $Width * $(if ($Bold) { 0.84 } else { 0.90 })
    if ($cap -lt 10.0) { $cap = 10.0 }
    $lines = 0
    foreach ($part in ($Text -split "`r?`n")) {
        if ($part.Length -eq 0) { $lines++; continue }
        $w = 0.0
        for ($i = 0; $i -lt $part.Length; $i++) {
            $cp = [int]$part[$i]
            if ($cp -le 0x7E) { $w += 1.0 } else { $w += 1.65 }
        }
        $lines += [int][Math]::Max(1, [Math]::Ceiling($w / $cap))
    }
    if ($lines -lt 1) { $lines = 1 }
    return [Math]::Min(409.0, [Math]::Max(18.0, $lines * 15.0 + 3.0))
}

function Get-LogReportNotes {
    # サマリー先頭の総合評価と、データ品質・解釈上の限界。数値は集計結果、基準は GC解説・タスク負荷の既存のしきい値だけを使う。
    $apErr = Get-KindTotal 'AP|ERROR'
    $apWarn = Get-KindTotal 'AP|WARN'
    $mwErr = Get-KindTotal 'MW|ERROR'
    $mwWarn = Get-KindTotal 'MW|WARN'
    $errTotal = $apErr + $mwErr
    $overview = New-Object System.Collections.Generic.List[object]
    $quality = New-Object System.Collections.Generic.List[object]

    $gcCrit = 0; $gcWarn = 0; $gcNote = 0; $gcGood = 0; $gcUnk = 0
    if ($script:optGc) {
        foreach ($j in $script:GcJvms) {
            if ($j.Severity -lt 0) { $gcUnk++ }
            elseif ($j.Severity -ge $script:SevCrit) { $gcCrit++ }
            elseif ($j.Severity -ge $script:SevWarn) { $gcWarn++ }
            elseif ($j.Severity -ge $script:SevNote) { $gcNote++ }
            else { $gcGood++ }
        }
    }
    $http = $null
    if ($script:optAccess -and $accessFiles.Length -gt 0) { $http = Get-HttpSummaryValues $accessFiles }
    $taskSkew = @()
    $taskWatch = @()
    $taskEven = @()
    if ($script:optTask) {
        $taskSkew = @($taskGroups | Where-Object { $_.JudgeLevel -ge 2 })
        $taskWatch = @($taskGroups | Where-Object { $_.JudgeLevel -eq 1 })
        $taskEven = @($taskGroups | Where-Object { $_.JudgeLevel -le 0 })
    }

    $lead = New-Object System.Collections.Generic.List[string]
    if ($gcCrit -gt 0) { $lead.Add(('総合評価が「重大」の JVM が {0:N0} 個あります。優先して GC所見シートの停止時間・ヒープ所見を確認してください。' -f $gcCrit)) }
    if ($errTotal -gt 0) { $lead.Add(('エラーは {0:N0} 件です。件数の多い原因分類から、分析シートの推奨対応を確認してください。' -f $errTotal)) }
    else { $lead.Add('アプリケーションとミドルウェアのエラーは 0 件です。') }
    if (-not $script:optGc) { $lead.Add('GC ログは解析していないため、GC の停止時間とヒープ使用量はこのレポートでは評価していません。') }
    elseif ($script:GcJvms.Count -eq 0) { $lead.Add('対象の gc.log から、時刻のある GC イベントは得られませんでした。') }
    elseif ($gcCrit -eq 0 -and $gcWarn -gt 0) { $lead.Add(('GC の総合評価が「警告」の JVM が {0:N0} 個あります。' -f $gcWarn)) }
    if ($null -ne $http -and $http[3] -gt 0) { $lead.Add(('accesslog の XML で 5xx と判定された応答が {0:N0} 件あります。' -f $http[3])) }
    if ($script:optTrace -and $script:TraceXmlFlagErr -gt 0) { $lead.Add(('tracelog XML の <ErrorFlag> に異常値が {0:N0} 件あります ({1} シートで確認してください)。' -f $script:TraceXmlFlagErr, $TraceXmlSheetName)) }
    if ($script:optAccess -and $script:AccessFlagErr -gt 0) { $lead.Add(('accesslog XML の <CA_ERRORFLG> に異常値が {0:N0} 件あります ({1} シートで確認してください)。' -f $script:AccessFlagErr, $AccessSheetName)) }
    if ($taskSkew.Length -gt 0) { $lead.Add(('タスク負荷分散で「偏りあり」と判定された集計 (サービス × 集計元) が {0:N0} 件あります。' -f $taskSkew.Length)) }
    $overview.Add(@('総合評価', ($lead.ToArray() -join ' '), ($gcCrit -gt 0 -or $partialFiles.Length -gt 0 -or ($script:optTrace -and $script:TraceXmlFlagErr -gt 0) -or ($script:optAccess -and $script:AccessFlagErr -gt 0))))

    $errText = ('アプリケーションのエラー {0:N0} 件、警告 {1:N0} 件、ミドルウェアのエラー {2:N0} 件 (1 行に分かれたスタックトレースを 1 件にまとめた後)、警告 {3:N0} 件です。' -f $apErr, $apWarn, $mwErr, $mwWarn)
    $svcWithFiles = 0
    $topN = -1; $topLabel = ''
    foreach ($c in $scopeContainers) {
        foreach ($s in $scopeServices) {
            $fc = [int]$fileCounts[$c + '|' + $s]
            if ($fc -eq 0) { continue }
            $svcWithFiles++
            $n = (Get-Count 'AP|ERROR' $c $s) + (Get-Count 'MW|ERROR' $c $s)
            if ($n -gt $topN) { $topN = $n; $topLabel = ('{0} / {1}' -f $c, $s) }
        }
    }
    if ($errTotal -gt 0 -and $svcWithFiles -gt 1 -and $topN -gt 0) {
        $errText += (' 最もエラー件数が多いのは {0} の {1:N0} 件 (全体の {2:N1}%) です。なお、この割合は発生箇所の多さを示すものであり、該当サービス自体が根本原因とは限りません。' -f $topLabel, $topN, ($topN * 100.0 / $errTotal))
    }
    elseif ($svcWithFiles -le 1) { $errText += ' 出力対象のコンテナとサービスが 1 組のため、サービス間の比較はできません。' }
    $overview.Add(@('エラーと警告', $errText, ($errTotal -gt 0)))

    if (-not $script:optGc) {
        $gcText = 'GC ログは出力していません。画面の「GC 分析」または -GcLog / -Section gc を指定すると、JVM ごとの停止時間・スループット・ヒープを評価します。'
    }
    elseif ($script:GcJvms.Count -eq 0) {
        $gcText = '出力対象に gc.log で始まるログファイルが存在しないか、時刻を認識できる GC イベントが記録されていません。'
    }
    else {
        $gcUnkText = ''
        if ($gcUnk -gt 0) { $gcUnkText = ('、評価不可 {0:N0} 個 (対象期間内に測定記録なし)' -f $gcUnk) }
        $gcText = ('JVM {0:N0} 個の総合評価は、重大 {1:N0} 個、警告 {2:N0} 個、注意 {3:N0} 個、良好 {4:N0} 個{5}です。総合評価は、その JVM の所見のうち最も高い重要度です。判定の基準 (Full GC、停止時間 200 / 500 / 1,000 ms、スループット 95% / 90%、生存データ量 70% / 85% など) は「{6}」シートに記載しています。' -f $script:GcJvms.Count, $gcCrit, $gcWarn, $gcNote, $gcGood, $gcUnkText, $GcSheetGuide)
        # メモリリークの判定の内訳 (判定できなかった JVM・増加の兆候がある JVM を明記する。総合評価が良好でも、メモリリークがないとは言えないため)
        $lkLeak = 0; $lkSign = 0; $lkNg = 0
        foreach ($j in $script:GcJvms) {
            if (-not $j.HasMeasure -or $null -eq $j.Leak) { continue }       # (測定記録のない JVM は評価不可に含めている)
            if ($j.Leak.Status -ceq 'Leak') { $lkLeak++ }
            elseif ($j.Leak.Status -ceq 'Sign') { $lkSign++ }
            elseif ($j.Leak.Status -ceq 'Insufficient' -or $j.Leak.Status -ceq 'NoData') { $lkNg++ }
        }
        $lkParts = New-Object System.Collections.Generic.List[string]
        if ($lkLeak -gt 0) { $lkParts.Add(('増加傾向あり {0:N0} 個' -f $lkLeak)) }
        if ($lkSign -gt 0) { $lkParts.Add(('緩やかな増加の兆候があるが判定に必要な情報が不足 {0:N0} 個' -f $lkSign)) }
        if ($lkNg -gt 0) { $lkParts.Add(('判定に必要な情報が不足して判定不可 {0:N0} 個' -f $lkNg)) }
        if ($lkSign -gt 0 -or $lkNg -gt 0) {
            $gcText += (' メモリリーク (GC 後ヒープの増加傾向) の判定は、{0}です (判定には、最後の JVM の起動以降に 10 分の区間 8 区間以上・2 時間以上の GC ログが必要。理由と必要なログは「{1}」シートを参照)。' -f ($lkParts.ToArray() -join '、'), $GcSheetFindings)
        }
        elseif ($lkLeak -gt 0) {
            $gcText += (' メモリリーク (GC 後ヒープの増加傾向) の判定は、{0}です (「{1}」シートを参照)。' -f ($lkParts.ToArray() -join '、'), $GcSheetFindings)
        }
        $supplemented = @($script:GcJvms | Where-Object { $_.HeapMaxConfigured -or $_.HeapInitConfigured }).Count
        if ($supplemented -gt 0) {
            $gcText += (' GC ログに初期ヒープまたは最大ヒープの設定値がない JVM {0:N0} 個は、評価の前提 (構成前提) の値で補って評価しています (採用した値は GC分析・GC考察シートを参照)。' -f $supplemented)
        }
    }
    $overview.Add(@('GC', $gcText, ($gcCrit -gt 0 -or $gcWarn -gt 0)))

    # HTTP 応答: ミドルウェアの access_log (mid/<ECSタスクID>/access_log*) の HTTP ステータスで判断する。
    #   access_log がない (または MW アクセス集計を選んでいない) 場合は、アプリケーションの accesslog (XML) の判定結果を使う
    $appHttpText = ''
    $appHttpAlert = ($null -ne $http -and $http[3] -gt 0)
    if (-not $script:optAccess) {
        $appHttpText = 'アプリケーションの accesslog (XML) は出力対象外のため集計していません。'
    }
    elseif ($null -eq $http) {
        $appHttpText = 'ファイル名に accesslog を含むアプリケーションログもありません。'
    }
    elseif ($null -eq $http[5]) {
        $appHttpText = ('アプリケーションの accesslog (XML) は {0:N0} 件ありますが、HTTP ステータスを判定できたものはありません。' -f $http[0])
    }
    else {
        $appHttpText = ('アプリケーションの accesslog (XML) では、判定できた {0:N0} 件のうち 4xx が {1:N0} 件、5xx が {2:N0} 件 (4xx と 5xx の合計 {3:N2}%。判定できない XML {4:N0} 件は分母に含めない) です。' -f $http[1], $http[2], $http[3], $http[5], $http[4])
    }
    $httpAlert = $appHttpAlert
    $mwHttpSum = $null
    if ($script:optMwAccess -and $mwAccessFiles.Length -gt 0 -and $script:MwAccessTotal -gt 0) { $mwHttpSum = Get-MwAccessCategorySummary }
    if ($null -ne $mwHttpSum) {
        $mc = $mwHttpSum.Cats
        # 主に評価する区分: JMeter (負荷試験のリクエスト)。JMeter の行がない場合は通常リクエスト、どちらもない場合はヘルスチェック
        $mi = 0
        if ($mc[0].Total -le 0) { $mi = 2; if ($mc[2].Total -le 0) { $mi = 1 } }
        $mb = $mc[$mi]
        $mainLabel = @('JMeter (負荷試験) のリクエスト', 'ヘルスチェックのリクエスト', '通常リクエスト')[$mi]
        $pct = { param([long]$V) if ($mb.Total -gt 0) { return (100.0 * $V / $mb.Total) } return 0.0 }
        $parts = New-Object System.Collections.Generic.List[string]
        $parts.Add(('ミドルウェアの access_log ({0:N0} ファイル、合計 {1:N0} リクエスト) の HTTP ステータスで判断しています。' -f $mwAccessFiles.Length, $mwHttpSum.All.Total))
        $line = ('{0} {1:N0} 件: 2xx (成功) {2:N0} 件 ({3:N2}%)、3xx (リダイレクト) {4:N0} 件、4xx (クライアントエラー) {5:N0} 件 ({6:N2}%)、5xx (サーバーエラー) {7:N0} 件 ({8:N2}%)' -f $mainLabel, $mb.Total, $mb.B[0], (& $pct $mb.B[0]), $mb.B[1], $mb.B[2], (& $pct $mb.B[2]), $mb.B[3], (& $pct $mb.B[3]))
        $mb1xx = [long]0; $mbUnk = [long]0; $otherDetail = ''
        if ($mb.B[4] -gt 0) {
            foreach ($sk in $mb.Status.Keys) {
                if ($sk.Length -eq 3 -and $sk[0] -eq '1') { $mb1xx += $mb.Status[$sk] }
                elseif ($sk -eq $script:MwUnknownText -or $sk.Length -eq 0 -or ($sk[0] -ne '2' -and $sk[0] -ne '3' -and $sk[0] -ne '4' -and $sk[0] -ne '5')) { $mbUnk += $mb.Status[$sk] }
            }
            $od = New-Object System.Collections.Generic.List[string]
            if ($mb1xx -gt 0) { $od.Add(('1xx {0:N0} 件' -f $mb1xx)) }
            if ($mbUnk -gt 0) { $od.Add(('ステータス不明 {0:N0} 件' -f $mbUnk)) }
            $otherDetail = ($od.ToArray() -join '・')
            if ($otherDetail.Length -gt 0) { $line += ('、その他・不明 {0:N0} 件 ({1})' -f $mb.B[4], $otherDetail) }
            else { $line += ('、その他・不明 {0:N0} 件' -f $mb.B[4]) }
        }
        $line += ('。エラー率 (4xx + 5xx) は {0:N2}% です (分母はリクエスト数。3xx はエラーに含めない)。' -f (& $pct ($mb.B[2] + $mb.B[3])))
        $parts.Add($line)
        $others = New-Object System.Collections.Generic.List[string]
        for ($ci = 0; $ci -lt 3; $ci++) {
            if ($ci -eq $mi -or $mc[$ci].Total -le 0) { continue }
            $oText = ('{0} {1:N0} 件 (うち 4xx / 5xx {2:N0} 件' -f $script:MwAccessCatLabels[$ci], $mc[$ci].Total, ($mc[$ci].B[2] + $mc[$ci].B[3]))
            if ($mc[$ci].B[4] -gt 0) { $oText += ('、その他・不明 {0:N0} 件' -f $mc[$ci].B[4]) }
            $others.Add($oText + ')')
        }
        if ($others.Count -gt 0) { $parts.Add(('そのほか、' + ($others.ToArray() -join '、') + 'です。')) }
        if ($mb.B[3] -gt 0) {
            $parts.Add('5xx はサーバー側 (ミドルウェア・アプリケーション) でリクエストを処理できなかった応答です。発生した時間帯は「MWアクセス_時間帯別」シート、エラー・警告のログはエラー一覧・グラフシートと突き合わせてください。')
        }
        elseif ($mb.B[2] -gt 0) {
            $parts.Add('5xx はありません。4xx はリクエスト側の要因 (URL・パラメーター・認証など) で発生するため、試験シナリオやリクエスト設定を確認してください。')
        }
        elseif (($mb.B[0] + $mb.B[1]) -eq $mb.Total) {
            $parts.Add('4xx / 5xx はなく、すべて 2xx / 3xx で応答しています。')
        }
        else {
            $odParen = if ($otherDetail.Length -gt 0) { (': ' + $otherDetail) } else { '' }
            $parts.Add(('読み取れた範囲で 4xx / 5xx は 0 件ですが、その他・不明 ({0:N0} 件{1}) が含まれるため、すべてが 2xx / 3xx で応答したとは言えません。' -f $mb.B[4], $odParen))
        }
        $hcErr = $mc[1].B[2] + $mc[1].B[3]
        if ($hcErr -gt 0) {
            $elbErr = $mc[1].ElbErr
            $pathErr = $hcErr - $elbErr
            if ($elbErr -gt 0 -and $pathErr -gt 0) {
                $parts.Add(('ヘルスチェックの 4xx / 5xx {0:N0} 件のうち、{1} による {2:N0} 件は ELB がタスクを異常と判定した可能性があります (残り {3:N0} 件は {4} へのリクエスト)。' -f $hcErr, $script:TaskHealthWord, $elbErr, $pathErr, $script:MwAccessHealthPath))
            }
            elseif ($elbErr -gt 0) {
                $parts.Add(('ヘルスチェック ({0}) の 4xx / 5xx ({1:N0} 件) は、ELB がタスクを異常と判定した可能性があります。' -f $script:TaskHealthWord, $elbErr))
            }
            else {
                $parts.Add(('ヘルスチェック区分の 4xx / 5xx ({0:N0} 件) は {1} へのリクエストであり、{2} による応答ではありません (ELB 以外の監視・確認リクエストの可能性があります)。' -f $hcErr, $script:MwAccessHealthPath, $script:TaskHealthWord))
            }
        }
        $parts.Add(('区分別・ステータスコード別の内訳は「{0}」シートにあります。' -f $script:MwAccessSheetSummary))
        if ($script:optAccess -and $null -ne $http -and $null -ne $http[5]) { $parts.Add($appHttpText) }
        $parts.Add('HTTP のエラー率の合否の基準は、このツールでは設けていません (試験の目標値と比べて判断してください)。')
        $httpText = ($parts.ToArray() -join '')
        $httpAlert = ($mb.B[2] + $mb.B[3] -gt 0) -or ($mc[1].B[2] + $mc[1].B[3] -gt 0) -or $appHttpAlert
    }
    else {
        if (-not $script:optMwAccess) {
            $httpText = 'MW アクセス集計を出力対象に選んでいないため、ミドルウェアの access_log の HTTP ステータスは集計していません (画面の「MW アクセス集計」、または -Section に mwaccess を指定すると集計します)。'
        }
        elseif ($mwAccessFiles.Length -eq 0) {
            $httpText = '出力対象にミドルウェアの access_log (mid/<ECSタスクID>/access_log*) がないため、ミドルウェアでの HTTP ステータスは集計していません。'
        }
        else {
            $httpText = ('ミドルウェアの access_log ({0:N0} ファイル) に、HTTP ステータスを読めるリクエストの行がありませんでした。' -f $mwAccessFiles.Length)
        }
        $httpText += $appHttpText
        if ($script:optAccess -and $null -ne $http -and $null -ne $http[5]) { $httpText += '3xx はエラーに含めていません。' }
        $httpText += 'HTTP のエラー率の合否の基準は、このツールでは設けていません (試験の目標値と比べて判断してください)。'
    }
    $overview.Add(@('HTTP 応答', $httpText, $httpAlert))

    if (-not $script:optTask) {
        $taskText = 'タスク負荷分散は出力対象外のため、タスクへの負荷分散は評価していません。'
    }
    elseif (($taskAccessFiles.Length + $taskTraceFiles.Length) -eq 0) {
        $taskText = 'tracelog と access_log が出力対象にないため、タスクへの負荷分散は評価していません。'
    }
    elseif ($taskGroups.Length -eq 0) {
        $taskText = 'tracelog または access_log はありましたが、リクエストの時刻を認識できた行がないため、負荷分散は評価していません。'
    }
    else {
        $taskText = ('サービス × 集計元の {0:N0} 件を集計し、判定は「偏りあり」{1:N0} 件、「やや偏り」等の要確認 (1 タスクのみ・件数僅少による参考値を含む) {2:N0} 件、「均等」または判定不可 {3:N0} 件です。偏りの比 (= リクエスト数 ÷ 各時刻の稼働タスクへ均等配分した件数) が最大 {5:N2} 以上または最小 {6:N2} 以下を「偏りあり」、{7:N2} 以上または {8:N2} 以下を「やや偏り」としています。1 タスクあたりの平均件数が {4:N0} 件未満の場合は偶然のばらつきが大きいため参考値とし、「偏りあり」にはしていません。' -f $taskGroups.Length, $taskSkew.Length, $taskWatch.Length, $taskEven.Length, $script:TaskMinMeanCount, $script:TaskBalanceWarn, $script:TaskBalanceWarnLow, $script:TaskBalanceNote, $script:TaskBalanceNoteLow)
        if ($taskSkew.Length -gt 0) {
            $names = @($taskSkew | ForEach-Object { '{0} / {1} ({2})' -f $_.Container, $_.Service, $_.SrcShort })
            $taskText += (' 偏りあり: {0}。' -f ($names -join '、'))
        }
        $taskText += (' ' + $script:RoutingSentence)
        if (-not $script:IsRoundRobin) { $taskText += (' ' + $script:NotRoundRobinNote) }
    }
    $overview.Add(@('タスク負荷', $taskText, ($taskSkew.Length -gt 0)))

    $next = New-Object System.Collections.Generic.List[string]
    if ($errTotal -gt 0) { $next.Add('エラーの内容・考えられる原因・推奨対応は、AP_エラー分析と MW_エラー分析(マージ後) を件数の多い順に見てください。') }
    if ($gcCrit -gt 0 -or $gcWarn -gt 0 -or $gcNote -gt 0) { $next.Add('GC の数値と時刻は GC所見、推移は GCグラフで確認してください。') }
    if ($null -ne $http -and ($http[2] + $http[3]) -gt 0) {
        if ($script:optTask -and $taskGroups.Length -gt 0) {
            $next.Add('4xx / 5xx がどのタスクに寄っているかは、タスク負荷分散と ECS突合せで確認してください。')
        }
        else {
            $next.Add('accesslog で 4xx / 5xx となった応答の詳細は accesslog一覧で確認してください。')
        }
    }
    if ($taskSkew.Length -gt 0) { $next.Add('偏っているタスクの時間帯を、ECS の CPU・メモリと突き合わせてください。ログの偏りだけでは CPU の原因とは断定できません。') }
    if ($partialFiles.Length -gt 0) { $next.Add('読み込みエラーのファイルは、対象ファイルシートの備考を見て、再取得が必要かを判断してください。') }
    $next.Add('グラフシートの集計単位 (1 時間 / 30 分 / 10 分) を切り替えると、総件数を変えずに時間帯の偏りを細かく確認できます (分析シートの「最多発生時間帯」は初期表示の集計単位のままです)。')
    $overview.Add(@('次に確認すること', ($next.ToArray() -join ' '), $false))

    $timed = 0
    foreach ($f in $files) { if ($f.NeedRead -and $null -ne $f.First) { $timed++ } }
    $untimedRead = $readFileCount - $timed
    $periodNote = ('対象期間は {0} (開始時刻 ～ 終了時刻) です。{1}。すべてのシートの件数はこの期間の記録だけを集計しています (時刻不明の記録は残しています)。対象期間外として除いた件数: {2}。ログの全期間 (参考) は {3}、時刻を特定できたファイルは {4:N0} / {5:N0} です。' -f $winRangeText, $winEndText, $winOutText, $logFullText, $timed, $readFileCount)
    if ($untimedRead -gt 0) { $periodNote += (' 読み込んだうち時刻のない {0:N0} ファイルはログ期間に含まれません。' -f $untimedRead) }
    if ($skipFileCount -gt 0) { $periodNote += (' このほか、選択したカテゴリの対象外のため読み込みを省略した {0:N0} ファイル (処理区分「スキップ」) があり、未読のため時刻判定の対象外です。' -f $skipFileCount) }
    $periodNote += ' 時刻のないエラー行に補った日付は、件数には残し、ログ期間からは除いています。'
    $quality.Add(@('時刻の範囲', $periodNote, $false))
    $partialTarget = @($partialFiles | Where-Object { $_.Analyze }).Length
    $partialSearch = $partialFiles.Length - $partialTarget
    if ($partialFiles.Length -gt 0) {
        $errDetail = ''
        if ($partialSearch -gt 0) { $errDetail = (' (出力対象 {0:N0}、検索のみ {1:N0})' -f $partialTarget, $partialSearch) }
        $readNote = ('読み込みエラーは {0:N0} ファイル{1}です。読めた行だけを集計しているため、件数はファイル全体の件数より少ないことがあります。対象ファイルシートの備考に理由があります。' -f $partialFiles.Length, $errDetail)
        if ($skipFileCount -gt 0) { $readNote += (' (このほか、選択したカテゴリの対象外のため未読 {0:N0} ファイル)' -f $skipFileCount) }
        $quality.Add(@('読み込み', $readNote, $true))
    }
    elseif ($skipFileCount -gt 0) {
        if ($readFileCount -eq 0) {
            $readNote = ('読み込みエラーはありません。選択したカテゴリに該当する読み込み対象ファイルはありません (全 {0:N0} ファイルは対象外のため未読です)。' -f $skipFileCount)
        }
        else {
            $readNote = ('読み込みエラーはありません。読み込み対象の {0:N0} ファイルは最後まで読んでいます (選択したカテゴリの対象外のため読み込みを省略した {1:N0} ファイルは未読です)。' -f $readFileCount, $skipFileCount)
        }
        if ($searchFiles.Length -gt 0) { $readNote += (' 検索のみの {0:N0} ファイルも最後まで読んでいます。' -f $searchFiles.Length) }
        $quality.Add(@('読み込み', $readNote, $false))
    }
    else { $quality.Add(@('読み込み', '読み込みエラーはありません。対象ファイルは最後まで読んでいます。', $false)) }
    $unparsed = 0L; $noStatus = 0L
    foreach ($tl in $script:TaskLoads.Values) {
        if ($tl.Src -eq 'ACCESS') { $unparsed += [long]$tl.Unparsed; $noStatus += [long]$tl.NoStatus }
    }
    if ($script:optTask -and $taskAccessFiles.Length -gt 0) {
        $quality.Add(@('access_log', ('時刻を認識できない行は {0:N0} 行で、リクエスト数に含めていません。HTTP ステータスを読み取れない行は {1:N0} 行です。ステータスがなくても、時刻がある行はリクエスト数に含めています。' -f $unparsed, $noStatus), ($unparsed -gt 0)))
    }
    $cuts = New-Object System.Collections.Generic.List[string]
    foreach ($kc in $kindClasses) {
        $total = Get-KindTotal $kc.Key
        $shown = $script:Details[$kc.Key].Count
        if ($total -gt $shown) {
            $sheetName = $kc.Sheet + '一覧'
            if ($kc.Key -eq 'MW|ERROR') { $sheetName = $MwErrMergedList }
            $cuts.Add(('{0} は {1:N0} 件中 {2:N0} 件' -f $sheetName, $total, $shown))
        }
    }
    if ($script:optSql -and $script:SqlTotal -gt $script:SqlRows.Count) { $cuts.Add(('SQL一覧 は {0:N0} 件中 {1:N0} 件' -f $script:SqlTotal, $script:SqlRows.Count)) }
    if ($script:optTrace -and $script:TraceTotal -gt $script:TraceRows.Count) { $cuts.Add(('tracelog抽出 は {0:N0} 行中 {1:N0} 行' -f $script:TraceTotal, $script:TraceRows.Count)) }
    if ($script:optTrace -and $script:TraceXmlFlagErr -gt $script:TraceXmlRows.Count) { $cuts.Add(('{0} は ErrorFlag 異常 {1:N0} 件中 {2:N0} 件' -f $TraceXmlSheetName, $script:TraceXmlFlagErr, $script:TraceXmlRows.Count)) }
    if ($script:optAccess -and $script:AccessFlagErr -gt $script:AccessRows.Count) { $cuts.Add(('accesslog一覧 は CA_ERRORFLG 異常 {0:N0} 件中 {1:N0} 件' -f $script:AccessFlagErr, $script:AccessRows.Count)) }
    if ($script:optMwAccess -and $script:MwAccessDetailTruncated) { $cuts.Add(('{0} は {1:N0} 行中 {2:N0} 行' -f $MwAccessSheetDetail, $script:MwAccessDetailTotalRows, $MaxMwAccessRows)) }
    if ($script:SearchTotal -gt $script:SearchRows.Count) { $cuts.Add(('検索結果 は {0:N0} 行中 {1:N0} 行' -f $script:SearchTotal, $script:SearchRows.Count)) }
    if ($script:optGc -and $script:GcListTotal -gt $script:GcListRows.Count) { $cuts.Add(('GC一覧 は {0:N0} 行中 {1:N0} 行' -f $script:GcListTotal, $script:GcListRows.Count)) }
    if ($cuts.Count -gt 0) { $quality.Add(@('一覧の上限', ('次の一覧は上限で省略しています。{0}。分析・グラフ・サマリーの件数は全件です。' -f ($cuts.ToArray() -join '、')), $true)) }
    else { $quality.Add(@('一覧の上限', '一覧シートの出力上限による省略はありません。', $false)) }
    $quality.Add(@('解釈上の限界', '時刻はログに記録された値をそのまま使用し、タイムゾーン変換は行いません (ECS突合せシートの UTC 列のみ access_log の時差表記から換算します)。原因分類はメッセージのパターン照合に基づく推定であり、根本原因を確定するものではありません。タスクの偏り・エラー・CPU 負荷が同時刻に発生していても、本レポートのみでは因果関係を断定できません。GC の所見は、ログの値と GC解説シートの基準に基づく目安です。', $false))
    return @{ Overview = $overview; Quality = $quality }
}

function Expand-XmlSheetData {
    # XML シート用: 疎配列の行データを列数分の配列へ展開し、展開列 (フラグ強調列を含む) の列定義リストを返す
    # Items の要素はその場で展開後の行に置き換える (展開前の行を先に解放して、件数が多い場合のメモリの使用量を抑えるため)
    param([object[]]$Items, [int]$BaseIdx, [string]$FlagTag, $ColNames, $ColWidth, [int]$EmptyFlagStyle)
    $nCols = $ColNames.Count
    $flagColIdx = [System.Collections.Generic.List[int]]::new()
    $flagStyleSlot = @{}
    $flagSuffix = '/' + $FlagTag
    for ($k = 0; $k -lt $nCols; $k++) {
        $nm = $ColNames[$k]
        if ($nm -ieq $FlagTag -or $nm.EndsWith($flagSuffix, $script:TraceCmp)) {
            $flagStyleSlot[$k] = $BaseIdx + $nCols + $flagColIdx.Count
            $flagColIdx.Add($k)
        }
    }
    $rowLen = $BaseIdx + $nCols + $flagColIdx.Count
    if ($script:Fast) {
        # 高速化の処理 (C#): 下と同じ展開
        $script:FastXmlRows::ExpandRows($Items, $BaseIdx, $nCols, $flagColIdx.ToArray(), $script:S_FLAG_ALERT, $script:S_FLAG_NORM, $EmptyFlagStyle, $script:FastFlagRule)
    }
    else {
        for ($ri = 0; $ri -lt $Items.Length; $ri++) {
            $src = $Items[$ri]
            $row = [object[]]::new($rowLen)
            [Array]::Copy($src, $row, $BaseIdx)
            $ix = $src[$BaseIdx]
            $vs = $src[$BaseIdx + 1]
            $nu = $src[$BaseIdx + 2]
            for ($k = 0; $k -lt $nu; $k++) { $row[$BaseIdx + $ix[$k]] = $vs[$k] }
            for ($fi = 0; $fi -lt $flagColIdx.Count; $fi++) {
                $fk = $flagColIdx[$fi]
                $fv = [string]$row[$BaseIdx + $fk]
                if (Test-IsFlagError $fv) { $row[$BaseIdx + $nCols + $fi] = $script:S_FLAG_ALERT }
                elseif ($fv.Length -gt 0) { $row[$BaseIdx + $nCols + $fi] = $script:S_FLAG_NORM }
                else { $row[$BaseIdx + $nCols + $fi] = $EmptyFlagStyle }
            }
            $Items[$ri] = $row
        }
    }
    $expanded = $Items
    $dynCols = New-Object System.Collections.Generic.List[object]
    $utf8 = [System.Text.Encoding]::UTF8
    for ($k = 0; $k -lt $nCols; $k++) {
        $cName = $ColNames[$k]
        $w = [int](($cName.Length + $utf8.GetByteCount($cName)) / 2)
        if ($ColWidth[$k] -gt $w) { $w = $ColWidth[$k] }
        $w = [Math]::Min(60, [Math]::Max(10, $w + 3))
        if ($flagStyleSlot.ContainsKey($k)) {
            $dynCols.Add(@{ H = $cName; W = $w; S = $EmptyFlagStyle; HS = $script:S_HDR_FLAG; I = ($BaseIdx + $k); SI = $flagStyleSlot[$k] })
        }
        else {
            $dynCols.Add(@{ H = $cName; W = $w; S = $script:S_WRAP; I = ($BaseIdx + $k) })
        }
    }
    return @{ Rows = $expanded; Cols = $dynCols }
}

function Write-LogWorkbook {
    param([IO.Compression.ZipArchive]$Xlsx)
    $graphNames = New-Object System.Collections.Generic.List[object]
    $chartSheetNo = 0
    $anchors = $null
    $chartXmls = $null

    if ($script:optCore) {
    # ===== サマリー =====
    $sheet = Open-XlsxSheet -Zip $xlsx -Name 'サマリー' -ColWidths @(30, 22, 15, 15, 15, 15, 15, 15) -Selected
    $merges = New-Object System.Collections.Generic.List[string]
    $r = 1
    Write-XlsxRow $sheet $r @('ログ調査レポート') @($S_TITLE) 30
    $r++
    Write-XlsxRow $sheet $r @(('生成日時: {0}  ／  対象: {1} ／ {2}  ／  対象期間: {3}' -f $generatedAt.ToString('yyyy/MM/dd HH:mm:ss'), $scopeContainerText, $scopeServiceText, $winRangeText)) @($S_NOTE)
    $reportNotes = Get-LogReportNotes
    $r += 2
    Write-XlsxRow $sheet $r @('■ 総合評価', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    foreach ($note in $reportNotes.Overview) {
        $r++
        $valueStyle = $S_WRAP
        if ($note[2]) { $valueStyle = $S_ALERT_B }
        Write-XlsxRow $sheet $r @($note[0], $note[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $valueStyle, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP) (Get-NoteHeight $note[1] 112.0 ($valueStyle -eq $S_ALERT_B))
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-TaskSection $sheet $r '■ 評価の前提 (ログから確認できる項目はログの値を優先)' 8
    $assumptions = [System.Collections.Generic.List[object]]::new()
    $assumptions.Add(@('タスク配置と振り分け', $script:RoutingNote))
    foreach ($s in $scopeServices) {
        $serviceConfig = $script:ReportServices[$s]
        if ($null -eq $serviceConfig) {
            $assumptions.Add(@($s, 'このサービスの割り当て (CPU・メモリ・ヒープ) は評価の前提に設定されていません。GC ログなど、ログから確認できる値だけで評価します。'))
            continue
        }
        foreach ($c in $scopeContainers) {
            if (-not $fileCounts[$c + '|' + $s]) { continue }
            $part = $serviceConfig[$c]
            $assumptions.Add(@(("$s / $c"), ('{0} ／ JVM ヒープ: 初期 (INIT) {1}m・最大 (MAX) {2}m' -f
                (Get-TaskCapacityText $serviceConfig $c), $part.InitMiB, $part.MaxMiB)))
        }
    }
    $assumptions.Add(@('Java・ヒープ指定', ('{0} ／ {1}' -f $ReportConfig.Java, $ReportConfig.HeapOptions)))
    $assumptions.Add(@('RDS Proxy', $ReportConfig.Proxy))
    $assumptions.Add(@('DB エンジン', ('{0} ／ グローバルデータベース: {1}' -f $ReportConfig.Engine, $ReportConfig.GlobalDatabase)))
    $assumptions.Add(@('プライマリ', $ReportConfig.Primary))
    $assumptions.Add(@('セカンダリ', $ReportConfig.Secondary))
    foreach ($item in $assumptions) {
        $r++
        Write-XlsxRow $sheet $r @($item[0], $item[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP) (Get-NoteHeight $item[1])
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ 解析条件', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $graphUnitNote = $bucketText
    if ($graphSwitchable) { $graphUnitNote = ('{0} (「グラフ」シートのプルダウンで {1} に切り替えられます)' -f $bucketText, ($unitTexts -join ' / ')) }
    elseif ($droppedUnits.Count -gt 0) { $graphUnitNote = ('{0} (ログ期間が長いため、この単位のみで集計しています)' -f $bucketText) }
    $graphPeriodNote = ('{0} ({1})' -f $periodTexts[$periodInit], $periodRuleText)
    if ($graphOutside -gt 0) { $graphPeriodNote += (' ／ 表示の開始時刻より前のエラー・警告 {0:N0} 件はグラフの対象外' -f $graphOutside) }
    $sqlCondLine = '出力しない (SQL クエリは未選択のため解析していません)'
    if ($script:optSql) { $sqlCondLine = ('SQL 文のあとにカンマ区切りで出力されている実値を ? に埋め込み、そのまま実行できる SQL 文として SQL一覧シートに出力 (置換済 {0:N0} 件 / 未置換 {1:N0} 件)' -f $script:SqlBindCounts[1], $script:SqlBindCounts[2]) }
    $traceCondLine = '出力しない (tracelog 抽出・XML は未選択のため解析していません)'
    $traceXmlCondLine = '出力しない (tracelog 抽出・XML は未選択のため解析していません)'
    if ($script:optTrace) { $traceCondLine = $traceCondText; $traceXmlCondLine = $traceXmlCondText }
    $accessCondLine = '出力しない (accesslog 一覧は未選択のため解析していません)'
    if ($script:optAccess) { $accessCondLine = $accessCondText }
    $taskCondLine = '出力しない (タスク負荷分散は未選択のため解析していません)'
    if ($script:optTask) { $taskCondLine = $taskCondText }
    $mwAccessCondLine = '出力しない (MW アクセス集計は未選択のため解析していません)'
    if ($script:optMwAccess) { $mwAccessCondLine = $mwAccessCondText }
    $conditions = @(
        @('入力ファイル', $zipFull),
        @('対象コンテナ', $scopeContainerText),
        @('対象 ECS サービス', $scopeServiceText),
        @('出力カテゴリ', $selectedSectionText),
        @('対象期間', ('{0} (開始時刻 ～ 終了時刻。開始時刻の既定はログの終了日の 0:00。すべての分析・一覧シート・件数はこの期間で集計) ／ {1}' -f $winRangeText, $winEndText)),
        @('対象期間外 (集計から除外)', $winOutText),
        @('ログの全期間 (参考)', $logFullText),
        @('対象ファイル数 / 総行数', $fileCountText),
        @('読み込みエラー', ('{0:N0} ファイル' -f $partialFiles.Length)),
        @('グラフの集計単位', $graphUnitNote),
        @('グラフの表示期間', $graphPeriodNote),
        @('ログの文字コード', $encoding.WebName),
        @('エラー / 警告の判定', ('エラー: レベル ERROR / FATAL / SEVERE / CRITICAL、またはアプリケーションログで「{0}」を含む行 ／ 警告: レベル WARN / WARNING' -f $ApErrorText)),
        @('調査対象から除外', ('mid フォルダー配下の perf フォルダー内のファイル: {0:N0} ファイル' -f $excludedFiles.Count)),
        @('SQL のパラメーター (?)', $sqlCondLine),
        @('tracelog 抽出条件', $traceCondLine),
        @('tracelog XML 一覧', $traceXmlCondLine),
        @('accesslog 一覧', $accessCondLine),
        @('タスク負荷分散', $taskCondLine),
        @('MW アクセスログ集計', $mwAccessCondLine),
        @('MW エラーの 1 行マージ', ('JBoss の標準エラー出力 ([stderr]) などで 1 行ずつ別のログとして出力されたスタックトレースを、Java のスタックトレースの出力形式 (at 行・... N more・Caused by: など) と、出力元の同一性 (同じログファイル・レベル・ロガー・スレッド、連続する行番号、同じ発生時刻) から 1 件にまとめて集計 ({0:N0} 行 → {1:N0} 件)。まとめる前の行は {2} / {3} シート (グレーアウト) に出力' -f $script:RawErrTotal, (Get-KindTotal 'MW|ERROR'), $MwErrRawAnalysis, $MwErrRawList))
    )
    if ($script:optGc) {
        $gcCond = ('出力する: mid フォルダー配下の gc.log で始まるファイル {0:N0} ファイル / JVM (ECS タスク) {1:N0} 個 / GC {2:N0} 回' -f $gcFiles.Length, $script:GcJvms.Count, $script:GcEventTotal)
        if ($gcUnit -gt 0) { $gcCond += (' ／ GC時系列・GCグラフの集計単位: {0}' -f $gcUnitText) }
        $conditions += , @('GC ログの解析', $gcCond)
    }
    else {
        $conditions += , @('GC ログの解析', '出力しない (-GcLog または -Section gc を指定すると、gc.log で始まるファイルを解析して GC 分析のシートを出力します)')
    }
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
        $valueStyle = $S_WRAP
        if ($cnd[0] -eq '読み込みエラー' -and $partialFiles.Length -gt 0) {
            $cnd[1] += ' (読めた範囲のみ集計。「対象ファイル」の備考を参照)'
            $valueStyle = $S_ALERT_B
        }
        Write-XlsxRow $sheet $r @($cnd[0], $cnd[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $valueStyle, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP) (Get-NoteHeight $cnd[1] 112.0 ($valueStyle -eq $S_ALERT_B))
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ データ品質', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    foreach ($note in $reportNotes.Quality) {
        $r++
        $valueStyle = $S_WRAP
        if ($note[2]) { $valueStyle = $S_ALERT_B }
        Write-XlsxRow $sheet $r @($note[0], $note[1], $null, $null, $null, $null, $null, $null) @($S_LABEL, $valueStyle, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP, $S_WRAP) (Get-NoteHeight $note[1] 112.0 ($valueStyle -eq $S_ALERT_B))
        $merges.Add(('B{0}:H{0}' -f $r))
    }

    $r += 2
    Write-XlsxRow $sheet $r @('■ 発生件数サマリー', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
    $r++
    Write-XlsxRow $sheet $r @('コンテナ', 'ECS サービス', 'APエラー', 'AP警告', 'MWエラー', 'MW警告', 'SQL 出力件数', '対象ファイル数') @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 24
    $tot = @(0, 0, 0, 0, 0, 0)
    foreach ($c in $scopeContainers) {
        foreach ($s in $scopeServices) {
            $fc = [int]$fileCounts[$c + '|' + $s]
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
            $sqlCell = $v[4]
            if (-not $script:optSql) { $sqlCell = '-'; $st[6] = $S_CENTER }
            Write-XlsxRow $sheet $r @($c, $s, $v[0], $v[1], $v[2], $v[3], $sqlCell, $v[5]) $st
        }
    }
    $r++
    $totSqlCell = $tot[4]
    $totSqlStyle = $S_INT_LABEL
    if (-not $script:optSql) { $totSqlCell = '-'; $totSqlStyle = $S_CENTER }
    Write-XlsxRow $sheet $r @('合計', $null, $tot[0], $tot[1], $tot[2], $tot[3], $totSqlCell, $tot[5]) @($S_LABEL, $S_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $totSqlStyle, $S_INT_LABEL)
    $merges.Add(('A{0}:B{0}' -f $r))
    $r++
    Write-XlsxRow $sheet $r @(('※ MWエラーは、1 行ずつ出力されたスタックトレースを 1 件にまとめた件数 (1 行マージ後) です。まとめる前の行数: {0:N0} 行 (「{1}」シート)。グラフ・原因分類別件数も 1 行マージ後の件数です。' -f $script:RawErrTotal, $MwErrRawList)) @($S_NOTE)

    if ($script:optAccess -and $accessFiles.Length -gt 0) {
        # (accesslog概要シートにも同じ表を出力する。基本レポートを選ばない実行でも HTTP 応答状況を確認できるようにするため)
        $r = Write-HttpStatusTable $sheet ($r + 2) $accessFiles $merges
        $r++
        Write-XlsxRow $sheet $r @(('※ accesslog 一覧は、XML {0:N0} 行のうち <CA_ERRORFLG> が 0 以外 (異常値: {1}) の {2:N0} 件のみ「{3}」シートに出力しています (HTTP 応答状況と「{4}」シートの件数分布は全件)。' -f $script:AccessTotal, $FlagErrorLabel, $script:AccessFlagErr, $AccessSheetName, $AccessOverviewSheet)) @($S_NOTE)
        if ($script:AccessFlagErr -gt 0) {
            $r++
            Write-XlsxRow $sheet $r @(('※ 注意: accesslog の <CA_ERRORFLG> が異常値 ({0}) の行が {1:N0} 件あります。「{2}」シートの CA_ERRORFLG 列を確認してください。' -f $FlagErrorLabel, $script:AccessFlagErr, $AccessSheetName)) @($S_ALERT_NOTE)
        }
    }

    # GC の状況 (GC 分析選択時): コンテナ × ECS サービスごと
    if ($script:optGc) {
        $r += 2
        Write-XlsxRow $sheet $r @('■ GC の状況 (GC ログ)', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
        $r++
        Write-XlsxRow $sheet $r @('コンテナ', 'ECS サービス', 'JVM 数', 'GC 回数 (停止)', 'Full GC', ('最大停止時間' + "`n" + '(ms)'), ('最低の GC' + "`n" + 'スループット (%)'), ('所見の件数' + "`n" + '(重大 / 警告)')) @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 32
        if ($script:GcJvms.Count -eq 0) {
            $r++
            Write-XlsxRow $sheet $r @('出力対象のミドルウェアログに、ファイル名が gc.log で始まるファイル (または GC のイベント) はありませんでした。') @($S_NOTE)
        }
        foreach ($c in $scopeContainers) {
            foreach ($s in $scopeServices) {
                $js = @($script:GcJvms | Where-Object { $_.Container -eq $c -and $_.Service -eq $s })
                if ($js.Length -eq 0) { continue }
                $gN = 0; $gFull = 0; $gMax = [double]::NaN; $gTp = [double]::NaN; $gCrit = 0; $gWarn = 0
                foreach ($j in $js) {
                    $gN += $j.Stats.PauseCount
                    $gFull += $j.Stats.Cnt[$GcCatFull]
                    if (-not [double]::IsNaN($j.Stats.MaxP) -and ([double]::IsNaN($gMax) -or $j.Stats.MaxP -gt $gMax)) { $gMax = $j.Stats.MaxP }
                    if (-not [double]::IsNaN($j.Stats.Throughput) -and ([double]::IsNaN($gTp) -or $j.Stats.Throughput -lt $gTp)) { $gTp = $j.Stats.Throughput }
                    foreach ($fd in $j.Findings) {
                        if ($fd[0] -eq $SevCrit) { $gCrit++ } elseif ($fd[0] -eq $SevWarn) { $gWarn++ }
                    }
                }
                $gst = @($S_TEXT, $S_TEXT, $S_INT, $S_INT, $S_INT, $S_DEC1, $S_DEC2, $S_CENTER)
                if ($gFull -gt 0) { $gst[4] = $S_INT_ALERT_B }
                if (-not [double]::IsNaN($gTp) -and [Math]::Round($gTp, 12) -lt 95) { $gst[6] = $S_DEC2_ALERT }
                if ($gCrit -gt 0) { $gst[7] = $S_SEV_CRIT } elseif ($gWarn -gt 0) { $gst[7] = $S_ALERT_C }
                $r++
                Write-XlsxRow $sheet $r @($c, $s, $js.Length, $gN, $gFull, (Get-GcCellValue $gMax), (Get-GcCellValue $gTp), ('{0} / {1}' -f $gCrit, $gWarn)) $gst
            }
        }
        $r++
        Write-XlsxRow $sheet $r @(('※ JVM (ECS タスク) ごとの評価・所見・グラフは「{0}」「{1}」「{2}」シートを参照してください。' -f $GcSheetAnalysis, $GcSheetFindings, $GcSheetChart)) @($S_NOTE)
    }

    # タスク負荷分散 (tracelog / access_log): コンテナ × ECS サービス × 集計元ごと
    if ($script:optTask -and ($taskAccessFiles.Length + $taskTraceFiles.Length) -gt 0) {
        $r += 2
        Write-XlsxRow $sheet $r @('■ タスク負荷分散 (tracelog / access_log)', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
        $r++
        Write-XlsxRow $sheet $r @('コンテナ', 'ECS サービス', '集計元', 'タスク数', 'リクエスト数', ('最大の割合 (%)' + "`n" + '(均等時の割合)'), ('偏り (最大 ÷ ' + "`n" + '均等配分)'), '判定') @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 32
        if ($taskGroups.Length -eq 0) {
            $r++
            Write-XlsxRow $sheet $r @('tracelog・access_log に、リクエストの時刻を認識できる行がありませんでした。') @($S_NOTE)
        }
        foreach ($g in $taskGroups) {
            $r++
            $hiS = $S_DEC2
            if ($g.RatioMax -ge $TaskBalanceNote) { $hiS = $S_DEC2_ALERT }
            Write-XlsxRow $sheet $r @($g.Container, $g.Service, $g.SrcLabel, $g.N, $g.Total, ('{0:N1} ({1:N1})' -f $g.MaxShare, $g.EvenShare), (Get-TaskNum $g.RatioMax), $g.Judge) @($S_TEXT, $S_TEXT, $S_WRAP, $S_INT, $S_INT, $S_CENTER, $hiS, $TaskJudgeStyles[$g.JudgeLevel])
        }
        $r++
        Write-XlsxRow $sheet $r @(('※ 分析・グラフ・1 時間ごとの表・ECS メトリクスとの突き合わせ (確認すべきタスクID) は「{0}」「{1}」「{2}」「{3}」シートを参照してください。' -f $TaskSheetAnalysis, $TaskSheetChart, $TaskSheetHourly, $TaskSheetEcs)) @($S_NOTE)
    }

    # MW アクセスログ (access_log) リクエスト区分別件数 (JMeter / ヘルスチェック / 通常リクエスト)
    if ($script:optMwAccess -and $mwAccessFiles.Length -gt 0) {
        $mwSum = Get-MwAccessCategorySummary
        $r += 2
        Write-XlsxRow $sheet $r @('■ ミドルウェア access_log リクエスト区分別件数', $null, $null, $null, $null, $null, $null, $null) @($S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION, $S_SECTION) 22
        $r++
        Write-XlsxRow $sheet $r @('リクエスト区分', '件数', '割合 (%)', '送信元IP数', '2xx', '3xx', '4xx', '5xx') @($S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER, $S_HEADER) 24
        for ($ci = 0; $ci -lt 3; $ci++) {
            $mb = $mwSum.Cats[$ci]
            $mShare = $null
            if ($mwSum.All.Total -gt 0) { $mShare = 100.0 * $mb.Total / $mwSum.All.Total }
            $mst = @($S_TEXT, $S_INT, $S_DEC2, $S_INT, $S_INT, $S_INT, $S_INT, $S_INT)
            if ($mb.B[2] -gt 0) { $mst[6] = $S_INT_ALERT }
            if ($mb.B[3] -gt 0) { $mst[7] = $S_INT_ALERT_B }
            $r++
            Write-XlsxRow $sheet $r @($MwAccessCatLabels[$ci], $mb.Total, $mShare, $mb.Ips.Count, $mb.B[0], $mb.B[1], $mb.B[2], $mb.B[3]) $mst
        }
        $r++
        $allShare = $null
        if ($mwSum.All.Total -gt 0) { $allShare = 100.0 }
        Write-XlsxRow $sheet $r @('合計', $mwSum.All.Total, $allShare, $mwSum.All.Ips.Count, $mwSum.All.B[0], $mwSum.All.B[1], $mwSum.All.B[2], $mwSum.All.B[3]) @($S_LABEL, $S_INT_LABEL, $S_DEC2, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL, $S_INT_LABEL)
        $r++
        $mwFoot = ('※ IP 別・時間帯別・ステータスコード別の集計および絞り込みは「{0}」「{1}」「{2}」「{3}」シートを参照してください。' -f $MwAccessSheetSummary, $MwAccessSheetIp, $MwAccessSheetHourly, $MwAccessSheetDetail)
        if ($mwSum.All.B[4] -gt 0) {
            $mwFoot = ('※ その他・不明 (1xx・ステータス不明) が {0:N0} 件あるため、2xx～5xx の合計はリクエスト数より少なくなります。' -f $mwSum.All.B[4]) + $mwFoot
        }
        Write-XlsxRow $sheet $r @($mwFoot) @($S_NOTE)
    }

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

    if ($script:optTrace) {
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
        elseif ($traceXmlFiles.Length -gt 0) {
            $r++
            $txNoteStyle = $S_NOTE
            if ($script:TraceXmlFlagErr -gt 0) { $txNoteStyle = $S_ALERT_NOTE }
            Write-XlsxRow $sheet $r @(('※ アプリケーションログの tracelog 内の XML は {1:N0} 行あり、うち <ErrorFlag> が 0 以外 (異常) の {2:N0} 件のみ「{0}」シートに出力しています (出力形式: {3})。' -f $TraceXmlSheetName, $script:TraceXmlTotal, $script:TraceXmlFlagErr, $traceXmlModeText)) @($txNoteStyle)
        }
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
    $graphGuide = ('エラー／警告の発生件数グラフ (時間帯別・ECS サービス別)。表示期間は{1} から最終時刻まで ({0})' -f $lastDayText, $script:WinStartPhrase)
    if ($graphSwitchable) { $graphGuide += ('。時間帯別のグラフの集計単位 ({0}) も切り替えられます' -f ($unitTexts -join ' / ')) }
    $sheetGuide = @(
        @('グラフ', $graphGuide),
        @('AP_エラー分析 / AP_警告分析', 'アプリケーションログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応'),
        @('AP_エラー一覧 / AP_警告一覧', 'アプリケーションログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)'),
        @(($MwErrMergedAnalysis + ' / MW_警告分析'), 'ミドルウェア(JBoss EAP)ログ: 同種メッセージごとの件数・発生時刻・考えられる原因・推奨対応 (エラーは、1 行ずつ出力されたスタックトレースを 1 件にまとめた 1 行マージ後)'),
        @(($MwErrMergedList + ' / MW_警告一覧'), 'ミドルウェア(JBoss EAP)ログ: 発生 1 件ごとの時刻・内容・考えられる原因 (時刻順)。エラーは 1 行マージ後で、まとめた行数・行番号の範囲・スレッド・スタックトレースを表示')
    )
    if ($script:optGc) {
        $sheetGuide += , @($GcSheetAnalysis, 'GC ログ: JVM (ECS タスク) ごとの総合評価と、GC の回数・停止時間 (平均・P95・P99・最大)・GC スループット・ヒープ使用量・割り当て速度などの統計値・JVM の設定')
        $sheetGuide += , @($GcSheetFindings, 'GC ログ: JVM ごとの状況の説明 (所見)。重要度・状況・考えられる原因・推奨対応')
        $sheetGuide += , @($GcSheetInsight, 'GC ログ: JVM ごと・観点ごと (停止時間の分布と目標・種別・G1 のフェーズ・Full GC・退避失敗・Humongous・並行マーキング・Mixed GC 後のヒープ・生存データ量・メモリリーク (GC 後ヒープの増加傾向)・オーバーヘッド・割り当て・ヒープの構成・CPU・メタスペース・安全点・再起動・access_log との突合せ) の判定と、根拠の数値・しきい値・考察・確認と対応')
        $sheetGuide += , @($GcSheetChart, ('GC ログ: JVM をプルダウンで選んで表示する時系列グラフと各グラフの読み取り・評価 (ヒープ使用量・領域別使用量・停止時間・GC 回数・GC スループット・割り当て速度/昇格速度・メタスペース・CPU 時間・停止時間の分布 (P50/P90/P99)・安全点。{0})' -f $gcUnitPhrase).Replace('。)', ')'))
        $sheetGuide += , @($GcSheetSeries, ('GC ログ: JVM ごと・{0}の集計表 (GCグラフの元データ)' -f $gcUnitPhrase).Replace('・の', 'の'))
        $sheetGuide += , @($GcSheetPause, 'GC ログ: JVM ごと・種別ごとの停止時間の統計 (回数・合計・平均・P50 / P90 / P99・最大・目標超過・分布) と並行サイクルの時間')
        $sheetGuide += , @($GcSheetTop, 'GC ログ: JVM ごとの停止時間の長い GC (時刻・種別・原因・ヒープ・G1 / Full GC のフェーズ・CPU 時間)')
        $sheetGuide += , @($GcSheetList, 'GC ログ: GC 1 回ごとの詳細 (発生時刻・種別・原因・停止時間・GC 前後のヒープ/世代/メタスペース・CPU 時間・割り当て量・昇格量。時刻順)')
        $sheetGuide += , @($GcSheetCause, 'GC ログ: JVM ごとの GC の種別・原因別の回数・停止時間と、原因の説明')
        $sheetGuide += , @($GcSheetGuide, 'GC ログ: GC の種類・指標の見方と判定基準の説明')
    }
    if ($script:optTask -and $taskGroups.Length -gt 0) {
        $sheetGuide += , @($TaskSheetAnalysis, 'tracelog・access_log: ECS サービスごとのタスクへの負荷分散の状況 (タスク数・割合・偏りの判定)、1 タスクに集中した場合 (全タスクの合計) と分散後の負荷の比較 (ピーク 1 分・ピーク 1 時間・期間全体)、所見')
        $sheetGuide += , @($TaskSheetChart, ('タスク負荷: 全サービスの比較と、サービスごとのタスク別のリクエスト数の推移・1 タスクに集中した場合と分散後の負荷の推移 ({0}ごと)・タスク別のリクエスト数 (期間全体) のグラフと表' -f $taskUnitText))
        $sheetGuide += , @($TaskSheetHourly, ('タスク負荷: サービスごと・{0}ごとのタスク別のリクエスト数 (件数が多いほど濃い色)、合計 (1 タスクに集中した場合)、偏り' -f $taskHourText))
        $sheetGuide += , @($TaskSheetEcs, 'タスク負荷: ECS メトリクス (Container Insights の CPU・メモリ) と突き合わせるための、確認すべきタスクID と時間帯 (ログの時刻・UTC)・リクエスト数、ピーク時刻のタスク別の件数、ECS タスクID と IP アドレスの対応、1 タスクに集中した場合の CPU の試算、CloudWatch での確認方法')
    }
    if ($script:optMwAccess -and $mwAccessFiles.Length -gt 0) {
        $sheetGuide += , @($MwAccessSheetSummary, 'MW アクセスログ (access_log): JMeter / ヘルスチェック / 通常リクエスト の区分別サマリーと、区分ごとのステータスコード別集計')
        $sheetGuide += , @($MwAccessSheetIp, 'MW アクセスログ: 区分 × コンテナ × サービス × 送信元IPアドレス別の集計 (オートフィルターで JMeter / ヘルスチェック / 通常リクエスト を絞り込み可能)')
        $sheetGuide += , @($MwAccessSheetHourly, 'MW アクセスログ: 区分 × 時間帯 (1 時間ごと) × コンテナ × サービス別の集計 (ステータスコード別件数付き)')
        $sheetGuide += , @($MwAccessSheetDetail, 'MW アクセスログ: 区分 × 時間帯 × コンテナ × サービス × ECS タスクID × 送信元IP × ステータスコード の詳細集計 (任意の組み合わせで絞り込み可能)')
    }
    if ($script:optSql) {
        $sheetGuide += , @('SQL一覧 / SQL集計', 'ログに出力された SQL クエリの一覧 (パラメーター ? を実値に置き換えた、そのまま実行できる形式。出力時刻・ファイル・行番号) と、同一 SQL ごとの集計')
    }
    if ($script:optTrace) {
        $sheetGuide += , @($TraceSheetName, ('ファイル名に {0} を含むログから抽出した、{1} を含み、かつ {2} を含む行の一覧 (出力日時・ファイル・行番号)' -f $TraceFileWord, $TraceRequired, ($TraceKeywords -join ' / ')))
        if ($traceXmlFiles.Length -gt 0) {
            $sheetGuide += , @($TraceXmlSheetName, ('アプリケーションログの {0} に含まれる XML (CA Dump!! 等) のうち <ErrorFlag> が 0 以外 (異常) の行の一覧 ({1}。XML 内の <ErrorFlag> を専用列に強調表示。正常な行は出力しない)' -f $TraceFileWord, $traceXmlModeText))
            $sheetGuide += , @($TraceXmlOverviewSheet, ('{0} の概要: <ErrorFlag> の値ごとの件数と、1 時間ごとの件数分布 (一覧の出力上限に関係なく全件を集計)' -f $TraceXmlSheetName))
        }
    }
    if ($script:optAccess) {
        $sheetGuide += , @($AccessSheetName, ('ファイル名に {0} を含むアプリケーションログの XML のうち <CA_ERRORFLG> が 0 以外 (異常) の行の一覧 ({1}。1 件 1 行。正常な行は出力しない)' -f $AccessFileWord, $accessXmlModeText))
        $sheetGuide += , @($AccessOverviewSheet, ('{0} の概要: HTTP 応答状況 (サマリーと同じ表)、<CA_ERRORFLG> の値ごとの件数と、1 時間ごとの件数分布 (一覧の出力上限に関係なく全件を集計)' -f $AccessSheetName))
    }
    if ($hasSearch) {
        $sheetGuide += , @('検索結果', '-SearchText で指定した文字列を含む行の一覧 (時刻・ファイル・行番号)')
    }
    $sheetGuide += , @('グラフデータ', 'グラフの元データ (表示期間 (対象期間の開始時刻から最終時刻まで) の ECS サービス別件数・集計単位ごとの時間帯別件数)')
    if ($script:optTask -and $taskGroups.Length -gt 0) { $sheetGuide += , @($TaskSheetData, 'タスク負荷グラフの元データ (全サービスの比較・サービスごとのタスク別の時系列)') }
    $sheetGuide += , @('対象ファイル', '読み込んだログファイルの一覧 (ログ形式・行数・期間・件数)')
    $sheetGuide += , @(($MwErrRawAnalysis + ' / ' + $MwErrRawList), 'グレーアウト (参考): ミドルウェアログのエラーの、1 行マージ前の分析・一覧 (ログ 1 行ごと)')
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
    if ($script:RawErrTotal -gt $MaxDetailRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: MWエラーの 1 行マージ前の行は {0:N0} 行のうち {1:N0} 行のみ {2}シートに出力しています。' -f $script:RawErrTotal, $MaxDetailRows, $MwErrRawList)) @($S_ALERT_NOTE)
    }
    if ($script:optGc -and $script:GcListTotal -gt $script:GcListRows.Count) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: GC一覧 は {0:N0} 行のうち {1:N0} 行のみ {2}シートに出力しています (分析・時系列・グラフは全件を反映)。' -f $script:GcListTotal, $script:GcListRows.Count, $GcSheetList)) @($S_ALERT_NOTE)
    }
    if ($script:optSql -and $script:SqlTotal -gt $MaxSqlRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: SQL は {0:N0} 件のうち {1:N0} 件のみ SQL一覧シートに出力しています (SQL集計は全件を反映)。' -f $script:SqlTotal, $MaxSqlRows)) @($S_ALERT_NOTE)
    }
    if ($script:optTrace -and $script:TraceTotal -gt $MaxTraceRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: tracelog 抽出は {0:N0} 行のうち {1:N0} 行のみ {2}シートに出力しています (抽出行数は全件を反映)。' -f $script:TraceTotal, $MaxTraceRows, $TraceSheetName)) @($S_ALERT_NOTE)
    }
    if ($script:optTrace -and $script:TraceXmlFlagErr -gt $script:MaxTraceXmlRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: tracelog XML は ErrorFlag 異常の {0:N0} 件のうち {1:N0} 件のみ {2}シートに出力しています ({3}。{4}シートの件数分布は全件を反映)。' -f $script:TraceXmlFlagErr, $script:MaxTraceXmlRows, $TraceXmlSheetName, $traceXmlLimitText, $TraceXmlOverviewSheet)) @($S_ALERT_NOTE)
    }
    if ($script:optAccess -and $script:AccessFlagErr -gt $script:MaxAccessRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: accesslog は CA_ERRORFLG 異常の {0:N0} 件のうち {1:N0} 件のみ {2}シートに出力しています ({3}。{4}シートの件数分布は全件を反映)。' -f $script:AccessFlagErr, $script:MaxAccessRows, $AccessSheetName, $accessLimitText, $AccessOverviewSheet)) @($S_ALERT_NOTE)
    }
    if ($script:optMwAccess -and $script:MwAccessDetailTruncated) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: {0} は {1:N0} 行のうち {2:N0} 行のみ出力しています (集計・IP別・時間帯別は全件を反映)。' -f $MwAccessSheetDetail, $script:MwAccessDetailTotalRows, $MaxMwAccessRows)) @($S_ALERT_NOTE)
    }
    if ($script:SearchTotal -gt $MaxSearchRows) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: 検索結果は {0:N0} 行のうち {1:N0} 行のみ 検索結果シートに出力しています (一致行数は全件を反映)。' -f $script:SearchTotal, $MaxSearchRows)) @($S_ALERT_NOTE)
    }
    if ($partialFiles.Length -gt 0) {
        $r++
        Write-XlsxRow $sheet $r @(('※ 注意: {0} ファイルで読み込みエラーが発生しました。「対象ファイル」シートの備考を確認してください。' -f $partialFiles.Length)) @($S_ALERT_NOTE)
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
    # 表示期間は終了日の 1 つに固定 (GraphPeriodNo は常に 1)
    $graphNames.Add(@{ Name = 'GraphPeriodNo'; Sheet = $null; F = '1' })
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
    for ($b = 0; $b -lt $nShow; $b++) { $timeCatCache[$b] = ([datetime]::new($unitInit.First + [long]($s0 + $b) * $unitInit.Ticks)).ToString($unitInit.Format) }
    $svcCatCache = [string[]]$scopeServices

    $chartWidths = New-Object double[] 24
    for ($i = 0; $i -lt 24; $i++) { $chartWidths[$i] = 9.5 }
    # 先頭 3 行 (タイトル・注記・切り替え) を固定し、開いたときに切り替えのプルダウンを選択した状態にする
    $activeCell = 'F3'
    if ($graphSwitchable) { $activeCell = 'C3' }
    $sheet = Open-XlsxSheet -Zip $xlsx -Name 'グラフ' -ColWidths $chartWidths -FreezeRow 3 -ActiveCell $activeCell
    $sheet.Def.TitleRow = 0                              # 印刷タイトルは設定しない
    Write-XlsxRow $sheet 1 @('エラー・警告 発生件数グラフ') @($S_TITLE) 27
    Write-XlsxRow $sheet 2 @(('{0} ／ ログ期間: {1} (元データは「{2}」シート)' -f $scopeNote, $logPeriodText, $dataSheetName)) @($S_NOTE)
    # 3 行目: 集計単位 (C3。選択肢が 1 つの場合は表示のみ) と表示期間 (F3:G3 を結合) のプルダウン
    $hint = ('← ▼ から選ぶと集計単位が切り替わります。{0}' -f $periodRuleText)
    if ($graphOutside -gt 0) { $hint += (' ／ 表示の開始時刻より前のエラー・警告 {0:N0} 件はグラフの対象外です' -f $graphOutside) }
    $unitStyle = $S_UNIT_INPUT
    if (-not $graphSwitchable) {
        $unitStyle = $S_UNIT_LABEL
        if ($droppedUnits.Count -gt 0) { $hint += (' (ログ期間が長いため、集計単位は {0} のみ)' -f $bucketText) }
    }
    $periodCellText = ('{0} {1} ～' -f $periodSel.Text, ([datetime]::new($periodSel.Start)).ToString('MM/dd H:mm'))
    Write-XlsxRow $sheet 3 @('時間帯の集計単位', $null, $bucketText, $null, '表示期間', $periodCellText, $null, $null, $hint) @($S_UNIT_LABEL, -1, $unitStyle, -1, $S_UNIT_LABEL, $S_UNIT_LABEL, $S_UNIT_LABEL, -1, $S_NOTE) 24
    $dvFormat = '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{0}" error="一覧から選択してください。" promptTitle="{0}" prompt="{1}" sqref="{2}"><formula1>"{3}"</formula1></dataValidation>'
    $validations = New-Object System.Collections.Generic.List[string]
    if ($graphSwitchable) {
        $validations.Add(($dvFormat -f '時間帯の集計単位', ('{0} から選ぶと、時間帯別のグラフの集計単位が切り替わります。' -f ($unitTexts -join ' / ')), 'C3', ($unitTexts -join ',')))
    }
    # 表示期間 (F3:G3) は対象期間の開始時刻に固定のため、入力規則 (プルダウン) は設けない
    $validationXml = $null
    if ($validations.Count -gt 0) { $validationXml = ('<dataValidations count="{0}">' -f $validations.Count) + ($validations.ToArray() -join '') + '</dataValidations>' }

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
    function Get-AnalysisRows {
        # 分析シートの行 (同種メッセージの集約グループを件数の多い順に並べる)
        param($Groups)
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        $list = @($Groups | Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'First' })
        foreach ($g in $list) {
            $exText = $g.Exception
            if ($g.Root.Length -gt 0 -and $g.Root -ne $g.Exception) {
                if ($exText.Length -gt 0) { $exText = $exText + "`n" + '根本原因: ' + $g.Root } else { $exText = '根本原因: ' + $g.Root }
            }
            $rows.Add(@($g.Container, $g.Service, $g.Count, $g.First, $g.Last, (Get-PeakText $g.Minutes), $g.Level, $g.Logger,
                    $g.Message, $exText, $g.Category, $g.Cause, $g.Action, ('{0} ({1}行目)' -f $g.SampleFile, $g.SampleLine)))
        }
        return , $rows
    }
    function Get-AnalysisColumns {
        param([string]$Word, [string]$MessageHeader)
        if (-not $MessageHeader) { $MessageHeader = $Word + 'の内容 (代表メッセージ)' }
        return @(
            @{ H = 'No'; W = 6; S = $script:S_INT; I = -1 },
            @{ H = 'コンテナ'; W = 9; S = $script:S_CENTER; I = 0 },
            @{ H = 'ECS サービス'; W = 13; S = $script:S_TEXT; I = 1 },
            @{ H = '件数'; W = 9; S = $script:S_INT; I = 2 },
            @{ H = '初回発生時刻'; W = 23; S = $script:S_DT; I = 3 },
            @{ H = '最終発生時刻'; W = 23; S = $script:S_DT; I = 4 },
            @{ H = ('最多発生時間帯' + "`n" + '(' + $script:bucketText + '単位)'); W = 25; S = $script:S_TEXT; I = 5 },
            @{ H = 'レベル'; W = 9; S = $script:S_ALERT_C; I = 6 },
            @{ H = 'ロガー'; W = 30; S = $script:S_WRAP; I = 7 },
            @{ H = $MessageHeader; W = 60; S = $script:S_WRAP; I = 8 },
            @{ H = '例外クラス / 根本原因'; W = 40; S = $script:S_WRAP; I = 9 },
            @{ H = '原因分類'; W = 24; S = $script:S_ALERT_B; I = 10 },
            @{ H = '考えられる原因'; W = 60; S = $script:S_WRAP; I = 11 },
            @{ H = '推奨対応'; W = 55; S = $script:S_WRAP; I = 12 },
            @{ H = '代表ログ (ファイル・行)'; W = 38; S = $script:S_WRAP; I = 13 }
        )
    }
    function Get-ListColumns {
        # 一覧シートの列。Merged: 1 行マージ後の MW エラー (マージした行数・行番号の範囲・スレッド・最終行の時刻を加える)
        param([string]$Word, [bool]$IsMw, [bool]$Merged)
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'No'; W = 7; S = $script:S_INT; I = -1 })
        $cols.Add(@{ H = '発生時刻'; W = 23; S = $script:S_DT; I = 0 })
        if ($Merged) { $cols.Add(@{ H = ('最終行の時刻' + "`n" + '(まとめた最後の行)'); W = 23; S = $script:S_DT; I = 18 }) }
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $script:S_CENTER; I = 1 })
        $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $script:S_TEXT; I = 2 })
        if ($IsMw) {
            $cols.Add(@{ H = 'ECS タスクID'; W = 36; S = $script:S_TEXT; I = 3 })
            $cols.Add(@{ H = 'ログファイル'; W = 52; S = $script:S_TEXT; I = 4 })
        }
        else {
            $cols.Add(@{ H = 'ログファイル'; W = 34; S = $script:S_TEXT; I = 4 })
        }
        if ($Merged) {
            $cols.Add(@{ H = ('行番号' + "`n" + '(開始)'); W = 9; S = $script:S_INT; I = 5 })
            $cols.Add(@{ H = ('行番号' + "`n" + '(終了)'); W = 9; S = $script:S_INT; I = 15 })
            $cols.Add(@{ H = ('まとめた' + "`n" + '行数'); W = 9; S = $script:S_INT; I = 16 })
        }
        else {
            $cols.Add(@{ H = '行番号'; W = 9; S = $script:S_INT; I = 5 })
        }
        $cols.Add(@{ H = 'レベル'; W = 9; S = $script:S_ALERT_C; I = 6 })
        $cols.Add(@{ H = 'ロガー'; W = 32; S = $script:S_WRAP; I = 7 })
        if ($Merged) { $cols.Add(@{ H = 'スレッド'; W = 24; S = $script:S_WRAP; I = 17 }) }
        if ($Merged) { $cols.Add(@{ H = ($Word + 'の内容 (先頭行)'); W = 70; S = $script:S_WRAP; I = 8 }) }
        else { $cols.Add(@{ H = ($Word + 'の内容 (メッセージ)'); W = 70; S = $script:S_WRAP; I = 8 }) }
        $cols.Add(@{ H = '例外クラス'; W = 40; S = $script:S_WRAP; I = 9 })
        $cols.Add(@{ H = '根本原因 (Caused by)'; W = 45; S = $script:S_WRAP; I = 10 })
        # 詳細は折り返さず 1 行表示 (右隣の列が常に値を持つため、列幅を超えた分は表示されない。全文はセル選択で確認)
        if ($Merged) { $cols.Add(@{ H = ('詳細 (2 行目以降のスタックトレース)' + "`n" + '※全文はセルを選択して確認'); W = 60; S = $script:S_TEXT; I = 14 }) }
        else { $cols.Add(@{ H = ('詳細 (スタックトレース抜粋)' + "`n" + '※全文はセルを選択して確認'); W = 50; S = $script:S_TEXT; I = 14 }) }
        $cols.Add(@{ H = '原因分類'; W = 24; S = $script:S_ALERT_B; I = 11 })
        $cols.Add(@{ H = '考えられる原因'; W = 60; S = $script:S_WRAP; I = 12 })
        $cols.Add(@{ H = '推奨対応'; W = 55; S = $script:S_WRAP; I = 13 })
        return , $cols.ToArray()
    }
    $mergeRuleText = ('1 行ずつ別のログとして出力されたスタックトレース (JBoss の [stderr] など) を 1 件にまとめて表示 (Java のスタックトレースの形式 (at 行・... N more・Caused by: など) と、同じログファイル・レベル・ロガー・スレッド、連続する行番号、同じ発生時刻の行をまとめる)')

    foreach ($kc in $kindClasses) {
        $total = Get-KindTotal $kc.Key
        $merged = ($kc.Key -eq 'MW|ERROR')

        # --- 分析シート (同種メッセージごと) ---
        $kp = $kc.Key.Split('|')
        $grpRows = Get-AnalysisRows @($script:Groups.Values | Where-Object { $_.Kind -eq $kp[0] -and $_.Class -eq $kp[1] })
        $cols = Get-AnalysisColumns $kc.Word
        $warnNote = ''
        if ($kp[1] -eq 'WARN') { $cols = Expand-WarningColumns $grpRows $cols ([ref]$warnNote) }
        $note = ('{0} ／ {1:N0} 件 ({2:N0} 種類) ／ 同種のメッセージを集約し、件数の多い順に表示' -f $scopeNote, $total, $grpRows.Count)
        if ($merged) {
            $cols = Get-AnalysisColumns $kc.Word ($kc.Word + 'の内容 (代表メッセージ: スタックトレースの先頭行)')
            $note2 = ('※ {0}。まとめる前の行 ({1:N0} 行) の集計は「{2}」シート (グレーアウト) を参照' -f $mergeRuleText, $script:RawErrTotal, $MwErrRawAnalysis)
            Write-TableSheet -Zip $xlsx -Name $MwErrMergedAnalysis -Title ($kc.Long + '分析 (1 行マージ後)') -Note $note -NoteIsAlert $false -Columns $cols -Rows $grpRows -Note2 $note2
        }
        else {
            Write-TableSheet -Zip $xlsx -Name ($kc.Sheet + '分析') -Title ($kc.Long + '分析') -Note $note -NoteIsAlert $false -Columns $cols -Rows $grpRows -Note2 $warnNote
        }

        # --- 一覧シート (発生 1 件ごと・時刻順) ---
        if ($merged) { $items = Get-TimeSortedRows $script:Details[$kc.Key] 19 } else { $items = Get-TimeSortedRows $script:Details[$kc.Key] }
        $cols = Get-ListColumns $kc.Word $kc.IsMw $merged
        $warnNote = ''
        if ($kp[1] -eq 'WARN') { $cols = Expand-WarningColumns $items $cols ([ref]$warnNote) }
        $noteAlert = $false
        if ($total -gt $items.Length) {
            $note = ('{0} ／ 注意: {1:N0} 件のうち {2:N0} 件のみ出力 (上限 -MaxDetailRows。全件の傾向は分析シートを参照)' -f $scopeNote, $total, $items.Length)
            $noteAlert = $true
        }
        else {
            $note = ('{0} ／ {1:N0} 件 ／ 発生時刻順' -f $scopeNote, $total)
        }
        if ($merged) {
            $note2 = ('※ {0}。まとめる前の行 ({1:N0} 行) は「{2}」シート (グレーアウト) を参照' -f $mergeRuleText, $script:RawErrTotal, $MwErrRawList)
            Write-TableSheet -Zip $xlsx -Name $MwErrMergedList -Title ($kc.Long + '一覧 (1 行マージ後)') -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items -Note2 $note2
        }
        else {
            Write-TableSheet -Zip $xlsx -Name ($kc.Sheet + '一覧') -Title ($kc.Long + '一覧') -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items -Note2 $warnNote
        }
    }
    } # end if ($script:optCore)

    # ===== GC ログ (GC 分析選択時) =====
    $gcChartSheetNo = 0
    $gcAnchors = New-Object System.Text.StringBuilder
    $gcChartXmls = New-Object System.Collections.Generic.List[string]
    if ($script:optGc) {
        $gcAll = $script:GcJvms.ToArray()      # (@() で List を配列にすると Windows PowerShell 5.1 で失敗することがあるため ToArray を使う)
        $gcScopeNote = ('{0} ／ GC ログ (mid 配下の gc.log*) {1:N0} ファイル ／ JVM (ECS タスク) {2:N0} 個' -f $scopeNote, $gcFiles.Length, $gcAll.Length)
        $fmtTime = { param($t) if ($t -gt 0) { [datetime]::new([long]$t) } else { $null } }

        # --- GC分析: JVM ごとの総合評価・統計値・JVM の設定 ---
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($j in $gcAll) {
            $st = $j.Stats
            $c = $st.Cnt
            $sevCnt = @(0, 0, 0, 0)
            foreach ($fd in $j.Findings) { $sevCnt[[int]$fd[0]]++ }
            $top = @($j.Findings | Where-Object { $_[0] -ge $SevNote } | Sort-Object @{ Expression = { $_[0] }; Descending = $true } | Select-Object -First 3 | ForEach-Object { '[' + $SevLabels[$_[0]] + '] ' + $_[1] })
            $lifeText = ('起動 {0} 回 / 再起動 {1} 回 / 停止 {2} 回' -f $j.Starts.Count, $j.Restarts.Count, $j.Exits.Count)
            $heapNote = '設定値'
            if ($j.HeapMaxEstimated) { $heapNote = '推定 (確保済みの最大値)' } elseif ([double]::IsNaN($j.HeapMax)) { $heapNote = '不明' }
            elseif ($j.HeapMaxConfigured) { $heapNote = '構成前提' }
            $liveRatio = [double]::NaN
            if (-not [double]::IsNaN($st.LiveMax) -and -not [double]::IsNaN($j.HeapMax) -and $j.HeapMax -gt 0) { $liveRatio = $st.LiveMax / $j.HeapMax * 100 }
            $fail = $st.Evac + $st.PromoFail + $st.CmFail + $st.MarkAbort
            $hours = [double]::NaN
            if ($st.ElapsedMs -gt 0) { $hours = $st.ElapsedMs / 3600000 }
            $trend = [double]::NaN
            if (-not [double]::IsNaN($st.Slope) -and -not [double]::IsNaN($st.R2) -and $st.R2 -ge 0.6) { $trend = $st.Slope }
            # セルごとのスタイル (評価の高い値を強調する)
            $sFull = $S_INT; if ($c[$GcCatFull] -gt 0) { $sFull = $S_INT_ALERT_B }
            $sTp = $S_DEC2; if (-not [double]::IsNaN($st.Throughput) -and $st.Throughput -lt 95) { $sTp = $S_DEC2_ALERT }
            $sMax = $S_DEC1; if (-not [double]::IsNaN($st.MaxP) -and $st.MaxP -ge 1000) { $sMax = $S_DEC1_ALERT }
            $sLive = $S_DEC1; if (-not [double]::IsNaN($liveRatio) -and $liveRatio -ge 70) { $sLive = $S_DEC1_ALERT }
            $sFail = $S_INT; if ($fail -gt 0) { $sFail = $S_INT_ALERT_B }
            # メモリリークの判定 (Get-GcLeakAssessment。判定できない場合もその旨を書く)
            $leakShort = ''; $sLeak = $S_WRAP
            if ($null -ne $j.Leak) {
                $leakShort = [string]$j.Leak.Short
                if ($j.Leak.Status -ceq 'Leak' -or $j.Leak.Status -ceq 'Sign') { $sLeak = $S_ALERT_B }
            }
            $rows.Add(@(
                    (Get-GcAssessText $j), $j.Container, $j.Service, $j.Task, $j.Gc, $j.Version, $j.Cpus,
                    (Get-GcCellValue $j.HeapMax), $heapNote, (& $fmtTime $j.First), (& $fmtTime $j.Last), (Get-GcCellValue $hours), $lifeText,
                    $st.PauseCount, $c[$GcCatYoung], $c[$GcCatMixed], $c[$GcCatFull], $c[$GcCatConcPause], $c[$GcCatOther], $st.ConcCnt,
                    ($st.PauseSum / 1000), (Get-GcCellValue $st.PauseAvg), (Get-GcCellValue $st.P95), (Get-GcCellValue $st.P99), (Get-GcCellValue $st.MaxP),
                    (& $fmtTime $st.MaxPTicks), (($st.MaxPType + ' ' + $st.MaxPCause).Trim()),
                    (Get-GcCellValue $st.Throughput), (Get-GcCellValue $st.WorstTp),
                    (Get-GcCellValue $st.AllocRate), (Get-GcCellValue $st.PromoRate),
                    (Get-GcCellValue $st.HaMin), (Get-GcCellValue $st.HaAvg), (Get-GcCellValue $st.HaMax),
                    (Get-GcCellValue $st.LiveMax), (Get-GcCellValue $liveRatio), (Get-GcCellValue $trend), (Get-GcCellValue $st.MetaMax),
                    $fail, ('{0} / {1} / {2}' -f $sevCnt[3], $sevCnt[2], $sevCnt[1]), ($top -join "`n"),
                    ($j.Files.ToArray() -join "`n"), $j.ConfigText,
                    (Get-GcAssessStyle $j), $sFull, $sTp, $sMax, $sLive, $sFail,
                    $leakShort, $sLeak
                ))
        }
        $cols = @(
            @{ H = 'No'; W = 5; S = $S_INT; I = -1 },
            @{ H = '総合評価'; W = 10; S = $S_CENTER; I = 0; SI = 43 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 },
            @{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 2 },
            @{ H = 'ECS タスクID'; W = 34; S = $S_TEXT; I = 3 },
            @{ H = 'GC 方式'; W = 14; S = $S_WRAP; I = 4 },
            @{ H = 'Java バージョン'; W = 16; S = $S_WRAP; I = 5 },
            @{ H = 'CPU'; W = 12; S = $S_WRAP; I = 6 },
            @{ H = ('最大ヒープ' + "`n" + '(MB)'); W = 10; S = $S_DEC1; I = 7 },
            @{ H = ('最大ヒープ' + "`n" + 'の確認'); W = 12; S = $S_WRAP; I = 8 },
            @{ H = 'ログ開始'; W = 20; S = $S_DT_MIN; I = 9 },
            @{ H = 'ログ終了'; W = 20; S = $S_DT_MIN; I = 10 },
            @{ H = ('期間' + "`n" + '(時間)'); W = 9; S = $S_DEC1; I = 11 },
            @{ H = ('JVM の起動・' + "`n" + '再起動・停止'); W = 18; S = $S_WRAP; I = 12 },
            @{ H = ('GC 回数' + "`n" + '(停止)'); W = 9; S = $S_INT; I = 13 },
            @{ H = 'Young GC'; W = 9; S = $S_INT; I = 14 },
            @{ H = 'Mixed GC'; W = 9; S = $S_INT; I = 15 },
            @{ H = 'Full GC'; W = 8; S = $S_INT; I = 16; SI = 44 },
            @{ H = ('Remark・' + "`n" + 'Cleanup 等'); W = 10; S = $S_INT; I = 17 },
            @{ H = ('その他の' + "`n" + '停止'); W = 8; S = $S_INT; I = 18 },
            @{ H = ('並行' + "`n" + 'サイクル'); W = 8; S = $S_INT; I = 19 },
            @{ H = ('停止時間' + "`n" + '合計 (秒)'); W = 10; S = $S_DEC2; I = 20 },
            @{ H = ('平均停止' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 21 },
            @{ H = ('P95' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 22 },
            @{ H = ('P99' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 23 },
            @{ H = ('最大停止' + "`n" + '(ms)'); W = 10; S = $S_DEC1; I = 24; SI = 46 },
            @{ H = '最大停止の時刻'; W = 20; S = $S_DT_MIN; I = 25 },
            @{ H = '最大停止の種別・原因'; W = 30; S = $S_WRAP; I = 26 },
            @{ H = ('GC' + "`n" + 'スループット (%)'); W = 11; S = $S_DEC2; I = 27; SI = 45 },
            @{ H = ('最低スループット' + "`n" + '(10 分間, %)'); W = 12; S = $S_DEC2; I = 28 },
            @{ H = ('割り当て速度' + "`n" + '平均 (MB/秒)'); W = 11; S = $S_DEC1; I = 29 },
            @{ H = ('昇格速度' + "`n" + '平均 (MB/秒)'); W = 11; S = $S_DEC2; I = 30 },
            @{ H = ('GC 後ヒープ' + "`n" + '最小 (MB)'); W = 10; S = $S_DEC1; I = 31 },
            @{ H = ('GC 後ヒープ' + "`n" + '平均 (MB)'); W = 10; S = $S_DEC1; I = 32 },
            @{ H = ('GC 後ヒープ' + "`n" + '最大 (MB)'); W = 10; S = $S_DEC1; I = 33 },
            @{ H = ('生存データ量' + "`n" + 'の推定 (MB)'); W = 11; S = $S_DEC1; I = 34 },
            @{ H = ('最大ヒープ' + "`n" + 'に対する割合 (%)'); W = 12; S = $S_DEC1; I = 35; SI = 47 },
            @{ H = ('増加傾向' + "`n" + '(MB/時)'); W = 10; S = $S_DEC1; I = 36 },
            @{ H = ('メモリリーク' + "`n" + 'の判定'); W = 16; S = $S_WRAP; I = 49; SI = 50 },
            @{ H = ('メタスペース' + "`n" + '最大 (MB)'); W = 11; S = $S_DEC1; I = 37 },
            @{ H = ('退避失敗・' + "`n" + '昇格失敗等'); W = 10; S = $S_INT; I = 38; SI = 48 },
            @{ H = ('所見 (重大 /' + "`n" + '警告 / 注意)'); W = 12; S = $S_CENTER; I = 39 },
            @{ H = '主な所見 (詳細は GC所見シート)'; W = 45; S = $S_WRAP; I = 40 },
            @{ H = 'GC ログファイル'; W = 40; S = $S_WRAP; I = 41 },
            @{ H = ('JVM の設定' + "`n" + '(GC ログの先頭の情報)'); W = 60; S = $S_TEXT; I = 42 }
        )
        $note = ('{0} ／ GC {1:N0} 回 ／ 総合評価は所見の最も高い重要度 (重大 / 警告 / 注意 / 良好 / 評価不可)。各指標の見方は「{2}」シートを参照' -f $gcScopeNote, $script:GcEventTotal, $GcSheetGuide)
        if ($gcAll.Length -eq 0) { $note = ('{0} ／ 出力対象のミドルウェアログに、ファイル名が gc.log で始まるファイル (または GC のイベント) はありませんでした。' -f $scopeNote) }
        Write-TableSheet -Zip $xlsx -Name $GcSheetAnalysis -Title 'GC 分析 (JVM ごとの評価)' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

        # --- GC所見: JVM ごとの状況の説明 (重要度の高い順) ---
        $fRows = New-Object System.Collections.Generic.List[object]
        foreach ($j in $gcAll) {
            $k = 0
            foreach ($fd in $j.Findings) {
                $fRows.Add([pscustomobject]@{
                        Sev = [int]$fd[0]; No = $j.No; K = $k
                        Row = @($SevLabels[[int]$fd[0]], $j.Container, $j.Service, $j.Task, $fd[1], $fd[2], $fd[3], $fd[4], $fd[5], $SevStyles[[int]$fd[0]])
                    })
                $k++
            }
        }
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($x in @($fRows | Sort-Object @{ Expression = 'Sev'; Descending = $true }, @{ Expression = 'No' }, @{ Expression = 'K' })) { $rows.Add($x.Row) }
        $cols = @(
            @{ H = 'No'; W = 5; S = $S_INT; I = -1 },
            @{ H = '重要度'; W = 8; S = $S_CENTER; I = 0; SI = 9 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 },
            @{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 2 },
            @{ H = 'ECS タスクID'; W = 34; S = $S_WRAP; I = 3 },
            @{ H = '項目'; W = 24; S = $S_ALERT_B; I = 4 },
            @{ H = '状況 (詳細な説明)'; W = 80; S = $S_WRAP; I = 5 },
            @{ H = '考えられる原因'; W = 55; S = $S_WRAP; I = 6 },
            @{ H = '推奨対応'; W = 55; S = $S_WRAP; I = 7 },
            @{ H = '関連する時刻'; W = 22; S = $S_WRAP; I = 8 }
        )
        $sevSum = @(0, 0, 0, 0)
        foreach ($x in $fRows) { $sevSum[$x.Sev]++ }
        $note = ('{0} ／ 所見 {1:N0} 件 (重大 {2:N0} / 警告 {3:N0} / 注意 {4:N0} / 情報 {5:N0}) ／ 重要度の高い順' -f $gcScopeNote, $fRows.Count, $sevSum[3], $sevSum[2], $sevSum[1], $sevSum[0])
        $note2 = ('※ 判定は GC ログの値に基づく目安です (最大ヒープが GC ログにない場合は評価の前提 (構成前提) の値で補い、その旨を記載しています)。判定基準は「{0}」シートを参照してください。同じ時刻のミドルウェアログ ({1}) やアクセス状況とあわせて確認してください。' -f $GcSheetGuide, $MwErrMergedList)
        Write-TableSheet -Zip $xlsx -Name $GcSheetFindings -Title 'GC 所見 (状況の説明)' -Note $note -NoteIsAlert ($sevSum[3] -gt 0) -Columns $cols -Rows $rows -Note2 $note2

        # --- GC考察: JVM ごと・観点ごとの判定 (根拠の数値・しきい値・考察・確認と対応) ---
        $insRows = New-Object 'System.Collections.Generic.List[object[]]'
        $insCnt = @(0, 0, 0, 0, 0)          # 評価不可 / 良好 / 注意 / 警告 / 重大
        foreach ($j in $gcAll) {
            if ($null -eq $j.Insights) { $j.Insights = Get-GcInsights $j $gcSeriesRows $gcUnitText }
            foreach ($it in $j.Insights) {
                $lvl = [int]$it.Level
                $insCnt[$lvl + 1]++
                $insRows.Add(@($j.No, (Get-GcLevelText $lvl), $j.Container, $j.Service, $j.Task, $it.Aspect, $it.Evidence, $it.Threshold, $it.Discussion, $it.Action, (Get-GcLevelStyle $lvl)))
            }
        }
        $cols = @(
            @{ H = 'JVM No'; W = 7; S = $S_INT; I = 0 },
            @{ H = '判定'; W = 9; S = $S_CENTER; I = 1; SI = 10 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 2 },
            @{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 3 },
            @{ H = 'ECS タスクID'; W = 20; S = $S_WRAP; I = 4 },
            @{ H = '観点'; W = 22; S = $S_ALERT_B; I = 5 },
            @{ H = '根拠 (GC ログの数値)'; W = 60; S = $S_WRAP; I = 6 },
            @{ H = '判定のしきい値'; W = 40; S = $S_WRAP; I = 7 },
            @{ H = '考察'; W = 70; S = $S_WRAP; I = 8 },
            @{ H = '確認・対応'; W = 50; S = $S_WRAP; I = 9 }
        )
        $note = ('{0} ／ {1:N0} 観点 (重大 {2:N0} / 警告 {3:N0} / 注意 {4:N0} / 良好 {5:N0} / 評価不可 {6:N0}) ／ JVM ごとに観点の順' -f $gcScopeNote, $insRows.Count, $insCnt[4], $insCnt[3], $insCnt[2], $insCnt[1], $insCnt[0])
        $note2 = ('※ 判定は GC ログの値と「判定のしきい値」(-GcRuleFile・-GcPauseTargetMs で変更可。GC所見と共通の項目は同じ基準) に基づく目安です。GC ログにない値を評価の前提で補った項目には「(構成前提)」と記載しています。「評価不可」は根拠となるログの項目がない観点で、必要なログの設定を「確認・対応」に示します。区間の値は{0}ごとの集計です。' -f $gcUnitText)
        Write-TableSheet -Zip $xlsx -Name $GcSheetInsight -Title 'GC 考察 (観点ごとの判定と根拠)' -Note $note -NoteIsAlert ($insCnt[4] -gt 0) -Columns $cols -Rows $insRows -Note2 $note2


        # --- GC時系列の列の定義 (GCグラフの系列が列の位置を参照するため、グラフより先に作成する) ---
        $gcAnySp = $false
        $gcAnyAcc = $false
        foreach ($j in $gcAll) { if ($j.HasSp) { $gcAnySp = $true } }
        foreach ($r in $gcSeriesRows) { if ($null -ne $r[45]) { $gcAnyAcc = $true; break } }
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'JVM No'; W = 7; S = $S_INT; I = 0 })
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
        $cols.Add(@{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 2 })
        $cols.Add(@{ H = 'ECS タスクID'; W = 34; S = $S_TEXT; I = 3 })
        $startHdr = '開始時刻'
        if ($gcUnitPhrase) { $startHdr += ("`n(" + $gcUnitPhrase + ')') }
        $cols.Add(@{ H = $startHdr; W = 17; S = $S_DT_MIN; I = 4 })
        $cols.Add(@{ H = ('GC 回数' + "`n" + '(停止)'); W = 9; S = $S_INT; I = 5 })
        $cols.Add(@{ H = 'Young GC'; W = 8; S = $S_INT; I = 6 })
        $cols.Add(@{ H = 'Mixed GC'; W = 8; S = $S_INT; I = 7 })
        $cols.Add(@{ H = 'Full GC'; W = 8; S = $S_INT; I = 8 })
        $cols.Add(@{ H = ('Remark・' + "`n" + 'Cleanup 等'); W = 9; S = $S_INT; I = 9 })
        $cols.Add(@{ H = ('その他の' + "`n" + '停止'); W = 8; S = $S_INT; I = 10 })
        $cols.Add(@{ H = ('並行' + "`n" + 'サイクル'); W = 8; S = $S_INT; I = 11 })
        $cols.Add(@{ H = ('停止時間' + "`n" + '合計 (ms)'); W = 10; S = $S_DEC1; I = 12 })
        $cols.Add(@{ H = ('最大停止' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 13 })
        $cols.Add(@{ H = ('平均停止' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 14 })
        $cols.Add(@{ H = ('GC スループ' + "`n" + 'ット (%)'); W = 10; S = $S_DEC2; I = 15 })
        $cols.Add(@{ H = ('GC 前ヒープ' + "`n" + '最大 (MB)'); W = 10; S = $S_DEC1; I = 16 })
        $cols.Add(@{ H = ('GC 後ヒープ' + "`n" + '最小 (MB)'); W = 10; S = $S_DEC1; I = 17 })
        $cols.Add(@{ H = ('GC 後ヒープ' + "`n" + '平均 (MB)'); W = 10; S = $S_DEC1; I = 18 })
        $cols.Add(@{ H = ('GC 後ヒープ' + "`n" + '最大 (MB)'); W = 10; S = $S_DEC1; I = 19 })
        $cols.Add(@{ H = ('ヒープ容量' + "`n" + '(MB)'); W = 10; S = $S_DEC1; I = 20 })
        $cols.Add(@{ H = ('最大ヒープ' + "`n" + '(MB)'); W = 10; S = $S_DEC1; I = 21 })
        $cols.Add(@{ H = ('Young' + "`n" + 'GC 後 (MB)'); W = 10; S = $S_DEC1; I = 22 })
        $cols.Add(@{ H = ('Old' + "`n" + 'GC 後 (MB)'); W = 10; S = $S_DEC1; I = 23 })
        $cols.Add(@{ H = ('Humongous' + "`n" + 'GC 後 (MB)'); W = 10; S = $S_DEC1; I = 24 })
        $cols.Add(@{ H = ('メタスペース' + "`n" + '使用量 (MB)'); W = 11; S = $S_DEC1; I = 25 })
        $cols.Add(@{ H = ('メタスペース' + "`n" + 'コミット (MB)'); W = 11; S = $S_DEC1; I = 26 })
        $cols.Add(@{ H = ('割り当て量' + "`n" + '(MB)'); W = 10; S = $S_DEC1; I = 27 })
        $cols.Add(@{ H = ('割り当て速度' + "`n" + '(MB/秒)'); W = 10; S = $S_DEC1; I = 28 })
        $cols.Add(@{ H = ('昇格量' + "`n" + '(MB)'); W = 9; S = $S_DEC1; I = 29 })
        $cols.Add(@{ H = ('昇格速度' + "`n" + '(MB/秒)'); W = 9; S = $S_DEC2; I = 30 })
        $cols.Add(@{ H = ('CPU User' + "`n" + '(秒)'); W = 9; S = $S_DEC2; I = 31 })
        $cols.Add(@{ H = ('CPU Sys' + "`n" + '(秒)'); W = 9; S = $S_DEC2; I = 32 })
        $cols.Add(@{ H = ('CPU Real' + "`n" + '(秒)'); W = 9; S = $S_DEC2; I = 33 })
        $cols.Add(@{ H = '退避失敗'; W = 8; S = $S_INT; I = 34 })
        $cols.Add(@{ H = ('Humongous' + "`n" + '割り当て'); W = 9; S = $S_INT; I = 35 })
        $cols.Add(@{ H = 'System.gc()'; W = 10; S = $S_INT; I = 36 })
        $cols.Add(@{ H = ('停止時間' + "`n" + 'P50 (ms)'); W = 9; S = $S_DEC1; I = 40 })
        $cols.Add(@{ H = ('停止時間' + "`n" + 'P90 (ms)'); W = 9; S = $S_DEC1; I = 41 })
        $cols.Add(@{ H = ('停止時間' + "`n" + 'P99 (ms)'); W = 9; S = $S_DEC1; I = 42 })
        $cols.Add(@{ H = ('目標超過' + "`n" + 'の停止 (回)'); W = 9; S = $S_INT; I = 43 })
        $cols.Add(@{ H = ('停止時間の' + "`n" + '目標 (ms)'); W = 9; S = $S_DEC1; I = 47 })
        if ($gcAnySp) {
            $cols.Add(@{ H = ('安全点停止' + "`n" + '合計 (ms)'); W = 10; S = $S_DEC1; I = 37 })
            $cols.Add(@{ H = ('安全点停止' + "`n" + '最大 (ms)'); W = 10; S = $S_DEC1; I = 38 })
            $cols.Add(@{ H = ('安全点到達' + "`n" + '(TTSP) 最大 (ms)'); W = 11; S = $S_DEC1; I = 44 })
        }
        if ($gcAnyAcc) {
            $cols.Add(@{ H = ('access_log' + "`n" + 'リクエスト数'); W = 11; S = $S_INT; I = 45 })
            $cols.Add(@{ H = ('access_log' + "`n" + '5xx'); W = 9; S = $S_INT; I = 46 })
        }
        $cols.Add(@{ H = '備考'; W = 30; S = $S_WRAP; I = 39 })
        $gcSeriesCols = $cols.ToArray()
        $gcSeriesColPos = @{}
        for ($i = 0; $i -lt $gcSeriesCols.Length; $i++) { $gcSeriesColPos[[int]$gcSeriesCols[$i].I] = $i }

        # --- GCグラフ: JVM をプルダウンで選んで表示する時系列グラフ (元データは GC時系列シート) ---
        $nJ = $gcJvmsTimed.Length
        $seriesDataRow = 5                                    # GC時系列シートのデータの先頭行
        if ($nJ -gt 0) {
            $initIdx = 0
            for ($q = 1; $q -lt $nJ; $q++) { if ($gcJvmsTimed[$q].Severity -gt $gcJvmsTimed[$initIdx].Severity) { $initIdx = $q } }
            $initJvm = $gcJvmsTimed[$initIdx]
            $chartH = 18                                      # グラフ 1 つの高さ (行)
            $chartStep = $chartH + 3                          # グラフ + 「読み取れること」行 + 「評価」行 + 空行
            $chartRows = 5                                    # グラフの段数 (左右 2 つずつ。10 グラフ)
            $listSecRow = 5 + $chartRows * $chartStep + 1     # JVM 一覧の見出し
            $listHdrRow = $listSecRow + 1
            $jr1 = $listHdrRow + 1
            $jrN = $jr1 + $nJ - 1
            $gs = "'" + $GcSheetChart + "'"
            $graphNames.Add(@{ Name = 'GcJvmNo'; Sheet = $null; F = ('IFERROR(MATCH({0}!$C$3,{0}!$B${1}:$B${2},0),{3})' -f $gs, $jr1, $jrN, ($initIdx + 1)) })
            $graphNames.Add(@{ Name = 'GcRow1'; Sheet = $null; F = ('INDEX({0}!$R${1}:$R${2},GcJvmNo)' -f $gs, $jr1, $jrN) })
            $graphNames.Add(@{ Name = 'GcRow2'; Sheet = $null; F = ('INDEX({0}!$S${1}:$S${2},GcJvmNo)' -f $gs, $jr1, $jrN) })
            $ss = "'" + $GcSheetSeries + "'"
            # (GC時系列の列は出力する列だけを詰めて並べるため、行データの位置 → シートの列の位置 を対応表で引く)
            $colRef = { param([int]$Col) ('INDEX({0}!${1}:${1},GcRow1):INDEX({0}!${1}:${1},GcRow2)' -f $ss, $script:ColNames[$gcSeriesColPos[$Col]]) }
            $graphNames.Add(@{ Name = 'GcCat'; Sheet = $GcSheetSeries; F = (& $colRef 4) })

            # グラフの定義: 系列 = @(GC時系列の列, 凡例名, 色の番号 (-1 は基準線))
            $gcChartDefs = @(
                @{ Title = 'ヒープ使用量 (MB)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0'
                    Series = @(@(16, 'GC 前 (最大)', 0), @(19, 'GC 後 (最大)', 1), @(17, 'GC 後 (最小)', 2), @(20, 'ヒープ容量 (確保済み)', 3), @(21, '最大ヒープ', -1)) },
                @{ Title = 'GC 後の領域別の使用量 (MB)'; Kind = 'area'; Min = 0; Max = $null; Fmt = '#,##0'
                    Series = @(@(22, 'Young (Eden + Survivor)', 0), @(23, 'Old', 1), @(24, 'Humongous', 2)) },
                @{ Title = 'GC の停止時間 (ms)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0'
                    Series = @(@(12, '停止時間の合計', 0), @(13, '最大の停止時間', 1)) },
                @{ Title = 'GC の回数 (区分別)'; Kind = 'bar'; Min = 0; Max = $null; Fmt = '#,##0'
                    Series = @(@(6, 'Young GC', 0), @(8, 'Full GC', 1), @(7, 'Mixed GC', 2), @(9, 'Remark・Cleanup 等', 3), @(10, 'その他の停止', 4)) },
                @{ Title = 'GC スループット (%: GC で停止していない時間の割合)'; Kind = 'line'; Min = $null; Max = 100; Fmt = '0.0'
                    Series = @(, @(15, 'GC スループット', 0)) },      # (系列が 1 つの場合は , で配列の配列にする)
                @{ Title = '割り当て速度・昇格速度 (MB/秒)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0.0'
                    Series = @(@(28, '割り当て速度', 0), @(30, '昇格速度 (Old 領域へ)', 1)) },
                @{ Title = 'メタスペース (MB)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0'
                    Series = @(@(25, '使用量', 0), @(26, 'コミット', 1)) },
                @{ Title = 'GC の CPU 時間 (秒)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0.0'
                    Series = @(@(31, 'User (ユーザー)', 0), @(32, 'Sys (カーネル)', 1), @(33, 'Real (経過時間)', 2)) },
                @{ Title = '停止時間の分布 (ms: 区間ごとの P50 / P90 / P99 / 最大)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0'; Extra = 'dist'
                    Series = @(@(40, 'P50', 0), @(41, 'P90', 1), @(42, 'P99', 2), @(13, '最大', 3), @(47, '停止時間の目標', -1)) }
            )
            if ($gcAnySp) {
                $gcChartDefs += @{ Title = '安全点 (safepoint) の停止・到達時間 (ms)'; Kind = 'line'; Min = 0; Max = $null; Fmt = '#,##0'; Extra = 'sp'
                    Series = @(@(37, '安全点停止の合計', 0), @(38, '安全点停止の最大', 1), @(44, '到達時間 (TTSP) の最大', 2)) }
            }
            else {
                $gcChartDefs += @{ Title = '停止時間の目標超過・退避失敗・Full GC の回数'; Kind = 'bar'; Min = 0; Max = $null; Fmt = '#,##0'; Extra = 'tgt'
                    Series = @(@(43, '目標超過の停止', 0), @(34, '退避失敗', 1), @(8, 'Full GC', 2)) }
            }
            # 初期表示の JVM のキャッシュ (名前の参照に対応していないアプリケーション用)
            $s0 = $initJvm.SeriesFirst
            $sn = $initJvm.SeriesCount
            $catCache = New-Object double[] $sn
            for ($b = 0; $b -lt $sn; $b++) { $catCache[$b] = ([datetime]$gcSeriesRows[$s0 + $b][4]).ToOADate() }
            $catFormat = 'm/d h:mm'
            if ($gcUnit -ge 1440) { $catFormat = 'yyyy/m/d' }
            $namedCols = @{}
            $gcOutline = ($sn -le 60)
            for ($k = 0; $k -lt $gcChartDefs.Length; $k++) {
                $cd = $gcChartDefs[$k]
                $series = @()
                foreach ($sd in $cd.Series) {
                    $col = [int]$sd[0]
                    if (-not $namedCols.ContainsKey($col)) {
                        $namedCols[$col] = 1
                        # (名前は GcV16 のような書き方にするとセル番地 (GCV16 列) と解釈されるため、英字を 4 文字以上にする)
                        $graphNames.Add(@{ Name = ('GcCol{0}' -f $col); Sheet = $GcSheetSeries; F = (& $colRef $col) })
                    }
                    $cache = New-Object object[] $sn
                    for ($b = 0; $b -lt $sn; $b++) { $cache[$b] = $gcSeriesRows[$s0 + $b][$col] }
                    $color = $GcRefColor
                    $dash = $true
                    if ([int]$sd[2] -ge 0) { $color = $GcPalette[[int]$sd[2]]; $dash = $false }
                    $series += @{ Name = [string]$sd[1]; Color = $color; Dash = $dash; ValRef = ("{0}!GcCol{1}" -f $ss, $col); Cache = $cache }
                }
                $stacked = ($cd.Kind -eq 'bar')
                $gcChartXmls.Add((Get-ChartXml -Title $cd.Title -CatRef ("{0}!GcCat" -f $ss) -CatNumCache $catCache -CatFormat $catFormat -Series $series -Stacked $stacked `
                            -AxisId (2000 + $k * 10) -Outline $gcOutline -Kind $cd.Kind -ValMin $cd.Min -ValMax $cd.Max -ValFormat $cd.Fmt -PlotVisibleOnly $false))
                $c0 = ($k % 2) * 12
                $r0 = 4 + [int][Math]::Floor($k / 2) * $chartStep
                [void]$gcAnchors.Append((Get-AnchorXml $gcChartXmls.Count $c0 $r0 ($c0 + 12) ($r0 + $chartH)))
            }

            $gw = New-Object double[] 24
            for ($i = 0; $i -lt 24; $i++) { $gw[$i] = 9.5 }
            $sheet = Open-XlsxSheet -Zip $xlsx -Name $GcSheetChart -ColWidths $gw -FreezeRow 4 -ActiveCell 'C3'
            $sheet.Def.TitleRow = 0
            $gcChartSheetNo = $sheet.Def.No
            $gMerges = New-Object System.Collections.Generic.List[string]
            Write-XlsxRow $sheet 1 @('GC グラフ (JVM ごとの時系列)') @($S_TITLE) 27
            Write-XlsxRow $sheet 2 @(('{0} ／ {1}ごとに集計 ／ 元データは「{2}」シート ／ グラフの色は系列ごとに固定 (凡例を参照)' -f $gcScopeNote, $gcUnitText, $GcSheetSeries)) @($S_NOTE)
            $vals = New-Object object[] 13
            $stl = New-Object int[] 13
            for ($i = 0; $i -lt 13; $i++) { $stl[$i] = -1 }
            $vals[0] = '対象 JVM'; $stl[0] = $S_UNIT_LABEL
            $vals[2] = $initJvm.Label; for ($i = 2; $i -le 11; $i++) { $stl[$i] = $S_UNIT_INPUT }
            $vals[12] = '← ▼ から JVM (コンテナ / ECS サービス / ECS タスクID) を選ぶと、すべてのグラフと各グラフ直下の読み取り・評価が切り替わります'; $stl[12] = $S_NOTE
            Write-XlsxRow $sheet 3 $vals $stl 24
            $gMerges.Add('A3:B3')
            $gMerges.Add('C3:L3')
            # 選んだ JVM の概要 (JVM 一覧から取り出す)
            $lr = ('$' + '{0}$' + $jr1 + ':$' + '{0}$' + $jrN)
            $infoF = ('"GC 方式: "&INDEX({0},GcJvmNo)&"　最大ヒープ: "&INDEX({1},GcJvmNo)&"　ログ期間: "&INDEX({2},GcJvmNo)&"　総合評価: "&INDEX({3},GcJvmNo)&"　主な所見: "&INDEX({4},GcJvmNo)' -f ($lr -f 'I'), ($lr -f 'K'), ($lr -f 'M'), ($lr -f 'Q'), ($lr -f 'T'))
            $heapText = { param($j) if ([double]::IsNaN($j.HeapMax)) { '不明' } elseif ($j.HeapMaxEstimated) { '{0} MB (推定)' -f (Format-GcNum $j.HeapMax 0) } elseif ($j.HeapMaxConfigured) { '{0} MB (構成前提)' -f (Format-GcNum $j.HeapMax 0) } else { '{0} MB' -f (Format-GcNum $j.HeapMax 0) } }
            $periodText = { param($j) '{0} ～ {1}' -f ([datetime]::new($j.First)).ToString('yyyy/MM/dd HH:mm'), ([datetime]::new($j.Last)).ToString('yyyy/MM/dd HH:mm') }
            $topText = { param($j) $t = @($j.Findings | Where-Object { $_[0] -ge $SevNote } | Sort-Object @{ Expression = { $_[0] }; Descending = $true } | Select-Object -First 2 | ForEach-Object { $_[1] }); if ($t.Length -eq 0) { 'なし' } else { $t -join ' / ' } }
            $infoV = ('GC 方式: {0}　最大ヒープ: {1}　ログ期間: {2}　総合評価: {3}　主な所見: {4}' -f $initJvm.Gc, (& $heapText $initJvm), (& $periodText $initJvm), (Get-GcAssessText $initJvm), (& $topText $initJvm))
            Write-XlsxRow $sheet 4 @(@{ F = $infoF; V = $infoV }) @($S_UNIT_LABEL) 20

            # 全 JVM × 8 グラフの「読み取れること」「評価」を算出し、各グラフ直下へ INDEX 数式で配置する
            $nCharts = $gcChartDefs.Length
            $gcChartSummaries = New-Object object[] $nJ
            for ($q = 0; $q -lt $nJ; $q++) {
                $gcChartSummaries[$q] = [object[]](Get-GcChartSummaries $gcJvmsTimed[$q] $gcSeriesRows $gcUnit $gcUnitText) +
                    [object[]](Get-GcChartSummariesDeep $gcJvmsTimed[$q] $gcSeriesRows $gcUnitText @($gcChartDefs[8].Extra, $gcChartDefs[9].Extra))
            }
            $initSummaries = $gcChartSummaries[$initIdx]
            $evalSecRow = $jrN + 2
            $evalHdrRow = $evalSecRow + 1
            $er1 = $evalHdrRow + 1
            $erN = $er1 + $nJ * $nCharts - 1
            $badgeRefs = New-Object System.Collections.Generic.List[string]
            for ($p = 0; $p -lt $chartRows; $p++) {
                $kL = $p * 2
                $kR = $kL + 1
                $readRow = 4 + $p * $chartStep + $chartH + 1   # グラフ直下 (1 起点)
                $evalRow = $readRow + 1
                $readH = 20.0
                $evalH = 20.0
                # プルダウンで別 JVM に切り替えても折り返しが切れないよう、全 JVM の最大高さを確保する
                for ($q = 0; $q -lt $nJ; $q++) {
                    $smL = $gcChartSummaries[$q][$kL]
                    $smR = $gcChartSummaries[$q][$kR]
                    $readH = [Math]::Max($readH, (Get-NoteHeight $smL.Reading 92.0))
                    $readH = [Math]::Max($readH, (Get-NoteHeight $smR.Reading 92.0))
                    $evalH = [Math]::Max($evalH, (Get-NoteHeight $smL.Evaluation 83.0))
                    $evalH = [Math]::Max($evalH, (Get-NoteHeight $smR.Evaluation 83.0))
                }
                $idxL = ('(GcJvmNo-1)*{0}+{1}' -f $nCharts, ($kL + 1))
                $idxR = ('(GcJvmNo-1)*{0}+{1}' -f $nCharts, ($kR + 1))

                # 「読み取れること」行 (左: A:B ラベル / C:L 本文、右: M:N ラベル / O:X 本文)
                $rv = New-Object object[] 24
                $rs = New-Object int[] 24
                for ($i = 0; $i -lt 24; $i++) { $rs[$i] = $S_WRAP }
                $rv[0] = '読み取れること'; $rs[0] = $S_LABEL; $rs[1] = $S_LABEL
                $rv[2] = @{ F = ('INDEX($J${0}:$J${1},{2})' -f $er1, $erN, $idxL); V = $initSummaries[$kL].Reading }
                $rv[12] = '読み取れること'; $rs[12] = $S_LABEL; $rs[13] = $S_LABEL
                $rv[14] = @{ F = ('INDEX($J${0}:$J${1},{2})' -f $er1, $erN, $idxR); V = $initSummaries[$kR].Reading }
                Write-XlsxRow $sheet $readRow $rv $rs $readH
                $gMerges.Add(('A{0}:B{0}' -f $readRow))
                $gMerges.Add(('C{0}:L{0}' -f $readRow))
                $gMerges.Add(('M{0}:N{0}' -f $readRow))
                $gMerges.Add(('O{0}:X{0}' -f $readRow))

                # 「評価」行 (左: A:B ラベル / C 判定 / D:L 詳細、右: M:N ラベル / O 判定 / P:X 詳細)
                $ev = New-Object object[] 24
                $es = New-Object int[] 24
                for ($i = 0; $i -lt 24; $i++) { $es[$i] = $S_WRAP }
                $ev[0] = '評価'; $es[0] = $S_LABEL; $es[1] = $S_LABEL
                $ev[2] = @{ F = ('INDEX($I${0}:$I${1},{2})' -f $er1, $erN, $idxL); V = $initSummaries[$kL].Badge }
                $es[2] = (Get-GcLevelStyle $initSummaries[$kL].Level)
                $ev[3] = @{ F = ('INDEX($R${0}:$R${1},{2})' -f $er1, $erN, $idxL); V = $initSummaries[$kL].Evaluation }
                $ev[12] = '評価'; $es[12] = $S_LABEL; $es[13] = $S_LABEL
                $ev[14] = @{ F = ('INDEX($I${0}:$I${1},{2})' -f $er1, $erN, $idxR); V = $initSummaries[$kR].Badge }
                $es[14] = (Get-GcLevelStyle $initSummaries[$kR].Level)
                $ev[15] = @{ F = ('INDEX($R${0}:$R${1},{2})' -f $er1, $erN, $idxR); V = $initSummaries[$kR].Evaluation }
                Write-XlsxRow $sheet $evalRow $ev $es $evalH
                $gMerges.Add(('A{0}:B{0}' -f $evalRow))
                $gMerges.Add(('D{0}:L{0}' -f $evalRow))
                $gMerges.Add(('M{0}:N{0}' -f $evalRow))
                $gMerges.Add(('P{0}:X{0}' -f $evalRow))
                $badgeRefs.Add(('C{0}' -f $evalRow))
                $badgeRefs.Add(('O{0}' -f $evalRow))
            }

            # JVM 一覧 (プルダウンの選択肢。グラフはこの表の 時系列の開始行・終了行 で GC時系列シートの範囲を参照する)
            $secVals = New-Object object[] 24
            $secStl = New-Object int[] 24
            for ($i = 0; $i -lt 24; $i++) { $secStl[$i] = $S_SECTION }
            $secVals[0] = '■ JVM 一覧 (対象 JVM のプルダウンの選択肢)'
            Write-XlsxRow $sheet $listSecRow $secVals $secStl 22
            $hv = New-Object object[] 24
            $hs = New-Object int[] 24
            for ($i = 0; $i -lt 24; $i++) { $hs[$i] = $S_HEADER }
            $hv[0] = 'No'; $hv[1] = '表示名 (コンテナ / ECS サービス / ECS タスクID)'; $hv[8] = 'GC 方式'; $hv[10] = '最大ヒープ'; $hv[12] = 'ログ期間'
            $hv[16] = '総合評価'; $hv[17] = ('時系列の' + "`n" + '開始行'); $hv[18] = ('時系列の' + "`n" + '終了行'); $hv[19] = '主な所見'
            Write-XlsxRow $sheet $listHdrRow $hv $hs 30
            foreach ($mm in @('B{0}:H{0}', 'I{0}:J{0}', 'K{0}:L{0}', 'M{0}:P{0}', 'T{0}:X{0}')) { $gMerges.Add(($mm -f $listHdrRow)) }
            for ($q = 0; $q -lt $nJ; $q++) {
                $j = $gcJvmsTimed[$q]
                $rr = $jr1 + $q
                $rv = New-Object object[] 24
                $rs = New-Object int[] 24
                for ($i = 0; $i -lt 24; $i++) { $rs[$i] = $S_WRAP }
                $rv[0] = $q + 1; $rs[0] = $S_INT
                $rv[1] = $j.Label
                $rv[8] = $j.Gc
                $rv[10] = (& $heapText $j)
                $rv[12] = (& $periodText $j)
                $rv[16] = (Get-GcAssessText $j); $rs[16] = (Get-GcAssessStyle $j)
                $rv[17] = $seriesDataRow + $j.SeriesFirst; $rs[17] = $S_INT
                $rv[18] = $seriesDataRow + $j.SeriesFirst + $j.SeriesCount - 1; $rs[18] = $S_INT
                $rv[19] = (& $topText $j)
                Write-XlsxRow $sheet $rr $rv $rs
                foreach ($mm in @('B{0}:H{0}', 'I{0}:J{0}', 'K{0}:L{0}', 'M{0}:P{0}', 'T{0}:X{0}')) { $gMerges.Add(($mm -f $rr)) }
            }

            # グラフ別の読み取り・評価一覧 (全 JVM。上の各グラフ直下の INDEX 数式がこの表を参照する)
            $secVals = New-Object object[] 24
            $secVals[0] = '■ グラフ別の読み取り・評価一覧 (全 JVM ／ 各グラフ直下の欄の参照元)'
            Write-XlsxRow $sheet $evalSecRow $secVals $secStl 22
            $ehv = New-Object object[] 24
            $ehv[0] = 'No'; $ehv[1] = '表示名 (コンテナ / ECS サービス / ECS タスクID)'; $ehv[5] = 'グラフ'; $ehv[8] = '評価'; $ehv[9] = '読み取れること'; $ehv[17] = '評価の詳細'
            Write-XlsxRow $sheet $evalHdrRow $ehv $hs 24
            foreach ($mm in @('B{0}:E{0}', 'F{0}:H{0}', 'J{0}:Q{0}', 'R{0}:X{0}')) { $gMerges.Add(($mm -f $evalHdrRow)) }
            for ($q = 0; $q -lt $nJ; $q++) {
                $j = $gcJvmsTimed[$q]
                $sums = $gcChartSummaries[$q]
                for ($k = 0; $k -lt $nCharts; $k++) {
                    $er = $er1 + $q * $nCharts + $k
                    $sm = $sums[$k]
                    $cTitle = $gcChartDefs[$k].Title
                    $erv = New-Object object[] 24
                    $ers = New-Object int[] 24
                    for ($i = 0; $i -lt 24; $i++) { $ers[$i] = $S_WRAP }
                    $erv[0] = $q + 1; $ers[0] = $S_INT
                    $erv[1] = $j.Label
                    $erv[5] = $cTitle
                    $erv[8] = $sm.Badge; $ers[8] = (Get-GcLevelStyle $sm.Level)
                    $erv[9] = $sm.Reading
                    $erv[17] = $sm.Evaluation
                    $eh = [Math]::Max((Get-NoteHeight $sm.Reading 73.0), (Get-NoteHeight $sm.Evaluation 64.0))
                    $eh = [Math]::Max($eh, (Get-NoteHeight $j.Label 36.0))
                    $eh = [Math]::Max($eh, (Get-NoteHeight $cTitle 27.0))
                    Write-XlsxRow $sheet $er $erv $ers $eh
                    foreach ($mm in @('B{0}:E{0}', 'F{0}:H{0}', 'J{0}:Q{0}', 'R{0}:X{0}')) { $gMerges.Add(($mm -f $er)) }
                }
            }

            $cfSq = ($badgeRefs.ToArray() -join ' ')
            $gcCfXml = ('<conditionalFormatting sqref="{0}">' +
                '<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"重大"</formula></cfRule>' +
                '<cfRule type="cellIs" dxfId="1" priority="2" operator="equal"><formula>"警告"</formula></cfRule>' +
                '<cfRule type="cellIs" dxfId="2" priority="3" operator="equal"><formula>"注意"</formula></cfRule>' +
                '<cfRule type="cellIs" dxfId="3" priority="4" operator="equal"><formula>"良好"</formula></cfRule>' +
                '<cfRule type="cellIs" dxfId="3" priority="5" operator="equal"><formula>"評価不可"</formula></cfRule>' +
                '</conditionalFormatting>') -f $cfSq
            $dv = ('<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="対象 JVM" error="一覧から選択してください。" promptTitle="対象 JVM" prompt="▼ から選ぶと、GC のグラフと各グラフ直下の読み取り・評価が選んだ JVM (ECS タスク) に切り替わります。" sqref="C3:L3"><formula1>$B${0}:$B${1}</formula1></dataValidation></dataValidations>' -f $jr1, $jrN)
            Close-XlsxSheet $sheet $null $gMerges.ToArray() 2 -ValidationXml $dv -CondFormatXml $gcCfXml
        }

        # --- GC時系列: JVM ごと・集計単位ごとの表 (GCグラフの元データ。列の定義は GCグラフの前に作成済み) ---
        $cols = $gcSeriesCols
        $note = ('{0} ／ {1}に集計 ({2:N0} 行) ／ JVM ごとに時刻順 (各 JVM のログの期間)' -f $gcScopeNote, $gcUnitPhrase, $gcSeriesRows.Count)
        if ($gcSeriesRows.Count -eq 0) { $note = ('{0} ／ 時刻の分かる GC のイベントがないため、時系列の集計はありません' -f $gcScopeNote) }
        $note2 = ('※ {0}シートのグラフがこの表を行の位置で参照しています。行の並べ替え・削除はしないでください (絞り込みは可能)。GC 後の領域別の使用量・メタスペース・ヒープ容量は、再起動をまたがずに直前の測定値を引き継ぎます。ヒープ容量は測定のある区間では区間内の最大値です。GC スループットは、区間と JVM のログの期間の重なりが区間の半分 (最大 5 分) 以上の区間だけ求めます (ログの最初・最後の短い重なりでは 1 回の停止で値が大きく下がるため)' -f $GcSheetChart)
        Write-TableSheet -Zip $xlsx -Name $GcSheetSeries -Title ('GC 時系列 ({0})' -f $gcUnitPhrase).Replace(' ()', '') -Note $note -NoteIsAlert $false -Columns $cols -Rows $gcSeriesRows -Note2 $note2

        # --- GC停止分析: JVM ごと・種別ごとの停止時間の統計 (P50 / P90 / P99・目標超過・分布) ---
        $psRows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($j in $gcAll) {
            $dp = $j.Deep
            if ($null -eq $dp) { continue }
            $allSum = 0.0
            foreach ($s in $dp.Stats) { if ($s.Cat -eq -1) { $allSum = $s.Sum } }
            $psItems = New-Object System.Collections.Generic.List[object]
            foreach ($s in $dp.Stats) { $psItems.Add($s) }
            if ($dp.ConcDurStats.Cnt -gt 0) { $psItems.Add($dp.ConcDurStats) }
            if ($dp.ConcMarkStats.Cnt -gt 0) { $psItems.Add($dp.ConcMarkStats) }
            foreach ($s in $psItems) {
                if ($s.Cnt -eq 0) { continue }
                $isConcRow = ($s.Cat -eq $GcCatConc)
                $catName = '-'
                if ($s.Cat -eq -1) { $catName = '全体' } elseif ($s.Cat -eq -2) { $catName = '(再掲)' } elseif ($s.Cat -ge 0) { $catName = $GcCatNames[$s.Cat] }
                $name = $s.Name
                if ($isConcRow) { $name += ' (停止しない処理の時間)' }
                $r = [object[]]::new(28)
                $r[0] = $j.No; $r[1] = $j.Container; $r[2] = $j.Service; $r[3] = $j.Task; $r[4] = $catName; $r[5] = $name
                $r[6] = $s.Cnt; $r[7] = $s.Sum / 1000
                if (-not $isConcRow -and $allSum -gt 0) { $r[8] = $s.Sum / $allSum * 100 }
                $r[9] = Get-GcCellValue $s.Avg; $r[10] = Get-GcCellValue $s.P50; $r[11] = Get-GcCellValue $s.P90; $r[12] = Get-GcCellValue $s.P99; $r[13] = Get-GcCellValue $s.Max
                if (-not $isConcRow) {
                    $r[14] = $dp.Target; $r[15] = $s.Over; $r[16] = $s.Over * 100.0 / $s.Cnt
                    for ($h = 0; $h -lt $s.Hist.Length; $h++) { $r[17 + $h] = $s.Hist[$h] }
                }
                $r[24] = $(if ($s.Cat -eq -1) { $dp.TargetSrc } else { '' })
                $r[25] = Get-GcCellValue $s.P95
                if (-not $isConcRow) {
                    $r[26] = $s.OverSum / 1000
                    if ($s.Sum -gt 0) { $r[27] = $s.OverSum / $s.Sum * 100 }
                }
                $psRows.Add($r)
            }
        }
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'JVM No'; W = 7; S = $S_INT; I = 0 })
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
        $cols.Add(@{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 2 })
        $cols.Add(@{ H = 'ECS タスクID'; W = 20; S = $S_WRAP; I = 3 })
        $cols.Add(@{ H = '区分'; W = 12; S = $S_CENTER; I = 4 })
        $cols.Add(@{ H = '種別'; W = 34; S = $S_WRAP; I = 5 })
        $cols.Add(@{ H = '回数'; W = 9; S = $S_INT; I = 6 })
        $cols.Add(@{ H = ('合計' + "`n" + '(秒)'); W = 9; S = $S_DEC2; I = 7 })
        $cols.Add(@{ H = ('停止時間の' + "`n" + '合計に占める割合 (%)'); W = 12; S = $S_DEC1; I = 8 })
        $cols.Add(@{ H = ('平均' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 9 })
        $cols.Add(@{ H = ('P50' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 10 })
        $cols.Add(@{ H = ('P90' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 11 })
        $cols.Add(@{ H = ('P99' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 12 })
        $cols.Add(@{ H = ('最大' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 13 })
        $cols.Add(@{ H = ('目標' + "`n" + '(ms)'); W = 8; S = $S_DEC1; I = 14 })
        $cols.Add(@{ H = ('目標超過' + "`n" + '(回)'); W = 9; S = $S_INT; I = 15 })
        $cols.Add(@{ H = ('目標超過' + "`n" + 'の割合 (%)'); W = 9; S = $S_DEC2; I = 16 })
        for ($h = 0; $h -lt $GcHistLabels.Length; $h++) { $cols.Add(@{ H = ('分布 (回)' + "`n" + $GcHistLabels[$h]); W = 10; S = $S_INT; I = 17 + $h }) }
        $cols.Add(@{ H = '停止時間の目標の根拠'; W = 30; S = $S_WRAP; I = 24 })
        $cols.Add(@{ H = 'P95 (ms)'; W = 10; S = $S_DEC1; I = 25 })
        $cols.Add(@{ H = '目標超過の停止時間 合計 (秒)'; W = 21; S = $S_DEC2; I = 26 })
        $cols.Add(@{ H = '停止時間に占める目標超過の割合 (%)'; W = 25; S = $S_DEC1; I = 27 })
        $note = ('{0} ／ {1:N0} 行 ／ JVM ごとに 全体 → 区分 (Young / Mixed / Full / 並行サイクルの停止 / その他) → 種別 (回数の多い順) → 再掲 (退避失敗・Humongous) → 並行サイクルの時間' -f $gcScopeNote, $psRows.Count)
        $note2 = '※ P50 / P90 / P95 / P99 は停止時間を短い順に並べて求めます (nearest-rank 法)。目標超過の停止時間は、目標を超えた各停止の全時間を合算します。分布の区切りは 10 / 50 / 100 / 200 / 500 / 1,000 ms (下限を含み上限を含まない)。並行サイクルの行は、アプリケーションを停止しない処理の所要時間です。'
        Write-TableSheet -Zip $xlsx -Name $GcSheetPause -Title 'GC 停止分析 (種別ごとの停止時間の分布)' -Note $note -NoteIsAlert $false -Columns $cols.ToArray() -Rows $psRows -Note2 $note2

        # --- GC停止上位: JVM ごとの停止時間の長い GC (時刻・種別・原因・ヒープ・フェーズ・CPU 時間) ---
        $tpRows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($j in $gcAll) {
            $dp = $j.Deep
            if ($null -eq $dp) { continue }
            $rank = 0
            foreach ($t in $dp.Top) {
                $rank++
                $nn = [double[]]$t[7]
                $r = [object[]]::new(36)
                $r[0] = $j.No; $r[1] = $rank; $r[2] = $j.Container; $r[3] = $j.Service; $r[4] = $j.Task
                $r[5] = [datetime]::new([long]$t[1])
                if ([double]$t[2] -ge 0) { $r[6] = [double]$t[2] / 1000 }
                $r[7] = $GcCatNames[[int]$t[3]]; $r[8] = [string]$t[4]; $r[9] = [string]$t[5]
                $r[10] = [double]$t[0]
                if ($dp.Target -gt 0) { $r[11] = [double]$t[0] / $dp.Target }
                $r[12] = Get-GcCellValue $nn[$GN_HB]; $r[13] = Get-GcCellValue $nn[$GN_HA]; $r[14] = Get-GcCellValue $nn[$GN_HC]
                if (-not [double]::IsNaN($nn[$GN_HB]) -and -not [double]::IsNaN($nn[$GN_HA])) { $r[15] = $nn[$GN_HB] - $nn[$GN_HA] }
                $r[16] = Get-GcCellValue $nn[$GN_OB]; $r[17] = Get-GcCellValue $nn[$GN_OA]; $r[18] = Get-GcCellValue $nn[$GN_HUA]
                $r[19] = Get-GcCellValue $nn[$GN_PPRE]; $r[20] = Get-GcCellValue $nn[$GN_PEVAC]; $r[21] = Get-GcCellValue $nn[$GN_PPOST]; $r[22] = Get-GcCellValue $nn[$GN_POTHER]
                $r[23] = Get-GcCellValue $nn[$GN_FP1]; $r[24] = Get-GcCellValue $nn[$GN_FP2]; $r[25] = Get-GcCellValue $nn[$GN_FP3]; $r[26] = Get-GcCellValue $nn[$GN_FP4]
                $r[27] = Get-GcCellValue $nn[$GN_USER]; $r[28] = Get-GcCellValue $nn[$GN_SYS]; $r[29] = Get-GcCellValue $nn[$GN_REAL]
                if ($nn[$GN_REAL] -gt 0 -and -not [double]::IsNaN($nn[$GN_USER]) -and -not [double]::IsNaN($nn[$GN_SYS])) { $r[30] = ($nn[$GN_USER] + $nn[$GN_SYS]) / $nn[$GN_REAL] }
                $fl = [int]$t[6]
                $ft = New-Object System.Collections.Generic.List[string]
                if (($fl -band $GF_EVACFAIL) -ne 0) { $ft.Add('退避失敗') }
                if (($fl -band $GF_PROMOFAIL) -ne 0) { $ft.Add('昇格失敗') }
                if (($fl -band $GF_CMFAIL) -ne 0) { $ft.Add('concurrent mode failure') }
                if (($fl -band $GF_CONCSTART) -ne 0) { $ft.Add('並行マーキング開始') }
                if ($ft.Count -gt 0) { $r[31] = $ft -join ' / ' }
                $r[32] = [string]$t[8]; $r[33] = [int]$t[9]
                $r[34] = Get-GcCellValue $nn[$GN_WORK]
                if ($null -ne $r[30] -and $nn[$GN_WORK] -gt 0) { $r[35] = $r[30] / $nn[$GN_WORK] * 100 }
                $tpRows.Add($r)
            }
        }
        $cols = @(
            @{ H = 'JVM No'; W = 7; S = $S_INT; I = 0 },
            @{ H = '順位'; W = 6; S = $S_INT; I = 1 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 2 },
            @{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 3 },
            @{ H = 'ECS タスクID'; W = 20; S = $S_WRAP; I = 4 },
            @{ H = '発生時刻'; W = 23; S = $S_DT; I = 5 },
            @{ H = ('稼働時間' + "`n" + '(秒)'); W = 11; S = $S_DEC1; I = 6 },
            @{ H = '区分'; W = 12; S = $S_CENTER; I = 7 },
            @{ H = '種別'; W = 28; S = $S_WRAP; I = 8 },
            @{ H = '原因'; W = 26; S = $S_WRAP; I = 9 },
            @{ H = ('停止時間' + "`n" + '(ms)'); W = 10; S = $S_DEC1_ALERT; I = 10 },
            @{ H = ('目標の' + "`n" + '倍数'); W = 8; S = $S_DEC1; I = 11 },
            @{ H = ('GC 前' + "`n" + 'ヒープ (MB)'); W = 10; S = $S_DEC1; I = 12 },
            @{ H = ('GC 後' + "`n" + 'ヒープ (MB)'); W = 10; S = $S_DEC1; I = 13 },
            @{ H = ('ヒープ' + "`n" + '容量 (MB)'); W = 10; S = $S_DEC1; I = 14 },
            @{ H = ('回収量' + "`n" + '(MB)'); W = 9; S = $S_DEC1; I = 15 },
            @{ H = ('Old 前' + "`n" + '(MB)'); W = 9; S = $S_DEC1; I = 16 },
            @{ H = ('Old 後' + "`n" + '(MB)'); W = 9; S = $S_DEC1; I = 17 },
            @{ H = ('Humongous' + "`n" + '後 (MB)'); W = 10; S = $S_DEC1; I = 18 },
            @{ H = ('前処理' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 19 },
            @{ H = ('退避' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 20 },
            @{ H = ('後処理' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 21 },
            @{ H = ('その他' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 22 },
            @{ H = ('Full GC' + "`n" + 'マーク (ms)'); W = 10; S = $S_DEC1; I = 23 },
            @{ H = ('Full GC' + "`n" + '準備 (ms)'); W = 10; S = $S_DEC1; I = 24 },
            @{ H = ('Full GC 参照' + "`n" + 'の更新 (ms)'); W = 11; S = $S_DEC1; I = 25 },
            @{ H = ('Full GC コン' + "`n" + 'パクション (ms)'); W = 11; S = $S_DEC1; I = 26 },
            @{ H = ('User' + "`n" + '(秒)'); W = 8; S = $S_DEC2; I = 27 },
            @{ H = ('Sys' + "`n" + '(秒)'); W = 8; S = $S_DEC2; I = 28 },
            @{ H = ('Real' + "`n" + '(秒)'); W = 8; S = $S_DEC2; I = 29 },
            @{ H = ('並列度' + "`n" + '(User+Sys)/Real'); W = 12; S = $S_DEC2; I = 30 },
            @{ H = 'フラグ'; W = 18; S = $S_WRAP; I = 31 },
            @{ H = 'ファイル'; W = 30; S = $S_WRAP; I = 32 },
            @{ H = '行'; W = 8; S = $S_INT; I = 33 },
            @{ H = '実ワーカー数'; W = 11; S = $S_INT; I = 34 },
            @{ H = '並列度 ÷ 実ワーカー数 (%)'; W = 21; S = $S_DEC1; I = 35 }
        )
        $note = ('{0} ／ JVM ごとに停止時間の長い上位 {1:N0} 件 (-GcTopPauses) ／ {2:N0} 行' -f $gcScopeNote, [int]$GcTopPauses, $tpRows.Count)
        $note2 = '※ フェーズ (前処理 = Pre Evacuate + Merge Heap Roots / 退避 = Evacuate Collection Set / 後処理 = Post Evacuate / その他 = Other、Full GC の Phase 1～4) は、GC ログに gc+phases の行がある場合だけ表示します。同じ時刻のミドルウェアログ・access_log とあわせて確認してください。'
        Write-TableSheet -Zip $xlsx -Name $GcSheetTop -Title 'GC 停止上位 (停止時間の長い GC)' -Note $note -NoteIsAlert $false -Columns $cols -Rows $tpRows -Note2 $note2

        # --- GC一覧: GC 1 回ごとの詳細 (時刻順) ---
        $items = Get-TimeSortedRows $script:GcListRows 47
        $u = $script:GcListUsed
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'No'; W = 7; S = $S_INT; I = -1 })
        $cols.Add(@{ H = '発生時刻'; W = 23; S = $S_DT; I = 0 })
        if ($u[1]) { $cols.Add(@{ H = ('JVM の稼働' + "`n" + '時間 (秒)'); W = 11; S = $S_DEC3; I = 1 }) }
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 2 })
        $cols.Add(@{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 3 })
        $cols.Add(@{ H = 'ECS タスクID'; W = 34; S = $S_TEXT; I = 4 })
        $cols.Add(@{ H = 'ログファイル'; W = 40; S = $S_TEXT; I = 5 })
        $cols.Add(@{ H = '行番号'; W = 9; S = $S_INT; I = 6 })
        if ($u[7]) { $cols.Add(@{ H = 'GC ID'; W = 8; S = $S_INT; I = 7 }) }
        $cols.Add(@{ H = '区分'; W = 16; S = $S_ALERT_B; I = 8 })
        $cols.Add(@{ H = '種別'; W = 28; S = $S_WRAP; I = 9 })
        if ($u[10]) { $cols.Add(@{ H = '原因'; W = 24; S = $S_WRAP; I = 10 }) }
        $optCols = @(
            @(11, ('停止時間' + "`n" + '(ms)'), 10, $S_DEC3), @(12, ('並行処理の' + "`n" + '時間 (ms)'), 10, $S_DEC3),
            @(13, ('GC 前ヒープ' + "`n" + '(MB)'), 10, $S_DEC1), @(14, ('GC 後ヒープ' + "`n" + '(MB)'), 10, $S_DEC1), @(15, ('解放量' + "`n" + '(MB)'), 9, $S_DEC1),
            @(16, ('ヒープ容量' + "`n" + '(MB)'), 10, $S_DEC1), @(17, ('使用率' + "`n" + '(GC 前, %)'), 9, $S_DEC1),
            @(18, ('Young' + "`n" + 'GC 前 (MB)'), 10, $S_DEC1), @(19, ('Young' + "`n" + 'GC 後 (MB)'), 10, $S_DEC1),
            @(20, ('Old' + "`n" + 'GC 前 (MB)'), 10, $S_DEC1), @(21, ('Old' + "`n" + 'GC 後 (MB)'), 10, $S_DEC1),
            @(22, ('Humongous' + "`n" + 'GC 前 (MB)'), 10, $S_DEC1), @(23, ('Humongous' + "`n" + 'GC 後 (MB)'), 10, $S_DEC1),
            @(24, ('Eden' + "`n" + 'GC 前 (MB)'), 10, $S_DEC1), @(25, ('Eden' + "`n" + 'GC 後 (MB)'), 10, $S_DEC1), @(26, ('Eden' + "`n" + '容量 (MB)'), 10, $S_DEC1),
            @(27, ('Survivor' + "`n" + 'GC 前 (MB)'), 10, $S_DEC1), @(28, ('Survivor' + "`n" + 'GC 後 (MB)'), 10, $S_DEC1),
            @(29, ('メタスペース' + "`n" + 'GC 前 (MB)'), 11, $S_DEC1), @(30, ('メタスペース' + "`n" + 'GC 後 (MB)'), 11, $S_DEC1), @(31, ('メタスペース' + "`n" + 'コミット (MB)'), 11, $S_DEC1),
            @(32, ('CPU User' + "`n" + '(秒)'), 9, $S_DEC2), @(33, ('CPU Sys' + "`n" + '(秒)'), 9, $S_DEC2), @(34, ('CPU Real' + "`n" + '(秒)'), 9, $S_DEC2),
            @(35, ('並列' + "`n" + 'ワーカー数'), 9, $S_INT),
            @(36, ('前処理' + "`n" + '(ms)'), 9, $S_DEC1), @(37, ('退避' + "`n" + '(ms)'), 9, $S_DEC1), @(38, ('後処理' + "`n" + '(ms)'), 9, $S_DEC1), @(39, ('その他' + "`n" + '(ms)'), 9, $S_DEC1),
            @(40, ('前回の GC' + "`n" + 'からの間隔 (秒)'), 11, $S_DEC3), @(41, ('割り当て量' + "`n" + '(MB)'), 10, $S_DEC1), @(42, ('割り当て速度' + "`n" + '(MB/秒)'), 11, $S_DEC1),
            @(43, ('昇格量' + "`n" + '(MB)'), 9, $S_DEC1), @(44, ('退避失敗・' + "`n" + '昇格失敗など'), 14, $S_ALERT_B), @(45, '備考', 24, $S_WRAP)
        )
        foreach ($oc in $optCols) {
            if ($u[[int]$oc[0]]) { $cols.Add(@{ H = $oc[1]; W = $oc[2]; S = $oc[3]; I = $oc[0] }) }
        }
        $cols.Add(@{ H = ('ログの内容 (要約の行)' + "`n" + '※全文はセルを選択して確認'); W = 80; S = $S_TEXT; I = 46 })
        $noteAlert = $false
        if ($script:GcListTotal -gt $items.Length) {
            $note = ('{0} ／ 注意: {1:N0} 行のうち上限 (-MaxGcRows {2:N0} 行) まで出力 (分析・時系列・グラフは全件を反映)' -f $gcScopeNote, $script:GcListTotal, $MaxGcRows)
            $noteAlert = $true
        }
        else {
            $note = ('{0} ／ {1:N0} 行 (GC {2:N0} 回 + JVM の起動・停止) ／ 発生時刻順 ／ 値のない列は省略' -f $gcScopeNote, $items.Length, $script:GcEventTotal)
        }
        $note2 = '※ 割り当て量 = 今回の GC 前のヒープ - 前回の GC 後のヒープ。昇格量 = Young GC での Old 世代の増加分。停止時間は ms、CPU 時間は秒、容量は MB'
        Write-TableSheet -Zip $xlsx -Name $GcSheetList -Title 'GC 一覧 (GC 1 回ごと)' -Note $note -NoteIsAlert $noteAlert -Columns $cols.ToArray() -Rows $items -Note2 $note2
        $script:GcListRows.Clear()

        # --- GC原因別: JVM ごとの GC の種別・原因別の回数・停止時間 ---
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($j in $gcAll) {
            $jt = 0
            foreach ($cz in $j.Causes) { $jt += $cz.Num }
            foreach ($cz in $j.Causes) {
                $avg = $null
                if ($cz.PauseCnt -gt 0) { $avg = $cz.Sum / $cz.PauseCnt }
                $sumV = $null
                if ($cz.PauseCnt -gt 0) { $sumV = $cz.Sum }
                $pct = $null
                if ($jt -gt 0) { $pct = $cz.Num / $jt * 100 }
                $rows.Add(@($j.Container, $j.Service, $j.Task, $GcCatNames[$cz.Cat], $cz.Type, $cz.Cause, $cz.Num, $pct, $sumV, $avg, (Get-GcCellValue $cz.Max),
                        (& $fmtTime $cz.First), (& $fmtTime $cz.Last), (Get-GcCauseText $cz.Cat $cz.Type $cz.Cause)))
            }
        }
        $cols = @(
            @{ H = 'No'; W = 5; S = $S_INT; I = -1 },
            @{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 0 },
            @{ H = 'ECS サービス'; W = 12; S = $S_TEXT; I = 1 },
            @{ H = 'ECS タスクID'; W = 34; S = $S_TEXT; I = 2 },
            @{ H = '区分'; W = 16; S = $S_ALERT_B; I = 3 },
            @{ H = '種別'; W = 28; S = $S_WRAP; I = 4 },
            @{ H = '原因'; W = 26; S = $S_WRAP; I = 5 },
            @{ H = '回数'; W = 8; S = $S_INT; I = 6 },
            @{ H = ('割合' + "`n" + '(%)'); W = 7; S = $S_DEC1; I = 7 },
            @{ H = ('停止時間' + "`n" + '合計 (ms)'); W = 11; S = $S_DEC1; I = 8 },
            @{ H = ('平均' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 9 },
            @{ H = ('最大' + "`n" + '(ms)'); W = 9; S = $S_DEC1; I = 10 },
            @{ H = '初回'; W = 20; S = $S_DT_MIN; I = 11 },
            @{ H = '最終'; W = 20; S = $S_DT_MIN; I = 12 },
            @{ H = '原因・種別の説明'; W = 80; S = $S_WRAP; I = 13 }
        )
        $note = ('{0} ／ JVM ごとに、GC の区分・種別・原因別の回数と停止時間を集計 ({1:N0} 行)' -f $gcScopeNote, $rows.Count)
        Write-TableSheet -Zip $xlsx -Name $GcSheetCause -Title 'GC 原因別集計' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows

        # --- GC解説: GC の種類・指標の見方と判定基準 ---
        $guide = @(
            @('GC の区分', 'Young GC', 'Young 領域 (新しいオブジェクトを割り当てる Eden と、生き残ったオブジェクトを一時的に置く Survivor) だけを回収する停止です。通常は数 ms ～ 数十 ms で、頻繁に発生するのは正常です。生き残ったオブジェクトの一部は Old 領域へ移動 (昇格) します。', '1 回の停止が 200 ms (G1 の停止時間の目標 MaxGCPauseMillis の既定値) を超える場合は要確認。'),
            @('GC の区分', 'Mixed GC', 'G1 GC で、Young 領域に加えて、ゴミの多い Old 領域の一部をあわせて回収する停止です。並行マーキングサイクルのあとに数回続けて発生します。', 'Young GC より停止が長くなりやすい。'),
            @('GC の区分', 'Full GC', 'ヒープ全体を回収・圧縮する長い停止 (数百 ms ～ 数秒) です。G1 / CMS / ZGC では通常は発生せず、発生した場合はヒープ不足・退避失敗・メタスペース不足・System.gc() などの異常を示します。Parallel / Serial GC では Old 領域の回収として通常発生します。', 'G1 / CMS で 1 回でも発生した場合は「重大」。Parallel / Serial では 1 秒以上の停止、または 10 分に 1 回以上の頻度で「警告」。'),
            @('GC の区分', '並行サイクルの停止 (Remark・Cleanup・Initial Mark 等)', 'Old 領域を並行マーキングする際の短い停止です (G1 の Remark / Cleanup、CMS の Initial Mark / Final Remark、ZGC・Shenandoah の短い停止)。', '通常は数 ms ～ 数十 ms。'),
            @('GC の区分', '並行サイクル', 'アプリケーションと並行して、Old 領域の生存オブジェクトをマーキングする処理です (停止しません)。G1 では Old 領域の使用率がしきい値 (IHOP) を超えると開始します。', '中止は「重大」。Full GC と重なる区間はマーキングサイクルの開始・終了で判断します。終了行だけの場合は、所要時間を終了時刻から差し引きます。'),
            @('指標', '停止時間', 'GC のためにアプリケーションのすべてのスレッドが停止した時間 (ms) です。停止中に処理していたリクエストは、その分だけ応答が遅れます。', 'Full GC 以外の最大が 200 ms 以上で「注意」、500 ms 以上で「警告」、1,000 ms 以上で「重大」。'),
            @('指標', 'P95 / P99', '停止時間を短い順に並べ、データ数 × 0.95 / 0.99 を切り上げた順位の値です。停止が 100 回未満の P99 は最大値と同じです。', ''),
            @('指標', '目標超過の停止時間', '目標を超えた各停止の全時間を合計し、全停止時間に占める割合を算出します。回数の割合と合わせて、少数の長い停止へ時間が集中しているかを確認できます。', ''),
            @('指標', 'Full GC の正味回収量', '同一イベントの GC 前後のヒープ使用量の差です。使用量の減少なしにはログ値の丸めも含まれます。回収後の使用量の連続増加は、再起動と測定欠落で区切ります。', '同程度の負荷で回収後も使用量が増え続ける場合は、クラス別の保持量を比較してください。'),
            @('指標', 'GC スループット', 'ログの期間 (または区間) のうち、GC で停止していない時間の割合 (%) です。100% - 停止時間の合計 ÷ 経過時間。', '全体で 95% 未満で「警告」、90% 未満で「重大」。10 分間の値が 90% 未満で「注意」、80% 未満で「警告」。'),
            @('指標', 'GC 前 / GC 後のヒープ', 'GC の直前・直後のヒープ全体の使用量 (MB) です。GC 後の値は、GC で回収できなかったデータ (生存オブジェクト) の量の目安です。', ''),
            @('指標', '生存データ量の推定', ('最後に JVM が起動してからの、{0} 分ごとの GC 後ヒープの最小値のうち最大の値です。その時点でアプリケーションが保持しているデータ量の目安です。' -f $GcBaselineMinutes), '最大ヒープの 70% 以上で「警告」、85% 以上で「重大」 (空きが少なく、GC の頻発・Full GC・OutOfMemoryError につながる)。'),
            @('指標', '増加傾向', ('最後に JVM が起動してからの {0} 分ごとの GC 後ヒープの最小値の回帰直線の傾き (MB/時) と決定係数 (R²) です。生存データが時間とともに増え続けている場合は、メモリリークの可能性があります。GC分析の「増加傾向」には、判定に使える (8 区間以上・2 時間以上) 回帰直線で R² が 0.6 以上の場合だけ傾きを表示します。' -f $GcBaselineMinutes), '2 時間以上・8 点以上で算出。R² が 0.6 以上で増加量が最大ヒープの 5% (最低 20 MB) 以上の場合に「警告」、24 時間以内に最大ヒープの 90% に達するペースの場合は「重大」。'),
            @('指標', 'メモリリークの判定', '増加傾向による判定の結果です (GC分析・GC所見・GCグラフ・GC考察で同じ結果)。「警告 / 重大 (増加傾向あり)」「注意 (増加の兆候あり・情報不足で判定不可)」「判定不可 (情報不足)」「判定不可 (記録なし)」「増加傾向なし」のいずれかです。判定できない場合も、GC所見に「メモリリークの判定 (判定不可)」として理由と必要なログを書きます (総合評価が良好でも、メモリリークがないとは言えません)。', ('判定に必要な情報: 最後の JVM の起動以降に {0} 分の区間 8 区間以上・2 時間以上。足りない場合でも、4 区間以上の暫定の回帰直線で傾きが正・R² 0.6 以上・増加量 5 MB (しきい値の 10%) 以上、かつこのペースで 24 時間以内の記録で増加量がしきい値に達するときは「注意」(増加の兆候。判定に必要な情報が不足)。判定できる期間でも増加量がしきい値未満で、同じ条件を満たす場合も「注意」(判定に必要な期間が不足)。Old 領域を回収する GC (Full GC・Mixed GC・並行サイクル) がない期間の増加は、回収前の不要なオブジェクトの可能性もある旨を添えます。' -f $GcBaselineMinutes)),
            @('指標', 'ヒープ容量 / 最大ヒープ', 'ヒープ容量は JVM が OS から確保しているヒープの大きさ (コミット済み)、最大ヒープは -Xmx などで設定した上限です。', '最大ヒープは GC ログの Heap Max Capacity・CommandLine flags 等を優先。値がない場合はサービス・コンテナ別の構成前提を使い、未設定または観測値と矛盾する場合は確保済み容量の最大値で代用 (推定)。'),
            @('指標', '割り当て速度', '連続する停止で、前回の GC 後から今回の GC 前までのヒープ使用量の増分を実測間隔の秒数で割った推定値 (MB/秒) です。再起動・欠測・同時刻の対は使いません。', '平均 1,000 MB/秒以上で「注意」。並行回収がある場合は、実際の割り当て量より小さくなることがあります。'),
            @('指標', '昇格速度', 'Young GC で Old 領域へ昇格した量の推定値を、昇格量と割り当て量が両方分かる間隔の秒数で割った値 (MB/秒) です。', '同じ間隔の割り当て量に占める昇格量が 20% 以上 (昇格量 100 MB 以上・割り当て速度 1 MB/秒以上) で「注意」。'),
            @('指標', 'Humongous', 'G1 GC で、リージョンサイズの半分以上の大きなオブジェクトです。Old 領域に直接割り当てられ、断片化や Full GC の原因になります。', 'Humongous の割り当てによる GC が 10 回以上 (または Young GC の 5% 以上)、または Humongous 領域が最大ヒープの 10% 以上で「注意」(25% 以上で「警告」)。'),
            @('指標', 'メタスペース', 'クラスのメタデータを格納するヒープ外の領域 (MB) です。', 'Last ditch collection で「重大」、Metadata GC Threshold が 3 回以上、または 20% 以上 (32 MB 以上) の増加で「注意」。'),
            @('指標', 'User / Sys / Real', 'CPU 時間 (User: ユーザー、Sys: カーネル) と経過時間 (Real) です。並列度 (User + Sys) ÷ Real を実ワーカー数で割るには、各停止の gc+task と gc+cpu の記録を使います。', '50 ms 以上の停止の 10% 以上 (3 回以上) で User + Sys < Real × 0.9 の場合は「警告」 (CPU 不足・ECS の CPU 制限)。Sys が User の 30% 以上 (User + Sys が 1 秒以上) で「注意」。'),
            @('指標', '退避失敗・昇格失敗', 'GC で生き残ったオブジェクトを移す先の空き領域がなくなった状態です (G1 の to-space exhausted / Evacuation Failure、Parallel / CMS の promotion failed、CMS の concurrent mode failure)。停止時間が大幅に延び、Full GC につながります。', '1 回でも発生した場合は「重大」。'),
            @('指標', 'JVM の再起動', 'Using G1 などの JVM の起動時の行、または JVM の稼働時間の巻き戻りから、JVM の再起動を検出します。', '再起動を検出した場合は「警告」 (OutOfMemoryError・ECS タスクの再起動の可能性)。'),
            @('指標', '安全点の停止', 'GC を含む、JVM のすべての停止の時間です (-Xlog:safepoint または -XX:+PrintGCApplicationStoppedTime を出力している場合のみ)。', '最大 1,000 ms 以上で「警告」。'),
            @('集計方法', 'access_log の 5xx 突合せ', '同じ ECS タスクの高負荷区間とその他の区間で、リクエスト数を分母とした 5xx 率と差を比較します。', 'どちらかのリクエスト数がゼロ、または ZIP 更新日時に基づく GC 時刻を含む場合は評価不可。タイムゾーンの一致を確認してください。'),
            @('集計方法', 'JVM の単位', 'ECS タスクID のフォルダー (mid/<ECS タスクID>/) ごとに、gc.log で始まるファイル (ローテーションされたファイルを含む) をまとめて 1 つの JVM として集計します。', ''),
            @('集計方法', '集計単位', ('GC時系列シート・GCグラフシートは、{0}集計しています (-GcBucketMinutes で変更できます。0 の場合は、GC ログの期間から 1 JVM あたりの区間数が {1} 以下になる単位を自動で決定)。' -f $(if ($gcUnitPhrase) { $gcUnitPhrase + 'に' } else { '' }), $GcMaxBuckets), ''),
            @('集計方法', '対応する GC ログの形式', 'JDK 9 以降の統合ログ (-Xlog:gc*。デコレーターの time / uptime / uptimemillis など) と、JDK 8 以前の形式 (-XX:+PrintGCDetails / -XX:+PrintGCDateStamps / -XX:+PrintGCTimeStamps) の G1 / Parallel / CMS / Serial GC に対応しています (ZGC・Shenandoah は主な項目のみ)。', '稼働時間だけが出力されているログは、zip のファイルの更新日時を最後の行の時刻とみなして時刻を求めます。'),
            @('判定', '重要度', '重大: 応答時間・可用性に大きな影響があり、対策が必要 / 警告: 影響が出ている可能性が高く、確認が必要 / 注意: 傾向として確認が望ましい / 情報: 参考情報。JVM の総合評価は、所見の最も高い重要度です (問題がない場合は「良好」)。', '判定は GC ログの値に基づく目安です。アクセス状況・ミドルウェアログとあわせて確認してください。')
        )
        $rows = New-Object 'System.Collections.Generic.List[object[]]'
        foreach ($gd in $guide) { $rows.Add([object[]]$gd) }
        $cols = @(
            @{ H = '分類'; W = 12; S = $S_LABEL; I = 0 },
            @{ H = '項目'; W = 26; S = $S_ALERT_B; I = 1 },
            @{ H = '説明'; W = 90; S = $S_WRAP; I = 2 },
            @{ H = '目安・判定基準 (所見の重要度)'; W = 70; S = $S_WRAP; I = 3 }
        )
        Write-TableSheet -Zip $xlsx -Name $GcSheetGuide -Title 'GC 解説 (GC の種類・指標の見方)' -Note 'GC分析・GC所見・GCグラフ・GC時系列・GC一覧・GC原因別の各シートの指標と、所見の判定基準の説明' -NoteIsAlert $false -Columns $cols -Rows $rows
    }

    # ===== タスク負荷分散 (tracelog / access_log がある場合) =====
    if ($script:optTask) {
        if ($taskGroups.Length -gt 0) { Write-TaskSheets $xlsx }
        elseif (-not $script:optCore) {
            $emptyTaskRows = New-Object 'System.Collections.Generic.List[object[]]'
            Write-TableSheet -Zip $xlsx -Name $TaskSheetAnalysis -Title 'タスク負荷分散' `
                -Note ('{0} ／ 出力対象に tracelog・access_log がないか、リクエストの時刻を認識できる行がありませんでした。' -f $scopeNote) `
                -NoteIsAlert $false -Columns @(@{ H = '項目'; W = 30; S = $S_TEXT; I = 0 }) -Rows $emptyTaskRows
        }
    }

    # ===== MW アクセスログ集計 (access_log がある場合) =====
    if ($script:optMwAccess) {
        if ($mwAccessFiles.Length -gt 0) { Write-MwAccessSheets $xlsx }
        elseif (-not $script:optCore) {
            $emptyMwRows = New-Object 'System.Collections.Generic.List[object[]]'
            Write-TableSheet -Zip $xlsx -Name $MwAccessSheetSummary -Title 'ミドルウェア アクセスログ集計' `
                -Note ('{0} ／ 出力対象のミドルウェアログに、ファイル名が {1} で始まるファイルはありませんでした。' -f $scopeNote, $TaskAccessPrefix) `
                -NoteIsAlert $false -Columns @(@{ H = '項目'; W = 30; S = $S_TEXT; I = 0 }) -Rows $emptyMwRows
        }
    }

    # ===== SQL一覧・SQL集計 =====
    if ($script:optSql) {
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
    Write-TableSheet -Zip $xlsx -Name 'SQL一覧' -Title 'SQL クエリ一覧' -Note $note -NoteIsAlert $noteAlert -Columns $cols -Rows $items -Note2 $script:DatabaseNote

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
    Write-TableSheet -Zip $xlsx -Name 'SQL集計' -Title 'SQL クエリ集計' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rows -Note2 $script:DatabaseNote
    } # end if ($script:optSql)

    # ===== tracelog抽出・tracelog_XML一覧 =====
    if ($script:optTrace) {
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

    # ===== tracelog_XML一覧 (アプリケーションログの tracelog がある場合) =====
    if ($traceXmlFiles.Length -gt 0) {
        $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()
        $txSorted = Get-TimeSortedRows $script:TraceXmlRows
        $script:TraceXmlRows.Clear()
        $txExpanded = Expand-XmlSheetData $txSorted 13 $TraceXmlFlagTag $script:TraceXmlColNames $script:TraceXmlColWidth $S_FLAG_NORM
        $txSorted = $null
        $items = $txExpanded.Rows
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add(@{ H = 'No'; W = 8; S = $S_INT; I = -1 })
        $cols.Add(@{ H = ('出力日時' + "`n" + '(時刻のない行は直前のログの時刻)'); W = 26; S = $S_DT; I = 0 })
        $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
        $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 })
        $cols.Add(@{ H = 'IP アドレス'; W = 16; S = $S_TEXT; I = 3 })
        $cols.Add(@{ H = 'ログファイル'; W = 38; S = $S_TEXT; I = 4 })
        $cols.Add(@{ H = '行番号'; W = 9; S = $S_INT; I = 5 })
        # <ErrorFlag> は常に先頭付近へ配置し、見出し (バーガンディ背景)・異常値 (赤背景・濃赤太字)・通常値 (淡黄背景) で目立たせる
        $cols.Add(@{ H = ('ErrorFlag' + "`n" + '(★重要)'); W = 14; S = $S_FLAG_NORM; HS = $S_HDR_FLAG; I = 11; SI = 12 })
        if ($script:TraceXmlExpand) {
            $cols.Add(@{ H = ('XML の' + "`n" + 'ルート要素'); W = 16; S = $S_TEXT; I = 6 })
            foreach ($dc in $txExpanded.Cols) { $cols.Add($dc) }
            if ($script:TraceXmlHasOver) { $cols.Add(@{ H = ('その他の項目' + "`n" + '(項目名=値)'); W = 50; S = $S_WRAP; I = 10 }) }
        }
        $cols.Add(@{ H = ('XML 以外の出力内容' + "`n" + '(Bean・クラス・メッセージ等)'); W = 48; S = $S_TEXT; I = 7 })
        if ($script:TraceXmlHasNote) { $cols.Add(@{ H = '備考'; W = 50; S = $S_ALERT_B; I = 9 }) }
        $cols.Add(@{ H = ('XML 全文' + "`n" + '※全文はセルを選択して確認'); W = 80; S = $S_TEXT; I = 8 })
        $noteAlert = ($script:TraceXmlFlagErr -gt 0)
        # 一覧に出力するのは ErrorFlag が正常値以外 (異常) の行だけ (正常値の行・ErrorFlag のない行は、件数分布シートでのみ全件を数える)
        if ($script:TraceXmlFlagErr -gt $items.Length) {
            $note = ('{0} ／ 注意: ErrorFlag 異常 ({6}) の {3:N0} 件のうち {2:N0} 件のみ出力 ({5}) ／ XML 全 {1:N0} 行 (異常でない {7:N0} 行は出力しません) ／ 出力形式: {4}' -f $scopeNote, $script:TraceXmlTotal, $items.Length, $script:TraceXmlFlagErr, $traceXmlModeText, $traceXmlLimitText, $FlagErrorLabel, ($script:TraceXmlTotal - $script:TraceXmlFlagErr))
            $noteAlert = $true
        }
        else {
            $note = ('{0} ／ 対象 {1:N0} ファイル ／ ErrorFlag が 0 以外 (異常: {5}) の {3:N0} 件のみ出力 ／ XML 全 {2:N0} 行 (異常でない {6:N0} 行は出力しません) ／ 出力形式: {4}' -f $scopeNote, $traceXmlFiles.Length, $script:TraceXmlTotal, $script:TraceXmlFlagErr, $traceXmlModeText, $FlagErrorLabel, ($script:TraceXmlTotal - $script:TraceXmlFlagErr))
        }
        $note2 = ('※ このシートには <ErrorFlag> が正常値 ({1}) 以外の行だけを出力しています (ErrorFlag の値が空・タグがない行は 0 と同じ扱いで出力しません)。異常値は赤背景・太字で強調表示しています。ErrorFlag の値ごとの時間帯別の件数分布 (正常な行を含む全件) は「{0}」シートにあります。' -f $TraceXmlOverviewSheet, $FlagNormalText)
        Write-TableSheet -Zip $xlsx -Name $TraceXmlSheetName -Title 'tracelog XML 一覧 (ErrorFlag が 0 以外の行のみ)' -Note $note -NoteIsAlert $noteAlert -Columns $cols.ToArray() -Rows $items -Note2 $note2
        $script:CalTraceSheet += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
        $script:CalTraceOutN = $items.Length
        Write-FlagOverviewSheet -Zip $xlsx -Name $TraceXmlOverviewSheet -Title 'tracelog XML 一覧の概要 (ErrorFlag の値ごとの時間帯別件数)' -FlagName 'ErrorFlag' -ListSheet $TraceXmlSheetName `
            -Hours $script:TraceXmlFlagHours -Values $script:TraceXmlFlagValues -Total $script:TraceXmlTotal -Shown $items.Length -Abnormal $script:TraceXmlFlagErr -ScopeNote $scopeNote
    }
    } # end if ($script:optTrace)

    # ===== accesslog一覧 =====
    if ($script:optAccess) {
    # CA_ERRORFLG は設定にかかわらず必ず列に展開し、他の XML 項目は -AccessXmlMode (Expand / Raw) に応じて展開または文字列のまま出力する
    $calT0 = [System.Diagnostics.Stopwatch]::GetTimestamp()
    $axSorted = Get-TimeSortedRows $script:AccessRows
    $script:AccessRows.Clear()
    $axExpanded = Expand-XmlSheetData $axSorted 12 $AccessFlagTag $script:AccessColNames $script:AccessColWidth $S_CENTER
    $axSorted = $null
    $items = $axExpanded.Rows
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add(@{ H = 'No'; W = 8; S = $S_INT; I = -1 })
    $cols.Add(@{ H = ('出力日時' + "`n" + '(時刻のない行は直前のログの時刻)'); W = 26; S = $S_DT; I = 0 })
    $cols.Add(@{ H = 'コンテナ'; W = 9; S = $S_CENTER; I = 1 })
    $cols.Add(@{ H = 'ECS サービス'; W = 13; S = $S_TEXT; I = 2 })
    $cols.Add(@{ H = 'ログファイル'; W = 34; S = $S_TEXT; I = 3 })
    $cols.Add(@{ H = '行番号'; W = 9; S = $S_INT; I = 4 })
    # <CA_ERRORFLG> は XML 展開設定にかかわらず必ず Excel 表の列に展開する
    $cols.Add(@{ H = 'CA_ERRORFLG'; W = 15; S = $S_CENTER; HS = $S_HDR_FLAG; I = 10; SI = 11 })
    if ($script:AccessXmlExpand) {
        $cols.Add(@{ H = ('XML の' + "`n" + 'ルート要素'); W = 18; S = $S_TEXT; I = 5 })
        foreach ($dc in $axExpanded.Cols) { $cols.Add($dc) }
        if ($script:AccessHasOver) { $cols.Add(@{ H = ('その他の項目' + "`n" + '(項目名=値)'); W = 50; S = $S_WRAP; I = 9 }) }
    }
    $cols.Add(@{ H = ('XML 以外の出力内容' + "`n" + '(レベル・スレッドなど)'); W = 40; S = $S_TEXT; I = 6 })
    if ($script:AccessHasNote) { $cols.Add(@{ H = '備考'; W = 50; S = $S_ALERT_B; I = 8 }) }
    # XML 全文は折り返さず 1 行表示 (全文はセル選択で確認)
    $cols.Add(@{ H = ('XML 全文' + "`n" + '※全文はセルを選択して確認'); W = 80; S = $S_TEXT; I = 7 })
    $noteAlert = ($script:AccessFlagErr -gt 0)
    if ($script:AccessFlagErr -gt $items.Length) {
        $note = ('{0} ／ 注意: CA_ERRORFLG 異常 ({6}) の {3:N0} 件のうち {2:N0} 件のみ出力 ({5}) ／ XML 全 {1:N0} 行 (異常でない {7:N0} 行は出力しません) ／ 出力形式: {4}' -f $scopeNote, $script:AccessTotal, $items.Length, $script:AccessFlagErr, $accessXmlModeText, $accessLimitText, $FlagErrorLabel, ($script:AccessTotal - $script:AccessFlagErr))
        $noteAlert = $true
    }
    elseif ($accessFiles.Length -eq 0) {
        $note = ('{0} ／ 出力対象のアプリケーションログに、ファイル名に {1} を含むファイルはありませんでした。' -f $scopeNote, $AccessFileWord)
    }
    else {
        $note = ('{0} ／ ファイル名に {1} を含むアプリケーションログ ({2:N0} ファイル) ／ CA_ERRORFLG が 0 以外 (異常: {6}) の {4:N0} 件のみ出力 ／ XML 全 {3:N0} 行 (異常でない {7:N0} 行は出力しません) ／ 出力形式: {5}' -f $scopeNote, $AccessFileWord, $accessFiles.Length, $script:AccessTotal, $script:AccessFlagErr, $accessXmlModeText, $FlagErrorLabel, ($script:AccessTotal - $script:AccessFlagErr))
    }
    $axNote2 = ('※ このシートには <CA_ERRORFLG> が正常値 ({1}) 以外の行だけを出力しています (CA_ERRORFLG の値が空・タグがない行は 0 と同じ扱いで出力しません)。CA_ERRORFLG の値ごとの時間帯別の件数分布 (正常な行を含む全件) と HTTP 応答状況は「{0}」シートにあります。' -f $AccessOverviewSheet, $FlagNormalText)
    Write-TableSheet -Zip $xlsx -Name $AccessSheetName -Title 'accesslog 一覧 (CA_ERRORFLG が 0 以外の行のみ)' -Note $note -NoteIsAlert $noteAlert -Columns $cols.ToArray() -Rows $items -Note2 $axNote2
    $script:CalAccessSheet += [System.Diagnostics.Stopwatch]::GetTimestamp() - $calT0
    $script:CalAccessOutN = $items.Length
    Write-FlagOverviewSheet -Zip $xlsx -Name $AccessOverviewSheet -Title 'accesslog 一覧の概要 (HTTP 応答状況・CA_ERRORFLG の値ごとの時間帯別件数)' -FlagName 'CA_ERRORFLG' -ListSheet $AccessSheetName `
        -Hours $script:AccessFlagHours -Values $script:AccessFlagValues -Total $script:AccessTotal -Shown $items.Length -Abnormal $script:AccessFlagErr -ScopeNote $scopeNote -HttpFiles $accessFiles
    } # end if ($script:optAccess)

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
    if ($script:optCore) {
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
    Write-XlsxRow $sheet 3 @(('ECS サービス別の発生件数は表示期間 ({0}) の表、時間帯別の発生件数は集計単位 ({1}) ごとの表を横に並べています。グラフには「グラフ」シートで選んだ集計単位の表を表示します。{2}。' -f ($periodTexts -join ' / '), ($unitTexts -join ' / '), $periodRuleText)) @($S_NOTE)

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
        $vals[$c0] = ('■ ECS サービス別 発生件数 ({0}: {1} ～)' -f $graphPeriods[$p].Text, ([datetime]::new($graphPeriods[$p].Start)).ToString('yyyy/MM/dd HH:mm'))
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
            $vals[$u.Col] = ([datetime]::new($u.First + [long]$b * $u.Ticks)).ToString($u.Format)
            $rowStyles[$u.Col] = $S_TEXT
            for ($m = 0; $m -lt $nV; $m++) {
                $vals[$u.Col + 1 + $m] = $u.Data[$m][$b]
                $rowStyles[$u.Col + 1 + $m] = $S_INT
            }
        }
        Write-XlsxRow $sheet ($timeFirstRow + $b) $vals $rowStyles
    }
    Close-XlsxSheet $sheet $null $null
    } # end if ($script:optCore) グラフデータ

    # ===== タスク負荷データ (タスク負荷グラフの元データ) =====
    if ($script:optTask -and $taskGroups.Length -gt 0) { Write-TaskDataSheet $xlsx $taskGroups $taskLayout }

    # ===== 対象ファイル・MW エラー 1 行マージ前 =====
    if ($script:optCore) {
    $rows = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($f in $allFiles) {
        $mode = '解析対象'
        if (-not $f.Analyze) { $mode = '検索のみ' }
        elseif (-not $f.NeedRead) { $mode = 'スキップ' }
        $traceHits = $null
        if ($f.Trace) { $traceHits = $f.TraceHits }
        $accessRows = $null
        if ($f.Access) { $accessRows = $f.AccessRows }
        $rawErr = $null
        if ($f.NeedEvents -and $f.Kind -eq 'MW') { $rawErr = $f.RawErr }
        $gcEv = $null
        if ($f.Gc) { $gcEv = $f.GcEvents }
        $taskInfo = $null
        if ($f.TaskSrc.Length -gt 0) { $taskInfo = ('{0}: {1}' -f $TaskSrcShort[$f.TaskSrc], $f.TaskKey) }
        $linesVal = $f.Lines
        $errVal = $f.Err
        $warnVal = $f.Warn
        $sqlVal = $f.Sql
        if ($f.Analyze -and -not $f.NeedRead) { $linesVal = $null }
        if (-not $f.NeedEvents) { $errVal = $null; $warnVal = $null }
        if (-not $f.NeedSql) { $sqlVal = $null }
        $winOutVal = $null
        if ($script:WinOn -and $f.NeedRead) { $winOutVal = $f.WinOut }
        $txFlagVal = $null
        if ($f.TraceXml) { $txFlagVal = $f.TraceXmlFlagErr }
        $axFlagVal = $null
        if ($f.Access) { $axFlagVal = $f.AccessFlagErr }
        $rows.Add(@($KindLabel[$f.Kind], $f.Container, $f.Service, $f.Task, $f.ZipPath, $f.Size, $linesVal, $f.First, $f.Last, $errVal, $warnVal, $sqlVal, $f.Note,
                $mode, $f.Format, $f.FormatBy, $f.Hits, $traceHits, $accessRows, $rawErr, $gcEv, $taskInfo, $f.TaskReq, $winOutVal, $txFlagVal, $axFlagVal))
    }
    # 調査対象から除外したファイル (読み込んでいないため、パスとサイズのみ)
    foreach ($x in $excludedFiles) {
        $rows.Add(@('-', $x.Container, $x.Service, '-', $x.ZipPath, $x.Size, $null, $null, $null, $null, $null, $null, 'mid 配下の perf フォルダー内のため調査対象外',
                '除外', '-', '-', $null, $null, $null, $null, $null, $null, $null, $null, $null, $null))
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
    $cols.Add(@{ H = ('エラー行数' + "`n" + '(マージ前)'); W = 11; S = $S_INT; I = 19 })
    $cols.Add(@{ H = '警告件数'; W = 11; S = $S_INT; I = 10 })
    if ($script:optSql) { $cols.Add(@{ H = 'SQL 件数'; W = 11; S = $S_INT; I = 11 }) }
    if ($script:optTrace) { $cols.Add(@{ H = ('tracelog' + "`n" + '抽出行数'); W = 11; S = $S_INT; I = 17 }) }
    if ($script:optTrace -and $traceXmlFiles.Length -gt 0) { $cols.Add(@{ H = ('tracelog XML' + "`n" + 'ErrorFlag 異常' + "`n" + '(一覧に出力)'); W = 14; S = $S_INT; I = 24 }) }
    if ($script:optAccess) { $cols.Add(@{ H = ('accesslog' + "`n" + 'XML 行数' + "`n" + '(全件)'); W = 11; S = $S_INT; I = 18 }) }
    if ($script:optAccess) { $cols.Add(@{ H = ('accesslog' + "`n" + 'CA_ERRORFLG 異常' + "`n" + '(一覧に出力)'); W = 16; S = $S_INT; I = 25 }) }
    if ($script:optGc) { $cols.Add(@{ H = ('GC' + "`n" + 'イベント数'); W = 11; S = $S_INT; I = 20 }) }
    if ($script:optTask -and ($taskAccessFiles.Length + $taskTraceFiles.Length) -gt 0) {
        $cols.Add(@{ H = ('タスク負荷分散' + "`n" + '(集計元: タスク)'); W = 30; S = $S_TEXT; I = 21 })
        $cols.Add(@{ H = ('リクエスト数' + "`n" + '(タスク負荷分散)'); W = 13; S = $S_INT; I = 22 })
    }
    if ($hasSearch) { $cols.Add(@{ H = '検索一致行数'; W = 13; S = $S_INT; I = 16 }) }
    if ($script:WinOn) { $cols.Add(@{ H = ('対象期間外' + "`n" + '(除外件数)'); W = 12; S = $S_INT; I = 23 }) }
    $cols.Add(@{ H = '備考'; W = 50; S = $S_ALERT_B; I = 12 })
    $note = ('{0} ／ 出力対象 {1}' -f $scopeNote, $fileCountText)
    if ($searchFiles.Length -gt 0) { $note += (' ／ 検索のみ (出力対象外のログ) {0:N0} ファイル' -f $searchFiles.Length) }
    if ($excludedFiles.Count -gt 0) { $note += (' ／ 除外 (mid 配下の perf フォルダー内) {0:N0} ファイル' -f $excludedFiles.Count) }
    $note2 = '※ ミドルウェアログのエラー件数は 1 行マージ後の件数 (1 行ずつ出力されたスタックトレースを 1 件にまとめた件数)、エラー行数 (マージ前) はまとめる前の行数'
    if ($script:WinOn) { $note2 += (' ／ ログ開始・終了時刻はファイル全体の時刻、件数は対象期間 ({0}) の件数。対象期間外 (除外件数) は期間外として集計から除いた記録の数 (エラー・警告・SQL・一覧の行・タスク負荷のリクエストなどの合計)' -f $winRangeText) }
    Write-TableSheet -Zip $xlsx -Name '対象ファイル' -Title '対象ファイル一覧' -Note $note -NoteIsAlert $false -Columns $cols.ToArray() -Rows $rows -Note2 $note2

    # ===== MW エラーの 1 行マージ前の分析・一覧 (グレーアウトしてシートの最後に置く。参考) =====
    $rawRows = Get-AnalysisRows $script:RawGroups.Values
    $cols = Get-AnalysisColumns 'エラー'
    $note = ('{0} ／ {1:N0} 行 ({2:N0} 種類) ／ 1 行マージ前 (ログ 1 行ごと) の集計。スタックトレースを 1 件にまとめた集計は「{3}」シートを参照' -f $scopeNote, $script:RawErrTotal, $rawRows.Count, $MwErrMergedAnalysis)
    Write-TableSheet -Zip $xlsx -Name $MwErrRawAnalysis -Title 'ミドルウェアログ：エラー分析 (1 行マージ前・参考)' -Note $note -NoteIsAlert $false -Columns $cols -Rows $rawRows -Gray
    $items = Get-TimeSortedRows $script:RawDetails
    $cols = Get-ListColumns 'エラー' $true $false
    if ($script:RawErrTotal -gt $items.Length) {
        $note = ('{0} ／ 注意: {1:N0} 行のうち {2:N0} 行のみ出力 (上限 -MaxDetailRows) ／ 1 行マージ前 (ログ 1 行ごと)。1 件にまとめた一覧は「{3}」シートを参照' -f $scopeNote, $script:RawErrTotal, $items.Length, $MwErrMergedList)
    }
    else {
        $note = ('{0} ／ {1:N0} 行 ／ 発生時刻順 ／ 1 行マージ前 (ログ 1 行ごと)。1 件にまとめた一覧は「{2}」シートを参照' -f $scopeNote, $script:RawErrTotal, $MwErrMergedList)
    }
    Write-TableSheet -Zip $xlsx -Name $MwErrRawList -Title 'ミドルウェアログ：エラー一覧 (1 行マージ前・参考)' -Note $note -NoteIsAlert $false -Columns $cols -Rows $items -Gray
    } # end if ($script:optCore) 対象ファイル・マージ前

    # 保護: 万一出力されたシートが 0 枚にならないようにする
    if ($script:SheetDefs.Count -eq 0) {
        $emptyRows = New-Object 'System.Collections.Generic.List[object[]]'
        Write-TableSheet -Zip $xlsx -Name '出力結果' -Title '出力結果' -Note ('{0} ／ 選択したカテゴリ ({1}) に該当する出力データはありませんでした。' -f $scopeNote, $selectedSectionText) -NoteIsAlert $false -Columns @(@{ H = '項目'; W = 30; S = $S_TEXT; I = 0 }) -Rows $emptyRows
    }

    # ===== ブック構成ファイル =====
    $nsBase = 'http://schemas.openxmlformats.org'
    $nSheets = $script:SheetDefs.Count

    # グラフを置くシートごとの描画 (drawingN.xml)。グラフの番号 (chartN.xml) はブック全体の通し番号、描画内の参照 (rIdN) は描画ごとの番号
    $drawings = New-Object System.Collections.Generic.List[object]
    if ($chartSheetNo -gt 0) { $drawings.Add(@{ SheetNo = $chartSheetNo; Anchors = $anchors; Charts = $chartXmls }) }
    if ($gcChartSheetNo -gt 0) { $drawings.Add(@{ SheetNo = $gcChartSheetNo; Anchors = $gcAnchors; Charts = $gcChartXmls }) }
    if ($null -ne $script:TaskDrawing) { $drawings.Add(@{ SheetNo = $script:TaskDrawing.SheetNo; Anchors = $script:TaskDrawing.Anchors; Charts = $script:TaskDrawing.Charts }) }
    $chartTotal = 0
    for ($d = 0; $d -lt $drawings.Count; $d++) {
        $dr = $drawings[$d]
        $dn = $d + 1
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships">')
        for ($i = 0; $i -lt $dr.Charts.Count; $i++) {
            $chartTotal++
            Add-ZipTextEntry $xlsx ('xl/charts/chart{0}.xml' -f $chartTotal) $dr.Charts[$i]
            [void]$sb.Append(('<Relationship Id="rId{0}" Type="{1}/officeDocument/2006/relationships/chart" Target="../charts/chart{2}.xml"/>' -f ($i + 1), $nsBase, $chartTotal))
        }
        [void]$sb.Append('</Relationships>')
        Add-ZipTextEntry $xlsx ('xl/drawings/drawing{0}.xml' -f $dn) ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="' + $nsBase + '/drawingml/2006/spreadsheetDrawing" xmlns:a="' + $nsBase + '/drawingml/2006/main">' + $dr.Anchors.ToString() + '</xdr:wsDr>')
        Add-ZipTextEntry $xlsx ('xl/drawings/_rels/drawing{0}.xml.rels' -f $dn) $sb.ToString()
        Add-ZipTextEntry $xlsx ('xl/worksheets/_rels/sheet{0}.xml.rels' -f $dr.SheetNo) ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsBase + '/package/2006/relationships"><Relationship Id="rId1" Type="' + $nsBase + '/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + $dn + '.xml"/></Relationships>')
    }

    Add-ZipTextEntry $xlsx 'xl/styles.xml' (Get-StylesXml)

    # workbook.xml
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + $nsBase + '/spreadsheetml/2006/main" xmlns:r="' + $nsBase + '/officeDocument/2006/relationships">')
    [void]$sb.Append('<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300" tabRatio="900"/></bookViews><sheets>')
    foreach ($d in $script:SheetDefs) {
        [void]$sb.Append(('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (ConvertTo-XmlText $d.Name), $d.No))
    }
    [void]$sb.Append('</sheets>')
    $defNamesSb = New-Object System.Text.StringBuilder
    # グラフの集計単位の切り替えに使う名前 (Sheet を指定した名前は、そのシートだけで有効な名前)
    foreach ($gn in $graphNames) {
        $scope = ''
        if ($gn.Sheet) {
            $sd = @($script:SheetDefs | Where-Object { $_.Name -eq $gn.Sheet })[0]
            $scope = (' localSheetId="{0}"' -f ($sd.No - 1))
        }
        [void]$defNamesSb.Append(('<definedName name="{0}"{1}>{2}</definedName>' -f $gn.Name, $scope, (ConvertTo-XmlText $gn.F)))
    }
    foreach ($d in $script:SheetDefs) {
        if ($d.FilterRef) {
            $fp = $d.FilterRef.Split(':')
            $abs = [regex]::Replace($fp[0], '^([A-Z]+)(\d+)$', '$$$1$$$2') + ':' + [regex]::Replace($fp[1], '^([A-Z]+)(\d+)$', '$$$1$$$2')
            [void]$defNamesSb.Append(('<definedName name="_xlnm._FilterDatabase" localSheetId="{0}" hidden="1">{1}!{2}</definedName>' -f ($d.No - 1), ("'" + $d.Name + "'"), $abs))
        }
    }
    foreach ($d in $script:SheetDefs) {
        if ($d.TitleRow -gt 0) {
            [void]$defNamesSb.Append(('<definedName name="_xlnm.Print_Titles" localSheetId="{0}">{1}!${2}:${2}</definedName>' -f ($d.No - 1), ("'" + $d.Name + "'"), $d.TitleRow))
        }
    }
    if ($defNamesSb.Length -gt 0) {
        [void]$sb.Append('<definedNames>').Append($defNamesSb.ToString()).Append('</definedNames>')
    }
    [void]$sb.Append('<calcPr calcId="191029"/></workbook>')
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
    for ($i = 1; $i -le $drawings.Count; $i++) {
        [void]$sb.Append(('<Override PartName="/xl/drawings/drawing{0}.xml" ContentType="{1}.drawing+xml"/>' -f $i, $ct))
    }
    for ($i = 1; $i -le $chartTotal; $i++) {
        [void]$sb.Append(('<Override PartName="/xl/charts/chart{0}.xml" ContentType="{1}.drawingml.chart+xml"/>' -f $i, $ct))
    }
    [void]$sb.Append('</Types>')
    Add-ZipTextEntry $xlsx '[Content_Types].xml' $sb.ToString()
}

# 同じフォルダーに書き出し、ブックを閉じてから一度の移動で公開する。
$outTmp = Join-Path $outDir ([IO.Path]::GetRandomFileName())
$outStream = [IO.FileStream]::new($outTmp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
try {
    $xlsx = [IO.Compression.ZipArchive]::new($outStream, [IO.Compression.ZipArchiveMode]::Create)
    try { Write-LogWorkbook $xlsx } finally { $xlsx.Dispose() }
    if ($autoReportName) {
        try { [IO.File]::Move($outTmp, $outFull) }
        catch [IO.IOException] {
            if (-not [IO.File]::Exists($outFull)) { throw }
            $stem = [IO.Path]::GetFileNameWithoutExtension($outFull)
            do {
                $candOut = Join-Path $outDir ($stem + '_' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.xlsx')
            } while ((Test-SameFilePath $candOut $calFull) -or (Test-SameFilePath $candOut $zipFull) -or [IO.File]::Exists($candOut))
            $outFull = $candOut
            [IO.File]::Move($outTmp, $outFull)
        }
    }
    else { Move-CompletedFile $outTmp $outFull }
}
finally {
    $outStream.Dispose()
    [IO.File]::Delete($outTmp)
}

# ロックを保持したまま、この実行が使用したチェックポイントだけを片付ける。
if (-not $KeepWork) {
    foreach ($f in $allFiles) {
        [IO.File]::Delete((Join-Path $workDir $f.CkName))
        [IO.File]::Delete((Get-CheckpointSpanPath (Join-Path $workDir $f.CkName)))
    }
    [IO.File]::Delete($sigFile)
    $removeEmptyWorkDir = $true
}

# 一覧の 1 行あたりの処理時間を保存する (今回解析した行・出力した行がともに $CalMinRows 行以上の場合。GUI の処理時間の目安に使う)
#   Parse = 対象ファイル (tracelog / accesslog) の読み込み・解析 (今回解析したファイルの時間 / 行数)、Out = 一覧への登録・列の展開・シートへの書き込み (出力した行)
$calCanSave = $true
try { Assert-SafeCalibrationPath $calFull $zipFull $outFull $workDir }
catch {
    Write-Warning ('処理時間校正ファイルの保存を中止しました: {0}' -f $_.Exception.Message)
    $calCanSave = $false
}
$calMs = 1000.0 / [System.Diagnostics.Stopwatch]::Frequency
if ($calCanSave -and $script:optTrace -and $script:CalTraceParseN -ge $CalMinRows -and $script:CalTraceOutN -ge $CalMinRows) {
    $calParse = ($script:CalTraceParse / $script:CalTraceParseN + [Math]::Max([long]0, [long]($script:CalTraceReplay - $script:CalTraceKeep)) / [double]$script:TraceXmlTotal) * $calMs
    $calOut = ($script:CalTraceKeep + $script:CalTraceSheet) * $calMs / $script:CalTraceOutN
    Save-ListCalibration $calFull ('trace|' + $TraceXmlMode) $calParse $calOut $script:TraceXmlTotal
}
if ($calCanSave -and $script:optAccess -and $script:CalAccessParseN -ge $CalMinRows -and $script:CalAccessOutN -ge $CalMinRows) {
    $calParse = ($script:CalAccessParse / $script:CalAccessParseN + [Math]::Max([long]0, [long]($script:CalAccessReplay - $script:CalAccessKeep)) / [double]$script:AccessTotal) * $calMs
    $calOut = ($script:CalAccessKeep + $script:CalAccessSheet) * $calMs / $script:CalAccessOutN
    Save-ListCalibration $calFull ('access|' + $AccessXmlMode) $calParse $calOut $script:AccessTotal
}

#endregion

#region ---------- 5. 結果表示 ----------

Write-Host ''
Write-Host '===== 解析結果 ====='
Write-Host ('対象            : {0} ／ {1}' -f ($scopeContainers -join ', '), ($scopeServices -join ', '))
Write-Host ('出力カテゴリ    : {0}' -f $selectedSectionText)
Write-Host ('対象期間        : {0} (ログの全期間: {1})' -f $winRangeText, $logFullText)
Write-Host ('対象期間外      : {0}' -f $winOutText)
Write-Host ('対象ファイル    : {0}' -f $fileCountText)
if ($script:optCore) {
    Write-Host ('エラー / 警告   : AP エラー {0:N0} 件 / AP 警告 {1:N0} 件 / MW エラー {2:N0} 件 (1 行マージ前 {4:N0} 行) / MW 警告 {3:N0} 件' -f (Get-KindTotal 'AP|ERROR'), (Get-KindTotal 'AP|WARN'), (Get-KindTotal 'MW|ERROR'), (Get-KindTotal 'MW|WARN'), $script:RawErrTotal)
}
if ($script:optGc) {
    $gcCrit = 0; $gcWarn = 0
    foreach ($j in $script:GcJvms) {
        foreach ($fd in $j.Findings) { if ($fd[0] -eq $SevCrit) { $gcCrit++ } elseif ($fd[0] -eq $SevWarn) { $gcWarn++ } }
    }
    Write-Host ('GC ログ         : {0:N0} ファイル / JVM {1:N0} 個 / GC {2:N0} 回 ／ 所見: 重大 {3:N0} 件・警告 {4:N0} 件 (集計単位 {5})' -f $gcFiles.Length, $script:GcJvms.Count, $script:GcEventTotal, $gcCrit, $gcWarn, $gcUnitText)
}
if ($script:optSql) {
    Write-Host ('SQL クエリ      : {0:N0} 件 ({1:N0} 種類) ／ パラメーター (?) の置換: 置換済 {2:N0} 件・未置換 {3:N0} 件' -f $script:SqlTotal, $script:SqlGroups.Count, $script:SqlBindCounts[1], $script:SqlBindCounts[2])
}
if ($script:optTrace) {
    $traceParts = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $TraceKeywords.Length; $i++) { $traceParts.Add(('{0} {1:N0} 行' -f $TraceKeywords[$i], $script:TraceCounts[$i])) }
    Write-Host ('tracelog 抽出   : {0:N0} 行 ({1}) ／ 対象 {2:N0} ファイル' -f $script:TraceTotal, ($traceParts.ToArray() -join ' / '), $traceFiles.Length)
    if ($traceXmlFiles.Length -gt 0) {
        Write-Host ('tracelog XML    : {0:N0} 行 (うち ErrorFlag 異常 {1:N0} 件のみ一覧に {5:N0} 行出力 / 項目 {2:N0} 列 / 形式 {3}) ／ 対象 {4:N0} ファイル' -f $script:TraceXmlTotal, $script:TraceXmlFlagErr, $script:TraceXmlColNames.Count, $TraceXmlMode, $traceXmlFiles.Length, $script:CalTraceOutN)
    }
}
if ($script:optAccess) {
    Write-Host ('accesslog 一覧  : {0:N0} 行 (うち CA_ERRORFLG 異常 {1:N0} 件のみ一覧に {5:N0} 行出力 / XML の項目 {2:N0} 列 / 形式 {3}) ／ 対象 {4:N0} ファイル' -f $script:AccessTotal, $script:AccessFlagErr, $script:AccessColNames.Count, $AccessXmlMode, $accessFiles.Length, $script:CalAccessOutN)
}
if ($script:optMwAccess -and $mwAccessFiles.Length -gt 0) {
    Write-Host ('MW アクセス集計 : 合計 {0:N0} 件 (JMeter {1:N0} / ヘルスチェック {2:N0} / 通常リクエスト {3:N0}) ／ 対象 {4:N0} ファイル' -f $script:MwAccessTotal, $script:MwAccessCatTotals[0], $script:MwAccessCatTotals[1], $script:MwAccessCatTotals[2], $mwAccessFiles.Length)
}
if ($script:optTask -and ($taskAccessFiles.Length + $taskTraceFiles.Length) -gt 0) {
    $taskWarn = @($taskGroups | Where-Object { $_.JudgeLevel -ge 2 }).Length
    $taskNote = @($taskGroups | Where-Object { $_.JudgeLevel -eq 1 }).Length
    Write-Host ('タスク負荷分散  : access_log {0:N0} ファイル / tracelog {1:N0} ファイル ／ {2:N0} 件 (サービス × 集計元) ／ 偏りあり {3:N0} 件・やや偏り・分散なし {4:N0} 件' -f $taskAccessFiles.Length, $taskTraceFiles.Length, $taskGroups.Length, $taskWarn, $taskNote)
}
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
}
finally {
    if ($null -ne $workLock) { $workLock.Dispose() }
    if ($removeEmptyWorkDir -and [IO.Directory]::Exists($workDir)) {
        try {
            if ([IO.Directory]::GetFileSystemEntries($workDir).Length -eq 0) { [IO.Directory]::Delete($workDir) }
        }
        catch [IO.IOException] { Write-Warning ('空の作業フォルダーを削除できませんでした: {0}' -f $workDir) }
    }
}

#endregion
