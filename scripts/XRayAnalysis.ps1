# XRayAnalysis.ps1 - トレースの処理分類 (アプリ / DB クエリ / DB プール借り受け / DB 初期接続 など) と自己時間の算出
# XRayCommon.ps1 から dot-source される。Excel には依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

# ---------------------------------------------------------------- 分類定義
# Code はタイムラインのセルに書き込む値 (条件付き書式で色を付ける)。Rgb はモノトーン基調の中で区別できる落ち着いた色。
# Label は分類の表示名 (タイムライン・内訳の分類の列。条件付き書式もこの文字列で色を付ける)。
# Description は内訳の「内容」の列 (固定表示の名前の列 B に入るため短くする。詳しい説明は README とガイド)。
# IndexTitle は Index の自己時間の列の見出し (Index の分類の列はこの表の順にループして作る)。
# App はサービス自身の処理 (Java に限らない。Lambda の関数セグメント AWS::Lambda::Function を含む)。
# API Gateway や Lambda サービス (AWS::Lambda) のセグメントは Remote (XRayManagedOriginRegex)。
$script:XRayCategoryDefs = @(
    [pscustomobject]@{ Key = 'App';       Code = 1; Label = 'アプリ処理'; Rgb = @(107, 107, 107); Description = 'アプリ自身の処理 (Lambda 関数を含む)'; IndexTitle = 'アプリ[ms]' }
    [pscustomobject]@{ Key = 'DbQuery';   Code = 2; Label = 'DBクエリ';   Rgb = @(43, 93, 140);   Description = 'SQL などの DB 呼び出し';               IndexTitle = 'DBクエリ[ms]' }
    [pscustomobject]@{ Key = 'DbBorrow';  Code = 3; Label = 'DB借り受け'; Rgb = @(192, 138, 46);  Description = 'コネクションプールからの借り受け';     IndexTitle = 'DB借り受け[ms]' }
    [pscustomobject]@{ Key = 'DbConnect'; Code = 4; Label = 'DB初期接続'; Rgb = @(122, 78, 140);  Description = 'DB への物理接続の新規作成';            IndexTitle = 'DB初期接続[ms]' }
    [pscustomobject]@{ Key = 'Remote';    Code = 5; Label = '外部/AWS';   Rgb = @(181, 181, 181); Description = 'HTTP・AWS SDK 呼び出し / AWS サービス'; IndexTitle = '外部/AWS[ms]' }
    [pscustomobject]@{ Key = 'Init';      Code = 6; Label = '初期化';     Rgb = @(140, 123, 107); Description = 'Lambda の初期化 (コールドスタート)';  IndexTitle = '初期化[ms]' }
)
$script:XRayInProgressCode = 9

function Get-XRayCategoryDefs { return $script:XRayCategoryDefs }

$script:XRayCategoryByKey = @{}
foreach ($d in $script:XRayCategoryDefs) { $script:XRayCategoryByKey[$d.Key] = $d }

function Get-XRayCategoryDef {
    param([string]$Key)
    return $script:XRayCategoryByKey[$Key]
}

# クラス名やメソッド名の前置き (例: "com.zaxxer.hikari.HikariDataSource.", "## ", "Driver ") を許す
$script:XRayNamePrefix = '^(?:#+\s*)?(?:[\w$<>]+(?:\.|#|::|\s+))*'
$script:XRayConnectRegex = $script:XRayNamePrefix + '(?:connect|reconnect|forceConnect|initialConnect|createConnection|newConnection|openConnection|establishConnection|createPhysicalConnection|getPhysicalConnection|createManagedConnection|createPoolEntry|addConnection)(?:\([^)]*\))?\z'
$script:XRayBorrowRegex = $script:XRayNamePrefix + '(?:getConnection|borrowConnection|borrowObject|acquireConnection|getPooledConnection|reserveConnection|checkoutConnection|getManagedConnection|allocateConnection)(?:\([^)]*\))?\z'
# pool / jca は英数字の区切りでのみ見る。ObjectPool、JCache、commons.pool2 の部分文字列では DB とみなさない。
# ConnectionPool / JDBC pool のように接続プールと分かる語は対象に残す。
$script:XRayDbContextRegex = '(?i)jdbc|sql|datasource|data\s*source|(?:^|[^a-z])db(?:[^a-z]|$)|database|(?:connection|jdbc|sql|db)\s*pool|(?:^|[^a-z0-9])pool(?:[^a-z0-9]|$)|hikari|c3p0|dbcp|ironjacamar|(?:^|[^a-z0-9])jca(?:[^a-z0-9]|$)|managedconnection(?:factory)?|connectionmanager|rds|aurora|postgres|pgjdbc|mysql|mariadb|oracle|driver'
$script:XRayNonDbContextRegex = '(?i)http|jetty|netty|grpc|webdriver|chromedriver|thread\s*pool'
# 大文字小文字は区別する。Java の init / restore メソッドを Lambda の初期化と取り違えない。
$script:XRayInitRegex = '^(?:Initialization|Init|Restore|Cold\s*Start)\z'
$script:XRayManagedOriginRegex = '^AWS::(?:ApiGateway|CloudFront|Lambda\z|ElasticLoadBalancing|AppSync|StepFunctions|SNS|SQS|EventBridge|AppRunner::Service\z)'

# 性能: ノードごとに何度も使う正規表現は一度だけ作る (毎回パターン文字列とオプションから引かない)。
# 大文字小文字の無視はカルチャに依存させない (トルコ語ロケールの I/ı などで判定が変わらないように)。
$script:XRayRxIgnoreCase = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant'
$script:XRayConnectRx = [regex]::new($script:XRayConnectRegex, $script:XRayRxIgnoreCase)
$script:XRayBorrowRx = [regex]::new($script:XRayBorrowRegex, $script:XRayRxIgnoreCase)
$script:XRayDbContextRx = [regex]::new($script:XRayDbContextRegex, $script:XRayRxIgnoreCase)
$script:XRayNonDbContextRx = [regex]::new($script:XRayNonDbContextRegex, $script:XRayRxIgnoreCase)
$script:XRayInitRx = [regex]::new($script:XRayInitRegex, [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
$script:XRayManagedOriginRx = [regex]::new($script:XRayManagedOriginRegex)
# 分類で参照する属性キー (db.* / code.*)。X-Ray の annotation キーはドットを使えない (OpenTelemetry の "db.system" は "db_system")
$script:XRayAttrKeyRx = [regex]::new('^(?:db|code)[._]', $script:XRayRxIgnoreCase)
$script:XRayEmptyAttr = @{}

function Get-XRayAttributeIndex {
    # annotations / metadata のうち、分類と SQL の照合に使う db.* / code.* の キー→値 を 1 段の索引にする (キーは小文字、'_' は '.')。
    # 性能: 分類に関係しないキーは正規化・登録しない (OpenTelemetry のスパンは属性が多く、数千ノードで数秒かかっていた)。
    param($Doc)
    $idx = @{}
    $sources = [System.Collections.Generic.List[object]]::new()
    $ann = $Doc['annotations']
    if ($ann -is [System.Collections.IDictionary]) { $sources.Add($ann) }
    $meta = $Doc['metadata']
    if ($meta -is [System.Collections.IDictionary]) {
        foreach ($ns in $meta.psbase.Keys) {
            $m = $meta[$ns]
            if ($m -is [System.Collections.IDictionary]) { $sources.Add($m) }
        }
    }
    $rx = $script:XRayAttrKeyRx
    foreach ($src in $sources) {
        foreach ($k in $src.psbase.Keys) {
            $ks = [string]$k
            if (-not $rx.IsMatch($ks)) { continue }
            $v = $src[$k]
            if ($null -eq $v -or $v -is [System.Collections.IDictionary]) { continue }
            $nk = $ks.ToLowerInvariant().Replace('_', '.')
            if (-not $idx.ContainsKey($nk)) { $idx[$nk] = $v }
        }
    }
    return $idx
}

function Get-XRayNameCandidates {
    param($Node, $Attr)
    $list = [System.Collections.Generic.List[string]]::new()
    if ($Node.Name) { $list.Add($Node.Name.Trim()) }
    $fn = [string]$Attr['code.function']
    if ($fn) {
        $list.Add($fn)
        $cns = [string]$Attr['code.namespace']
        if ($cns) { $list.Add("$cns.$fn") }
    }
    return , $list
}

function Test-XRayAnyMatch {
    param($Candidates, [string]$Pattern)
    foreach ($c in $Candidates) { if ([regex]::IsMatch($c, $Pattern, 'IgnoreCase')) { return $true } }
    return $false
}

function Get-XRayNodeCategory {
    # 戻り値: 分類キー (App / DbQuery / DbBorrow / DbConnect / Remote / Init)
    # トレースに書かれている事実 (サブセグメント名・sql 属性・db.* 属性・namespace) だけで判定し、推測で DB 処理を作り出さない。
    param($Node, $Attr)
    $doc = $Node.Doc
    if ($null -eq $Attr) { $Attr = Get-XRayAttributeIndex $doc }
    # 名前の候補 (Get-XRayNameCandidates と同じ): サブセグメント名、code.function、code.namespace + '.' + code.function
    # 性能: ノードごとに呼ぶため、候補作り・正規表現の照合で関数を呼ばない
    $name = [string]$Node.Name
    $cns = [string]$Attr['code.namespace']
    $cands = [System.Collections.Generic.List[string]]::new(3)
    if ($name) { $cands.Add($name.Trim()) }
    $fn = [string]$Attr['code.function']
    if ($fn) { $cands.Add($fn); if ($cns) { $cands.Add($cns + '.' + $fn) } }
    # 性能: Get-Val (関数呼び出し) ではなく辞書を直接引く (存在しないキーは $null)
    $sql = $doc['sql']
    $hasSql = ($sql -is [System.Collections.IDictionary]) -and $sql.psbase.Count -gt 0
    $sqlText = ''
    if ($hasSql) { $sqlText = [string]$sql['sanitized_query'] }
    # X-Ray の sql 属性 (本文または preparation) と、文そのもの (db.statement / db.query.text) はクエリ。
    # db.operation だけの getConnection は借り受けのままにする (操作名が SELECT とは限らない)。
    $hasQueryText = $sqlText.Trim().Length -gt 0 -or ($hasSql -and $sql['preparation']) -or $Attr.ContainsKey('db.statement') -or $Attr.ContainsKey('db.query.text')
    $hasDbAttr = $hasQueryText -or $hasSql -or $Attr.ContainsKey('db.system') -or $Attr.ContainsKey('db.system.name') -or $Attr.ContainsKey('db.operation')
    $ns = [string]$doc['namespace']
    $aws = $doc['aws']; if ($aws -isnot [System.Collections.IDictionary]) { $aws = $null }
    $httpRequest = $doc['http']
    if ($httpRequest -is [System.Collections.IDictionary]) { $httpRequest = $httpRequest['request'] } else { $httpRequest = $null }
    if ($httpRequest -isnot [System.Collections.IDictionary]) { $httpRequest = $null }
    $httpUrl = $null; $httpMethod = $null
    if ($null -ne $httpRequest) { $httpUrl = $httpRequest['url']; $httpMethod = $httpRequest['method'] }
    $awsOperation = $null; $awsTable = $null
    if ($null -ne $aws) { $awsOperation = $aws['operation']; $awsTable = $aws['table_name'] }
    $inferred = $doc['inferred'] -is [bool] -and $doc['inferred']

    if ($Node.Kind -eq 'Segment') {
        if ($inferred) {
            if ($hasDbAttr -or $Node.Origin -like 'AWS::DynamoDB*' -or ($null -ne $Node.Parent -and $Node.Parent.Category -eq 'DbQuery')) { return 'DbQuery' }
            return 'Remote'
        }
        if ($Node.Origin -and $script:XRayManagedOriginRx.IsMatch($Node.Origin)) { return 'Remote' }
        if ($hasDbAttr) { return 'DbQuery' }
        return 'App'
    }

    # DynamoDB は sql / db.* が無くても DB クエリ。HTTP リクエストが一緒に付いていても Remote にしない。
    # 旧 SDK のサブセグメント名は AmazonDynamoDBv2。table_name があれば名前が違っても同じ。
    $nm = $Node.Name
    if ($ns -eq 'aws' -and ($awsTable -or $nm -eq 'DynamoDB' -or $nm -eq 'AmazonDynamoDB' -or $nm -eq 'AmazonDynamoDBv2')) { return 'DbQuery' }
    # 明示的な HTTP 呼び出しは、親が DB でも DB 接続と誤認しない。sql / db.* がある呼び出しは下で DB クエリにする。
    if (-not $hasDbAttr -and ($httpUrl -or $httpMethod)) { return 'Remote' }
    # namespace=aws でも sql / db.* / getConnection / connect はここで Remote にせず、下の DB 判定へ進む。
    # (RDS Data API や aws 名前空間付きの SQL 計装を外部呼び出しに落とさない)
    $parentCat = $null
    if ($null -ne $Node.Parent) { $parentCat = $Node.Parent.Category }
    $inDbContext = $hasDbAttr -or ($parentCat -in @('DbBorrow', 'DbConnect', 'DbQuery'))
    if (-not $hasDbAttr) {
        $isNonDb = $false
        foreach ($c in $cands) { if ($script:XRayNonDbContextRx.IsMatch($c)) { $isNonDb = $true; break } }
        if (-not $isNonDb -and $cns -and $script:XRayNonDbContextRx.IsMatch($cns)) { $isNonDb = $true }
        if ($isNonDb) { $inDbContext = $false }
        elseif (-not $inDbContext) {
            foreach ($c in $cands) { if ($script:XRayDbContextRx.IsMatch($c)) { $inDbContext = $true; break } }
            if (-not $inDbContext -and $cns -and $script:XRayDbContextRx.IsMatch($cns)) { $inDbContext = $true }
        }
    }

    if ($inDbContext -and -not $hasQueryText) {
        # inDbContext は sql / db.* / 親の DB 分類 / JDBC らしい名前が無いと真にならない。namespace=aws だけでは借り受けにしない。
        foreach ($c in $cands) { if ($script:XRayConnectRx.IsMatch($c)) { return 'DbConnect' } }
        foreach ($c in $cands) { if ($script:XRayBorrowRx.IsMatch($c)) { return 'DbBorrow' } }
    }
    if ($hasDbAttr) { return 'DbQuery' }
    $inherit = -not $ns -and $parentCat -in @('Remote', 'DbQuery')
    if (-not $ns -and (-not $inherit -or ($null -ne $Node.Parent -and $Node.Parent.Origin -eq 'AWS::Lambda')) -and $script:XRayInitRx.IsMatch($name.Trim())) { return 'Init' }
    # 外部呼び出し / DB クエリの内側にある名前だけのサブセグメントは親の分類を引き継ぐ。
    if ($inherit) { return $parentCat }
    if ($ns -eq 'remote' -or $ns -eq 'aws' -or $httpUrl -or $awsOperation) { return 'Remote' }
    return 'App'
}

function Get-XRayIntervalUnion {
    # [s,e] の配列の和集合 (開始順) を返す
    param($Intervals)
    # 注意: @(List[object]) は要素が配列のとき失敗するため ToArray() を使う
    if ($Intervals -is [System.Collections.Generic.List[object]]) { $sorted = $Intervals.ToArray() } else { $sorted = @($Intervals) }
    if ($sorted.Count -gt 1) {
        # 性能: Sort-Object ではなく開始時刻をキーにした Array.Sort (和集合の結果は並べ替えの安定性に依存しない)
        $keys = [double[]]::new($sorted.Count)
        for ($i = 0; $i -lt $sorted.Count; $i++) { $keys[$i] = [double]$sorted[$i][0] }
        [Array]::Sort($keys, $sorted)
    }
    $out = [System.Collections.Generic.List[object]]::new()
    foreach ($iv in $sorted) {
        if ($out.Count -gt 0 -and $iv[0] -le $out[$out.Count - 1][1]) {
            if ($iv[1] -gt $out[$out.Count - 1][1]) { $out[$out.Count - 1][1] = $iv[1] }
        } else {
            $out.Add(@([double]$iv[0], [double]$iv[1]))
        }
    }
    return , $out
}

function Get-XRayBucketRange {
    # 区間 [StartMs, EndMs] (トレース先頭からの相対ms) が占めるタイムライン列の範囲 (0 始まり) を返す。最低 1 列。
    param([double]$StartMs, [double]$EndMs, [double]$TotalMs, [int]$Buckets)
    if ($TotalMs -le 0) { return @(0, 0) }
    $eps = 1e-9
    $b0 = [int][math]::Floor($StartMs / $TotalMs * $Buckets + $eps)
    $b1 = [int][math]::Ceiling($EndMs / $TotalMs * $Buckets - $eps) - 1
    if ($b0 -lt 0) { $b0 = 0 }
    if ($b0 -gt $Buckets - 1) { $b0 = $Buckets - 1 }
    if ($b1 -lt $b0) { $b1 = $b0 }
    if ($b1 -gt $Buckets - 1) { $b1 = $Buckets - 1 }
    return @($b0, $b1)
}

function Get-XRayQuerySignature {
    # 明示的に別の SQL / DynamoDB 操作が記録されている場合だけ、同じ分類でも別操作として扱う。
    param($Doc, $Attr)
    # 性能: Get-Val (関数呼び出し) ではなく辞書を直接引く (存在しないキーは $null)
    $sql = ''
    $sqlDoc = $Doc['sql']
    if ($sqlDoc -is [System.Collections.IDictionary]) { $sql = [string]$sqlDoc['sanitized_query'] }
    if (-not $sql) {
        if ($null -eq $Attr) { $Attr = Get-XRayAttributeIndex $Doc }
        $sql = [string]$Attr['db.query.text']
        if (-not $sql) { $sql = [string]$Attr['db.statement'] }
    }
    if ($sql.Trim()) { return 'sql:' + $sql.Trim() }
    $aws = $Doc['aws']
    if ($aws -is [System.Collections.IDictionary]) {
        $op = [string]$aws['operation']
        if ($op) { return 'aws:' + $op + ':' + [string]$aws['table_name'] }
    }
    return ''
}

function Test-XRaySlowBorrow {
    param($Node, [double]$ThresholdMs)
    if ($null -eq $Node.DurationMs) { return $false }
    # エポック秒同士を double で引くと 50ms が 49.999952ms になる場合がある。
    # しきい値付近では元の十進表記で比較する。表示用の丸めでは直前の値も該当してしまう。
    if ([math]::Abs($Node.DurationMs - $ThresholdMs) -lt 0.001) {
        $style = [Globalization.NumberStyles]::Float
        $inv = [Globalization.CultureInfo]::InvariantCulture
        $start = [decimal]0; $end = [decimal]0
        if ([decimal]::TryParse((ConvertTo-ScalarText $Node.Doc['start_time']), $style, $inv, [ref]$start) -and
            [decimal]::TryParse((ConvertTo-ScalarText $Node.Doc['end_time']), $style, $inv, [ref]$end)) {
            try { return (($end - $start) * [decimal]1000) -ge [decimal]$ThresholdMs } catch { Write-Verbose $_.Exception.Message }
        }
    }
    return $Node.DurationMs -ge $ThresholdMs
}

function Invoke-XRayTraceAnalysis {
    # モデルの各ノードに Category / CategoryCode / SelfMs / SelfIntervals / DurationMs / Note を付け、
    # 分類別の集計と DB 接続イベント一覧を Model.Analysis に格納する。
    param($Model, [double]$SlowBorrowMs = 50)
    $nodes = $Model.Nodes
    $count = $nodes.Count
    # 性能: ノード ([pscustomobject]) をハッシュテーブルや HashSet のキーにしない。[pscustomobject] のハッシュ値はすべて同じなので、
    # キーが増えるほど検索が線形に遅くなる (Windows PowerShell 5.1 では 4,000 ノードで 40 秒以上かかっていた)。
    # ノードの位置 (Row - 1。この関数の最初に振る) で引く配列を使う。
    $byKey = $script:XRayCategoryByKey
    $IDict = [System.Collections.IDictionary]
    # 属性の索引は分類と SQL の照合で使うため 1 ノード 1 回だけ作る (annotations / metadata の無いノードは空の索引を共有する)
    $attrs = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        $n.Row = $i + 1
        $doc = $n.Doc
        if ($doc['annotations'] -is $IDict -or $doc['metadata'] -is $IDict) { $attrs[$i] = Get-XRayAttributeIndex $doc } else { $attrs[$i] = $script:XRayEmptyAttr }
        $n.Category = Get-XRayNodeCategory $n $attrs[$i]
        $n.CategoryCode = $byKey[$n.Category].Code
        $n.DurationMs = $null
        $n.SelfMs = $null
        $n.SelfIntervals = $null
        $n.SlowBorrow = $false
        $n.SelfIncomplete = $false
        if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -ge $n.Start) { $n.DurationMs = ($n.End - $n.Start) * 1000.0 }
    }

    # 自己時間 = 親の区間から、親の区間に切り詰めた子の区間の和集合を除いた部分。
    # 子の区間を開始時刻順に並べて先頭から重なりをたどる (Get-XRayIntervalUnion で和集合を作ってから差を取るのと同じ結果)。
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        if ($null -eq $n.DurationMs) { continue }
        $kids = $n.Children
        $kc = $kids.Count
        if ($kc -eq 0) {
            $n.SelfMs = $n.DurationMs
            if ($n.DurationMs -gt 0) { $n.SelfIntervals = ,@($n.Start, $n.End) }
            continue
        }
        $ns = [double]$n.Start; $ne = [double]$n.End
        $starts = [double[]]::new($kc); $ends = [double[]]::new($kc); $m = 0
        foreach ($c in $kids) {
            $cs = $c.Start; $ce = $c.End
            if ($null -ne $cs -and $null -ne $ce -and $ce -lt $cs) {
                # 子の開始・終了が逆転している場合、親と重なる範囲を確定できないため未集計とする。
                $n.SelfIncomplete = $true
                break
            }
            if (($null -ne $cs -and $cs -ge $ne) -or ($null -ne $ce -and $ce -le $ns)) { continue }
            if ($null -eq $cs -or $null -eq $ce) {
                # 不明な区間をトレース末尾で補うと、親の自己時間を実測値のように誤表示する。
                $n.SelfIncomplete = $true
                break
            }
            $s = [math]::Max([double]$cs, $ns)
            $e = [math]::Min([double]$ce, $ne)
            if ($e -gt $s) { $starts[$m] = $s; $ends[$m] = $e; $m++ }
        }
        if ($n.SelfIncomplete) { continue }
        if ($m -gt 1) { [Array]::Sort($starts, $ends, 0, $m) }
        $self = [System.Collections.Generic.List[object]]::new()
        $cursor = $ns
        $sum = 0.0
        for ($k = 0; $k -lt $m; $k++) {
            if ($starts[$k] -gt $cursor) { $self.Add(@($cursor, $starts[$k])); $sum += ($starts[$k] - $cursor) }
            if ($ends[$k] -gt $cursor) { $cursor = $ends[$k] }
        }
        if ($ne -gt $cursor) { $self.Add(@($cursor, $ne)); $sum += ($ne - $cursor) }
        $n.SelfMs = $sum * 1000.0
        $n.SelfIntervals = $self
    }

    # 同じ分類の入れ子は 1 回の操作とみなす (例: ラッパー DataSource.getConnection の内側の HikariDataSource.getConnection、
    # createPoolEntry の内側の Driver.connect、SQL サブセグメントの内側のローカル処理)。
    # 件数・合計所要・最大所要は一番外側だけで数え、二重に数えない (自己時間は元々重ならないのでそのまま)。
    # outer[i]: ノード i が内側にあるときの一番外側のノード ($null なら外側)。sigs[i]: DB クエリの SQL / 操作 (親より先に計算済み)
    $outer = [object[]]::new($count)
    $sigs = [string[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        if ($n.Category -eq 'DbQuery') { $sigs[$i] = Get-XRayQuerySignature $n.Doc $attrs[$i] }
        if ($n.Kind -eq 'Segment') {
            # X-Ray が下流に補った推論セグメントは呼び出し元と同じ操作を表す。
            # 呼び出し元自体が入れ子の内側なら、その一番外側を指す (注記の No. が内側のノードを指さないように。件数は従来どおり)
            $inferred = $n.Doc['inferred']
            if ($inferred -is [bool] -and $inferred -and $n.Parent -and $n.Parent.Category -eq $n.Category) {
                $pi = $n.Parent.Row - 1
                $o = $n.Parent
                if ($null -ne $outer[$pi]) { $o = $outer[$pi] }
                # 呼び出し元と SQL / AWS 操作が明示的に違う推論セグメントは別操作にする
                $different = $false
                if ($n.Category -eq 'DbQuery' -and $sigs[$i]) {
                    $oi = $o.Row - 1
                    if (($sigs[$pi] -and $sigs[$pi] -cne $sigs[$i]) -or ($sigs[$oi] -and $sigs[$oi] -cne $sigs[$i])) { $different = $true }
                }
                if (-not $different) { $outer[$i] = $o }
            }
            continue
        }
        $p = $n.Parent
        while ($null -ne $p -and $p.Kind -ne 'Segment') {
            if ($p.Category -eq $n.Category) {
                $pi = $p.Row - 1
                $o = $p
                if ($null -ne $outer[$pi]) { $o = $outer[$pi] }
                if ($n.Category -eq 'DbQuery' -and $sigs[$i]) {
                    $oi = $o.Row - 1
                    if (($sigs[$pi] -and $sigs[$pi] -cne $sigs[$i]) -or ($sigs[$oi] -and $sigs[$oi] -cne $sigs[$i])) { break }
                }
                $outer[$i] = $o
                break
            }
            $p = $p.Parent
        }
    }

    # 親子順の逆にたどり、借り受けごとの部分木の再走査を避ける。別サービスの接続は親に伝播させない。
    $connectBelow = [bool[]]::new($count)
    for ($i = $count - 1; $i -ge 0; $i--) {
        $n = $nodes[$i]
        if ($n.Parent -and $n.Kind -ne 'Segment' -and ($n.Category -eq 'DbConnect' -or $connectBelow[$i])) {
            $connectBelow[$n.Parent.Row - 1] = $true
        }
    }

    # 注記 (事実ベース / 推定は「推定」と明記)
    $events = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        $notes = [System.Collections.Generic.List[string]]::new()
        if ($n.HierarchyNote) { $notes.Add($n.HierarchyNote) }
        if ($n.SelfIncomplete) { $notes.Add('子の開始・終了時刻が不明なため、自己時間は計算していません') }
        if ($null -ne $outer[$i] -and ($n.Category -eq 'DbQuery' -or $n.Category -eq 'DbBorrow' -or $n.Category -eq 'DbConnect')) {
            $notes.Add(('No.{1} の{0}に含まれる処理 (件数と所要合計は No.{1} で 1 回と数えます)' -f $byKey[$n.Category].Label, $outer[$i].Row))
        }
        if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -lt $n.Start) { $notes.Add('終了時刻が開始時刻より前のため、時間は集計していません') }
        elseif ($null -ne $n.Start -and $null -eq $n.End) {
            $notes.Add('終了時刻の記録がないため、バーはトレースの終わりまで薄いグレーで表示')
        }
        if ($n.Category -eq 'DbConnect') {
            $notes.Add('DB への物理接続の作成と推定 (名前と属性による分類。接続の成否や、RDS Proxy から DB への接続は分かりません)')
            $events.Add($n)
        } elseif ($n.Category -eq 'DbBorrow') {
            if ($connectBelow[$i]) {
                $notes.Add('借り受け中に初期接続が発生 (名前と属性からの推定)')
            } elseif (Test-XRaySlowBorrow $n $SlowBorrowMs) {
                $notes.Add(('借り受けに {0} ms 以上かかっています (推定: 物理接続の新規作成、またはプールの空き待ち)' -f $SlowBorrowMs))
                $n.SlowBorrow = $true
            }
            $events.Add($n)
        }
        if ($notes.Count -eq 0) { $n.Note = '' } else { $n.Note = ($notes -join ' / ') }
    }

    $stats = [ordered]@{}
    foreach ($d in $script:XRayCategoryDefs) {
        # Count/SelfMs: 全ノード (処理時間の内訳用)。Events/DurationMs/MaxMs: 同じ分類の入れ子を除いた外側のノードだけ (操作の回数と所要)
        $stats[$d.Key] = [pscustomobject]@{ Key = $d.Key; Count = 0; Events = 0; TimedEvents = 0; SelfCount = 0; SelfMs = 0.0; DurationMs = 0.0; MaxMs = $null }
    }
    $slow = 0; $selfMissing = 0
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        $st = $stats[$n.Category]
        $st.Count++
        if ($null -ne $n.SelfMs) {
            $st.SelfCount++
            $st.SelfMs += $n.SelfMs
        } else { $selfMissing++ }
        if ($null -ne $outer[$i]) { continue }
        if ($n.SlowBorrow) { $slow++ }
        $st.Events++
        if ($null -ne $n.DurationMs) {
            $st.TimedEvents++
            $st.DurationMs += $n.DurationMs
            if ($null -eq $st.MaxMs -or $n.DurationMs -gt $st.MaxMs) { $st.MaxMs = $n.DurationMs }
        }
    }
    $selfTotal = 0.0
    foreach ($k in $stats.psbase.Keys) { $selfTotal += $stats[$k].SelfMs }
    $Model | Add-Member -Force -NotePropertyName Analysis -NotePropertyValue ([pscustomobject]@{
            Stats        = $stats
            SelfTotalMs  = $selfTotal
            SelfMissing  = $selfMissing
            DbEvents     = $events
            SlowBorrows  = $slow
            SlowBorrowMs = $SlowBorrowMs
        })
    return $Model
}

function Get-XRayCompositeCodes {
    # タイムライン各列で「最も長く自己時間を占めた分類」のコードを返す (0 = 何も記録されていない)
    param($Model, [int]$Buckets)
    $codes = [int[]]::new($Buckets)
    $total = [double]$Model.TotalMs
    if ($total -le 0 -or $null -eq $Model.TraceStart) { return , $codes }
    $cov = [double[,]]::new($Buckets, 10)
    $t0 = [double]$Model.TraceStart
    $eps = 1e-9
    $lastBucket = $Buckets - 1
    foreach ($n in $Model.Nodes) {
        if ($null -eq $n.SelfIntervals) { continue }
        $code = $n.CategoryCode
        foreach ($iv in $n.SelfIntervals) {
            $s = ($iv[0] - $t0) * 1000.0; $e = ($iv[1] - $t0) * 1000.0
            if ($e -le $s) { continue }
            # Get-XRayBucketRange と同じ計算 (性能のため区間ごとの関数呼び出しをしない)
            $b0 = [int][math]::Floor($s / $total * $Buckets + $eps)
            $b1 = [int][math]::Ceiling($e / $total * $Buckets - $eps) - 1
            if ($b0 -lt 0) { $b0 = 0 }
            if ($b0 -gt $lastBucket) { $b0 = $lastBucket }
            if ($b1 -lt $b0) { $b1 = $b0 }
            if ($b1 -gt $lastBucket) { $b1 = $lastBucket }
            for ($b = $b0; $b -le $b1; $b++) {
                $bs = $total * $b / $Buckets; $be = $total * ($b + 1) / $Buckets
                $ov = [math]::Min($e, $be) - [math]::Max($s, $bs)
                if ($ov -gt 0) { $cov[$b, $code] += $ov }
            }
        }
    }
    for ($b = 0; $b -lt $Buckets; $b++) {
        $best = 0; $bestV = 0.0
        for ($c = 1; $c -lt 10; $c++) { if ($cov[$b, $c] -gt $bestV) { $bestV = $cov[$b, $c]; $best = $c } }
        $codes[$b] = $best
    }
    return , $codes
}
