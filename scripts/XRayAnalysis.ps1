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

# ---------------------------------------------------------------- 呼び出し元の役割 (トレースマップの色分け)
# DB への呼び出しを「どこから呼んだか」で色分けする。サービスの円の札・DB への矢印・時間の内訳は、すべてこの表の色と名前を使う。
#  Front:   入口のリクエストを最初に受けるサービス / Back: 他のサービスから呼ばれるサービス / Client: どのサービスも通らない、クライアントからの直接の呼び出し
#  Other:   役割が決まらない呼び出し元 (API Gateway などの AWS のサービス、呼び出し元の記録がないもの)
# Rgb: 互いに・状態の色 (緑・橙・黄土・赤)・分類の色・灰色の線と見分けがつき、色覚の違い (1 型・2 型) があっても区別でき、
#   白い文字を載せても読める組を計算で選んだ (OKLab の距離: 互いに 15 以上、色覚の違いを模擬しても 10 以上。白文字とのコントラスト比 4.5 以上)。
# Dash: 色だけに頼らないよう、クライアントからの直接の呼び出しは破線にする (図には必ず「フロント → DB」などの文字も添える)
$script:XRayRoleDefs = @(
    [pscustomobject]@{ Key = 'Front';  Label = 'フロント';     Rgb = @(19, 90, 228);  Dash = $false }
    [pscustomobject]@{ Key = 'Back';   Label = 'バック';       Rgb = @(216, 27, 122); Dash = $false }
    [pscustomobject]@{ Key = 'Client'; Label = 'クライアント'; Rgb = @(0, 128, 160);  Dash = $true }
    [pscustomobject]@{ Key = 'Other';  Label = 'その他';       Rgb = @(90, 90, 90);   Dash = $false }
)
$script:XRayRoleByKey = @{}
foreach ($rd in $script:XRayRoleDefs) { $script:XRayRoleByKey[$rd.Key] = $rd }
function Get-XRayRoleDefs { return $script:XRayRoleDefs }

function Get-XRayCategoryDefs { return $script:XRayCategoryDefs }

$script:XRayCategoryByKey = @{}
$script:XRayCategoryCodeByKey = @{}
$script:XRayCategoryLabelByKey = @{}
foreach ($d in $script:XRayCategoryDefs) {
    $script:XRayCategoryByKey[$d.Key] = $d
    $script:XRayCategoryCodeByKey[$d.Key] = $d.Code
    $script:XRayCategoryLabelByKey[$d.Key] = $d.Label
}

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
$script:XRayDbContextRegex = '(?i)jdbc|sql|datasource|data\s*source|(?:^|[^a-z])db(?:[^a-z]|$)|database|(?:connection|jdbc|sql|db)\s*pool|(?:^|[^a-z0-9])pool(?:[^a-z0-9]|$)|hikari|c3p0|dbcp|agroal|r2dbc|ironjacamar|(?:^|[^a-z0-9])jca(?:[^a-z0-9]|$)|managedconnection(?:factory)?|connectionmanager|rds|aurora|postgres|pgjdbc|mysql|mariadb|oracle|sqlserver|mssql|driver'
$script:XRayNonDbContextRegex = '(?i)http|jetty|netty|grpc|webdriver|chromedriver|thread\s*pool'
# 大文字小文字は区別する。Java の init / restore メソッドを Lambda の初期化と取り違えない。
$script:XRayInitRegex = '^(?:Initialization|Init|Restore|Cold\s*Start)\z'
# AWS::AppRunner::Service は含めない: App Runner で動く利用者自身のアプリが発行するセグメントの origin (ECS・EKS のコンテナと同じ)
$script:XRayManagedOriginRegex = '^AWS::(?:ApiGateway|CloudFront|Lambda\z|ElasticLoadBalancing|AppSync|StepFunctions|SNS|SQS|EventBridge)'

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

function Test-XRayCallSegment {
    # 呼び出しそのものを表すセグメントか (呼び出し先であって、サービスではない)。Category を付けた後のノードに使う。
    #  - X-Ray が補った推論セグメント (inferred)
    #  - 親の無い呼び出し: OpenTelemetry の CLIENT スパンなどは、親が無いとサブセグメントではなくセグメントとして記録される。
    #    namespace (aws / remote) はサブセグメントの項目なので、サービスのセグメントには付かない。
    #    origin は呼び出しを記録した側 (コンテナなど) の種類で、呼び出し先の種類ではない
    param($Node)
    $doc = $Node.Doc
    if ($doc['inferred'] -is [bool] -and $doc['inferred']) { return $true }
    $ns = [string]$doc['namespace']
    return $ns -eq 'aws' -or $ns -eq 'remote' -or ($Node.Category -eq 'DbQuery' -and $Node.Children.Count -eq 0)
}

function Get-XRayRecorderName {
    # 呼び出しを記録したサービスの名前: OpenTelemetry のリソース属性 service.name (X-Ray では metadata の otel.resource.service.name になる)。無ければ空文字
    param($Node)
    $meta = $Node.Doc['metadata']
    if ($meta -isnot [System.Collections.IDictionary]) { return '' }
    foreach ($ns in $meta.get_Keys()) {
        $values = $meta[$ns]
        if ($values -isnot [System.Collections.IDictionary]) { continue }
        $name = $values['otel.resource.service.name']
        if ($name -is [string] -and $name.Trim()) { return $name.Trim() }
    }
    return ''
}

function Get-XRayAttributeIndexes {
    # annotations / metadata のうち、分類と SQL の照合に使う db.* / code.* の キー→値 を、ノードごとに 1 段の索引にする
    # (キーは小文字、'_' は '.'。値は $null にならない)。戻り値: ノードの順の索引の配列
    # 性能: 分類に関係しないキーは正規化・登録しない (OpenTelemetry のスパンは属性が多く、数千ノードで数秒かかっていた)。
    #   annotations / metadata の無いノードは空の索引を共有する。ノードごとに関数を呼ばない。
    #   .get_Keys() を使い、.psbase による PSObject ラップを避ける (数千ノードで 1 秒以上短縮)。
    param($Nodes)
    $IDict = [System.Collections.IDictionary]
    $rx = $script:XRayAttrKeyRx
    $empty = @{}
    $count = $Nodes.Count
    $indexes = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $doc = $Nodes[$i].Doc
        $sources = @()
        $ann = $doc['annotations']
        if ($ann -is $IDict) { $sources += , $ann }
        $meta = $doc['metadata']
        if ($meta -is $IDict) {
            foreach ($ns in $meta.get_Keys()) {
                $m = $meta[$ns]
                if ($m -is $IDict) { $sources += , $m }
            }
        }
        $idx = $empty
        foreach ($src in $sources) {
            foreach ($k in $src.get_Keys()) {
                $ks = [string]$k
                if ($ks -notmatch $rx) { continue }
                $v = $src[$k]
                if ($null -eq $v -or $v -is $IDict) { continue }
                if ($idx -eq $empty) { $idx = @{} }
                $nk = $ks.ToLowerInvariant().Replace('_', '.')
                if ($null -eq $idx[$nk]) { $idx[$nk] = $v }
            }
        }
        $indexes[$i] = $idx
    }
    return , $indexes
}

$script:XRayDynamoNameRx = [regex]::new('^(?:amazon ?)?dynamodb(?:v2)?\z', $script:XRayRxIgnoreCase)

function Set-XRayNodeCategories {
    # 各ノードに分類キー (App / DbQuery / DbBorrow / DbConnect / Remote / Init) を付ける。Indexes: Get-XRayAttributeIndexes の結果
    # トレースに書かれている事実 (サブセグメント名・sql 属性・db.* 属性・namespace) だけで判定し、推測で DB 処理を作り出さない。
    # 親の分類を使うので、Nodes は親が子より先に並んでいること (New-XRayTraceModel の並び)。
    # 性能: ノードごとに関数を呼ばず (Windows PowerShell 5.1 は 1 回 数十 µs)、分類が決まったら次のノードへ進む。辞書は直接引き、
    #   正規表現は -match で照合する (PowerShell 7 は IsMatch・ContainsKey・Add などのメソッド呼び出しが 1 回 数〜十数 µs かかる)
    param($Nodes, $Indexes)
    $IDict = [System.Collections.IDictionary]
    $IList = [System.Collections.IList]
    $rxManaged = $script:XRayManagedOriginRx; $rxNonDb = $script:XRayNonDbContextRx; $rxDb = $script:XRayDbContextRx
    $rxConnect = $script:XRayConnectRx; $rxBorrow = $script:XRayBorrowRx; $rxInit = $script:XRayInitRx
    $rxDynamo = $script:XRayDynamoNameRx
    $count = $Nodes.Count
    :nextNode for ($i = 0; $i -lt $count; $i++) {
        $n = $Nodes[$i]
        $attr = $Indexes[$i]
        $doc = $n.Doc
        $name = [string]$n.Name
        $trimmedName = $name.Trim()
        # 名前の候補: サブセグメント名、code.function / code.function.name、code.namespace + '.' + 関数名
        $cands = @(); $cns = ''
        if ($name) { $cands = @($trimmedName) }
        $hasQueryText = $false; $hasDbAttr = $false
        if ($attr.Count -gt 0) {
            $cns = [string]$attr['code.namespace']
            $fn = [string]$attr['code.function']
            if (-not $fn) { $fn = [string]$attr['code.function.name'] }
            if ($fn) { $cands += $fn; if ($cns) { $cands += ($cns + '.' + $fn) } }
            # 空文字や空白だけの db.statement 等で getConnection を DB クエリに誤分類しない ($null を先に弾いて不要な正規表現評価を避ける)
            $hasQueryText = ($null -ne $attr['db.statement'] -and [string]$attr['db.statement'] -match '\S') -or
                ($null -ne $attr['db.query.text'] -and [string]$attr['db.query.text'] -match '\S')
            $hasDbAttr = $hasQueryText -or
                ($null -ne $attr['db.system'] -and [string]$attr['db.system'] -match '\S') -or
                ($null -ne $attr['db.system.name'] -and [string]$attr['db.system.name'] -match '\S') -or
                ($null -ne $attr['db.operation'] -and [string]$attr['db.operation'] -match '\S') -or
                ($null -ne $attr['db.operation.name'] -and [string]$attr['db.operation.name'] -match '\S') -or
                ($null -ne $attr['db.name'] -and [string]$attr['db.name'] -match '\S') -or
                ($null -ne $attr['db.namespace'] -and [string]$attr['db.namespace'] -match '\S')
        }
        # X-Ray の sql 属性 (本文または preparation) と、文そのもの (db.statement / db.query.text) はクエリ。
        # db.operation だけの getConnection は借り受けのままにする (操作名が SELECT とは限らない)。
        $sql = $doc['sql']
        if ($sql -is $IDict -and $sql.get_Count() -gt 0) {
            $hasDbAttr = $true
            if (($null -ne $sql['sanitized_query'] -and [string]$sql['sanitized_query'] -match '\S') -or $sql['preparation']) { $hasQueryText = $true }
        }
        $parent = $n.Parent
        $parentCat = $null
        if ($null -ne $parent) { $parentCat = $parent.Category }

        $aws = $doc['aws']
        $awsOperation = $null; $awsTable = $null
        if ($aws -is $IDict) {
            $awsOperation = $aws['operation']
            $awsTable = $aws['table_name']
            if (-not $awsTable -and $aws['table_names'] -is $IList -and $aws['table_names'].Count -gt 0) { $awsTable = $aws['table_names'][0] }
        }

        if ($n.Kind -eq 'Segment') {
            $n.Category = 'App'
            if ($doc['inferred'] -is [bool] -and $doc['inferred']) {
                # X-Ray が下流に補った推論セグメント (親が無い SQL / RDS の推論セグメントも含める)
                $n.Category = 'Remote'
                if ($hasDbAttr -or $awsTable -or $n.Origin -like 'AWS::DynamoDB*' -or $n.Origin -like 'Database::*' -or $n.Origin -like 'AWS::RDS*' -or $parentCat -eq 'DbQuery') { $n.Category = 'DbQuery' }
            }
            elseif ($n.Origin -and $n.Origin -match $rxManaged) { $n.Category = 'Remote' }
            elseif ($hasDbAttr) { $n.Category = 'DbQuery' }
            else {
                # 親の無い呼び出しがセグメントとして記録されたもの (Test-XRayCallSegment)
                $segNs = [string]$doc['namespace']
                if ($segNs -eq 'aws' -or $segNs -eq 'remote') {
                    $n.Category = 'Remote'
                    if ($segNs -eq 'aws' -and ($awsTable -or $trimmedName -match $rxDynamo)) { $n.Category = 'DbQuery' }
                }
            }
            continue
        }

        $ns = [string]$doc['namespace']
        $httpUrl = $null; $httpMethod = $null
        $http = $doc['http']
        if ($http -is $IDict) {
            $httpRequest = $http['request']
            if ($httpRequest -is $IDict) { $httpUrl = $httpRequest['url']; $httpMethod = $httpRequest['method'] }
        }

        # DynamoDB は sql / db.* が無くても DB クエリ。HTTP リクエストが一緒に付いていても Remote にしない。
        # 旧 SDK のサブセグメント名は AmazonDynamoDBv2 / Amazon DynamoDB。table_name / table_names があれば名前が違っても同じ。
        if ($ns -eq 'aws' -and ($awsTable -or $trimmedName -match $rxDynamo)) { $n.Category = 'DbQuery'; continue }
        # 明示的な HTTP 呼び出しは、親が DB でも DB 接続と誤認しない。sql / db.* がある呼び出しは下で DB クエリにする。
        if (-not $hasDbAttr -and ($httpUrl -or $httpMethod)) { $n.Category = 'Remote'; continue }
        # namespace=aws でも sql / db.* / getConnection / connect はここで Remote にせず、下の DB 判定へ進む。
        # (RDS Data API や aws 名前空間付きの SQL 計装を外部呼び出しに落とさない)
        $inDbContext = $hasDbAttr -or $parentCat -eq 'DbBorrow' -or $parentCat -eq 'DbConnect' -or $parentCat -eq 'DbQuery'
        if (-not $hasDbAttr) {
            $isNonDb = $false
            foreach ($c in $cands) { if ($c -match $rxNonDb) { $isNonDb = $true; break } }
            if (-not $isNonDb -and $cns -and $cns -match $rxNonDb) { $isNonDb = $true }
            if ($isNonDb) { $inDbContext = $false }
            elseif (-not $inDbContext) {
                foreach ($c in $cands) { if ($c -match $rxDb) { $inDbContext = $true; break } }
                if (-not $inDbContext -and $cns -and $cns -match $rxDb) { $inDbContext = $true }
            }
        }
        if ($inDbContext -and -not $hasQueryText) {
            # inDbContext は sql / db.* / 親の DB 分類 / JDBC らしい名前が無いと真にならない。namespace=aws だけでは借り受けにしない。
            foreach ($c in $cands) { if ($c -match $rxConnect) { $n.Category = 'DbConnect'; continue nextNode } }
            foreach ($c in $cands) { if ($c -match $rxBorrow) { $n.Category = 'DbBorrow'; continue nextNode } }
        }
        if ($hasDbAttr) { $n.Category = 'DbQuery'; continue }
        # 外部呼び出し / DB クエリの内側にある名前だけのサブセグメントは親の分類を引き継ぐ (Lambda サービスの直下の Initialization などは初期化)
        $inherit = -not $ns -and ($parentCat -eq 'Remote' -or $parentCat -eq 'DbQuery')
        if (-not $ns -and (-not $inherit -or ($null -ne $parent -and $parent.Origin -eq 'AWS::Lambda')) -and $trimmedName -match $rxInit) { $n.Category = 'Init'; continue }
        if ($inherit) { $n.Category = $parentCat; continue }
        if ($ns -eq 'remote' -or $ns -eq 'aws' -or $httpUrl -or $awsOperation) { $n.Category = 'Remote'; continue }
        $n.Category = 'App'
    }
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

function Get-XRayQuerySignatures {
    # DB クエリのノードごとの SQL / DynamoDB 操作 (それ以外のノードは $null)。
    # 明示的に別の SQL / 操作が記録されている場合だけ、同じ分類の入れ子でも別操作として扱うために使う。
    param($Nodes, $Indexes)
    $IDict = [System.Collections.IDictionary]
    $count = $Nodes.Count
    $sigs = [object[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $Nodes[$i]
        if ($n.Category -ne 'DbQuery') { continue }
        $sql = ''
        $sqlDoc = $n.Doc['sql']
        if ($sqlDoc -is $IDict) { $sql = [string]$sqlDoc['sanitized_query'] }
        if (-not $sql) {
            $attr = $Indexes[$i]
            $sql = [string]$attr['db.query.text']
            if (-not $sql) { $sql = [string]$attr['db.statement'] }
        }
        $sql = $sql.Trim()
        if ($sql) { $sigs[$i] = 'sql:' + $sql; continue }
        $aws = $n.Doc['aws']
        if ($aws -is $IDict) {
            $op = [string]$aws['operation']
            if ($op) {
                $tbl = [string]$aws['table_name']
                if (-not $tbl -and $aws['table_names'] -is [System.Collections.IList] -and $aws['table_names'].Count -gt 0) { $tbl = $aws['table_names'] -join ',' }
                $sigs[$i] = 'aws:' + $op + ':' + $tbl
            }
        }
    }
    return , $sigs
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
    # 属性の索引は分類と SQL の照合で使うため 1 ノード 1 回だけ作る
    $attrs = Get-XRayAttributeIndexes $nodes
    Set-XRayNodeCategories $nodes $attrs
    $selfDone = $false
    if ($script:XlsxSerializerReady -and $count -gt 0) {
        $selfDone = [XRayTool.TraceNode]::ComputeSelfTimes($nodes, $script:XRayCategoryCodeByKey)
    }
    if (-not $selfDone) {
        for ($i = 0; $i -lt $count; $i++) {
            $n = $nodes[$i]
            $n.Row = $i + 1
            $n.CategoryCode = $byKey[$n.Category].Code
            $n.DurationMs = $null
            $n.SelfMs = $null
            $n.SelfIntervals = $null
            $n.SlowBorrow = $false
            $n.SelfIncomplete = $false
            if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -ge $n.Start) { $n.DurationMs = ($n.End - $n.Start) * 1000.0 }
        }

        # 自己時間 = 親の区間から、親の区間に切り詰めた子の区間の和集合を除いた部分。
        # 子の区間を開始時刻順に並べて先頭から重なりをたどる (和集合を作ってから差を取るのと同じ結果)。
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
            $inOrder = $true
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
                $s = [double]$cs; if ($s -lt $ns) { $s = $ns }
                $e = [double]$ce; if ($e -gt $ne) { $e = $ne }
                if ($e -gt $s) {
                    if ($m -gt 0 -and $s -lt $starts[$m - 1]) { $inOrder = $false }
                    $starts[$m] = $s; $ends[$m] = $e; $m++
                }
            }
            if ($n.SelfIncomplete) { continue }
            if (-not $inOrder) { [Array]::Sort($starts, $ends, 0, $m) }
            $cursor = $ns
            $sum = 0.0
            $n.SelfIntervals = @(
                for ($k = 0; $k -lt $m; $k++) {
                    if ($starts[$k] -gt $cursor) { , @($cursor, $starts[$k]); $sum += ($starts[$k] - $cursor) }
                    if ($ends[$k] -gt $cursor) { $cursor = $ends[$k] }
                }
                if ($ne -gt $cursor) { , @($cursor, $ne); $sum += ($ne - $cursor) }
            )
            $n.SelfMs = $sum * 1000.0
        }
    }

    # 同じ分類の入れ子は 1 回の操作とみなす (例: ラッパー DataSource.getConnection の内側の HikariDataSource.getConnection、
    # createPoolEntry の内側の Driver.connect、SQL サブセグメントの内側のローカル処理)。
    # 件数・合計所要・最大所要は一番外側だけで数え、二重に数えない (自己時間は元々重ならないのでそのまま)。
    # outer[i]: ノード i が内側にあるときの一番外側のノード ($null なら外側)。sigs[i]: DB クエリの SQL / 操作
    $outer = [object[]]::new($count)
    $sigs = Get-XRayQuerySignatures $nodes $attrs
    # 性能: 子サブセグメントのループ内で毎回 Test-XRayCallSegment 関数を呼ばないよう、Segment ノードだけ先に配列へ記録する
    $isCallSeg = [bool[]]::new($count)
    for ($i = 0; $i -lt $count; $i++) {
        $n = $nodes[$i]
        if ($n.Kind -eq 'Segment') {
            $isCallSeg[$i] = Test-XRayCallSegment $n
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
        while ($null -ne $p) {
            $isSeg = $p.Kind -eq 'Segment'
            # 通常のサービスセグメントはサービス境界なので超えない。ただし呼び出し単独のセグメント (OTel CLIENT スパンなど) は外側の同一操作として検査する
            if ($isSeg -and -not $isCallSeg[$p.Row - 1]) { break }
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
            if ($isSeg) { break }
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
        $cat = $n.Category
        $notes = @()
        if ($n.HierarchyNote) { $notes += $n.HierarchyNote }
        if ($n.Kind -eq 'Segment' -and $null -eq $n.Parent -and -not $n.ParentId -and $isCallSeg[$i]) {
            # トレースマップでは Client からの直接の呼び出しになる。どこから呼んだかの手がかりとして、記録したサービスの名前を添える
            $note = 'どのサービスの処理にも属さない呼び出し (親の記録がなく、呼び出し単独でセグメントとして記録)'
            $recorder = Get-XRayRecorderName $n
            if ($recorder) { $note += '。記録したサービス: ' + $recorder }
            $notes += $note
        }
        if ($n.SelfIncomplete) { $notes += '子の開始・終了の時刻がそろわないため、自己時間を計算できません' }
        if ($null -ne $outer[$i] -and ($cat -eq 'DbQuery' -or $cat -eq 'DbBorrow' -or $cat -eq 'DbConnect')) {
            $notes += ('外側の{0} (No.{1}) に含まれる処理 (件数・所要合計は外側で 1 回として集計)' -f $byKey[$cat].Label, $outer[$i].Row)
        }
        if ($null -ne $n.Start) {
            if ($null -eq $n.End) { $notes += '終了時刻なし (処理中): バーはトレース終端まで薄いグレーで表示' }
            elseif ($n.End -lt $n.Start) { $notes += '時刻不整合 (終了時刻が開始時刻より前): 所要時間・自己時間の集計対象外' }
        }
        if ($cat -eq 'DbConnect') {
            $notes += 'DB への物理接続の新規作成と推定 (名前・属性による分類。接続成否や RDS Proxy〜DB 実体間の接続確立までは判別できません)'
            $events.Add($n)
        } elseif ($cat -eq 'DbBorrow') {
            if ($connectBelow[$i]) {
                $notes += '借り受け中に初期接続が発生 (配下スパンからの推定)'
            } elseif (Test-XRaySlowBorrow $n $SlowBorrowMs) {
                $notes += ('借り受けが {0} ms 以上 (推定: 物理接続の新規作成またはプールの空き待ち)' -f $SlowBorrowMs)
                $n.SlowBorrow = $true
            }
            $events.Add($n)
        }
        $n.Note = $notes -join ' / '
    }

    $stats = [ordered]@{}
    foreach ($d in $script:XRayCategoryDefs) {
        # Count/SelfMs: 全ノード (処理時間の内訳用)。Events/DurationMs/MaxMs: 同じ分類の入れ子を除いた外側のノードだけ (操作の回数と所要)
        $stats[$d.Key] = [pscustomobject]@{ Key = $d.Key; Count = 0; Events = 0; TimedEvents = 0; SelfCount = 0; SelfMs = 0.0; DurationMs = 0.0; MaxMs = $null }
    }
    $slow = 0; $selfMissing = 0
    $queries = [System.Collections.Generic.List[object]]::new()   # DB クエリ (同じ分類の入れ子は外側だけ)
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
        if ($n.Category -eq 'DbQuery') { $queries.Add($n) }
        $st.Events++
        if ($null -ne $n.DurationMs) {
            $st.TimedEvents++
            $st.DurationMs += $n.DurationMs
            if ($null -eq $st.MaxMs -or $n.DurationMs -gt $st.MaxMs) { $st.MaxMs = $n.DurationMs }
        }
    }
    $selfTotal = 0.0
    foreach ($k in $stats.get_Keys()) { $selfTotal += $stats[$k].SelfMs }
    $Model | Add-Member -Force -NotePropertyName Analysis -NotePropertyValue ([pscustomobject]@{
            Stats        = $stats
            SelfTotalMs  = $selfTotal
            SelfMissing  = $selfMissing
            DbEvents     = $events
            DbQueries    = $queries
            SlowBorrows  = $slow
            SlowBorrowMs = $SlowBorrowMs
        })
    return $Model
}

function Get-XRayCompositeCodes {
    # タイムライン各列で「最も長く自己時間を占めた分類」のコードを返す (0 = 何も記録されていない)
    param($Model, [int]$Buckets)
    $total = [double]$Model.TotalMs
    if ($script:XlsxSerializerReady) {
        $nativeCodes = [XRayTool.TimelineBuilder]::BuildCompositeCodes($Model.Nodes, $total, $Model.TraceStart, $Buckets)
        if ($null -ne $nativeCodes) { return , $nativeCodes }
    }
    $codes = [int[]]::new($Buckets)
    if ($total -le 0 -or $null -eq $Model.TraceStart) { return , $codes }
    $cov = [double[,]]::new($Buckets, 10)
    $t0 = [double]$Model.TraceStart
    $eps = 1e-9
    $lastBucket = $Buckets - 1
    # 列の境界 (ms)。edge[b]〜edge[b + 1] が列 b
    $edge = [double[]]::new($Buckets + 1)
    for ($b = 0; $b -le $Buckets; $b++) { $edge[$b] = $total * $b / $Buckets }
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
                # 区間と列の重なり
                $lo = $edge[$b]; if ($s -gt $lo) { $lo = $s }
                $hi = $edge[$b + 1]; if ($e -lt $hi) { $hi = $e }
                if ($hi -gt $lo) { $cov[$b, $code] += $hi - $lo }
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
