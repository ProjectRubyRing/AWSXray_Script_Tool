# XRayAnalysis.ps1 - トレースの処理分類 (Java / DB クエリ / DB プール借り受け / DB 初期接続 など) と自己時間の算出
# XRayCommon.ps1 から dot-source される。Excel には依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

# ---------------------------------------------------------------- 分類定義
# Code はタイムラインのセルに書き込む値 (条件付き書式で色を付ける)。Rgb はモノトーン基調の中で区別できる落ち着いた色。
$script:XRayCategoryDefs = @(
    [pscustomobject]@{ Key = 'App';       Code = 1; Label = 'Java処理';   Rgb = @(107, 107, 107); Description = 'Java などアプリ自身の処理' }
    [pscustomobject]@{ Key = 'DbQuery';   Code = 2; Label = 'DBクエリ';   Rgb = @(43, 93, 140);   Description = 'SQL などの DB 呼び出し' }
    [pscustomobject]@{ Key = 'DbBorrow';  Code = 3; Label = 'DB借り受け'; Rgb = @(192, 138, 46);  Description = 'コネクションプールからの借り受け' }
    [pscustomobject]@{ Key = 'DbConnect'; Code = 4; Label = 'DB初期接続'; Rgb = @(122, 78, 140);  Description = 'DB への物理接続の新規作成' }
    [pscustomobject]@{ Key = 'Remote';    Code = 5; Label = '外部/AWS';   Rgb = @(181, 181, 181); Description = 'HTTP・AWS SDK 呼び出し / AWS サービス' }
    [pscustomobject]@{ Key = 'Init';      Code = 6; Label = '初期化';     Rgb = @(140, 123, 107); Description = 'Lambda の初期化 (コールドスタート)' }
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
$script:XRayConnectRegex = $script:XRayNamePrefix + '(?:connect|reconnect|forceConnect|initialConnect|createConnection|newConnection|openConnection|establishConnection|createPhysicalConnection|getPhysicalConnection|createManagedConnection|createPoolEntry|addConnection)(?:\([^)]*\))?$'
$script:XRayBorrowRegex = $script:XRayNamePrefix + '(?:getConnection|borrowConnection|borrowObject|acquireConnection|getPooledConnection|reserveConnection|checkoutConnection|getManagedConnection|allocateConnection)(?:\([^)]*\))?$'
$script:XRayDbContextRegex = '(?i)jdbc|sql|datasource|data\s*source|(?:^|[^a-z])db(?:[^a-z]|$)|database|pool|hikari|c3p0|dbcp|ironjacamar|jca|managedconnection(?:factory)?|connectionmanager|rds|aurora|postgres|pgjdbc|mysql|mariadb|oracle|driver'
$script:XRayNonDbContextRegex = '(?i)http|jetty|netty|grpc|webdriver|chromedriver|thread\s*pool'
$script:XRayInitRegex = '^(?:Initialization|Init|Restore|Cold\s*Start)$'
$script:XRayManagedOriginRegex = '^AWS::(?:ApiGateway|CloudFront|Lambda$|ElasticLoadBalancing|AppSync|StepFunctions|SNS|SQS|EventBridge|AppRunner::Service$)'

function Get-XRayAttributeIndex {
    # annotations / metadata の キー→値 を 1 段の索引にする。
    # X-Ray の annotation キーはドットを使えない (OpenTelemetry の "db.system" は "db_system" になる) ため '_' を '.' に揃える。
    # 性能: キーごとにスクリプトブロックを呼ばない (属性の多いノードが数千あると数秒かかっていた)。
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
    foreach ($src in $sources) {
        foreach ($k in $src.psbase.Keys) {
            $v = $src[$k]
            if ($null -eq $v -or $v -is [System.Collections.IDictionary]) { continue }
            $nk = ([string]$k).ToLowerInvariant().Replace('_', '.')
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
    $attr = $Attr
    if ($null -eq $attr) { $attr = Get-XRayAttributeIndex $doc }
    $cands = Get-XRayNameCandidates $Node $attr
    # 性能: Get-Val (関数呼び出し) ではなく辞書を直接引く (存在しないキーは $null)
    $sql = $doc['sql']
    $hasSql = ($sql -is [System.Collections.IDictionary]) -and $sql.psbase.Count -gt 0
    $hasStatement = ($hasSql -and ($sql['sanitized_query'] -or $sql['preparation'])) -or $attr.ContainsKey('db.statement') -or $attr.ContainsKey('db.operation') -or $attr.ContainsKey('db.query.text')
    $hasDbAttr = $hasStatement -or $hasSql -or $attr.ContainsKey('db.system') -or $attr.ContainsKey('db.system.name')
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
            if ($hasDbAttr -or $Node.Origin -like 'AWS::DynamoDB*' -or $Node.Parent.Category -eq 'DbQuery') { return 'DbQuery' }
            return 'Remote'
        }
        if ($Node.Origin -and [regex]::IsMatch($Node.Origin, $script:XRayManagedOriginRegex)) { return 'Remote' }
        if ($hasDbAttr) { return 'DbQuery' }
        return 'App'
    }

    # 明示的な HTTP/AWS 呼び出しは、親が DB でも DB 接続と誤認しない。
    if (-not $hasDbAttr -and ($httpUrl -or $httpMethod)) { return 'Remote' }
    if ($ns -eq 'aws') {
        if ($Node.Name -eq 'DynamoDB' -or $awsTable) { return 'DbQuery' }
        return 'Remote'
    }
    $parentCat = $null
    if ($null -ne $Node.Parent) { $parentCat = $Node.Parent.Category }
    $inDbContext = $hasDbAttr -or ($parentCat -in @('DbBorrow', 'DbConnect', 'DbQuery'))
    if (-not $hasDbAttr) {
        $isNonDb = $false
        $cns = [string]$attr['code.namespace']
        foreach ($c in $cands) { if ([regex]::IsMatch($c, $script:XRayNonDbContextRegex)) { $isNonDb = $true; break } }
        if (-not $isNonDb -and $cns -and [regex]::IsMatch($cns, $script:XRayNonDbContextRegex)) { $isNonDb = $true }
        if ($isNonDb) { $inDbContext = $false }
        elseif (-not $inDbContext) {
            foreach ($c in $cands) { if ([regex]::IsMatch($c, $script:XRayDbContextRegex)) { $inDbContext = $true; break } }
            if (-not $inDbContext -and $cns -and [regex]::IsMatch($cns, $script:XRayDbContextRegex)) { $inDbContext = $true }
        }
    }

    if ((Test-XRayAnyMatch $cands $script:XRayConnectRegex) -and $inDbContext -and -not $hasStatement) { return 'DbConnect' }
    if ((Test-XRayAnyMatch $cands $script:XRayBorrowRegex) -and $inDbContext -and -not $hasStatement -and $ns -ne 'aws') { return 'DbBorrow' }
    if ($hasDbAttr) { return 'DbQuery' }
    $inherit = -not $ns -and $parentCat -in @('Remote', 'DbQuery')
    if (-not $ns -and (-not $inherit -or $Node.Parent.Origin -eq 'AWS::Lambda') -and
        [regex]::IsMatch([string]$Node.Name, $script:XRayInitRegex, 'IgnoreCase')) { return 'Init' }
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
    if ($sorted.Count -gt 1) { $sorted = @($sorted | Sort-Object { $_[0] }) }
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
    $sql = [string](Get-Val (Get-Val $Doc 'sql') 'sanitized_query')
    if (-not $sql) {
        $attr = $Attr
        if ($null -eq $attr) { $attr = Get-XRayAttributeIndex $Doc }
        $sql = [string]$attr['db.query.text']
        if (-not $sql) { $sql = [string]$attr['db.statement'] }
    }
    if ($sql.Trim()) { return 'sql:' + $sql.Trim() }
    $aws = Get-Val $Doc 'aws'
    $op = [string](Get-Val $aws 'operation')
    if ($op) { return 'aws:' + $op + ':' + [string](Get-Val $aws 'table_name') }
    return ''
}

function Invoke-XRayTraceAnalysis {
    # モデルの各ノードに Category / CategoryCode / SelfMs / SelfIntervals / DurationMs / Note を付け、
    # 分類別の集計と DB 接続イベント一覧を Model.Analysis に格納する。
    param($Model, [double]$SlowBorrowMs = 50)
    $nodes = $Model.Nodes

    $no = 1
    # 属性の索引は分類と SQL の照合で使うため 1 ノード 1 回だけ作る
    $attrOf = @{}
    foreach ($n in $nodes) {
        $n.Row = $no; $no++
        $attrOf[$n] = Get-XRayAttributeIndex $n.Doc
        $n.Category = Get-XRayNodeCategory $n $attrOf[$n]
        $n.CategoryCode = (Get-XRayCategoryDef $n.Category).Code
        $n.DurationMs = $null
        $n.SelfMs = $null
        $n.SelfIntervals = $null
        $n.SlowBorrow = $false
        $n.SelfIncomplete = $false
        if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -ge $n.Start) { $n.DurationMs = ($n.End - $n.Start) * 1000.0 }
    }

    foreach ($n in $nodes) {
        if ($null -eq $n.DurationMs) { continue }
        if ($n.Children.Count -eq 0) {
            $n.SelfMs = $n.DurationMs
            if ($n.DurationMs -gt 0) { $n.SelfIntervals = ,@($n.Start, $n.End) }
            continue
        }
        $ivs = [System.Collections.Generic.List[object]]::new()
        foreach ($c in $n.Children) {
            if (($null -ne $c.Start -and $c.Start -ge $n.End) -or
                ($null -ne $c.End -and $c.End -le $n.Start)) { continue }
            if ($null -eq $c.Start -or $null -eq $c.End -or $c.End -lt $c.Start) {
                # 不明な区間をトレース末尾で補うと、親の自己時間を実測値のように誤表示する。
                $n.SelfIncomplete = $true
                break
            }
            $s = [math]::Max([double]$c.Start, [double]$n.Start)
            $e = [math]::Min([double]$c.End, [double]$n.End)
            if ($e -gt $s) { $ivs.Add(@($s, $e)) }
        }
        if ($n.SelfIncomplete) { continue }
        $union = Get-XRayIntervalUnion $ivs
        $self = [System.Collections.Generic.List[object]]::new()
        $cursor = [double]$n.Start
        foreach ($u in $union) {
            if ($u[0] -gt $cursor) { $self.Add(@($cursor, $u[0])) }
            if ($u[1] -gt $cursor) { $cursor = $u[1] }
        }
        if ($n.End -gt $cursor) { $self.Add(@($cursor, [double]$n.End)) }
        $sum = 0.0
        foreach ($s in $self) { $sum += ($s[1] - $s[0]) }
        $n.SelfMs = $sum * 1000.0
        $n.SelfIntervals = $self
    }

    # 同じ分類の入れ子は 1 回の操作とみなす (例: ラッパー DataSource.getConnection の内側の HikariDataSource.getConnection、
    # createPoolEntry の内側の Driver.connect、SQL サブセグメントの内側のローカル処理)。
    # 件数・合計所要・最大所要は一番外側だけで数え、二重に数えない (自己時間は元々重ならないのでそのまま)。
    $outerOf = @{}
    $querySignatures = @{}
    foreach ($n in $nodes) {
        if ($n.Category -eq 'DbQuery') { $querySignatures[$n] = Get-XRayQuerySignature $n.Doc $attrOf[$n] }
        if ($n.Kind -eq 'Segment') {
            # X-Ray が下流に補った推論セグメントは呼び出し元と同じ操作を表す。
            if ((Test-Truthy (Get-Val $n.Doc 'inferred')) -and $n.Parent -and $n.Parent.Category -eq $n.Category) {
                $outerOf[$n] = $n.Parent
            }
            continue
        }
        $p = $n.Parent
        while ($null -ne $p -and $p.Kind -ne 'Segment') {
            if ($p.Category -eq $n.Category) {
                $outer = $p
                if ($outerOf.ContainsKey($p)) { $outer = $outerOf[$p] }
                if ($n.Category -eq 'DbQuery' -and $querySignatures[$n]) {
                    if (($querySignatures[$p] -and $querySignatures[$p] -cne $querySignatures[$n]) -or
                        ($querySignatures[$outer] -and $querySignatures[$outer] -cne $querySignatures[$n])) { break }
                }
                $outerOf[$n] = $outer
                break
            }
            $p = $p.Parent
        }
    }

    # 親子順の逆にたどり、借り受けごとの部分木の再走査を避ける。別サービスの接続は親に伝播させない。
    $hasConnectBelow = [System.Collections.Generic.HashSet[object]]::new()
    for ($i = $nodes.Count - 1; $i -ge 0; $i--) {
        $n = $nodes[$i]
        if ($n.Parent -and $n.Kind -ne 'Segment' -and ($n.Category -eq 'DbConnect' -or $hasConnectBelow.Contains($n))) {
            [void]$hasConnectBelow.Add($n.Parent)
        }
    }

    # 注記 (事実ベース / 推定は「推定」と明記)
    $events = [System.Collections.Generic.List[object]]::new()
    foreach ($n in $nodes) {
        $notes = [System.Collections.Generic.List[string]]::new()
        if ($n.HierarchyNote) { $notes.Add($n.HierarchyNote) }
        if ($n.SelfIncomplete) { $notes.Add('子の時間範囲が不明なため、自己時間は未集計') }
        if ($outerOf.ContainsKey($n) -and $n.Category -in @('DbQuery', 'DbBorrow', 'DbConnect')) {
            $notes.Add(('外側の{0} (No.{1}) の内側 (件数・合計は外側で 1 回と数える)' -f (Get-XRayCategoryDef $n.Category).Label, $outerOf[$n].Row))
        }
        if ($null -ne $n.Start -and $null -ne $n.End -and $n.End -lt $n.Start) { $notes.Add('時刻不整合: 終了が開始より前のため、時間を集計しません') }
        elseif ($null -ne $n.Start -and $null -eq $n.End) {
            $notes.Add('終了時刻なし: バーはトレース終端まで薄色で表示')
        }
        if ($n.Category -eq 'DbConnect') {
            $notes.Add('DB 物理接続の作成処理と推定 (スパン名・属性による分類。接続成功や Proxy→DB の物理接続確立を保証しない)')
            $events.Add($n)
        } elseif ($n.Category -eq 'DbBorrow') {
            if ($hasConnectBelow.Contains($n)) {
                $notes.Add('借り受け中に初期接続が発生 (スパンからの推定)')
            } elseif ($null -ne $n.DurationMs -and $n.DurationMs -ge $SlowBorrowMs) {
                $notes.Add(('借り受けが {0}ms 以上 (推定: 物理接続の新規作成 または プールの空き待ち)' -f $SlowBorrowMs))
                $n.SlowBorrow = $true
            }
            $events.Add($n)
        }
        $n.Note = ($notes -join ' / ')
    }

    $stats = [ordered]@{}
    foreach ($d in $script:XRayCategoryDefs) {
        # Count/SelfMs: 全ノード (処理時間の内訳用)。Events/DurationMs/MaxMs: 同じ分類の入れ子を除いた外側のノードだけ (操作の回数と所要)
        $stats[$d.Key] = [pscustomobject]@{ Key = $d.Key; Count = 0; Events = 0; TimedEvents = 0; SelfCount = 0; SelfMs = 0.0; DurationMs = 0.0; MaxMs = $null }
    }
    foreach ($n in $nodes) {
        $st = $stats[$n.Category]
        $st.Count++
        if ($null -ne $n.SelfMs) {
            $st.SelfCount++
            $st.SelfMs += $n.SelfMs
        }
        if ($outerOf.ContainsKey($n)) { continue }
        $st.Events++
        if ($null -ne $n.DurationMs) {
            $st.TimedEvents++
            $st.DurationMs += $n.DurationMs
            if ($null -eq $st.MaxMs -or $n.DurationMs -gt $st.MaxMs) { $st.MaxMs = $n.DurationMs }
        }
    }
    $selfTotal = 0.0
    foreach ($k in $stats.Keys) { $selfTotal += $stats[$k].SelfMs }

    $slow = 0; $selfMissing = 0
    foreach ($n in $nodes) {
        if ($n.SlowBorrow -and -not $outerOf.ContainsKey($n)) { $slow++ }
        if ($null -eq $n.SelfMs) { $selfMissing++ }
    }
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
    foreach ($n in $Model.Nodes) {
        if ($null -eq $n.SelfIntervals) { continue }
        foreach ($iv in $n.SelfIntervals) {
            $s = ($iv[0] - $t0) * 1000.0; $e = ($iv[1] - $t0) * 1000.0
            if ($e -le $s) { continue }
            $r = Get-XRayBucketRange $s $e $total $Buckets
            for ($b = $r[0]; $b -le $r[1]; $b++) {
                $bs = $total * $b / $Buckets; $be = $total * ($b + 1) / $Buckets
                $ov = [math]::Min($e, $be) - [math]::Max($s, $bs)
                if ($ov -gt 0) { $cov[$b, $n.CategoryCode] += $ov }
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
