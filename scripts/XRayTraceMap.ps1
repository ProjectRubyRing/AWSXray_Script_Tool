# XRayTraceMap.ps1 - X-Ray コンソールの「トレースマップ」(サービス間の呼び出し図) を Raw data から組み立てて描く
# XRayTraceWorkbook.ps1 から dot-source される。図の組み立て (グラフ・配置・線の経路) は Excel に依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# コンソールのトレースマップと同じ考え方で図にする。
#  - ノード: セグメント (サービス) を「名前 + 種類 (origin)」でまとめたもの。入口の前に Client を置く。
#  - 下流のセグメントが記録されていない呼び出し (namespace が aws / remote のサブセグメント、SQL・DB クエリ) は、
#    コンソールの推論ノードと同じく呼び出し先を 1 つのノードにする (例: DynamoDB のテーブル Orders、orderdb@host、payment-api)。
#    AWS の呼び出しは、記録があればテーブル・キュー・バケットなどの名前ごとに分ける (同じ DynamoDB でも表が違えば別の円)。
#  - エッジ: 呼び出し元 → 呼び出し先。回数と平均所要を持つ。
#  - DB のプール借り受け・物理接続、ローカルのサブセグメントはコンソールと同じく図に含めない (タイムラインで確認する)。
#  - 円の枠 = 状態の内訳 (コンソールと同じく OK / Error / Throttle / Fault / 処理中 の割合でドーナツ状に塗り分ける。色と凡例は状態の定義
#    XRayStatusDefs)。円の中 = 平均所要と回数 (概数。収まらなければ文字を小さくし、それでも入らなければ省略して全文を代替テキストに置く)。
#
# 配置 (階層型レイアウト。Sugiyama 法):
#  1. 深さ優先で循環 (戻りエッジ) を見つけて除き、最長経路で左から右の層を決める。
#  2. 2 層以上をまたぐエッジは、間の層に通過点 (ダミー) を置く。線が途中のノードを貫かず、通過点の位置で迂回する。
#  3. 層の中の並びは、隣の層の位置の平均 (重心) で上下に何度か並べ替え、交差の最も少ない並びを使う。
#  4. 縦の位置は、つながる相手の位置の平均に近づけながら、重ならない間隔と図の高さの範囲を守る (線をなるべく水平にする)。
#  5. 線はノードの列の中では水平に進み、列の間で曲げる。名前の高さを超えて分岐するときは、名前の右に縦線を引いて各矢印をつなぐ。

# 状態の重さ (状態の定義 XRayStatusDefs の Rank。OK < Pending < Error < Throttle < Fault)
$script:XRayMapStatusRank = @{}
foreach ($sd in (Get-XRayStatusDefs)) { $script:XRayMapStatusRank[$sd.Key] = $sd.Rank }

function Get-XRayMapWorseStatus {
    param([string]$A, [string]$B)
    if ([string]::IsNullOrEmpty($A)) { return $B }
    if ([string]::IsNullOrEmpty($B)) { return $A }
    if ($script:XRayMapStatusRank[$B] -gt $script:XRayMapStatusRank[$A]) { return $B }
    return $A
}

function Get-XRayMapNodeDuration {
    param($Node)
    if ($null -ne $Node.DurationMs) { return [double]$Node.DurationMs }
    if ($null -ne $Node.Start -and $null -ne $Node.End -and $Node.End -ge $Node.Start) { return ($Node.End - $Node.Start) * 1000.0 }
    return $null
}

# AWS SDK のサブセグメント名 → 種類。旧 SDK の名前 (AmazonDynamoDBv2・AmazonSQS・Amazon S3・AWSLambda など) も同じ種類にする
# (推論セグメントの origin と揃い、同じ呼び出し先が 2 つの円に分かれない)
$script:XRayMapAwsTypes = @(
    @('dynamodb(?:v2)?', 'AWS::DynamoDB::Table'), @('sqs', 'AWS::SQS::Queue'), @('sns', 'AWS::SNS::Topic'), @('s3', 'AWS::S3::Bucket'),
    @('lambda', 'AWS::Lambda'), @('kinesis', 'AWS::Kinesis::Stream'), @('(?:sfn|stepfunctions|states)', 'AWS::StepFunctions::StateMachine'),
    @('(?:eventbridge|events)', 'AWS::Events')
)
$script:XRayMapAwsTypeCache = [System.Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)

function Get-XRayMapInferredType {
    # 推論ノードの種類 (コンソールの表記に合わせる)
    param($Node)
    if ([string]$Node.Doc['namespace'] -eq 'aws') {
        $name = [string]$Node.Name
        $type = $null
        if ($script:XRayMapAwsTypeCache.TryGetValue($name, [ref]$type)) { return $type }
        foreach ($pair in $script:XRayMapAwsTypes) {
            if ([regex]::IsMatch($name, '^(?:Amazon\s?|AWS)?' + $pair[0] + '\z', $script:XRayRxIgnoreCase)) { $type = $pair[1]; break }
        }
        if (-not $type) { if ($name -match '^[A-Za-z0-9]+\z') { $type = 'AWS::' + $name } else { $type = 'AWS' } }
        $script:XRayMapAwsTypeCache[$name] = $type
        return $type
    }
    if ($Node.Doc['sql'] -is [System.Collections.IDictionary] -or $Node.Category -eq 'DbQuery') { return 'Database::SQL' }
    return 'remote'
}

function Get-XRayMapResourceName {
    # AWS の呼び出し先 (AwsTarget) から、円に書く短い名前を取り出す。テーブル名・バケット名・関数名はそのまま、
    # キューの URL は最後のパス (キュー名)、ARN はリソース名の部分 (トピック名・関数名・ステートマシン名)
    param([string]$Target)
    if ([string]::IsNullOrWhiteSpace($Target)) { return '' }
    $s = $Target.Trim()
    if ($s -match '^https?://') {
        $tail = $s.TrimEnd('/')
        return $tail.Substring($tail.LastIndexOf('/') + 1)
    }
    if ($s.StartsWith('arn:', [StringComparison]::Ordinal)) {
        $parts = $s.Split([char]':')
        if ($parts.Count -ge 7 -and $parts[6]) { return $parts[6] }        # function:名前 / stateMachine:名前
        if ($parts.Count -eq 6) {
            $res = $parts[5].Split([char]'/')
            if ($res.Count -ge 2 -and $res[1]) { return $res[1] }          # table/名前 / stream/名前
            if ($parts[5]) { return $parts[5] }                            # トピック名
        }
    }
    return $s
}

function New-XRayTraceMapGraph {
    # 戻り値: @{ Nodes; Edges }。Nodes[0] は Client (入口が無いトレースでは呼び出しの無い Client を含めない)。
    param($Model)
    $flat = $Model.Nodes.ToArray()
    $IDict = [System.Collections.IDictionary]
    $n = $flat.Count
    $maxOrder = 0
    foreach ($x in $flat) { if ($x.Order -gt $maxOrder) { $maxOrder = $x.Order } }
    $size = [math]::Max($maxOrder + 1, $n)
    $owner = [object[]]::new($size)          # Order → 所属するセグメント (孤立したサブセグメントの木はその根)
    $underCall = [bool[]]::new($size)        # 祖先 (同じセグメント内) に推論ノードにする呼び出しがある
    $isCall = [bool[]]::new($size)           # 推論ノードにする呼び出し
    # 下流のセグメントが、このサブセグメントか、その内側のサブセグメントにつながっている。
    # 呼び出しの内側に試行 (attempt) などのサブセグメントがあり、下流のセグメントがその内側の ID を親にしていると、
    # 直接の親だけを見る判定では外側の呼び出しも推論ノードになり、同じ呼び出しが 2 つの円で描かれる
    $hasDownstream = [bool[]]::new($size)
    foreach ($x in $flat) {
        if ($x.Kind -ne 'Segment') { continue }
        $p = $x.Parent
        while ($null -ne $p -and $p.Kind -ne 'Segment' -and -not $hasDownstream[$p.Order]) { $hasDownstream[$p.Order] = $true; $p = $p.Parent }
    }
    # フラットな一覧は親が子より先に並ぶ (前順)。念のため未計算の親は遡って求める。
    $resolveOwner = {
        param($node)
        $cur = $node
        while ($cur.Kind -ne 'Segment' -and $null -ne $cur.Parent) { $cur = $cur.Parent }
        return $cur
    }
    foreach ($x in $flat) {
        if ($x.Kind -eq 'Subsegment' -and -not $hasDownstream[$x.Order]) {
            # 下流への呼び出しを表すサブセグメントか (コンソールが推論ノードを作る対象)。性能のため関数にせずここで判定する
            $ns = [string]$x.Doc['namespace']
            $isCall[$x.Order] = $ns -eq 'aws' -or $ns -eq 'remote' -or $x.Category -eq 'DbQuery' -or $x.Doc['sql'] -is $IDict
        }
        if ($x.Kind -eq 'Segment' -or $null -eq $x.Parent) { $owner[$x.Order] = $x; continue }
        $p = $x.Parent
        $o = $owner[$p.Order]
        if ($null -eq $o) { $o = & $resolveOwner $x }
        $owner[$x.Order] = $o
        if ($p.Kind -ne 'Segment') { $underCall[$x.Order] = ($isCall[$p.Order] -or $underCall[$p.Order]) }
    }

    $nodes = [System.Collections.Generic.List[object]]::new()
    $nodeByKey = @{}
    $edges = [System.Collections.Generic.List[object]]::new()
    $edgeByKey = @{}
    $newNode = {
        param([string]$key, [string]$name, [string]$type, [string]$kind, [int]$order)
        if ($nodeByKey.ContainsKey($key)) { return $nodeByKey[$key] }
        $g = [pscustomobject]@{
            Index = $nodes.Count; Key = $key; Name = $name; Type = $type; Kind = $kind; FirstOrder = $order
            Count = 0; TotalMs = 0.0; TimedCount = 0; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'
            Layer = 0; Position = 0; X = 0.0; Y = 0.0
        }
        $nodes.Add($g); $nodeByKey[$key] = $g
        return $g
    }
    $addStat = {
        param($target, [string]$status, $ms)
        $target.Count++
        if ($null -ne $ms) { $target.TotalMs += [double]$ms; $target.TimedCount++ }
        switch ($status) {
            'Fault' { $target.Faults++ }
            'Error' { $target.Errors++ }
            'Throttle' { $target.Throttles++ }
            'Pending' { $target.Pendings++ }
        }
        $target.Status = Get-XRayMapWorseStatus $target.Status $status
    }
    $getEdge = {
        param($from, $to)
        $key = '{0}>{1}' -f $from.Index, $to.Index
        $e = $edgeByKey[$key]
        if ($null -eq $e) {
            $e = [pscustomobject]@{ From = $from.Index; To = $to.Index; Count = 0; TotalMs = 0.0; TimedCount = 0; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'; Back = $false }
            $edges.Add($e); $edgeByKey[$key] = $e
        }
        return $e
    }
    $addEdge = {
        param($from, $to, [string]$status, $ms)
        & $addStat (& $getEdge $from $to) $status $ms
    }

    $client = $null
    $hasEntry = $false
    foreach ($r in $Model.Roots) { if ($r.Kind -eq 'Segment' -and -not $r.ParentId) { $hasEntry = $true; break } }
    if ($hasEntry) { $client = & $newNode 'C|Client' 'Client' '' 'Client' -1 }

    # 推論ノードのキーと名前。AWS の呼び出しで呼び出し先 (テーブル・キューなど) が分かれば、それごとに 1 つの円にして名前もそれにする。
    # 推論セグメント自身に記録がなければ、呼び出し元のサブセグメントの記録を使う
    $inferredIdentity = {
        param($node, [string]$type)
        $target = ''
        if ($type.StartsWith('AWS', [StringComparison]::Ordinal)) {
            $target = [string]$node.AwsTarget
            if (-not $target -and $node.Kind -eq 'Segment' -and $null -ne $node.Parent) { $target = [string]$node.Parent.AwsTarget }
        }
        if ($target) { return @(('I||{0}|{1}' -f $type, $target), (Get-XRayMapResourceName $target)) }
        return @(('I|{0}|{1}' -f $node.Name, $type), [string]$node.Name)
    }

    # セグメント (サービス) のノード。出現順 (タイムラインと同じ親子順) に作る。
    $svcOf = [object[]]::new($size)
    foreach ($x in $flat) {
        if ($owner[$x.Order] -ne $x) { continue }
        $type = [string]$x.Origin
        if ($x.Kind -ne 'Segment' -and [string]$x.Doc['namespace']) { $type = [string]$x.Doc['namespace'] }
        $kind = 'Service'
        $name = [string]$x.Name
        $key = 'S|' + $name + '|' + $type
        if ($x.Doc['inferred'] -is [bool] -and $x.Doc['inferred']) {
            # X-Ray が補った推論セグメントは、推論ノード (記録のない呼び出し先) と同じキーでまとめる
            # (同じ DynamoDB への呼び出しが、推論セグメントのある呼び出しとない呼び出しで 2 つの円に分かれないように)
            $kind = 'Inferred'
            $id = & $inferredIdentity $x $type
            $key = $id[0]; $name = $id[1]
        }
        $g = & $newNode $key $name $type $kind $x.Order
        & $addStat $g $x.Status (Get-XRayMapNodeDuration $x)
        $svcOf[$x.Order] = $g
    }

    # 性能: 推論ノードへの呼び出し (数千件になる) は、呼び出し元と呼び出し先の組ごとに円とエッジを 1 回だけ求めて使い回し、集計もその場で行う
    $callCache = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($x in $flat) {
        if ($owner[$x.Order] -eq $x) {
            # セグメント: 呼び出し元 (親サブセグメントの所属セグメント) からのエッジ
            $target = $svcOf[$x.Order]
            if ($null -eq $x.Parent) {
                if ($null -ne $client -and $x.Kind -eq 'Segment' -and -not $x.ParentId) {
                    & $addEdge $client $target $x.Status (Get-XRayMapNodeDuration $x)
                }
                continue
            }
            $p = $x.Parent
            $src = $svcOf[$owner[$p.Order].Order]
            if ($null -eq $src -or $src -eq $target) { continue }
            $ms = $null; $st = $x.Status
            if ($p.Kind -eq 'Subsegment') { $ms = Get-XRayMapNodeDuration $p; $st = Get-XRayMapWorseStatus $p.Status $x.Status }
            if ($null -eq $ms) { $ms = Get-XRayMapNodeDuration $x }
            & $addEdge $src $target $st $ms
            continue
        }
        # サブセグメント: 下流セグメントが記録されていない呼び出しだけを推論ノードにする (入れ子の呼び出しは外側で 1 回)
        if (-not $isCall[$x.Order] -or $underCall[$x.Order]) { continue }
        $src = $svcOf[$owner[$x.Order].Order]
        if ($null -eq $src) { continue }
        $isDb = $x.Category -eq 'DbQuery' -or $x.Doc['sql'] -is $IDict
        $ck = "{0}`n{1}`n{2}`n{3}`n{4}" -f $src.Index, $x.Doc['namespace'], $isDb, $x.AwsTarget, $x.Name
        $pair = $null
        if (-not $callCache.TryGetValue($ck, [ref]$pair)) {
            $type = Get-XRayMapInferredType $x
            $id = & $inferredIdentity $x $type
            $g = & $newNode $id[0] $id[1] $type 'Inferred' $x.Order
            $pair = @($g, (& $getEdge $src $g))
            $callCache[$ck] = $pair
        }
        $ms = $x.DurationMs
        if ($null -eq $ms) { $ms = Get-XRayMapNodeDuration $x }
        if ($x.Status -eq 'OK') {
            foreach ($target in $pair) {
                $target.Count++
                if ($null -ne $ms) { $target.TotalMs += $ms; $target.TimedCount++ }
            }
        } else { foreach ($target in $pair) { & $addStat $target $x.Status $ms } }
    }
    return [pscustomobject]@{ Nodes = $nodes; Edges = $edges }
}

function Copy-XRayTraceMapGraph {
    # 配置用にグラフを複製する (元のグラフのノード・エッジの Index や層は変えない)
    param($Graph)
    $nodes = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $Graph.Nodes) { $nodes.Add($x.PSObject.Copy()) }
    $edges = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $Graph.Edges) { $edges.Add($e.PSObject.Copy()) }
    return [pscustomobject]@{ Nodes = $nodes; Edges = $edges; Layers = @() }
}

function Set-XRayTraceMapLayers {
    # 左から右へ層 (Layer) を割り当てる。循環するエッジは Back = $true にして層の計算から外す。
    # 戻り値: 層ごとのノードの一覧 (層の中は出現順)
    param($Graph)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    if ($cnt -eq 0) { return , @() }
    $out = [object[]]::new($cnt); $inDeg = [int[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[object]]::new() }
    foreach ($e in $edges) { $e.Back = $false; $out[$e.From].Add($e); $inDeg[$e.To]++ }
    # 深さ優先で戻りエッジを見つける (0=未訪問, 1=訪問中, 2=完了)。呼び出し元のないノード (Client) から始める
    $state = [int[]]::new($cnt)
    $starts = [System.Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { if ($inDeg[$i] -eq 0) { $starts.Add($i) } }
    for ($i = 0; $i -lt $cnt; $i++) { $starts.Add($i) }
    foreach ($s in $starts) {
        if ($state[$s] -ne 0) { continue }
        $stack = [System.Collections.Generic.Stack[object]]::new()
        $stack.Push(@($s, 0)); $state[$s] = 1
        while ($stack.Count -gt 0) {
            $top = $stack.Pop()
            $v = [int]$top[0]; $k = [int]$top[1]
            if ($k -lt $out[$v].Count) {
                $stack.Push(@($v, ($k + 1)))
                $e = $out[$v][$k]
                if ($state[$e.To] -eq 1) { $e.Back = $true }
                elseif ($state[$e.To] -eq 0) { $state[$e.To] = 1; $stack.Push(@($e.To, 0)) }
            } else {
                $state[$v] = 2
            }
        }
    }
    # 最長経路で層を決める (Kahn 法)
    $deg = [int[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $deg[$e.To]++ } }
    $queue = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { $nodes[$i].Layer = 0; if ($deg[$i] -eq 0) { $queue.Enqueue($i) } }
    while ($queue.Count -gt 0) {
        $v = $queue.Dequeue()
        foreach ($e in $out[$v]) {
            if ($e.Back) { continue }
            if ($nodes[$e.To].Layer -lt $nodes[$v].Layer + 1) { $nodes[$e.To].Layer = $nodes[$v].Layer + 1 }
            $deg[$e.To]--
            if ($deg[$e.To] -eq 0) { $queue.Enqueue($e.To) }
        }
    }
    # Client 以外の始点 (呼び出し元の記録がないノード) は、呼び出し先の直前の層へ寄せる (長い矢印を作らない)
    $hasPred = [bool[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $hasPred[$e.To] = $true } }
    for ($i = 0; $i -lt $cnt; $i++) {
        if ($hasPred[$i] -or $nodes[$i].Kind -eq 'Client') { continue }
        $min = [int]::MaxValue
        foreach ($e in $out[$i]) { if (-not $e.Back -and $nodes[$e.To].Layer -lt $min) { $min = $nodes[$e.To].Layer } }
        if ($min -ne [int]::MaxValue -and $min - 1 -gt $nodes[$i].Layer) { $nodes[$i].Layer = $min - 1 }
    }
    # 層ごとに出現順で並べる
    $maxLayer = 0
    foreach ($g in $nodes) { if ($g.Layer -gt $maxLayer) { $maxLayer = $g.Layer } }
    $layers = [object[]]::new($maxLayer + 1)
    for ($l = 0; $l -le $maxLayer; $l++) { $layers[$l] = [System.Collections.Generic.List[object]]::new() }
    foreach ($g in $nodes) { $layers[$g.Layer].Add($g) }
    for ($l = 0; $l -le $maxLayer; $l++) {
        $items = $layers[$l].ToArray()
        if ($items.Count -gt 1) {
            $keys = [object[]]::new($items.Count)
            for ($i = 0; $i -lt $items.Count; $i++) { $keys[$i] = [System.Tuple[int, int]]::new([int]$items[$i].FirstOrder, [int]$items[$i].Index) }
            [Array]::Sort($keys, $items)
        }
        for ($i = 0; $i -lt $items.Count; $i++) { $items[$i].Position = $i }
        $layers[$l] = [System.Collections.Generic.List[object]]::new([object[]]$items)
    }
    return , $layers
}

# ---------------------------------------------------------------- 文字の幅
# Meiryo UI の文字幅 (1 em = 1000。ASCII 0x20〜0x7E)。図のラベルの省略位置と文字枠の大きさを決めるための見積もり。
# かなは約 0.82 em (太字 0.9 em)、漢字・全角記号は 1 em。実際の表示幅は Excel の描画で数 % 変わるため、文字枠には余白を持たせる。
$script:XRayMapGlyphW = [int[]]@(
    340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
    430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
    636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
    618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804)
$script:XRayMapGlyphWBold = [int[]]@(
    332, 385, 537, 833, 677, 1141, 828, 296, 492, 492, 677, 833, 347, 468, 347, 594, 677, 677, 677, 677, 677, 677, 677, 677, 677, 677,
    404, 404, 833, 833, 833, 582, 1003, 740, 731, 688, 790, 653, 616, 775, 806, 509, 507, 743, 603, 908, 810, 801, 687, 801, 750, 674,
    661, 783, 729, 1051, 729, 702, 673, 492, 677, 492, 833, 677, 677, 630, 666, 547, 666, 620, 391, 666, 680, 305, 374, 625, 305, 1026,
    680, 649, 666, 666, 470, 550, 426, 680, 609, 895, 641, 609, 567, 652, 500, 652, 833)

function Measure-XRayMapText {
    # 文字列の表示幅の見積もり (ピクセル。96 dpi・倍率 100%)。Size: ポイント
    param([string]$Text, [double]$Size, [switch]$Bold)
    if ([string]::IsNullOrEmpty($Text)) { return 0.0 }
    $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $em = 0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x20 -and $c -le 0x7E) { $em += $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { continue }   # 下位サロゲート (上位サロゲートで 1 文字と数えた)
        elseif ($c -eq 0xB7) { $em += 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $em += $kana }
        elseif ($c -lt 0x2000) { $em += 620 }
        else { $em += 1000 }
    }
    # em / 1000 x ポイント x 96 / 72
    return $em * $Size / 750.0
}

function Get-XRayMapLineHeight {
    # Excel 16.0 の Meiryo UI で 7.5 pt の 1 行は約 12.4 pt。折り返し行にも行間を含めてからピクセルに換算する。
    param([double]$Size)
    return $Size * 4.0 / 3.0 * 1.7
}

function Get-XRayMapFitText {
    # 図のラベル用に、幅 MaxWidth (ピクセル) に収まるよう末尾を「…」で省略する (全文は図形の代替テキストとタイムラインにある)
    param([string]$Text, [double]$Size, [double]$MaxWidth, [switch]$Bold)
    $s = [string](ConvertTo-CellText $Text -SingleLine)
    if ((Measure-XRayMapText $s $Size -Bold:$Bold) -le $MaxWidth) { return $s }
    $ell = [string][char]0x2026
    $budget = $MaxWidth - (Measure-XRayMapText $ell $Size -Bold:$Bold)
    $sb = [System.Text.StringBuilder]::new()
    $w = 0.0
    $i = 0
    while ($i -lt $s.Length) {
        $len = 1
        if ([char]::IsHighSurrogate($s[$i]) -and $i + 1 -lt $s.Length -and [char]::IsLowSurrogate($s[$i + 1])) { $len = 2 }
        $piece = $s.Substring($i, $len)
        $cw = Measure-XRayMapText $piece $Size -Bold:$Bold
        if ($w + $cw -gt $budget) { break }
        [void]$sb.Append($piece); $w += $cw; $i += $len
    }
    return $sb.ToString().TrimEnd() + $ell
}

# ---------------------------------------------------------------- 数値の表記
function Format-XRayMapMs {
    param($Ms)
    if ($null -eq $Ms) { return '-' }
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    $v = [double]$Ms
    if ($v -lt 10) { return $v.ToString('0.##', $ci) + ' ms' }
    if ($v -lt 999.5) { return $v.ToString('0', $ci) + ' ms' }
    return ($v / 1000.0).ToString('0.##', $ci) + ' s'
}

function Get-XRayMapAverage {
    param($Item)
    if ($Item.TimedCount -le 0) { return $null }
    return $Item.TotalMs / $Item.TimedCount
}

function Get-XRayMapStatusText {
    # 異常の内訳 (例: "Fault 1 / 3")。すべて OK なら空。-NoTotal: 「/ 回数」を付けない
    param($Item, [switch]$NoTotal)
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($Item.Faults -gt 0) { $parts.Add(('Fault {0}' -f $Item.Faults)) }
    if ($Item.Throttles -gt 0) { $parts.Add(('Throttle {0}' -f $Item.Throttles)) }
    if ($Item.Errors -gt 0) { $parts.Add(('Error {0}' -f $Item.Errors)) }
    if ($Item.Pendings -gt 0) { $parts.Add(('処理中 {0}' -f $Item.Pendings)) }
    if ($parts.Count -eq 0) { return '' }
    $text = $parts -join ' · '
    if (-not $NoTotal -and $Item.Count -gt 1) { $text += (' / {0}' -f $Item.Count) }
    return $text
}

function Get-XRayMapStatsText {
    # 回数と平均所要 (例: "4 回 · 平均 11 ms"。1 回なら "11 ms")
    param($Item)
    $avg = Get-XRayMapAverage $Item
    if ($Item.Count -gt 1) {
        if ($null -eq $avg) { return ('{0} 回' -f $Item.Count) }
        return ('{0} 回 · 平均 {1}' -f $Item.Count, (Format-XRayMapMs $avg))
    }
    if ($null -eq $avg) { return '所要不明' }
    return (Format-XRayMapMs $avg)
}

function Get-XRayMapWorstOf {
    # 内訳から最も重い状態 (Fault > Throttle > Error > Pending > OK)
    param($Item)
    if ($Item.Faults -gt 0) { return 'Fault' }
    if ($Item.Throttles -gt 0) { return 'Throttle' }
    if ($Item.Errors -gt 0) { return 'Error' }
    if ($Item.Pendings -gt 0) { return 'Pending' }
    return 'OK'
}

# ---------------------------------------------------------------- 配置
function Get-XRayMapStyle {
    # 図の寸法 (ピクセル) と文字の大きさ (ポイント)。Large: 1 層 3 ノードまで (名前は円の下)。Compact: それ以上 (小さな円、名前は円の右)
    param([string]$Style)
    # PairStep: 往復の呼び出し (A → B と B → A) の 2 本の線の間隔。ラベルを線の上に置いても重ならない幅にする
    if ($Style -eq 'Large') {
        return @{
            Style = 'Large'; R = 26.0; Ring = 4.0; ClientR = 18.0; NameSize = 8.5; SubSize = 6.5; InnerSize = 7.5; CountSize = 6.5; ClientSize = 7.0
            NameMaxW = 150.0; NameWideW = 230.0; NameLines = 3; SubMaxW = 160.0; LabelGap = 3.0; Sep = 10.0; DummyHalf = 6.0; DummySep = 4.0; DummyW = 14.0
            Gap = 60.0; PadX = 10.0; PadY = 10.0; PortStep = 7.0; PairStep = 20.0
        }
    }
    return @{
        Style = 'Compact'; R = 11.0; Ring = 3.0; ClientR = 11.0; NameSize = 7.5; SubSize = 6.5; InnerSize = 0.0; CountSize = 0.0; ClientSize = 7.5
        NameMaxW = 220.0; NameWideW = 340.0; NameLines = 2; SubMaxW = 260.0; LabelGap = 5.0; Sep = 6.0; DummyHalf = 4.0; DummySep = 4.0; DummyW = 14.0
        Gap = 52.0; PadX = 10.0; PadY = 8.0; PortStep = 4.0; PairStep = 16.0
    }
}

function New-XRayMapRun {
    # 図の文字の並び 1 つ。Role: Ink (本文) / Sub (補足) / Status (ノード・エッジの状態の色)
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role)
    return [pscustomobject]@{ Text = $Text; Size = $Size; Bold = $Bold; Role = $Role }
}

function New-XRayMapInnerRun {
    # 円の中の 1 行。円の内側の幅 MaxWidth (ピクセル) に収まらないときは、文字を MinSize (pt) まで 0.5 pt ずつ小さくし、
    # それでも収まらなければ末尾を「…」で省略する (全文は円の代替テキストにある)。値の単位 (ms / s) を残すため、省略より先に文字を小さくする
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role, [double]$MaxWidth, [double]$MinSize = 6.0)
    $sz = $Size
    while ($sz -gt $MinSize -and (Measure-XRayMapText $Text $sz -Bold:$Bold) -gt $MaxWidth) { $sz = [math]::Max($MinSize, $sz - 0.5) }
    $t = $Text
    if ((Measure-XRayMapText $t $sz -Bold:$Bold) -gt $MaxWidth) { $t = Get-XRayMapFitText $t $sz $MaxWidth -Bold:$Bold }
    return (New-XRayMapRun $t $sz $Bold $Role)
}

function New-XRayMapNodeVisual {
    # ノードの円の大きさ・円の中の文字・名前の行と、ノードが占める範囲 (中心から上 Up / 下 Down、列の幅 ColW) を決める
    param($Node, $P)
    $compact = $P.Style -eq 'Compact'
    $isClient = $Node.Kind -eq 'Client'
    $r = $P.R; if ($isClient) { $r = $P.ClientR }
    $inner = [System.Collections.Generic.List[object]]::new()
    $lines = [System.Collections.Generic.List[object]]::new()
    $statusText = Get-XRayMapStatusText $Node
    if (-not $isClient) {
        $name = ConvertTo-CellText $Node.Name -SingleLine
        foreach ($part in (Split-XRayMapName $name $P.NameSize $P.NameMaxW $P.NameWideW $P.NameLines)) {
            $lines.Add(@(New-XRayMapRun $part $P.NameSize $true 'Ink'))
        }
    }
    if ($isClient) {
        if ($compact) { $lines.Add(@(New-XRayMapRun 'Client' $P.ClientSize $true 'Sub')) }
        else { $inner.Add((New-XRayMapRun 'Client' $P.ClientSize $true 'Sub')) }
    } elseif (-not $compact) {
        # 円の中に書ける幅: 枠の内側の直径の 9 割 (文字の行は円の中心より上下にずれるので、楕円の左右が欠ける分を見込む)
        $innerW = 0.9 * 2.0 * ($r - $P.Ring)
        $inner.Add((New-XRayMapInnerRun (Format-XRayMapMs (Get-XRayMapAverage $Node)).Replace(' ', '') $P.InnerSize $true 'Ink' $innerW))
        $inner.Add((New-XRayMapInnerRun ('{0} 回' -f $Node.Count) $P.CountSize $false 'Sub' $innerW))
        foreach ($part in (Split-XRayMapText (ConvertTo-CellText $Node.Type -SingleLine) $P.SubSize $P.SubMaxW)) {
            $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub'))
        }
        foreach ($part in (Split-XRayMapText $statusText $P.SubSize $P.SubMaxW -Bold)) {
            $lines.Add(@(New-XRayMapRun $part $P.SubSize $true 'Status'))
        }
    } else {
        # 名前の下に種類・回数・平均所要・異常の内訳。種類が長いときは独立した行に折り返す。
        $stats = Get-XRayMapStatsText $Node
        $tail = ''; if ($statusText) { $tail = ' · ' + $statusText }
        $fixedW = (Measure-XRayMapText $stats $P.SubSize) + (Measure-XRayMapText $tail $P.SubSize -Bold)
        $head = ''
        if ($Node.Type) {
            $type = ConvertTo-CellText $Node.Type -SingleLine
            if ($fixedW + (Measure-XRayMapText ($type + ' · ') $P.SubSize) -le $P.SubMaxW) {
                $head = $type + ' · '
            } else {
                foreach ($part in (Split-XRayMapText $type $P.SubSize $P.SubMaxW)) {
                    $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub'))
                }
            }
        }
        $runs = [System.Collections.Generic.List[object]]::new()
        $runs.Add((New-XRayMapRun ($head + $stats) $P.SubSize $false 'Sub'))
        if ($tail) { $runs.Add((New-XRayMapRun $tail $P.SubSize $true 'Status')) }
        $lines.Add($runs.ToArray())
    }
    $labelW = 0.0; $labelH = 0.0
    foreach ($ln in $lines) {
        $w = 0.0; $h = 0.0
        foreach ($run in $ln) {
            $w += Measure-XRayMapText $run.Text $run.Size -Bold:$run.Bold
            $lh = Get-XRayMapLineHeight $run.Size
            if ($lh -gt $h) { $h = $lh }
        }
        if ($w -gt $labelW) { $labelW = $w }
        $labelH += $h
    }
    if ($lines.Count -gt 0) { $labelW = Get-XRayMapTextBoxWidth $labelW; $labelH = [math]::Ceiling($labelH + 2.0) }
    if ($compact) {
        $half = [math]::Max($r, $labelH / 2.0) + 1.0
        $up = $half; $down = $half
        $colW = 2 * $r
        if ($lines.Count -gt 0) { $colW = 2 * $r + $P.LabelGap + $labelW }
    } else {
        $up = $r + 2.0
        $down = $r + 2.0
        if ($lines.Count -gt 0) { $down = $r + $P.LabelGap + $labelH + 2.0 }
        $colW = [math]::Max(2 * $r, $labelW)
    }
    return [pscustomobject]@{
        Node = $Node; R = $r; Ring = $P.Ring; Inner = $inner.ToArray(); Lines = $lines.ToArray()
        LabelW = $labelW; LabelH = $labelH; Up = $up; Down = $down; ColW = $colW
        X = 0.0; Y = 0.0; LabelX = 0.0; LabelY = 0.0
    }
}

function Set-XRayMapLayerOrder {
    # 層の並びを、隣の層 (Nb: 前の層または次の層のつながり) の位置の平均 (重心) の順にする。
    # 隣のないノードは今の位置を保つ。同じ値は今の並びを保つ (結果を決定的にする)。
    param($Ids, $Nb, [int[]]$Pos)
    $k = $Ids.Count
    if ($k -le 1) { return }
    $arr = $Ids.ToArray()
    $keys = [object[]]::new($k)
    for ($i = 0; $i -lt $k; $i++) {
        $v = $arr[$i]
        $key = [double]$Pos[$v]
        if ($Nb[$v].Count -gt 0) {
            $s = 0.0
            foreach ($w in $Nb[$v]) { $s += $Pos[$w] }
            $key = $s / $Nb[$v].Count
        }
        $keys[$i] = [System.Tuple[double, int]]::new($key, $Pos[$v])
    }
    [Array]::Sort($keys, $arr)
    $Ids.Clear(); $Ids.AddRange([int[]]$arr)
    for ($i = 0; $i -lt $k; $i++) { $Pos[$arr[$i]] = $i }
}

function Get-XRayMapCrossings {
    # 隣り合う層の間で交差する線分の組の数
    param($Order, $Succ, [int[]]$Pos)
    $total = 0
    for ($l = 0; $l -lt $Order.Count - 1; $l++) {
        # 片側が 1 点なら全ての線が端点を共有し、交差しない。
        if ($Order[$l].Count -le 1 -or $Order[$l + 1].Count -le 1) { continue }
        $su = [System.Collections.Generic.List[int]]::new(); $sv = [System.Collections.Generic.List[int]]::new()
        foreach ($u in $Order[$l]) { foreach ($w in $Succ[$u]) { $su.Add($Pos[$u]); $sv.Add($Pos[$w]) } }
        for ($i = 0; $i -lt $su.Count; $i++) {
            for ($j = $i + 1; $j -lt $su.Count; $j++) {
                if (($su[$i] - $su[$j]) * ($sv[$i] - $sv[$j]) -lt 0) { $total++ }
            }
        }
    }
    return $total
}

function Set-XRayMapLayerY {
    # 層の中の並び順を保ったまま、各ノードの縦位置 Y を希望の位置 Desired に近づける。
    # 隣どうしの間隔 (下の広がり + 間隔 + 上の広がり) と図の上下 (Top / Bottom) を守る、二乗誤差が最小の位置
    # (間隔の分をずらすと単調回帰になる。プール隣接違反アルゴリズムで解き、上下の範囲で切り詰める)。
    param([int[]]$Ids, [double[]]$Desired, [double[]]$Up, [double[]]$Down, [bool[]]$IsDummy, [double]$Sep, [double]$DummySep, [double]$Top, [double]$Bottom, [double[]]$Y)
    $k = $Ids.Count
    if ($k -eq 0) { return }
    $G = [double[]]::new($k)
    for ($i = 1; $i -lt $k; $i++) {
        $a = $Ids[$i - 1]; $b = $Ids[$i]
        $s = $Sep; if ($IsDummy[$a] -or $IsDummy[$b]) { $s = $DummySep }
        $G[$i] = $G[$i - 1] + $Down[$a] + $s + $Up[$b]
    }
    $bs = [double[]]::new($k); $bw = [int[]]::new($k); $bv = [double[]]::new($k); $nb = 0
    for ($i = 0; $i -lt $k; $i++) {
        $t = $Desired[$i] - $G[$i]
        $bs[$nb] = $t; $bw[$nb] = 1; $bv[$nb] = $t; $nb++
        while ($nb -gt 1 -and $bv[$nb - 2] -gt $bv[$nb - 1]) {
            $bs[$nb - 2] += $bs[$nb - 1]; $bw[$nb - 2] += $bw[$nb - 1]; $bv[$nb - 2] = $bs[$nb - 2] / $bw[$nb - 2]; $nb--
        }
    }
    $minQ = $Top + $Up[$Ids[0]]
    $maxQ = $Bottom - $Down[$Ids[$k - 1]] - $G[$k - 1]
    if ($maxQ -lt $minQ) { $maxQ = $minQ }
    $i = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $q = $bv[$b]
        if ($q -lt $minQ) { $q = $minQ } elseif ($q -gt $maxQ) { $q = $maxQ }
        for ($j = 0; $j -lt $bw[$b]; $j++) { $Y[$Ids[$i]] = $q + $G[$i]; $i++ }
    }
}

function Get-XRayMapPortOffsets {
    # ノードの片側に並べる接続点の縦の位置 (並びの中心からのずれ。ピクセル)。Partners: 並べた順の線の相手 (頂点の番号)。
    # 同じ相手との 2 本 (往復の呼び出し) は線の上のラベルが重ならないよう PairStep、それ以外は Step だけ空ける。
    # 並べた幅が 2 * MaxHalf を超えるときは、順序と間隔の比を保ったまま縮める (端に寄せて 1 点に重ねない)
    param([int[]]$Partners, [double]$Step, [double]$PairStep, [double]$MaxHalf = [double]::MaxValue)
    $k = $Partners.Count
    $offs = [double[]]::new($k)
    for ($j = 1; $j -lt $k; $j++) {
        $gapY = $Step
        if ($Partners[$j] -eq $Partners[$j - 1]) { $gapY = $PairStep }
        $offs[$j] = $offs[$j - 1] + $gapY
    }
    $span = 0.0
    if ($k -gt 0) { $span = $offs[$k - 1] }
    $scale = 1.0
    if ($span -gt 0 -and $span / 2.0 -gt $MaxHalf) { $scale = [math]::Max(0.0, $MaxHalf) * 2.0 / $span }
    for ($j = 0; $j -lt $k; $j++) { $offs[$j] = ($offs[$j] - $span / 2.0) * $scale }
    return , $offs
}

function Get-XRayMapBezierPoint {
    param($Seg, [double]$T)
    $u = 1.0 - $T
    $a = $u * $u * $u; $b = 3 * $u * $u * $T; $c = 3 * $u * $T * $T; $d = $T * $T * $T
    return @(($a * $Seg.P0[0] + $b * $Seg.C1[0] + $c * $Seg.C2[0] + $d * $Seg.P3[0]), ($a * $Seg.P0[1] + $b * $Seg.C1[1] + $c * $Seg.C2[1] + $d * $Seg.P3[1]))
}

function Get-XRayTraceMapLayout {
    # 図の配置 (ピクセル。図の左上が 0,0)。コンソールと同じく左から右へ呼び出しの順に並べる。
    # 1 層 LargeRows 個までなら大きな円 (名前は円の下)。それより多ければ小さな円 (名前は円の右) で全ノードを縦に並べる。
    # 戻り値: @{ Graph (図に描くグラフ。ノードに Layer / Position / X / Y); Style; Width; Height; Nodes (円・名前の位置); Paths (線); EdgeLabels }
    param($Graph, [int]$LargeRows = 3)
    if ($LargeRows -lt 1) { $LargeRows = 1 }
    $g = Copy-XRayTraceMapGraph $Graph
    $g.Layers = Set-XRayTraceMapLayers $g
    $maxCount = 0
    foreach ($ly in $g.Layers) { if ($ly.Count -gt $maxCount) { $maxCount = $ly.Count } }
    $styleName = 'Large'
    if ($maxCount -gt $LargeRows) { $styleName = 'Compact' }
    $P = Get-XRayMapStyle $styleName
    $compact = $styleName -eq 'Compact'
    $nodes = $g.Nodes; $edges = $g.Edges
    $n = $nodes.Count
    $nLayers = $g.Layers.Count
    $layout = [pscustomobject]@{
        Graph = $g; Layers = $g.Layers; Style = $styleName; Params = $P; Width = 200.0; Height = 2 * $P.PadY + 2 * $P.R
        Diameter = 2 * $P.R; Nodes = [object[]]@()
        Branches = [System.Collections.Generic.List[object]]::new()
        Paths = [System.Collections.Generic.List[object]]::new(); EdgeLabels = [System.Collections.Generic.List[object]]::new()
    }
    if ($n -eq 0) { return $layout }

    # ---- ノードの見た目 (円の大きさ・名前の行・占める範囲)
    $vis = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $vis[$i] = New-XRayMapNodeVisual $nodes[$i] $P }

    # ---- 2 層以上をまたぐエッジに通過点 (ダミー) を置く。戻りエッジは向きを逆にして同じように通す (描くときに元の向きへ戻す)
    $vLayer = [System.Collections.Generic.List[int]]::new()
    $vPred = [System.Collections.Generic.List[object]]::new()
    $vSucc = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $n; $i++) {
        $vLayer.Add([int]$nodes[$i].Layer)
        $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new())
    }
    $chains = [System.Collections.Generic.List[object]]::new()
    for ($ei = 0; $ei -lt $edges.Count; $ei++) {
        $e = $edges[$ei]
        $a = [int]$e.From; $b = [int]$e.To; $rev = $false
        if ($nodes[$b].Layer -lt $nodes[$a].Layer) { $t = $a; $a = $b; $b = $t; $rev = $true }
        $ids = [System.Collections.Generic.List[int]]::new(); $ids.Add($a)
        if ($nodes[$b].Layer -eq $nodes[$a].Layer) {
            # 同じ層どうし (層の計算上は起きない。念のため列の右側を回る弧にする)
            $ids.Add($b)
            $chains.Add([pscustomobject]@{ Edge = $e; Ids = $ids.ToArray(); Reversed = $rev; Flat = $true; Label = $null })
            continue
        }
        $prev = $a
        for ($l = $nodes[$a].Layer + 1; $l -lt $nodes[$b].Layer; $l++) {
            $d = $vLayer.Count
            $vLayer.Add($l)
            $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new())
            $vSucc[$prev].Add($d); $vPred[$d].Add($prev)
            $ids.Add($d); $prev = $d
        }
        $vSucc[$prev].Add($b); $vPred[$b].Add($prev)
        $ids.Add($b)
        $chains.Add([pscustomobject]@{ Edge = $e; Ids = $ids.ToArray(); Reversed = $rev; Flat = $false; Label = $null })
    }
    $vn = $vLayer.Count
    $isDummy = [bool[]]::new($vn)
    for ($v = $n; $v -lt $vn; $v++) { $isDummy[$v] = $true }

    # ---- 層の中の並び: ノードは層の出現順、ダミーはその後ろから始め、重心で上下に並べ替えて交差の最も少ない並びを使う
    $order = [object[]]::new($nLayers)
    for ($l = 0; $l -lt $nLayers; $l++) { $order[$l] = [System.Collections.Generic.List[int]]::new() }
    foreach ($ly in $g.Layers) { foreach ($gn in $ly) { $order[$gn.Layer].Add([int]$gn.Index) } }
    for ($v = $n; $v -lt $vn; $v++) { $order[$vLayer[$v]].Add($v) }
    $pos = [int[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) { for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i } }
    $saveOrder = {
        $snap = [object[]]::new($nLayers)
        for ($l = 0; $l -lt $nLayers; $l++) { $snap[$l] = $order[$l].ToArray() }
        return , $snap
    }
    for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos }
    $best = & $saveOrder
    $bestCross = Get-XRayMapCrossings $order $vSucc $pos
    for ($it = 0; $it -lt 7 -and $bestCross -gt 0; $it++) {
        if ($it % 2 -eq 0) { for ($l = $nLayers - 2; $l -ge 0; $l--) { Set-XRayMapLayerOrder $order[$l] $vSucc $pos } }
        else { for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos } }
        $c = Get-XRayMapCrossings $order $vSucc $pos
        if ($c -lt $bestCross) { $bestCross = $c; $best = & $saveOrder }
    }
    for ($l = 0; $l -lt $nLayers; $l++) {
        $order[$l].Clear(); $order[$l].AddRange([int[]]$best[$l])
        for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i }
    }

    # ---- 接続点の縦の広がり: 名前の右端から出る接続点 (小さな円の右側) は、並べた幅がノードの帯 (Up / Down) に収まるよう、帯を先に広げる。
    # 縦の位置と隣との間隔は広げた帯で決めるので、接続点から出る線が同じ列の他のノードの名前や円を横切らない。
    # 並べる順は縦の位置が決まってから相手の高さで決めるが、同じ相手の 2 本は必ず隣り合うので、並べた幅は順序によらない
    $branchOffset = [double[]]::new($n)
    $rightPartners = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $rightPartners[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($ch in $chains) {
        if ($ch.Flat) { continue }
        $ids = $ch.Ids
        for ($s = 0; $s -lt $ids.Count - 1; $s++) { if ($ids[$s] -lt $n) { $rightPartners[$ids[$s]].Add($ids[$s + 1]) } }
    }
    for ($i = 0; $i -lt $n; $i++) {
        if (-not $compact -or $vis[$i].Lines.Count -eq 0 -or $rightPartners[$i].Count -le 1) { continue }
        $parr = $rightPartners[$i].ToArray()
        [Array]::Sort($parr)
        $offs = Get-XRayMapPortOffsets $parr $P.PortStep $P.PairStep
        $need = $offs[$offs.Count - 1] + 2.0   # 端の接続点 + 線の太さの分の余白
        if ($need -gt $vis[$i].Up) {
            $branchOffset[$i] = $P.Gap / 4.0
            $vis[$i].Up = $need; $vis[$i].Down = $need
        }
    }

    # ---- 縦の位置: 各層を積み上げた高さの最大を図の高さにし、つながる相手の位置の平均に近づける (上下の掃引を繰り返す)
    $up = [double[]]::new($vn); $dn = [double[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) {
        if ($v -lt $n) { $up[$v] = $vis[$v].Up; $dn[$v] = $vis[$v].Down } else { $up[$v] = $P.DummyHalf; $dn[$v] = $P.DummyHalf }
    }
    $extent = [double[]]::new($nLayers)
    $content = 0.0
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l]
        $ext = 0.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            $ext += $up[$ids[$i]] + $dn[$ids[$i]]
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $ext += $P.DummySep } else { $ext += $P.Sep } }
        }
        $extent[$l] = $ext
        if ($ext -gt $content) { $content = $ext }
    }
    $top = $P.PadY; $bottom = $P.PadY + $content
    $Y = [double[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l].ToArray()
        $yy = $top + ($content - $extent[$l]) / 2.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $yy += $P.DummySep } else { $yy += $P.Sep } }
            $yy += $up[$ids[$i]]
            $Y[$ids[$i]] = $yy
            $yy += $dn[$ids[$i]]
        }
    }
    $sweep = {
        param([int]$Dir)   # 1: 前の層に合わせる / -1: 次の層に合わせる / 0: 両方
        $seq = [System.Collections.Generic.List[int]]::new()
        if ($Dir -ge 0) { for ($l = 0; $l -lt $nLayers; $l++) { $seq.Add($l) } } else { for ($l = $nLayers - 1; $l -ge 0; $l--) { $seq.Add($l) } }
        foreach ($l in $seq) {
            $ids = $order[$l].ToArray()
            $desired = [double[]]::new($ids.Count)
            for ($i = 0; $i -lt $ids.Count; $i++) {
                $v = $ids[$i]
                # ノードは隣のノードに合わせ、通過点 (長い線) は気にしない (呼び出しの連なりをまっすぐ保ち、長い線の側を曲げる)。
                # 隣が通過点だけのノード (長い線でだけつながる) と通過点自身は、線の前後に同じ重さで合わせる (長い線をまっすぐにする)
                $s = 0.0; $c = 0.0
                $nbLists = [System.Collections.Generic.List[object]]::new()
                if ($Dir -ge 0) { $nbLists.Add($vPred[$v]) }
                if ($Dir -le 0) { $nbLists.Add($vSucc[$v]) }
                foreach ($nbList in $nbLists) {
                    if ($nbList.Count -eq 0) { continue }
                    $hasReal = $false
                    foreach ($w in $nbList) { if (-not $isDummy[$w]) { $hasReal = $true; break } }
                    foreach ($w in $nbList) {
                        if (-not $isDummy[$v] -and $isDummy[$w] -and $hasReal) { continue }
                        $s += $Y[$w]; $c += 1.0
                    }
                }
                if ($c -gt 0) { $desired[$i] = $s / $c } else { $desired[$i] = $Y[$v] }
            }
            Set-XRayMapLayerY -Ids $ids -Desired $desired -Up $up -Down $dn -IsDummy $isDummy -Sep $P.Sep -DummySep $P.DummySep -Top $top -Bottom $bottom -Y $Y
        }
    }
    for ($it = 0; $it -lt 8; $it++) { if ($it % 2 -eq 0) { & $sweep -1 } else { & $sweep 1 } }
    & $sweep 0

    # ---- エッジのラベル: 呼び出し先の円と同じ値 (回数・平均所要) になる線には付けない。
    # 置く場所は、呼び出し先が 1 か所からしか呼ばれないなら呼び出し先の手前の列の間、複数から呼ばれる (線が集まる) なら呼び出し元の直後の列の間。
    # その列の間をラベルの幅まで広げる
    $inDeg = [int[]]::new($n)
    foreach ($e in $edges) { $inDeg[$e.To]++ }
    $gapNeed = [double[]]::new([math]::Max(1, $nLayers))
    foreach ($ch in $chains) {
        if ($ch.Flat) { continue }
        $e = $ch.Edge; $tg = $nodes[$e.To]
        $edgeAvg = Format-XRayMapMs (Get-XRayMapAverage $e)
        $show = $inDeg[$e.To] -ge 2 -or $e.Count -ne $tg.Count -or $edgeAvg -ne (Format-XRayMapMs (Get-XRayMapAverage $tg))
        if (-not $show) { continue }
        $text = Get-XRayMapStatsText $e
        $status = ''; if ($inDeg[$e.To] -ge 2) { $status = Get-XRayMapStatusText $e -NoTotal }
        $w = Measure-XRayMapText $text 7.0
        if ($status) { $w += Measure-XRayMapText (' · ' + $status) 7.0 -Bold }
        $w = [math]::Ceiling($w + 8.0)
        # 区間 (列の間) の番号: 層 l と l + 1 の間が l
        $lo = $vLayer[$ch.Ids[0]]; $hi = $vLayer[$ch.Ids[$ch.Ids.Count - 1]]
        $nearTarget = $inDeg[$e.To] -lt 2
        if ($ch.Reversed) { $nearTarget = -not $nearTarget }   # 戻りエッジは層の小さい側が呼び出し先
        if ($nearTarget) { $gi = $hi - 1 } else { $gi = $lo }
        $labelGap = $w + 24
        if ($gi -eq $lo) { $labelGap += $branchOffset[$ch.Ids[0]] }
        if ($labelGap -gt $gapNeed[$gi]) { $gapNeed[$gi] = $labelGap }
        $ch.Label = [pscustomobject]@{ Text = $text; Status = $status; Width = $w; Height = [math]::Ceiling((Get-XRayMapLineHeight 7.0)); Gap = $gi }
    }

    # ---- 横の位置: 列の幅 (名前の幅) と列の間隔 (曲がる場所。ラベルがあれば広げる)
    $colW = [double[]]::new($nLayers)
    for ($v = 0; $v -lt $vn; $v++) {
        $w = $P.DummyW; if ($v -lt $n) { $w = $vis[$v].ColW }
        if ($w -gt $colW[$vLayer[$v]]) { $colW[$vLayer[$v]] = $w }
    }
    $colLeft = [double[]]::new($nLayers); $colRight = [double[]]::new($nLayers)
    $xx = $P.PadX
    for ($l = 0; $l -lt $nLayers; $l++) {
        $colLeft[$l] = $xx; $colRight[$l] = $xx + $colW[$l]; $xx = $colRight[$l]
        if ($l -lt $nLayers - 1) { $xx += [math]::Max($P.Gap, $gapNeed[$l]) }
    }
    $width = $xx + $P.PadX
    $X = [double[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) {
        $l = $vLayer[$v]
        if ($v -ge $n -or -not $compact) { $X[$v] = ($colLeft[$l] + $colRight[$l]) / 2.0 }
        else { $X[$v] = $colLeft[$l] + $vis[$v].R }
    }
    for ($i = 0; $i -lt $n; $i++) {
        $vs = $vis[$i]
        $vs.X = $X[$i]; $vs.Y = $Y[$i]
        if ($compact) { $vs.LabelX = $X[$i] + $vs.R + $P.LabelGap; $vs.LabelY = $Y[$i] - $vs.LabelH / 2.0 }
        else { $vs.LabelX = $X[$i] - $vs.LabelW / 2.0; $vs.LabelY = $Y[$i] + $vs.R + $P.LabelGap }
        $nodes[$i].X = $X[$i]; $nodes[$i].Y = $Y[$i]; $nodes[$i].Position = $pos[$i]
    }

    # ---- 接続点: ノードの左右に出入りする線分を相手の高さの順に並べ、上から順に間隔を空けて円の縁 (Compact の右側は名前の右端) に置く
    $portL = @{}; $portR = @{}   # キー "チェーン:区間" → @(x, y)
    $sideItems = [object[]]::new($n * 2)
    for ($i = 0; $i -lt $n * 2; $i++) { $sideItems[$i] = [System.Collections.Generic.List[object]]::new() }
    for ($ci = 0; $ci -lt $chains.Count; $ci++) {
        $ch = $chains[$ci]
        if ($ch.Flat) { continue }
        $ids = $ch.Ids
        for ($s = 0; $s -lt $ids.Count - 1; $s++) {
            $lo = $ids[$s]; $hi = $ids[$s + 1]
            if ($lo -lt $n) { $sideItems[$lo * 2 + 1].Add(@($Y[$hi], $ci, $s, $hi)) }
            if ($hi -lt $n) { $sideItems[$hi * 2].Add(@($Y[$lo], $ci, $s, $lo)) }
        }
    }
    for ($i = 0; $i -lt $n; $i++) {
        $r = $vis[$i].R
        foreach ($side in 0, 1) {
            $list = $sideItems[$i * 2 + $side]
            $k = $list.Count
            if ($k -eq 0) { continue }
            $arr = $list.ToArray()
            if ($k -gt 1) {
                $keys = [object[]]::new($k)
                for ($j = 0; $j -lt $k; $j++) { $keys[$j] = [System.Tuple[double, int, int]]::new([double]$arr[$j][0], [int]$arr[$j][1], [int]$arr[$j][2]) }
                [Array]::Sort($keys, $arr)
            }
            $rightOnLabel = $compact -and $side -eq 1 -and $vis[$i].Lines.Count -gt 0
            $step = $P.PortStep
            # 円の縁に置く接続点は円の高さの 75 % の範囲、名前の右端の接続点は (広げた) 帯の内側に並べる
            $maxHalf = 0.75 * $r
            if ($rightOnLabel) { $maxHalf = [math]::Min($vis[$i].Up, $vis[$i].Down) - 2.0 }
            elseif ($k -gt 1) { $step = [math]::Min($P.PortStep, (1.4 * $r) / ($k - 1)) }
            # 上から順に間隔を積む。同じ相手との 2 本 (往復の呼び出し) は、線の上のラベルが重ならないよう広く空ける
            $partners = [int[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $partners[$j] = [int]$arr[$j][3] }
            $offs = Get-XRayMapPortOffsets $partners $step $P.PairStep $maxHalf
            if ($rightOnLabel) {
                $labelEnd = $vis[$i].LabelX + $vis[$i].LabelW + 2.0
                $px = $labelEnd + $branchOffset[$i]
            }
            if ($rightOnLabel -and $branchOffset[$i] -gt 0) {
                # 1 つの呼び出し元から各宛先に 1 本ずつなら、縦線から水平に分岐して密集を避ける。
                # 他の線や往復がある場合は、同じ列の隣のノードを避けるため、確保した帯の中で分岐する。
                $align = $order[$vLayer[$i]].Count -eq 1
                foreach ($item in $arr) {
                    if ($vPred[$item[3]].Count -ne 1 -or $chains[$item[1]].Reversed) { $align = $false; break }
                }
                if ($align) {
                    for ($j = 0; $j -lt $k; $j++) { $offs[$j] = $arr[$j][0] - $Y[$i] }
                }
                $layout.Branches.Add([pscustomobject]@{
                    From = $nodes[$i]
                    Commands = @(
                        @('M', $labelEnd, $Y[$i]), @('L', $px, $Y[$i]),
                        @('M', $px, ($Y[$i] + [math]::Min(0.0, $offs[0]))),
                        @('L', $px, ($Y[$i] + [math]::Max(0.0, $offs[$k - 1])))
                    )
                })
            }
            for ($j = 0; $j -lt $k; $j++) {
                $dy = $offs[$j]
                if (-not $rightOnLabel) {
                    $dxc = [math]::Sqrt([math]::Max(0.0, $r * $r - $dy * $dy))
                    if ($side -eq 1) { $px = $X[$i] + $dxc + 1.5 } else { $px = $X[$i] - $dxc - 1.5 }
                }
                $key = '{0}:{1}' -f $arr[$j][1], $arr[$j][2]
                if ($side -eq 1) { $portR[$key] = @($px, ($Y[$i] + $dy)) } else { $portL[$key] = @($px, ($Y[$i] + $dy)) }
            }
        }
    }

    # ---- 線の経路: 列の中は水平に進み、列の間だけで曲がる
    $paths = $layout.Paths
    for ($ci = 0; $ci -lt $chains.Count; $ci++) {
        $ch = $chains[$ci]
        $ids = $ch.Ids
        $segs = [System.Collections.Generic.List[object]]::new()
        if ($ch.Flat) {
            $a = $ids[0]; $b = $ids[1]
            $xa = $X[$a] + $vis[$a].R + 1.5; $xb = $X[$b] + $vis[$b].R + 1.5
            if ($compact -and $vis[$a].Lines.Count -gt 0) { $xa = $vis[$a].LabelX + $vis[$a].LabelW + 2.0 }
            if ($compact -and $vis[$b].Lines.Count -gt 0) { $xb = $vis[$b].LabelX + $vis[$b].LabelW + 2.0 }
            $bx = [math]::Max($xa, $xb) + 36.0
            $segs.Add([pscustomobject]@{ Kind = 'C'; P0 = @($xa, $Y[$a]); C1 = @($bx, $Y[$a]); C2 = @($bx, $Y[$b]); P3 = @($xb, $Y[$b]); Gap = -1 })
            if ($bx + 4 -gt $width) { $width = $bx + 4 }
        } else {
            $start = $portR[('{0}:0' -f $ci)]
            $cur = @($start[0], $start[1])
            $l0 = $vLayer[$ids[0]]
            if ($colRight[$l0] - $cur[0] -gt 0.5) {
                $segs.Add([pscustomobject]@{ Kind = 'L'; P0 = $cur; C1 = $null; C2 = $null; P3 = @($colRight[$l0], $cur[1]); Gap = -1 })
                $cur = @($colRight[$l0], $cur[1])
            }
            for ($s = 0; $s -lt $ids.Count - 1; $s++) {
                $w = $ids[$s + 1]; $lw = $vLayer[$w]
                $xl = $colLeft[$lw]
                if ($w -ge $n) { $yl = $Y[$w] }
                else {
                    # 接続点が列の左端より左にある (小さな円・円より短い名前) ときは、曲線を接続点で終える (列の左端は円の縁の内側)
                    $endPort = $portL[('{0}:{1}' -f $ci, $s)]
                    $yl = $endPort[1]
                    if ($endPort[0] -lt $xl) { $xl = $endPort[0] }
                }
                $h = ($xl - $cur[0]) / 2.0
                # Gap: この曲線がある列の間の番号 (層 lw - 1 と lw の間)
                $segs.Add([pscustomobject]@{ Kind = 'C'; P0 = $cur; C1 = @(($cur[0] + $h), $cur[1]); C2 = @(($xl - $h), $yl); P3 = @($xl, $yl); Gap = ($lw - 1) })
                $cur = @($xl, $yl)
                if ($w -ge $n) {
                    $segs.Add([pscustomobject]@{ Kind = 'L'; P0 = $cur; C1 = $null; C2 = $null; P3 = @($colRight[$lw], $yl); Gap = -1 })
                    $cur = @($colRight[$lw], $yl)
                } else {
                    $end = $portL[('{0}:{1}' -f $ci, $s)]
                    if ($end[0] - $cur[0] -gt 0.5) {
                        $segs.Add([pscustomobject]@{ Kind = 'L'; P0 = $cur; C1 = $null; C2 = $null; P3 = @($end[0], $yl); Gap = -1 })
                    }
                }
            }
        }
        if ($ch.Reversed) {
            # 戻りエッジ: 層の順に組んだ経路を逆にたどる (矢じりを本来の呼び出し先に付ける)
            $rs = [System.Collections.Generic.List[object]]::new()
            for ($j = $segs.Count - 1; $j -ge 0; $j--) {
                $sg = $segs[$j]
                $rs.Add([pscustomobject]@{ Kind = $sg.Kind; P0 = $sg.P3; C1 = $sg.C2; C2 = $sg.C1; P3 = $sg.P0; Gap = $sg.Gap })
            }
            $segs = $rs
        }
        $cmds = [System.Collections.Generic.List[object]]::new()
        $cmds.Add(@('M', $segs[0].P0[0], $segs[0].P0[1]))
        foreach ($sg in $segs) {
            if ($sg.Kind -eq 'L') { $cmds.Add(@('L', $sg.P3[0], $sg.P3[1])) }
            else { $cmds.Add(@('C', $sg.C1[0], $sg.C1[1], $sg.C2[0], $sg.C2[1], $sg.P3[0], $sg.P3[1])) }
        }
        $e = $ch.Edge
        $paths.Add([pscustomobject]@{
            Edge = $e; From = $nodes[$e.From]; To = $nodes[$e.To]; Commands = $cmds; Segments = $segs.ToArray()
            Status = (Get-XRayMapWorstOf $e); Reversed = $ch.Reversed; Label = $ch.Label
        })
    }

    # ---- ラベルの位置: 線の上 (列の間で曲がる区間の中ほど) に重ねて置く。円・名前・他のラベルと重ならない位置を、
    # 決めておいた列の間の曲線 → 他の曲線の順に探し、それでも重なるときは線の上・下に 1 段・2 段ずらした位置を探す。
    # どこにも置けないラベルは描かない (重ねて描くと読めない。回数と平均所要は線の代替テキストにある)。
    # 性能: 円・名前・置いたラベルは横 100 px ごとの区画に分けて持ち、候補の近くの区画だけを調べる。重なりの判定は関数を呼ばずにその場で行い、
    #   候補は順に作って最初に重ならなかったところで止める (Windows PowerShell 5.1 は関数呼び出しが重く、大きな図で数十秒かかっていた)
    $binW = 100.0
    $bins = @{}
    $addBox = {
        param([double[]]$NewBox)
        $b1 = [int][math]::Floor($NewBox[2] / $binW)
        for ($bi = [int][math]::Floor($NewBox[0] / $binW); $bi -le $b1; $bi++) {
            $lst = $bins[$bi]
            if ($null -eq $lst) { $lst = [System.Collections.Generic.List[double[]]]::new(); $bins[$bi] = $lst }
            $lst.Add($NewBox)
        }
    }
    foreach ($vs in $vis) {
        & $addBox ([double[]]@(($vs.X - $vs.R - 1), ($vs.Y - $vs.R - 1), ($vs.X + $vs.R + 1), ($vs.Y + $vs.R + 1)))
        if ($vs.Lines.Count -gt 0) { & $addBox ([double[]]@($vs.LabelX, $vs.LabelY, ($vs.LabelX + $vs.LabelW), ($vs.LabelY + $vs.LabelH))) }
    }
    $placed = [System.Collections.Generic.List[object]]::new()
    $tList = [double[]]@(0.5, 0.35, 0.65, 0.2, 0.8)
    foreach ($pth in $paths) {
        $lb = $pth.Label
        if ($null -eq $lb) { continue }
        $curves = [System.Collections.Generic.List[object]]::new()
        foreach ($sg in $pth.Segments) { if ($sg.Kind -eq 'C') { $curves.Add($sg) } }
        if ($curves.Count -eq 0) { continue }
        # 曲線の順番: 決めておいた列の間に近いものから (同じ近さなら描く向きの後ろ = 呼び出し先に近い方)
        $ck = [object[]]::new($curves.Count); $carr = $curves.ToArray()
        for ($j = 0; $j -lt $carr.Count; $j++) {
            $dist = 1000; if ($null -ne $carr[$j].Gap -and $carr[$j].Gap -ge 0) { $dist = [math]::Abs([int]$carr[$j].Gap - [int]$lb.Gap) }
            $ck[$j] = [System.Tuple[int, int]]::new($dist, -$j)
        }
        if ($carr.Count -gt 1) { [Array]::Sort($ck, $carr) }
        $hw = $lb.Width / 2.0; $hh = $lb.Height / 2.0
        $chosen = $null
        # 線の上 → 線の少し上・下 → さらに 1 段上・下の順に探す
        foreach ($shift in 0.0, -1.0, 1.0, -2.0, 2.0) {
            foreach ($cv in $carr) {
                foreach ($t in $tList) {
                    # 3 次ベジェ曲線の点 (Get-XRayMapBezierPoint と同じ計算)
                    $u = 1.0 - $t
                    $k0 = $u * $u * $u; $k1 = 3 * $u * $u * $t; $k2 = 3 * $u * $t * $t; $k3 = $t * $t * $t
                    $px = $k0 * $cv.P0[0] + $k1 * $cv.C1[0] + $k2 * $cv.C2[0] + $k3 * $cv.P3[0]
                    $py = $k0 * $cv.P0[1] + $k1 * $cv.C1[1] + $k2 * $cv.C2[1] + $k3 * $cv.P3[1] + $shift * ($hh + 3.0)
                    $l0 = $px - $hw; $t0 = $py - $hh; $r0 = $px + $hw; $bt0 = $py + $hh
                    $box = [double[]]@($l0, $t0, $r0, $bt0)
                    $ok = $true
                    $bEnd = [int][math]::Floor(($r0 + 2) / $binW)
                    for ($bi = [int][math]::Floor(($l0 - 2) / $binW); $bi -le $bEnd -and $ok; $bi++) {
                        $lst = $bins[$bi]
                        if ($null -eq $lst) { continue }
                        foreach ($ob in $lst) {
                            if ($l0 -lt $ob[2] + 2 -and $ob[0] -lt $r0 + 2 -and $t0 -lt $ob[3] + 2 -and $ob[1] -lt $bt0 + 2) { $ok = $false; break }
                        }
                    }
                    if ($ok) { $chosen = $box; break }
                }
                if ($null -ne $chosen) { break }
            }
            if ($null -ne $chosen) { break }
        }
        # 円・名前・他のラベルと重ならない位置が無いときは描かない (重なった文字は読めない。回数と平均所要は線の代替テキストにある)
        if ($null -eq $chosen) { continue }
        & $addBox $chosen
        $placed.Add($chosen)
        $layout.EdgeLabels.Add([pscustomobject]@{
            X = $chosen[0]; Y = $chosen[1]; Width = $lb.Width; Height = $lb.Height; Text = $lb.Text; Status = $lb.Status
            StatusOf = (Get-XRayMapWorstOf $pth.Edge); Description = ('{0} → {1}' -f $pth.From.Name, $pth.To.Name)
        })
    }

    # ---- 図の大きさ (線・ラベルがはみ出す場合も含める)
    $height = $bottom + $P.PadY
    foreach ($pb in $placed) {
        if ($pb[2] + 2 -gt $width) { $width = $pb[2] + 2 }
        if ($pb[3] + 2 -gt $height) { $height = $pb[3] + 2 }
    }
    $layout.Width = [math]::Ceiling([math]::Max(200.0, $width))
    $layout.Height = [math]::Ceiling($height)
    $layout.Nodes = $vis
    return $layout
}

# ---------------------------------------------------------------- 描画
function Get-XRayMapStatusColor {
    # 枠・矢印・文字の状態の色 (状態の定義 XRayStatusDefs の Map。無ければセルの塗りと同じ色。知らない状態は OK の色)
    param([string]$Status, $Theme)
    $sd = Get-XRayStatusDef $Status
    if ($null -eq $sd) { return $Theme.MapOk }
    if ($sd.Map) { return $Theme[$sd.Map] }
    return $Theme.StatusFill[$sd.Key]
}

function Get-XRayMapRunColor {
    param([string]$Role, [string]$Status, $Theme)
    if ($Role -eq 'Ink') { return $Theme.Ink }
    if ($Role -eq 'Status') {
        if ($Status -eq 'OK' -or $Status -eq 'Pending') { return $Theme.Sub }
        return (Get-XRayMapStatusColor $Status $Theme)
    }
    return $Theme.Sub
}

function ConvertTo-XRayMapParagraphs {
    # 図の文字の行 (並びの配列) を Add-XlsxShape の Paragraphs にする
    param($Lines, [string]$Status, $Theme)
    $paras = [System.Collections.Generic.List[object]]::new()
    foreach ($ln in $Lines) {
        $runs = [System.Collections.Generic.List[object]]::new()
        foreach ($r in @($ln)) { $runs.Add(@{ Text = $r.Text; Size = $r.Size; Bold = $r.Bold; Color = (Get-XRayMapRunColor $r.Role $Status $Theme) }) }
        $paras.Add(@{ Runs = $runs.ToArray() })
    }
    return , $paras.ToArray()
}

function Get-XRayMapNodeDescription {
    param($Node)
    $d = $Node.Name
    if ($Node.Type) { $d = '{0} ({1})' -f $Node.Name, $Node.Type }
    if ($Node.Kind -eq 'Client') { return 'Client (トレースの入口への呼び出し元)' }
    $d += ' — ' + (Get-XRayMapStatsText $Node)
    $st = Get-XRayMapStatusText $Node
    if ($st) { $d += ' · ' + $st }
    return $d
}

function Add-XRayMapRing {
    # ノードの円。枠は状態の内訳 (OK・Error・Throttle・Fault・処理中) の割合で塗り分ける (1 種類だけなら太い枠の円)
    param($Target, $Visual, $Theme)
    $T = $Theme
    $g = $Visual.Node
    $R = $Visual.R; $w = $Visual.Ring
    $cx = $Visual.X; $cy = $Visual.Y
    $desc = Get-XRayMapNodeDescription $g
    $paras = @()
    if ($Visual.Inner.Count -gt 0) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($innerRun in $Visual.Inner) { $list.Add(@($innerRun)) }
        $paras = ConvertTo-XRayMapParagraphs $list.ToArray() $g.Status $T
    }
    if ($g.Kind -eq 'Client') {
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'ellipse' -FillColor $T.LabelFill -LineColor $T.Faint -LineWidth 1.25 -Paragraphs $paras -FontName $T.Font -Name 'Node Client' -Description $desc
        return
    }
    $fill = $T.White
    if ($g.Kind -eq 'Inferred') { $fill = $T.MapInferred }
    # 状態ごとの回数 (塗り分けの順は状態の定義 XRayStatusDefs の順)
    $counts = @{ 'Error' = $g.Errors; 'Throttle' = $g.Throttles; 'Fault' = $g.Faults; 'Pending' = $g.Pendings }
    $counts['OK'] = [math]::Max(0, $g.Count - $g.Faults - $g.Errors - $g.Throttles - $g.Pendings)
    $parts = [System.Collections.Generic.List[object]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) {
        $cnt = $counts[$sd.Key]
        if ($cnt -gt 0) { $parts.Add(@($cnt, $sd.Key)) }
    }
    $name = 'Node {0}' -f $g.Index
    if ($parts.Count -le 1) {
        $st = 'OK'; if ($parts.Count -eq 1) { $st = $parts[0][1] }
        $gr = $R - $w / 2.0
        $sdef = Get-XRayStatusDef $st
        $dash = $null -ne $sdef -and $sdef.Dash
        Add-XlsxShape -Sheet $Target -X ($cx - $gr) -Y ($cy - $gr) -Width (2 * $gr) -Height (2 * $gr) -Geometry 'ellipse' -FillColor $fill -LineColor (Get-XRayMapStatusColor $st $T) -LineWidth ($w * 0.75) -LineDash:$dash -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
        return
    }
    # 内側の円 (文字) を先に描き、その上に枠の円弧を重ねる。内側の円は円弧の下に少し潜らせて隙間を作らない
    $ir = $R - $w + 0.75
    Add-XlsxShape -Sheet $Target -X ($cx - $ir) -Y ($cy - $ir) -Width (2 * $ir) -Height (2 * $ir) -Geometry 'ellipse' -FillColor $fill -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
    $total = 0.0
    foreach ($pc in $parts) { $total += $pc[0] }
    $cum = 0.0
    $thick = [long][math]::Round($w / (2 * $R) * 100000)
    foreach ($pc in $parts) {
        # 12 時の方向から時計回り (DrawingML の角度は 3 時の方向が 0、時計回り、1/60000 度)
        $a1 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        $cum += $pc[0]
        $a2 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        if ($a1 -eq $a2) { continue }
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'blockArc' -FillColor (Get-XRayMapStatusColor $pc[1] $T) -Adjust @{ adj1 = $a1; adj2 = $a2; adj3 = $thick } -Name ('{0} {1}' -f $name, $pc[1]) -Description ('{0}: {1} / {2}' -f $pc[1], $pc[0], $g.Count)
    }
}

function Add-XRayTraceMapShapes {
    # 配置済みの図を図形として描く。Target: シート、または Add-XlsxShapeGroup のグループ (座標はその左上から)
    param($Target, $Layout, $Theme)
    $T = $Theme
    $canvas = $T.MapCanvas; if ($null -eq $canvas) { $canvas = $T.White }
    $edgeGray = $T.MapEdge; if ($null -eq $edgeGray) { $edgeGray = ConvertTo-ExcelColor 140 140 140 }
    $compact = $Layout.Style -eq 'Compact'
    # 線 (円・名前の下に描く)
    foreach ($branch in $Layout.Branches) {
        Add-XlsxPath -Sheet $Target -Commands $branch.Commands -LineColor $edgeGray -LineWidth 1.25 -NoArrow -Name ('Branch {0}' -f $branch.From.Index) -Description ($branch.From.Name + ' からの分岐')
    }
    foreach ($pth in $Layout.Paths) {
        $color = $edgeGray
        if ($pth.Status -ne 'OK' -and $pth.Status -ne 'Pending') { $color = Get-XRayMapStatusColor $pth.Status $T }
        $desc = '{0} → {1}: {2}' -f $pth.From.Name, $pth.To.Name, (Get-XRayMapStatsText $pth.Edge)
        $st = Get-XRayMapStatusText $pth.Edge
        if ($st) { $desc += ' · ' + $st }
        Add-XlsxPath -Sheet $Target -Commands $pth.Commands -LineColor $color -LineWidth 1.25 -Name ('Edge {0}-{1}' -f $pth.Edge.From, $pth.Edge.To) -Description $desc
    }
    # 名前 (背景を図の地の色で塗り、下を通る線より読みやすくする) と円
    foreach ($vs in $Layout.Nodes) {
        $g = $vs.Node
        if ($vs.Lines.Count -gt 0) {
            $halign = 'ctr'; if ($compact) { $halign = 'l' }
            Add-XlsxShape -Sheet $Target -X $vs.LabelX -Y $vs.LabelY -Width $vs.LabelW -Height $vs.LabelH -Geometry 'rect' -FillColor $canvas -Paragraphs (ConvertTo-XRayMapParagraphs $vs.Lines $g.Status $T) -HAlign $halign -VAnchor 't' -FontName $T.Font -Name ('Label {0}' -f $g.Index) -Description (Get-XRayMapNodeDescription $g)
        }
        Add-XRayMapRing -Target $Target -Visual $vs -Theme $T
    }
    # エッジのラベル (線の上に重ねる)
    foreach ($lb in $Layout.EdgeLabels) {
        $runs = [System.Collections.Generic.List[object]]::new()
        $runs.Add(@{ Text = $lb.Text; Size = 7.0; Color = $T.Sub })
        if ($lb.Status) { $runs.Add(@{ Text = (' · ' + $lb.Status); Size = 7.0; Bold = $true; Color = (Get-XRayMapStatusColor $lb.StatusOf $T) }) }
        Add-XlsxShape -Sheet $Target -X $lb.X -Y $lb.Y -Width $lb.Width -Height $lb.Height -Geometry 'rect' -FillColor $canvas -Paragraphs @(@{ Runs = $runs.ToArray() }) -FontName $T.Font -Name 'Edge label' -Description $lb.Description
    }
}

function Get-XRayMapTextBoxWidth {
    # 文字枠の幅: 文字の幅の見積もりに、Excel の描画の差を見込んだ余白 (12 px か 8 % の大きい方) を足す
    param([double]$TextWidth)
    return [math]::Ceiling($TextWidth + [math]::Max(12.0, $TextWidth * 0.08))
}

# 行の先頭に置かない文字 (行頭禁則)。直前の 1 文字ごと次の行へ送る
$script:XRayMapNoLineStart = '、。，．・：；？！ー々〜）」』】〕］｝ぁぃぅぇぉっゃゅょァィゥェォッャュョ)]}:;,.!?'
# 直後で折り返してよい文字 / 直前で折り返してよい文字
$script:XRayMapBreakAfter = ' 、。・:.-_@/'
$script:XRayMapBreakBefore = '(（[［「『【'

function Get-XRayMapCharClass {
    # 語の切れ目を見つけるための文字の種類 (1 = カタカナ、2 = ひらがな、3 = 漢字、4 = 英小文字、5 = 英大文字、0 = その他)
    param([char]$Char)
    $c = [int]$Char
    if ($c -ge 0x30A1 -and $c -le 0x30FF) { return 1 }
    if ($c -ge 0x3041 -and $c -le 0x309F) { return 2 }
    if (($c -ge 0x4E00 -and $c -le 0x9FFF) -or $c -eq 0x3005) { return 3 }
    if ($c -ge 0x61 -and $c -le 0x7A) { return 4 }
    if ($c -ge 0x41 -and $c -le 0x5A) { return 5 }
    return 0
}

function Split-XRayMapText {
    # 文字枠の幅 (余白込み) に合わせ、句読点やホスト名・サービス名・テーブル名の区切りで折り返す。文字は省略しない。
    # 区切りが行の後半に無いときは、漢字とカタカナの境目や OrderItems の I の前などの語の切れ目、それも無ければ文字の途中で改行する (サロゲート ペアは分けない)。
    # Balance: 行数と語の途中での改行を増やさない範囲で幅を詰め、最後の行に 1〜2 文字だけ残るのを避ける
    # BadBreaks: 語の途中で改行した数を受け取る [ref]
    param([string]$Text, [double]$Size, [double]$MaxBoxWidth, [switch]$Bold, [switch]$Balance, [ref]$BadBreaks)
    if ($null -ne $BadBreaks) { $BadBreaks.Value = 0 }
    if ([string]::IsNullOrEmpty($Text)) { return , [string[]]@() }
    $n = $Text.Length
    # 性能: 1 文字ごとの幅を 1 回だけ求め、累積幅の差で行の幅を調べる (折り返しと幅の試行で同じ表を使う)
    $sum = [double[]]::new($n + 1)
    $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $scale = $Size / 750.0
    for ($i = 0; $i -lt $n; $i++) {
        # Measure-XRayMapText と同じ字幅
        $c = [int]$Text[$i]
        if ($c -ge 0x20 -and $c -le 0x7E) { $em = $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { $em = 0 }
        elseif ($c -eq 0xB7) { $em = 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $em = $kana }
        elseif ($c -lt 0x2000) { $em = 620 }
        else { $em = 1000 }
        $sum[$i + 1] = $sum[$i] + $em * $scale
    }
    if ((Get-XRayMapTextBoxWidth $sum[$n]) -le $MaxBoxWidth) { return , [string[]]@($Text) }
    $split = {
        param([double]$BoxWidth)
        # 文字枠の幅から余白 (Get-XRayMapTextBoxWidth の 12 px か 8 %) を除いた、文字に使える幅
        $avail = [math]::Min([math]::Floor($BoxWidth) - 12.0, [math]::Floor($BoxWidth) / 1.08)
        $out = [System.Collections.Generic.List[string]]::new()
        $s = 0; $bad = 0
        while ($s -lt $n) {
            while ($s -lt $n -and $Text[$s] -eq ' ') { $s++ }
            if ($s -ge $n) { break }
            $e = $s + 1
            if ($e -lt $n -and [char]::IsLowSurrogate($Text[$e])) { $e++ }
            while ($e -lt $n) {
                $next = $e + 1
                if ($next -lt $n -and [char]::IsLowSurrogate($Text[$next])) { $next++ }
                if ($sum[$next] - $sum[$s] -gt $avail) { break }
                $e = $next
            }
            if ($e -lt $n) {
                $cut = 0
                $low = $s + [math]::Max(1, [int][math]::Floor(($e - $s) / 2))
                for ($j = $e; $j -gt $low; $j--) {
                    if ($script:XRayMapBreakAfter.IndexOf($Text[$j - 1]) -ge 0 -or $script:XRayMapBreakBefore.IndexOf($Text[$j]) -ge 0) { $cut = $j; break }
                }
                if ($cut -eq 0) {
                    # 語の切れ目 (文字の種類が変わるところ。漢字の後の送り仮名と、OrderItems の O と r のような語の先頭は離さない)
                    for ($j = $e; $j -gt $low; $j--) {
                        $k1 = Get-XRayMapCharClass $Text[$j - 1]
                        if ($k1 -eq 0) { continue }
                        $k2 = Get-XRayMapCharClass $Text[$j]
                        if ($k2 -ne 0 -and $k1 -ne $k2 -and -not ($k1 -eq 3 -and $k2 -eq 2) -and -not ($k1 -eq 5 -and $k2 -eq 4)) { $cut = $j; break }
                    }
                }
                if ($cut -eq 0) { $cut = $e; $bad++ }
                # 行頭禁則 (行を空にしない範囲で前の文字ごと次の行へ送る)
                $back = $cut
                while ($back -gt $low -and $script:XRayMapNoLineStart.IndexOf($Text[$back]) -ge 0) { $back-- }
                if ($script:XRayMapNoLineStart.IndexOf($Text[$back]) -lt 0) { $cut = $back }
                if ([char]::IsLowSurrogate($Text[$cut])) { $cut-- }
                $e = $cut
            }
            $out.Add($Text.Substring($s, $e - $s).TrimEnd())
            $s = $e
        }
        return [pscustomobject]@{ Lines = $out.ToArray(); Bad = $bad }
    }
    $best = & $split $MaxBoxWidth
    if ($Balance -and $best.Lines.Count -gt 1) {
        for ($w = $MaxBoxWidth - 8.0; $w -gt $MaxBoxWidth / 2.0; $w -= 8.0) {
            $try = & $split $w
            if ($try.Lines.Count -gt $best.Lines.Count) { break }
            if ($try.Bad -le $best.Bad) { $best = $try }
        }
    }
    if ($null -ne $BadBreaks) { $BadBreaks.Value = $best.Bad }
    return , $best.Lines
}

function Split-XRayMapName {
    # ノードの名前の折り返し。まず標準の幅で折り返し、MaxLines 行を超える長い名前 (RDS のホスト名・長いテーブル名など) と
    # 語の途中で切れる名前は、枠を WideWidth まで広げて収まる幅を探す。見つからなければ、語の途中の改行と行数が最も少ないもの
    param([string]$Text, [double]$Size, [double]$BoxWidth, [double]$WideWidth, [int]$MaxLines)
    $best = $null; $bestScore = 0
    for ($w = $BoxWidth; $w -le $WideWidth; $w += 20.0) {
        $bad = 0
        $lines = Split-XRayMapText $Text $Size $w -Bold -Balance -BadBreaks ([ref]$bad)
        $score = $bad * 2 + [math]::Max(0, $lines.Count - $MaxLines)
        if ($null -eq $best -or $score -lt $bestScore) { $best = $lines; $bestScore = $score }
        if ($score -eq 0) { break }
    }
    return , $best
}

function New-XRayMapLegendText {
    # 凡例の文字枠 1 つ。幅は文字の幅 + 余白、右端が MaxWidth を超える文は折り返して行を増やす (Extra: 1 行のときより高くなった分)
    param([double]$X, [double]$Y, [string]$Text, [double]$Size, [bool]$Bold, $Color, [string]$Name, [double]$MaxWidth, [double]$MinHeight = 13.0)
    $lines = Split-XRayMapText $Text $Size ($MaxWidth - $X) -Bold:$Bold
    $w = 0.0
    foreach ($ln in $lines) {
        $bw = Get-XRayMapTextBoxWidth (Measure-XRayMapText $ln $Size -Bold:$Bold)
        if ($bw -gt $w) { $w = $bw }
    }
    $lineHeight = [math]::Ceiling((Get-XRayMapLineHeight $Size))
    $MinHeight = [math]::Max($MinHeight, $lineHeight)
    $extra = ($lines.Count - 1) * $lineHeight
    return [pscustomobject]@{ Kind = 'Text'; X = $X; Y = $Y; Width = $w; Height = ($MinHeight + $extra); Extra = $extra; Lines = $lines; Size = $Size; Bold = $Bold; Color = $Color; Name = $Name }
}

function Get-XRayTraceMapLegendLayout {
    # 凡例 (円の枠の状態・灰色の円・円の中・矢印の数字・ノード数) の図形の位置と大きさ (左上が 0,0。ピクセル)。
    # 状態の項目は状態の定義 (XRayStatusDefs) の順。文字枠の幅は文字の幅の見積もり + 余白 (Get-XRayMapTextBoxWidth) で、固定の幅にしない。
    # 凡例は固定列 (A〜B 列) の中に置くため、幅 MaxWidth を超えないよう状態の 2 列を 1 列にし、長い文は折り返す (行を増やす)。
    # 戻り値: @{ Width; Height; Items }。Items: @{ Kind = 'Ring'; X; Y; Fill; Line; Dash; Name } / @{ Kind = 'Text'; X; Y; Width; Height; Lines; Size; Bold; Color; Name }
    param($Layout, $Theme, [int]$Services, [int]$Calls, [double]$MaxWidth = 300.0)
    $T = $Theme
    $items = [System.Collections.Generic.List[object]]::new()
    $textH = [math]::Ceiling((Get-XRayMapLineHeight 7.5))
    $lineH = $textH + 3.0
    $ringTop = ($textH - 10.0) / 2.0
    $ringW = 15.0   # 円 (10 px) と文字の間
    $y = 4.0
    $title = New-XRayMapLegendText 0.0 $y '凡例 (円の枠 = 状態の内訳)' 7.5 $true $T.Sub 'Legend title' $MaxWidth 14.0
    $items.Add($title)
    $y += $lineH + $title.Extra

    # 状態: 2 列に並べ、A〜B 列に入らなければ 1 列
    $sdefs = @(Get-XRayStatusDefs)
    $texts = [object[]]::new($sdefs.Count)
    for ($i = 0; $i -lt $sdefs.Count; $i++) {
        $sd = $sdefs[$i]
        $tc = Get-XRayMapStatusColor $sd.Key $T
        if ($T.StatusFill.ContainsKey($sd.Key)) { $tc = $T.StatusFill[$sd.Key] }   # 処理中の文字は読める濃さ (セルの塗りと同じ灰色)
        $texts[$i] = [pscustomobject]@{ Def = $sd; Text = $sd.Legend; Color = $tc; Width = (Get-XRayMapTextBoxWidth (Measure-XRayMapText $sd.Legend 7.5)) }
    }
    $colW0 = 0.0; $colW1 = 0.0
    for ($i = 0; $i -lt $texts.Count; $i++) {
        if ($i % 2 -eq 0) { $colW0 = [math]::Max($colW0, $texts[$i].Width) } else { $colW1 = [math]::Max($colW1, $texts[$i].Width) }
    }
    $cols = 2
    $x1 = 2.0 + $ringW + $colW0 + 6.0
    if ($x1 + $ringW + $colW1 -gt $MaxWidth) { $cols = 1 }
    for ($i = 0; $i -lt $texts.Count; $i++) {
        $col = $i % $cols; $row = [math]::Floor($i / $cols)
        $x0 = 2.0; if ($col -eq 1) { $x0 = $x1 }
        $y0 = $y + $row * $lineH
        $sd = $texts[$i].Def
        $items.Add([pscustomobject]@{ Kind = 'Ring'; X = $x0; Y = ($y0 + $ringTop); Fill = $T.White; Line = (Get-XRayMapStatusColor $sd.Key $T); Dash = [bool]$sd.Dash; Name = ('Legend ' + $sd.Key) })
        $items.Add((New-XRayMapLegendText ($x0 + $ringW) $y0 $texts[$i].Text 7.5 $false $texts[$i].Color ('Legend text ' + $sd.Key) $MaxWidth))
    }
    $y += [math]::Ceiling($texts.Count / $cols) * $lineH

    # 灰色の円 (推論ノード) は状態とは別の行
    $items.Add([pscustomobject]@{ Kind = 'Ring'; X = 2.0; Y = ($y + $ringTop); Fill = $T.MapInferred; Line = $T.MapOk; Dash = $false; Name = 'Legend inferred' })
    $tb = New-XRayMapLegendText (2.0 + $ringW) $y '灰色の円: 呼び出し先側の記録なし (推論ノード)' 7.5 $false $T.Sub 'Legend inferred text' $MaxWidth
    $items.Add($tb)
    $y += $lineH + $tb.Extra
    $how = '円の中: 平均所要と回数'
    if ($Layout.Style -eq 'Compact') { $how = '名前の下: 種類 · 回数 · 平均所要' }
    foreach ($note in @($how, '矢印の数字: 呼び出し側で測った値 (円と同じなら省略)')) {
        $tb = New-XRayMapLegendText 2.0 $y $note 7.0 $false $T.Sub 'Legend note' $MaxWidth
        $items.Add($tb)
        $y += $tb.Height + 3.0
    }
    $counts = New-XRayMapLegendText 2.0 ($y + 2) ('ノード {0} / 呼び出し {1} 回' -f $Services, $Calls) 7.5 $true $T.Ink 'Legend counts' $MaxWidth 14.0
    $items.Add($counts)
    $height = $counts.Y + $counts.Height + 4.0
    $width = 0.0
    foreach ($it in $items) {
        $right = $it.X + 10.0
        if ($it.Kind -eq 'Text') { $right = $it.X + $it.Width }
        if ($right -gt $width) { $width = $right }
    }
    return [pscustomobject]@{ Width = [math]::Ceiling($width); Height = [math]::Ceiling($height); Items = $items }
}

function Add-XRayTraceMapLegend {
    # 凡例を図形で描く。Target: シートまたはグループ (左上が 0,0)。Legend: Get-XRayTraceMapLegendLayout の戻り値
    param($Target, $Legend, $Theme)
    $font = $Theme.Font
    foreach ($it in $Legend.Items) {
        if ($it.Kind -eq 'Ring') {
            Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width 10 -Height 10 -Geometry 'ellipse' -FillColor $it.Fill -LineColor $it.Line -LineWidth 2.0 -LineDash:$it.Dash -Name $it.Name
            continue
        }
        $paras = [System.Collections.Generic.List[object]]::new()
        foreach ($ln in $it.Lines) { $paras.Add(@{ Text = $ln; Size = $it.Size; Bold = $it.Bold; Color = $it.Color }) }
        Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'rect' -HAlign 'l' -VAnchor 't' -Paragraphs $paras.ToArray() -FontName $font -Name $it.Name
    }
}
