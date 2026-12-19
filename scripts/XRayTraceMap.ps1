# XRayTraceMap.ps1 - X-Ray コンソールの「トレースマップ」(サービス間の呼び出し図) を Raw data から組み立てる
# XRayTraceWorkbook.ps1 から dot-source される。図の組み立て (グラフ・配置) は Excel に依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# コンソールのトレースマップと同じ考え方で図にする。
#  - ノード: セグメント (サービス) を「名前 + 種類 (origin)」でまとめたもの。入口の前に Client を置く。
#  - 下流のセグメントが記録されていない呼び出し (namespace が aws / remote のサブセグメント、SQL・DB クエリ) は、
#    コンソールの推論ノードと同じく呼び出し先を 1 つのノードにする (例: DynamoDB、orderdb@host、payment-api)。
#  - エッジ: 呼び出し元 → 呼び出し先。回数と平均所要を添える。
#  - DB のプール借り受け・物理接続、ローカルのサブセグメントはコンソールと同じく図に含めない (タイムラインで確認する)。
#  - 円の枠の色 = 状態 (OK / Error / Throttle / Fault)。円の中 = 平均所要、回数。

$script:XRayMapStatusRank = @{ 'OK' = 0; 'Pending' = 1; 'Error' = 2; 'Throttle' = 3; 'Fault' = 4 }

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

function Test-XRayMapCall {
    # 下流への呼び出しを表すサブセグメントか (コンソールが推論ノードを作る対象)
    param($Node)
    if ($Node.Kind -ne 'Subsegment') { return $false }
    $ns = [string]$Node.Doc['namespace']
    if ($ns -eq 'aws' -or $ns -eq 'remote') { return $true }
    if ($Node.Category -eq 'DbQuery') { return $true }
    if ($Node.Doc['sql'] -is [System.Collections.IDictionary]) { return $true }
    return $false
}

function Get-XRayMapInferredType {
    # 推論ノードの種類 (コンソールの表記に合わせる)
    param($Node)
    $ns = [string]$Node.Doc['namespace']
    $name = [string]$Node.Name
    if ($ns -eq 'aws') {
        switch -regex ($name) {
            '^(?i)dynamodb$' { return 'AWS::DynamoDB::Table' }
            '^(?i)sqs$' { return 'AWS::SQS::Queue' }
            '^(?i)sns$' { return 'AWS::SNS::Topic' }
            '^(?i)s3$' { return 'AWS::S3::Bucket' }
            '^(?i)lambda$' { return 'AWS::Lambda' }
            '^(?i)kinesis$' { return 'AWS::Kinesis::Stream' }
            '^(?i)(?:sfn|stepfunctions|states)$' { return 'AWS::StepFunctions::StateMachine' }
            '^(?i)(?:eventbridge|events)$' { return 'AWS::Events' }
        }
        if ($name -match '^[A-Za-z0-9]+$') { return 'AWS::' + $name }
        return 'AWS'
    }
    if ($Node.Doc['sql'] -is [System.Collections.IDictionary] -or $Node.Category -eq 'DbQuery') { return 'Database::SQL' }
    return 'remote'
}

function New-XRayTraceMapGraph {
    # 戻り値: @{ Nodes; Edges }。Nodes[0] は Client (入口が無いトレースでは呼び出しの無い Client を含めない)。
    param($Model)
    $flat = $Model.Nodes.ToArray()
    $n = $flat.Count
    $maxOrder = 0
    foreach ($x in $flat) { if ($x.Order -gt $maxOrder) { $maxOrder = $x.Order } }
    $size = [math]::Max($maxOrder + 1, $n)
    $owner = [object[]]::new($size)          # Order → 所属するセグメント (孤立したサブセグメントの木はその根)
    $underCall = [bool[]]::new($size)        # 祖先 (同じセグメント内) に下流呼び出しがある
    $isCall = [bool[]]::new($size)
    $hasSegChild = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($x in $flat) {
        if ($x.Kind -eq 'Segment' -and $null -ne $x.Parent) { [void]$hasSegChild.Add([string]$x.Parent.Id) }
    }
    # フラットな一覧は親が子より先に並ぶ (前順)。念のため未計算の親は遡って求める。
    $resolveOwner = {
        param($node)
        $cur = $node
        while ($cur.Kind -ne 'Segment' -and $null -ne $cur.Parent) { $cur = $cur.Parent }
        return $cur
    }
    foreach ($x in $flat) {
        $isCall[$x.Order] = Test-XRayMapCall $x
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
    $addEdge = {
        param($from, $to, [string]$status, $ms)
        $key = '{0}>{1}' -f $from.Index, $to.Index
        $e = $edgeByKey[$key]
        if ($null -eq $e) {
            $e = [pscustomobject]@{ From = $from.Index; To = $to.Index; Count = 0; TotalMs = 0.0; TimedCount = 0; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'; Back = $false }
            $edges.Add($e); $edgeByKey[$key] = $e
        }
        & $addStat $e $status $ms
    }

    $client = $null
    $hasEntry = $false
    foreach ($r in $Model.Roots) { if ($r.Kind -eq 'Segment' -and -not $r.ParentId) { $hasEntry = $true; break } }
    if ($hasEntry) { $client = & $newNode 'C|Client' 'Client' '' 'Client' -1 }

    # セグメント (サービス) のノード。出現順 (タイムラインと同じ親子順) に作る。
    $svcOf = [object[]]::new($size)
    foreach ($x in $flat) {
        if ($owner[$x.Order] -ne $x) { continue }
        $type = [string]$x.Origin
        if ($x.Kind -ne 'Segment' -and [string]$x.Doc['namespace']) { $type = [string]$x.Doc['namespace'] }
        $kind = 'Service'
        if ($x.Doc['inferred'] -is [bool] -and $x.Doc['inferred']) { $kind = 'Inferred' }
        $g = & $newNode ('S|' + $x.Name + '|' + $type) ([string]$x.Name) $type $kind $x.Order
        & $addStat $g $x.Status (Get-XRayMapNodeDuration $x)
        $svcOf[$x.Order] = $g
    }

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
        if ($hasSegChild.Contains([string]$x.Id)) { continue }
        $src = $svcOf[$owner[$x.Order].Order]
        if ($null -eq $src) { continue }
        $type = Get-XRayMapInferredType $x
        $g = & $newNode ('I|' + $x.Name + '|' + $type) ([string]$x.Name) $type 'Inferred' $x.Order
        $ms = Get-XRayMapNodeDuration $x
        & $addStat $g $x.Status $ms
        & $addEdge $src $g $x.Status $ms
    }
    return [pscustomobject]@{ Nodes = $nodes; Edges = $edges }
}

function Set-XRayTraceMapLayers {
    # 左から右へ層 (Layer) を割り当て、層の中の並び (Position) を決める。循環するエッジは Back = $true にして層の計算から外す。
    param($Graph)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    if ($cnt -eq 0) { return }
    $out = [object[]]::new($cnt); $inDeg = [int[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[object]]::new() }
    foreach ($e in $edges) { $out[$e.From].Add($e); $inDeg[$e.To]++ }
    # 深さ優先で戻りエッジを見つける (0=未訪問, 1=訪問中, 2=完了)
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
    # 層ごとに並べる: 先頭の層は出現順、以降は呼び出し元の位置の平均 (重心) 順で交差を減らす
    $maxLayer = 0
    foreach ($g in $nodes) { if ($g.Layer -gt $maxLayer) { $maxLayer = $g.Layer } }
    $layers = [object[]]::new($maxLayer + 1)
    for ($l = 0; $l -le $maxLayer; $l++) { $layers[$l] = [System.Collections.Generic.List[object]]::new() }
    foreach ($g in $nodes) { $layers[$g.Layer].Add($g) }
    $preds = [object[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $preds[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($e in $edges) { if (-not $e.Back) { $preds[$e.To].Add($e.From) } }
    for ($l = 0; $l -le $maxLayer; $l++) {
        $items = $layers[$l].ToArray()
        $keys = [object[]]::new($items.Count)
        for ($i = 0; $i -lt $items.Count; $i++) {
            $bary = [double]$items[$i].FirstOrder
            $pl = $preds[$items[$i].Index]
            if ($l -gt 0 -and $pl.Count -gt 0) {
                $sum = 0.0
                foreach ($p in $pl) { $sum += $nodes[$p].Position }
                $bary = $sum / $pl.Count
            }
            $keys[$i] = [System.Tuple[double, int]]::new($bary, [int]$items[$i].FirstOrder)
        }
        if ($items.Count -gt 1) { [Array]::Sort($keys, $items) }
        for ($i = 0; $i -lt $items.Count; $i++) { $items[$i].Position = $i }
        $layers[$l] = [System.Collections.Generic.List[object]]::new([object[]]$items)
    }
    return , $layers
}

function Compress-XRayTraceMapLayers {
    # 1 層のノードが MaxPerLayer を超えるときは、先頭 (MaxPerLayer - 1) 個を残し、残りを「他 N ノード」1 つにまとめる。
    # 呼び出し先が数百あるトレースでも図が横に伸び続けず、固定表示と保存が重くならない (全ノードはタイムラインにある)。
    param($Graph, $Layers, [int]$MaxPerLayer)
    $nodes = $Graph.Nodes
    $mapTo = [int[]]::new($nodes.Count)
    for ($i = 0; $i -lt $nodes.Count; $i++) { $mapTo[$i] = $i }
    $newNodes = [System.Collections.Generic.List[object]]::new()
    $newLayers = [System.Collections.Generic.List[object]]::new()
    $merged = $false
    foreach ($ly in $Layers) {
        $keep = [System.Collections.Generic.List[object]]::new()
        $more = $null
        for ($i = 0; $i -lt $ly.Count; $i++) {
            $g = $ly[$i]
            if ($ly.Count -le $MaxPerLayer -or $i -lt $MaxPerLayer - 1) {
                $mapTo[$g.Index] = $newNodes.Count
                $g.Index = $newNodes.Count
                $newNodes.Add($g); $keep.Add($g)
                continue
            }
            $merged = $true
            if ($null -eq $more) {
                $more = [pscustomobject]@{
                    Index = $newNodes.Count; Key = 'M|' + $g.Layer; Name = ''; Type = 'タイムラインを参照'; Kind = 'More'; FirstOrder = $g.FirstOrder
                    Count = 0; TotalMs = 0.0; TimedCount = 0; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'
                    Layer = $g.Layer; Position = $keep.Count; X = 0.0; Y = 0.0; Members = 0
                }
                $newNodes.Add($more); $keep.Add($more)
            }
            $mapTo[$g.Index] = $more.Index
            $more.Members++
            $more.Count += $g.Count; $more.TotalMs += $g.TotalMs; $more.TimedCount += $g.TimedCount
            $more.Faults += $g.Faults; $more.Errors += $g.Errors; $more.Throttles += $g.Throttles; $more.Pendings += $g.Pendings
            $more.Status = Get-XRayMapWorseStatus $more.Status $g.Status
        }
        if ($null -ne $more) { $more.Name = '他 {0} ノード' -f $more.Members }
        $newLayers.Add($keep)
    }
    if (-not $merged) { return [pscustomobject]@{ Nodes = $nodes; Edges = $Graph.Edges; Layers = $Layers } }
    $edges = [System.Collections.Generic.List[object]]::new()
    $byKey = @{}
    foreach ($e in $Graph.Edges) {
        $f = $mapTo[$e.From]; $t = $mapTo[$e.To]
        if ($f -eq $t) { continue }
        $key = '{0}>{1}' -f $f, $t
        $ne = $byKey[$key]
        if ($null -eq $ne) {
            $ne = [pscustomobject]@{ From = $f; To = $t; Count = 0; TotalMs = 0.0; TimedCount = 0; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'; Back = $e.Back }
            $edges.Add($ne); $byKey[$key] = $ne
        }
        $ne.Count += $e.Count; $ne.TotalMs += $e.TotalMs; $ne.TimedCount += $e.TimedCount
        $ne.Faults += $e.Faults; $ne.Errors += $e.Errors; $ne.Throttles += $e.Throttles; $ne.Pendings += $e.Pendings
        $ne.Status = Get-XRayMapWorseStatus $ne.Status $e.Status
    }
    return [pscustomobject]@{ Nodes = $newNodes; Edges = $edges; Layers = $newLayers.ToArray() }
}

function Get-XRayTraceMapLayout {
    # 図の配置 (ピクセル。図の左上が 0,0)。コンソールと同じく左から右へ呼び出しの順に並べ、名前は円の下に書く。
    # 1 層のノードが 3 つまでなら大きな円。4 つ以上なら小さな円にして縦に MaxRows 個まで並べ、超える分は列を分ける
    # (固定表示する図の高さを抑え、下の詳細をスクロールして読める範囲を残すため)。
    param($Graph, [int]$MaxRows = 4, [int]$MaxPerLayer = 24)
    if ($MaxRows -lt 1) { $MaxRows = 1 }
    if ($MaxPerLayer -lt 2) { $MaxPerLayer = 2 }
    $layers = Set-XRayTraceMapLayers $Graph
    if ($null -eq $layers) { $layers = @() }
    $Graph = Compress-XRayTraceMapLayers $Graph $layers $MaxPerLayer
    $layers = $Graph.Layers
    $maxCount = 0
    foreach ($ly in $layers) { if ($ly.Count -gt $maxCount) { $maxCount = $ly.Count } }
    if ($maxCount -le 3) {
        $style = 'Large'; $d = 50.0; $slotH = 86.0; $colW = 196.0; $subColW = 176.0; $labelW = 176.0; $perColMax = 3
    } else {
        $style = 'Compact'; $d = 30.0; $slotH = 58.0; $colW = 186.0; $subColW = 156.0; $labelW = 152.0; $perColMax = $MaxRows
    }
    $rows = [math]::Max(1, [math]::Min($maxCount, $perColMax))
    $padTop = 8.0; $padLeft = 8.0
    $height = $padTop * 2 + $rows * $slotH
    $x = $padLeft
    $right = $padLeft
    foreach ($ly in $layers) {
        $count = $ly.Count
        if ($count -eq 0) { continue }
        $perCol = [math]::Min($count, $perColMax)
        $subCols = [int][math]::Ceiling($count / [double]$perCol)
        for ($i = 0; $i -lt $count; $i++) {
            $sc = [int][math]::Floor($i / [double]$perCol)
            $inCol = $i - $sc * $perCol
            $colCount = [math]::Min($perCol, $count - $sc * $perCol)
            $top = $padTop + ($rows - $colCount) * $slotH / 2.0
            $g = $ly[$i]
            $g.X = $x + $labelW / 2.0 + $sc * $subColW
            $g.Y = $top + $inCol * $slotH + $d / 2.0 + 2.0
            if ($g.X + $labelW / 2.0 -gt $right) { $right = $g.X + $labelW / 2.0 }
        }
        $x += $colW + ($subCols - 1) * $subColW
    }
    $width = [math]::Max(200.0, $right + $padLeft)
    return [pscustomobject]@{
        Graph = $Graph; Layers = $layers; Style = $style; Width = $width; Height = $height
        Diameter = $d; SlotHeight = $slotH; LabelWidth = $labelW
    }
}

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
    # 異常の内訳 (例: "Fault 1 / 3")。すべて OK なら空
    param($Item)
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($Item.Faults -gt 0) { $parts.Add(('Fault {0}' -f $Item.Faults)) }
    if ($Item.Throttles -gt 0) { $parts.Add(('Throttle {0}' -f $Item.Throttles)) }
    if ($Item.Errors -gt 0) { $parts.Add(('Error {0}' -f $Item.Errors)) }
    if ($Item.Pendings -gt 0) { $parts.Add(('処理中 {0}' -f $Item.Pendings)) }
    if ($parts.Count -eq 0) { return '' }
    $text = $parts -join ' · '
    if ($Item.Count -gt 1) { $text += (' / {0}' -f $Item.Count) }
    return $text
}

function Get-XRayMapShortText {
    # 図のラベル用に長い名前を省略する (末尾 … 。全文は図形の代替テキストとタイムラインにある)
    param([string]$Text, [double]$MaxWidth)
    $s = [string](ConvertTo-CellText $Text -SingleLine)
    if ((Get-XRayTextWidth $s) -le $MaxWidth) { return $s }
    $sb = [System.Text.StringBuilder]::new()
    $w = 0.0
    foreach ($ch in $s.ToCharArray()) {
        $cw = 1.0; if ([int]$ch -gt 0x7F) { $cw = 2.0 }
        if ($w + $cw -gt $MaxWidth - 1) { break }
        [void]$sb.Append($ch); $w += $cw
    }
    return $sb.ToString() + [string][char]0x2026
}

function Get-XRayMapStatusColor {
    param([string]$Status, $Theme)
    if ($Theme.StatusFill.ContainsKey($Status) -and $Status -ne 'Pending') { return $Theme.StatusFill[$Status] }
    if ($Status -eq 'Pending') { return $Theme.Faint }
    return $Theme.MapOk
}

function Get-XRayMapClientDiameter {
    param([double]$Diameter)
    return [math]::Max($Diameter * 0.8, 30.0)
}

function Add-XRayTraceMapShapes {
    # 配置済みの図をシートの図形として描く。OriginX / OriginY: 図の左上のシート上の位置 (ピクセル)
    param($Ws, $Layout, [double]$OriginX, [double]$OriginY, $Theme)
    $T = $Theme
    $font = $T.Font
    $nodes = $Layout.Graph.Nodes
    $d = $Layout.Diameter
    $r = $d / 2.0
    $large = $Layout.Style -eq 'Large'
    $edgeColor = ConvertTo-ExcelColor 140 140 140
    # エッジ (先に描いて円の下に置く)。逆向きのエッジもあるときは、重ならないよう左右にずらす。
    $pairs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($e in $Layout.Graph.Edges) { [void]$pairs.Add(('{0}>{1}' -f $e.From, $e.To)) }
    $labelShapes = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $Layout.Graph.Edges) {
        $a = $nodes[$e.From]; $b = $nodes[$e.To]
        $dx = $b.X - $a.X; $dy = $b.Y - $a.Y
        $len = [math]::Sqrt($dx * $dx + $dy * $dy)
        if ($len -le $d + 4) { continue }
        $ra = $r; if ($a.Kind -eq 'Client') { $ra = (Get-XRayMapClientDiameter $d) / 2.0 }
        if ($dx -gt $d + 12) {
            # 左から右への呼び出し: コンソールと同じく円の右端から次の円の左端へ (円の下の名前に線が掛からない)
            $x1 = $OriginX + $a.X + $ra + 2; $y1 = $OriginY + $a.Y
            $x2 = $OriginX + $b.X - $r - 3; $y2 = $OriginY + $b.Y
        } else {
            # 戻り・縦方向の呼び出し: 中心どうしを結ぶ線を円の縁で止める
            $ux = $dx / $len; $uy = $dy / $len
            $x1 = $OriginX + $a.X + $ux * ($ra + 2); $y1 = $OriginY + $a.Y + $uy * ($ra + 2)
            $x2 = $OriginX + $b.X - $ux * ($r + 3); $y2 = $OriginY + $b.Y - $uy * ($r + 3)
        }
        if ($pairs.Contains(('{0}>{1}' -f $e.To, $e.From))) {
            # 進行方向の右側へ 5 px ずらす (往復の 2 本が並ぶ)
            $lx = $x2 - $x1; $ly = $y2 - $y1
            $ll = [math]::Sqrt($lx * $lx + $ly * $ly)
            if ($ll -gt 0) {
                $ox = -$ly / $ll * 5.0; $oy = $lx / $ll * 5.0
                $x1 += $ox; $x2 += $ox; $y1 += $oy; $y2 += $oy
            }
        }
        $color = $edgeColor
        if ($e.Status -ne 'OK' -and $e.Status -ne 'Pending') { $color = Get-XRayMapStatusColor $e.Status $T }
        $desc = '{0} → {1}' -f $a.Name, $b.Name
        Add-XlsxConnector -Sheet $Ws -X1 $x1 -Y1 $y1 -X2 $x2 -Y2 $y2 -LineColor $color -LineWidth 1.25 -Name ('Edge {0}-{1}' -f $e.From, $e.To) -Description $desc
        $avg = Get-XRayMapAverage $e
        if ($null -eq $avg -and $e.Count -le 1) { continue }
        $label = Format-XRayMapMs $avg
        if ($e.Count -gt 1) { $label = '{0} 回 · 平均 {1}' -f $e.Count, $label }
        $lw = [math]::Ceiling((Get-XRayTextWidth $label) * 5.4 + 10)
        # 大きな円では線の中央、小さな円 (多くの先へ分かれる図) では呼び出し先の手前に置き、ラベルどうしが重ならないようにする
        $sx = $x2 - $x1; $sy = $y2 - $y1
        $sl = [math]::Sqrt($sx * $sx + $sy * $sy)
        $back = $sl * 0.6
        if (-not $large) { $back = [math]::Min($sl * 0.5, 22.0 + $lw / 2.0) }
        $mx = $x2 - $sx / $sl * $back; $my = $y2 - $sy / $sl * $back
        # 線の上側 (進行方向の左) へ少し離し、線と矢印を隠さない
        $mx += $sy / $sl * 8.0; $my += -$sx / $sl * 8.0
        $labelShapes.Add(@(($mx - $lw / 2.0), ($my - 7.0), $lw, 14.0, $label, $color, $desc))
    }
    foreach ($ls in $labelShapes) {
        Add-XlsxShape -Sheet $Ws -X $ls[0] -Y $ls[1] -Width $ls[2] -Height $ls[3] -Geometry 'rect' -FillColor $T.White -Paragraphs @(
            @{ Text = $ls[4]; Size = 7.5; Color = $ls[5] }
        ) -FontName $font -Name 'Edge label' -Description $ls[6]
    }
    # ノード
    foreach ($g in $nodes) {
        $cx = $OriginX + $g.X; $cy = $OriginY + $g.Y
        $ring = Get-XRayMapStatusColor $g.Status $T
        $dash = $g.Status -eq 'Pending'
        $avg = Get-XRayMapAverage $g
        $statusText = Get-XRayMapStatusText $g
        $desc = $g.Name
        if ($g.Type) { $desc = '{0} ({1})' -f $g.Name, $g.Type }
        if ($g.Kind -eq 'Client') {
            $cd = Get-XRayMapClientDiameter $d
            Add-XlsxShape -Sheet $Ws -X ($cx - $cd / 2.0) -Y ($cy - $cd / 2.0) -Width $cd -Height $cd -Geometry 'ellipse' -FillColor $T.LabelFill -LineColor $T.Faint -LineWidth 1.5 -Paragraphs @(
                @{ Text = 'Client'; Size = $(if ($large) { 8 } else { 6.5 }); Color = $T.Sub; Bold = $true }
            ) -FontName $font -Name 'Node Client' -Description 'Client (トレースの入口への呼び出し元)'
            continue
        }
        $paras = [System.Collections.Generic.List[object]]::new()
        if ($large) {
            $paras.Add(@{ Text = (Format-XRayMapMs $avg); Size = 8; Bold = $true; Color = $T.Ink })
            $paras.Add(@{ Text = ('{0} 回' -f $g.Count); Size = 7; Color = $T.Sub })
        } else {
            $paras.Add(@{ Text = (Format-XRayMapMs $avg).Replace(' ', ''); Size = 6.5; Bold = $true; Color = $T.Ink })
        }
        $fill = $T.White
        if ($g.Kind -eq 'Inferred' -or $g.Kind -eq 'More') { $fill = $T.MapInferred }
        Add-XlsxShape -Sheet $Ws -X ($cx - $r) -Y ($cy - $r) -Width $d -Height $d -Geometry 'ellipse' -FillColor $fill -LineColor $ring -LineWidth $(if ($large) { 3.5 } else { 2.75 }) -LineDash:$dash -Paragraphs $paras.ToArray() -FontName $font -Name ('Node {0}' -f $g.Index) -Description $desc
        # 名前と種類
        $typeLine = [string]$g.Type
        if (-not $large) {
            $typeLine = ('{0} · {1} 回' -f $typeLine, $g.Count).TrimStart(' ', [char]0x00B7)
        }
        if ($statusText) { $typeLine = ('{0} · {1}' -f $typeLine, $statusText).TrimStart(' ', [char]0x00B7) }
        $lw = $Layout.LabelWidth
        $nameMax = $lw / 6.2
        $lp = [System.Collections.Generic.List[object]]::new()
        $lp.Add(@{ Text = (Get-XRayMapShortText $g.Name $nameMax); Size = $(if ($large) { 8.5 } else { 7.5 }); Bold = $true; Color = $T.Ink })
        if ($typeLine) {
            $typeColor = $T.Sub
            if ($statusText) { $typeColor = $ring }
            $lp.Add(@{ Text = (Get-XRayMapShortText $typeLine ($lw / 5.0)); Size = 6.5; Color = $typeColor })
        }
        # 名前の枠は文字の幅に合わせて白で塗る (下を通る線より名前を読みやすくする。コンソールと同じ見え方)
        $textW = 0.0
        foreach ($p in $lp) {
            $w = (Get-XRayTextWidth ([string]$p.Text)) * [double]$p.Size * 0.62
            if ($w -gt $textW) { $textW = $w }
        }
        $bw = [math]::Min($lw, [math]::Ceiling($textW) + 6)
        $bh = 13.0 * $lp.Count + 1
        Add-XlsxShape -Sheet $Ws -X ($cx - $bw / 2.0) -Y ($cy + $r + 1) -Width $bw -Height $bh -Geometry 'rect' -FillColor $T.White -Paragraphs $lp.ToArray() -HAlign 'ctr' -VAnchor 't' -FontName $font -Name ('Label {0}' -f $g.Index) -Description $desc
    }
}
