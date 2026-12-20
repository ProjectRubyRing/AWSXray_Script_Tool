# XRayTraceWorkbook.ps1 - Raw data JSON の解析結果を OpenXML (.xlsx) として書き出す
# ConvertTo-XRayExcel.ps1 から dot-source される。XRayXlsx.ps1 を用いて直接 .xlsx を生成する (Excel COM 不要)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 書式の方針
#  - モノトーン基調 (黒・グレー・白)。色は「分類」と「異常ステータス」だけに使う。
#  - 範囲単位の書式と条件付き書式で色を付ける。

. (Join-Path $PSScriptRoot 'XRayTraceMap.ps1')

# 列の配置 (トレースシート)
$script:ColNo = 1; $script:ColName = 2; $script:ColCat = 3; $script:ColStatus = 4; $script:ColHttp = 5
$script:ColStart = 6; $script:ColDur = 7; $script:ColSelf = 8; $script:ColTimeline = 9
# トレースマップを固定表示する高さの上限 (ピクセル。倍率 100%)。これより高い図は固定しない
$script:XRayMapMaxFrozenPx = 400.0
# 詳細属性の長いキーを折り返すときの行数の上限と、折り返した 1 行の高さ (ポイント。Meiryo UI 10 pt)
$script:XRayDetailKeyMaxLines = 6
$script:XRayWrapLinePt = 14.4

function Get-OverallStatus {
    # トレース全体の状態: Fault > Throttle > Error > Pending > OK の順で最も重いもの (ノードを 1 回だけ走査する)
    param($Nodes)
    $hasThrottle = $false; $hasError = $false; $hasPending = $false
    foreach ($n in $Nodes) {
        $s = $n.Status
        if ($s -eq 'Fault') { return 'Fault' }
        if ($s -eq 'Throttle') { $hasThrottle = $true } elseif ($s -eq 'Error') { $hasError = $true } elseif ($s -eq 'Pending') { $hasPending = $true }
    }
    if ($hasThrottle) { return 'Throttle' }
    if ($hasError) { return 'Error' }
    if ($hasPending) { return 'Pending' }
    return 'OK'
}

function Set-XRayHairlines {
    # 範囲 (R1..R2, C1..C2) の行間に淡い横罫線、下端に濃い罫線を引く
    param($Ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2, $Theme, [switch]$NoBottom)
    if ($R2 -gt $R1) {
        Set-XlsxBorder -Sheet $Ws -R1 $R1 -C1 $C1 -R2 $R2 -C2 $C2 -EdgeMask 16 -Style 'hair' -Color $Theme.Hair
    }
    if (-not $NoBottom) {
        Set-XlsxBorder -Sheet $Ws -R1 $R1 -C1 $C1 -R2 $R2 -C2 $C2 -EdgeMask 8 -Style 'thin' -Color $Theme.Rule
    }
}

function Set-XRayHeaderRow {
    param($Ws, [int]$Row, [int]$C1, [int]$C2, $Theme)
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $C1 -R2 $Row -C2 $C2 -FillColor $Theme.HeaderFill -FontColor $Theme.White -Bold $true -VAlign 'center'
}

function Set-XRayNumericHeader {
    # 数値列の見出しを右寄せにして、値 (右に半角 1 つ分の余白: 書式 _)) と右端をそろえる
    param($Ws, [int]$Row, [int]$C1, [int]$C2)
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $C1 -R2 $Row -C2 $C2 -HAlign 'right' -Indent 1
}

function Write-XRaySectionTitle {
    # 見出し: 太字の黒文字 + 下に細い黒罫線 (塗りなし)
    param($Ws, [int]$Row, [string]$Text, [string]$Note, [int]$LastCol, $Theme)
    Set-XlsxCell -Sheet $Ws -Row $Row -Col 1 -Value $Text -AsText
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 1 -R2 $Row -C2 1 -Bold $true -FontSize 12
    if ($Note) {
        Set-XlsxCell -Sheet $Ws -Row $Row -Col $script:ColTimeline -Value $Note -AsText
        Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColTimeline -R2 $Row -C2 $script:ColTimeline -FontColor $Theme.Sub -FontSize 9
    }
    Set-XlsxBorder -Sheet $Ws -R1 $Row -C1 1 -R2 $Row -C2 $LastCol -EdgeMask 8 -Style 'thin' -Color $Theme.Ink
    Set-XlsxRowHeight -Sheet $Ws -Row $Row -Height 22
}

function Get-XRayCategoryRules {
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($d in (Get-XRayCategoryDefs)) {
        $fill = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        $font = $Theme.White
        if ($d.Key -eq 'Remote') { $font = $Theme.Ink }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $d.Label; Fill = $fill; FontColor = $font; Bold = $true })
    }
    return , $rules
}

function Get-XRayStatusRules {
    # 詳細シートと Index の状態の列の条件付き書式 (状態の定義 XRayStatusDefs から作る)。
    # 塗りのある状態 (Error・Throttle・Fault・Pending) は塗り + 白の太字、塗りのない OK は薄い文字
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) {
        if ($null -eq $sd.Rgb) { continue }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $sd.Key; Fill = $Theme.StatusFill[$sd.Key]; FontColor = $Theme.White; Bold = $true })
    }
    foreach ($sd in (Get-XRayStatusDefs)) {
        if ($null -ne $sd.Rgb) { continue }
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $sd.Key; Fill = $null; FontColor = $Theme.Faint; Bold = $false })
    }
    return , $rules
}

function Get-XRayBarRules {
    param($Theme)
    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($d in (Get-XRayCategoryDefs)) {
        $col = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        $rules.Add([pscustomobject]@{ Operator = 3; Value = $d.Code; Fill = $col; FontColor = $col; Bold = $false })
    }
    $rules.Add([pscustomobject]@{ Operator = 3; Value = $script:XRayInProgressCode; Fill = $Theme.InProgress; FontColor = $Theme.InProgress; Bold = $false })
    return , $rules
}

function Get-XRayTimelineRow {
    # タイムライン 1 行分の値 (左表 + バー + 右表)
    # 性能: ノードごとに呼ぶため、ConvertTo-CellText / Get-XRayBucketRange / Get-XRayCategoryDef を呼ばずに同じ処理をここで行う
    param($Node, $Model, [int]$Buckets)
    $total = [double]$Model.TotalMs
    $def = $script:XRayCategoryByKey[$Node.Category]
    $t0 = $Model.TraceStart
    $rx = $script:XRayAnyCtrlRegex
    $vals = [object[]]::new(8 + $Buckets + 6)
    $startMs = $null
    # バーの位置は表示用の丸め前の区間で決める。
    if ($null -ne $t0 -and $null -ne $Node.Start) { $startMs = ($Node.Start - $t0) * 1000.0 }
    $name = [string]$Node.Name
    if ($Node.Depth -gt 0) { $name = ('  ' * ($Node.Depth - 1)) + '└ ' + $name }
    if ($name.Length -gt 32000 -or $rx.IsMatch($name)) { $name = ConvertTo-CellText $name -SingleLine }
    $vals[0] = $Node.Row
    $vals[1] = $name
    $vals[2] = $def.Label
    $vals[3] = $Node.Status
    if ($null -ne $Node.HttpStatus) { $vals[4] = [string]$Node.HttpStatus }
    if ($null -ne $startMs) { $vals[5] = [math]::Round($startMs, 3) }
    if ($null -ne $Node.DurationMs) { $vals[6] = [math]::Round($Node.DurationMs, 3) }
    if ($null -ne $Node.SelfMs) { $vals[7] = [math]::Round($Node.SelfMs, 3) }

    if ($null -ne $startMs -and ($null -eq $Node.End -or $null -ne $Node.DurationMs)) {
        $code = $def.Code
        if ($total -gt 0) {
            # 処理中 (end_time なし) はトレース終端まで
            $endMs = $total
            if ($null -ne $Node.DurationMs) { $endMs = ($Node.End - $t0) * 1000.0 }
            # Get-XRayBucketRange と同じ計算
            $lastBucket = $Buckets - 1
            $b0 = [int][math]::Floor($startMs / $total * $Buckets + 1e-9)
            $b1 = [int][math]::Ceiling($endMs / $total * $Buckets - 1e-9) - 1
            if ($b0 -lt 0) { $b0 = 0 }
            if ($b0 -gt $lastBucket) { $b0 = $lastBucket }
            if ($b1 -lt $b0) { $b1 = $b0 }
            if ($b1 -gt $lastBucket) { $b1 = $lastBucket }
            if ($null -ne $Node.DurationMs) {
                for ($b = $b0; $b -le $b1; $b++) { $vals[8 + $b] = $code }
            } else {
                # 処理中: 開始列は分類色、以降トレース終端まで薄色
                $vals[8 + $b0] = $code
                for ($b = $b0 + 1; $b -le $b1; $b++) { $vals[8 + $b] = $script:XRayInProgressCode }
            }
        } else {
            $vals[8] = $code
        }
    }
    $tail = 8 + $Buckets
    $texts = @($Node.Note, $Node.Origin, $Node.Method, $Node.Resource, $Node.Id, $Node.ParentId)
    for ($k = 0; $k -lt 6; $k++) {
        $s = [string]$texts[$k]
        if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
        $vals[$tail + $k] = $s
    }
    return , $vals
}

function Get-XRayTimelineHeader {
    param([double]$TotalMs, [int]$Buckets, [string]$NameTitle = '名前 (親子関係を └ で表示)')
    $line = [System.Collections.Generic.List[object]]::new()
    foreach ($h in @('No', $NameTitle, '分類', '状態', 'HTTP', '開始[ms]', '所要[ms]', '自己[ms]')) { $line.Add($h) }
    $step = 5; if ($Buckets -gt 60) { $step = 10 }
    for ($b = 0; $b -lt $Buckets; $b++) {
        # 所要が 0 のときは先頭のみ 0ms を表示し、同じ目盛りを繰り返さない。右端 3 列未満は隣の「注記」と衝突しないよう省略。
        if ($TotalMs -le 0) {
            if ($b -eq 0) { $line.Add('0ms') } else { $line.Add($null) }
        } elseif ($b % $step -eq 0 -and ($Buckets - $b) -ge 3) {
            $line.Add((Format-XRayMs ($TotalMs * $b / $Buckets)))
        } else {
            $line.Add($null)
        }
    }
    foreach ($h in @('注記', 'Origin / Namespace', 'Method', 'URL / SQL / 操作', 'ID', '親ID')) { $line.Add($h) }
    return , $line.ToArray()
}

function Write-XRayTimelineTable {
    # ヘッダ + 行 を書き、書式を整える。戻り値: @{ First; Last } (データ行の範囲)
    param($Ws, [int]$Row, $Rows, $Model, [int]$Buckets, $Theme, [string]$NameTitle, [switch]$Composite)
    $lastCol = $script:ColTimeline + $Buckets + 5
    $hdr = [System.Collections.Generic.List[object]]::new()
    if ([string]::IsNullOrEmpty($NameTitle)) { $NameTitle = '名前 (親子関係を └ で表示)' }
    $hdr.Add((Get-XRayTimelineHeader $Model.TotalMs $Buckets $NameTitle))
    [void](Write-XlsxRows -Sheet $Ws -Row $Row -Col 1 -Rows $hdr -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $Row -C1 1 -C2 $lastCol -Theme $Theme
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColTimeline -R2 $Row -C2 ($script:ColTimeline + $Buckets - 1) -Bold $false -FontSize 8
    Set-XlsxRowHeight -Sheet $Ws -Row $Row -Height 20
    $first = $Row + 1
    if ($Rows.Count -eq 0) { return [pscustomobject]@{ First = $first; Last = $Row } }
    [void](Write-XlsxRows -Sheet $Ws -Row $first -Col 1 -Rows $Rows -AsText)
    $last = $first + $Rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $lastCol $Theme
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $script:ColStart -R2 $last -C2 $script:ColSelf -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws $Row $script:ColStart $script:ColSelf
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 $script:ColCat -R2 $last -C2 $script:ColHttp -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $Row -C1 1 -R2 $last -C2 1 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $script:ColTimeline -R2 $last -C2 ($script:ColTimeline + $Buckets - 1) -NumFmt ';;;'
    # 目盛り線
    $step = 5; if ($Buckets -gt 60) { $step = 10 }
    for ($b = 0; $b -lt $Buckets; $b += $step) {
        $bc = $script:ColTimeline + $b
        Set-XlsxBorder -Sheet $Ws -R1 $first -C1 $bc -R2 $last -C2 $bc -EdgeMask 1 -Style 'hair' -Color $Theme.Rule
    }
    $tlEndCol = $script:ColTimeline + $Buckets - 1
    Set-XlsxBorder -Sheet $Ws -R1 $first -C1 $tlEndCol -R2 $last -C2 $tlEndCol -EdgeMask 2 -Style 'hair' -Color $Theme.Rule
    $after = $script:ColTimeline + $Buckets
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $after -R2 $last -C2 $after -FontColor (ConvertTo-ExcelColor 90 90 90)
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 ($after + 4) -R2 $last -C2 ($after + 5) -FontColor $Theme.Sub -FontSize 9
    # セグメント行 (サービスの区切り) は太字 + 淡いグレー
    $segRows = [System.Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        if ($Composite -and $i -eq 0) { continue }
        $r = $Rows[$i]
        if ($r.Count -eq 0 -or $null -eq $r[0]) { continue }
        if ($Model.Nodes[[int]$r[0] - 1].Kind -ne 'Segment') { continue }
        $segRows.Add($first + $i)
    }
    if ($segRows.Count -gt 0) {
        Set-XlsxStyle -Sheet $Ws -Rows $segRows.ToArray() -C1 1 -C2 $script:ColSelf -FillColor $Theme.GroupFill -Bold $true
    }
    if ($Composite) {
        Set-XlsxStyle -Sheet $Ws -R1 $first -C1 1 -R2 $first -C2 $script:ColSelf -Italic $true -FontColor $Theme.Sub
    }
    return [pscustomobject]@{ First = $first; Last = $last }
}

function Write-XRayTraceMapSection {
    # トレースマップの見出しと図を Row から書く。戻り値: @{ FirstRow; LastRow; Layout; Services; Calls; Height (図の行の高さ。ピクセル) }
    # 図形は 2 つのグループに分ける: 凡例は固定列 (A〜B 列) の中、図は C 列から右 (横にスクロールすると下の詳細と一緒に動く)。
    # 固定列の境界をまたぐ図形は横スクロールで分断されるため、どちらのグループも境界をまたがない。
    # 図の円・矢印・名前は 1 つのグループの中で位置を決めるため、列幅の見積もりや表示倍率が実際と違っても互いにずれない。
    # 図の行の高さが XRayMapMaxFrozenPx 以下なら固定表示にする (Frozen。呼び出し側がこの値で枠を固定する)。注記も固定するかどうかに合わせて書く。
    param($Ws, $Model, [int]$Row, [int]$LastCol, $Theme)
    $T = $Theme
    $graph = New-XRayTraceMapGraph $Model
    $layout = Get-XRayTraceMapLayout $graph
    $calls = 0
    foreach ($e in $graph.Edges) { $calls += $e.Count }
    $services = 0
    foreach ($g in $graph.Nodes) { if ($g.Kind -ne 'Client') { $services++ } }
    $first = $Row + 1
    $rowPt = 15.0
    $rowPx = $rowPt * 96.0 / 72.0
    # 凡例 (固定列の中。A 列の左端から 6 px)。A〜B 列の幅の見積もりに収まるよう、文字枠の大きさと折り返しを決めてからグループを作る
    $legendMaxW = (Get-XlsxColumnLeft $Ws 3) - 6.0 - 4.0
    $legendSpec = Get-XRayTraceMapLegendLayout -Layout $layout -Theme $T -Services $services -Calls $calls -MaxWidth $legendMaxW
    $mapRows = [int][math]::Max([math]::Ceiling(($legendSpec.Height + 6.0) / $rowPx), [math]::Ceiling(($layout.Height + 2.0) / $rowPx))
    $height = $mapRows * $rowPx
    $frozen = $height -le $script:XRayMapMaxFrozenPx
    $note = 'X-Ray コンソールのトレースマップを、このトレースの Raw data から再現 (円 = サービス、円の枠 = 状態の内訳、灰色の円 = 記録のない呼び出し先)。DB の借り受け・接続とローカルの処理は含めません。' +
        '円の中と矢印の数字は概数 (10 ms 以上は整数ミリ秒、1 秒以上は秒) で、正確な値はタイムラインにあります。'
    if ($frozen) { $note += '図は固定表示で、下の詳細だけがスクロールします。' }
    else { $note += '図が高いため固定していません。シート上部に図があります。' }
    Write-XRaySectionTitle -Ws $Ws -Row $Row -Text 'トレースマップ' -Note $note -LastCol $LastCol -Theme $T
    $legend = Add-XlsxShapeGroup -Sheet $Ws -Col 1 -Row $first -OffsetX 6 -OffsetY 2 -Width $legendSpec.Width -Height $legendSpec.Height -Name 'Trace map legend' -Description 'トレースマップの凡例'
    Add-XRayTraceMapLegend -Target $legend -Legend $legendSpec -Theme $T
    $last = $first + $mapRows - 1
    for ($r = $first; $r -le $last; $r++) { Set-XlsxRowHeight -Sheet $Ws -Row $r -Height $rowPt }
    # 図の地: 固定表示する行を淡いグレーで塗る (図が詳細の列より広いときは図の右端まで)
    $mapLeft = (Get-XlsxColumnLeft $Ws 3) + 6.0
    $canvasCol = $LastCol
    $acc = Get-XlsxColumnLeft $Ws ($LastCol + 1)
    while ($acc -lt $mapLeft + $layout.Width + 8.0 -and $canvasCol -lt 16384) { $canvasCol++; $acc += Get-XlsxColumnPixels $Ws $canvasCol }
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 1 -R2 $last -C2 $canvasCol -FillColor $T.MapCanvas
    # 固定表示の下端
    Set-XlsxBorder -Sheet $Ws -R1 $last -C1 1 -R2 $last -C2 $canvasCol -EdgeMask 8 -Style 'thin' -Color $T.Rule
    if ($layout.Nodes.Count -gt 0) {
        $map = Add-XlsxShapeGroup -Sheet $Ws -Col 3 -Row $first -OffsetX 6 -OffsetY 0 -Width $layout.Width -Height $layout.Height -Name 'Trace map' -Description ('トレースマップ: ノード {0} / 呼び出し {1} 回' -f $services, $calls)
        Add-XRayTraceMapShapes -Target $map -Layout $layout -Theme $T
    } else {
        # 図にできるノードがない (空のグループは Excel が修復対象にするため作らない)
        Set-XlsxCell -Sheet $Ws -Row $first -Col 3 -Value '図にできる呼び出しがありません (タイムラインを参照)' -AsText
        Set-XlsxStyle -Sheet $Ws -R1 $first -C1 3 -FontColor $T.Sub -FontSize 9
    }
    return [pscustomobject]@{ FirstRow = $first; LastRow = $last; Layout = $layout; Services = $services; Calls = $calls; Height = $height; Frozen = $frozen }
}

function Write-TraceSheet {
    param($Wb, $Ws, $Model, [int]$BucketCount, $Theme, [switch]$NoDetails, [switch]$NoIndex, [string]$Region, [switch]$NoTraceMap)
    $T = $Theme
    $NB = $BucketCount
    $nodes = $Model.Nodes.ToArray()
    $an = $Model.Analysis
    $byKey = $script:XRayCategoryByKey
    $rx = $script:XRayAnyCtrlRegex
    $rootNode = $null
    $segRoots = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $Model.Roots) {
        if ($r.Kind -eq 'Segment' -and $null -ne $r.Start) { $segRoots.Add($r) }
    }
    if ($segRoots.Count -gt 0) {
        $sortedSegRoots = Get-XRaySortedNodes $segRoots.ToArray()
        $rootNode = $sortedSegRoots[0]
    } elseif ($nodes.Count -gt 0) {
        $rootNode = $nodes[0]
    }
    $total = [double]$Model.TotalMs
    $measuredMs = $null
    $durationText = '算出不可'
    if ($Model.HasDuration) {
        $measuredMs = [math]::Round($total, 3)
        $durationText = (Format-XRayMsText $total) + ' ms'
    }
    $after = $script:ColTimeline + $NB
    $lastCol = $after + 5

    # ---- ノードの集計と、列幅を決める文字列 (名前・注記・Origin・URL/SQL) を 1 回の走査で作る
    $segCount = 0; $faults = 0; $errors = 0; $throttles = 0; $pendings = 0
    $serviceSeen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $serviceNames = [System.Collections.Generic.List[string]]::new()
    $breakdownTotalLabel = '合計 (自己時間の和)'
    $nameTexts = [System.Collections.Generic.List[string]]::new()
    $nameTexts.Add('名前 (親子関係を └ で表示)')
    $nameTexts.Add($breakdownTotalLabel)
    foreach ($d in (Get-XRayCategoryDefs)) { $nameTexts.Add($d.Description) }
    $noteTexts = [System.Collections.Generic.List[string]]::new(); $noteTexts.Add('注記')
    $originTexts = [System.Collections.Generic.List[string]]::new(); $originTexts.Add('Origin / Namespace')
    $resTexts = [System.Collections.Generic.List[string]]::new(); $resTexts.Add('URL / SQL / 操作')
    foreach ($n in $nodes) {
        if ($n.Kind -eq 'Segment') {
            $segCount++
            if ($serviceSeen.Add([string]$n.Name)) { $serviceNames.Add([string]$n.Name) }
        }
        $s = $n.Status
        if ($s -eq 'Fault') { $faults++ } elseif ($s -eq 'Error') { $errors++ } elseif ($s -eq 'Throttle') { $throttles++ } elseif ($s -eq 'Pending') { $pendings++ }
        $s = [string]$n.Name
        if ($n.Depth -gt 0) { $s = ('  ' * ($n.Depth - 1)) + '└ ' + $s }
        if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
        $nameTexts.Add($s)
        $s = [string]$n.Note
        if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
        $noteTexts.Add($s)
        $s = [string]$n.Origin
        if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
        $originTexts.Add($s)
        $s = [string]$n.Resource
        if ($s.Length -gt 32000 -or $rx.IsMatch($s)) { $s = ConvertTo-CellText $s -SingleLine }
        $resTexts.Add($s)
    }
    $subCount = $nodes.Count - $segCount
    $overall = 'OK'
    if ($faults -gt 0) { $overall = 'Fault' } elseif ($throttles -gt 0) { $overall = 'Throttle' } elseif ($errors -gt 0) { $overall = 'Error' } elseif ($pendings -gt 0) { $overall = 'Pending' }
    $services = $serviceNames -join ', '

    # ---- 列幅
    $noW = 5.0
    if ($nodes.Count -ge 1000) { $noW = 7.0 } elseif ($nodes.Count -ge 100) { $noW = 6.0 }
    $nameW = Get-XRayFitWidth $nameTexts 38 110 3 -Bold
    $noteW = Get-XRayFitWidth $noteTexts 20 90 3
    $originW = Get-XRayFitWidth $originTexts 20 44 3
    $resW = Get-XRayFitWidth $resTexts 30 110 3
    $detailByNode = [System.Collections.Generic.List[object]]::new()
    $keyMax = 0.0
    # 詳細属性のキーの表示幅 (同じキーは 1 回だけ測る)
    $keyWidths = [System.Collections.Generic.Dictionary[string, double]]::new([StringComparer]::Ordinal)
    if (-not $NoDetails) {
        foreach ($n in $nodes) {
            $kvs = @(Get-NodeDetailRows $n)
            $detailByNode.Add($kvs)
            foreach ($kv in $kvs) {
                $ks = [string]$kv[0]
                if ($keyWidths.ContainsKey($ks)) { continue }
                $w = Get-XRayTextWidth $ks
                $keyWidths[$ks] = $w
                if ($w -gt $keyMax) { $keyMax = $w }
            }
        }
    }
    # H 列 (タイムラインの自己[ms]・内訳の最大所要[ms]) は見出し「最大所要[ms]」(太字・右寄せの字下げ) が切れない幅。
    # 詳細属性のキーは D〜H 列に書くので、長いキーがあれば H 列を 18 まで広げる。それでも入らないキーは D〜H を結合して折り返す
    $hW = [math]::Max(11.0, [math]::Ceiling((Get-XRayTextWidth '最大所要[ms]' -Bold) + 2.5))
    $spanBase = 9 + 7 + 11 + 11   # D〜G
    if ($keyMax + 3 -gt $spanBase + $hW) { $hW = [math]::Min(18.0, [math]::Max($hW, [math]::Ceiling($keyMax + 3 - $spanBase))) }
    $keyAvail = $spanBase + $hW - 1.0   # D〜H に 1 行で入るキーの幅
    $widths = @($noW, $nameW, 13, 9, 7, 11, 11, $hW)
    for ($i = 0; $i -lt $widths.Count; $i++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($i + 1) -Width ([double]$widths[$i]) }
    Set-XlsxColumnWidth -Sheet $Ws -Col $script:ColTimeline -EndCol ($after - 1) -Width 1.9
    $tailW = @($noteW, $originW, 8, $resW, 18, 18)
    for ($i = 0; $i -lt $tailW.Count; $i++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($after + $i) -Width ([double]$tailW[$i]) }

    # ---- タイトル
    Set-XlsxCell -Sheet $Ws -Row 1 -Col 1 -Value 'AWS X-RAY  トレース詳細' -AsText
    Set-XlsxStyle -Sheet $Ws -R1 1 -C1 1 -FontSize 9 -FontColor $T.Sub -Bold $true
    Set-XlsxCell -Sheet $Ws -Row 2 -Col 1 -Value ([string](ConvertTo-CellText $Model.TraceId -SingleLine)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 2 -C1 1 -FontSize 18 -Bold $true -FontColor $T.Ink
    Set-XlsxRowHeight -Sheet $Ws -Row 2 -Height 30
    $rootText = ''
    if ($null -ne $rootNode) { $rootText = ('{0} {1}' -f $rootNode.Method, (ConvertTo-CellText $rootNode.Resource -SingleLine)).Trim() }
    $subtitle = @((ConvertTo-LocalTimeText $Model.TraceStart), $durationText, $overall, $rootText) | Where-Object { $_ }
    Set-XlsxCell -Sheet $Ws -Row 3 -Col 1 -Value ([string](ConvertTo-CellText ($subtitle -join '   ·   ') -SingleLine)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 3 -C1 1 -FontColor $T.Sub

    # ---- トレースマップ (上部に固定表示し、下の詳細だけをスクロールさせる)
    # 長い呼び出しが多いなどで図が非常に高いときは固定しない (固定すると下の詳細を読む範囲がほとんど残らない。図はシートの上部にある)
    $row = 5
    $freezeRow = 4
    if (-not $NoTraceMap) {
        $map = Write-XRayTraceMapSection -Ws $Ws -Model $Model -Row $row -LastCol $lastCol -Theme $T
        if ($map.Frozen) { $freezeRow = $map.LastRow }
        $row = $map.LastRow + 2
    }

    # ---- サマリ
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'サマリ' -LastCol $lastCol -Theme $T
    $row++
    $jsonDur = '(JSON に Duration なし)'
    if ($null -ne $Model.JsonDuration) { $jsonDur = (Format-XRayMsText ($Model.JsonDuration * 1000.0)) + ' ms' }
    $st = $an.Stats
    $fmtStat = {
        param($s)
        if ($s.Events -eq 0) { return '検出なし' }
        if ($s.TimedEvents -eq 0) { return ('{0} 件   所要時間の記録なし' -f $s.Events) }
        # 所要合計・最大所要は外側のノードの所要時間 (自己時間ではない。自己時間は「処理時間の内訳」)
        $text = '{0} 件   所要合計 {1} ms   最大所要 {2} ms' -f $s.Events, (Format-XRayMsText $s.DurationMs), (Format-XRayMsText $s.MaxMs)
        if ($s.TimedEvents -lt $s.Events) { $text += ('   (時間を集計できたのは {0} 件)' -f $s.TimedEvents) }
        return $text
    }
    $borrowText = & $fmtStat $st['DbBorrow']
    if ($an.SlowBorrows -gt 0) { $borrowText += ('   (うち {0}ms 以上: {1} 件)' -f $an.SlowBorrowMs, $an.SlowBorrows) }
    $connectText = & $fmtStat $st['DbConnect']
    $summary = [System.Collections.Generic.List[object]]::new()
    $summary.Add(@($null, 'ソースファイル', (ConvertTo-CellText $Model.SourceName -SingleLine)))
    $summary.Add(@($null, '開始時刻 (ローカル)', (ConvertTo-LocalTimeText $Model.TraceStart)))
    $summary.Add(@($null, '開始時刻 (UTC)', (ConvertTo-LocalTimeText $Model.TraceStart -Utc)))
    $summary.Add(@($null, '所要時間 (セグメントから算出)', $durationText))
    $summary.Add(@($null, '所要時間 (JSON の Duration)', $jsonDur))
    $statusRowOffset = $summary.Count
    $summary.Add(@($null, 'ステータス', $overall))
    $rootStatusOffset = -1
    if ($null -ne $rootNode -and $rootNode.Status -ne $overall) {
        $rootStatusOffset = $summary.Count
        $summary.Add(@($null, '入口セグメントのステータス', $rootNode.Status))
    }
    if ($an.SelfMissing -gt 0) { $summary.Add(@($null, '自己時間の集計範囲', ('時間範囲が不明な {0} ノードを除外' -f $an.SelfMissing))) }
    $summary.Add(@($null, 'セグメント / サブセグメント', "$segCount / $subCount"))
    $summary.Add(@($null, 'Fault / Error / Throttle / 処理中 (ノード数)', "$faults / $errors / $throttles / $pendings"))
    if ($null -ne $rootNode) {
        $rootLine = $rootText
        if ($null -ne $rootNode.HttpStatus) { $rootLine = ('{0}   →  {1}' -f $rootLine, $rootNode.HttpStatus).Trim() }
        $summary.Add(@($null, 'ルート', (ConvertTo-CellText ('{0}   {1}' -f $rootNode.Name, $rootLine) -SingleLine)))
    }
    $summary.Add(@($null, '関与サービス (セグメント名)', (ConvertTo-CellText $services -SingleLine)))
    $summary.Add(@($null, 'DB クエリ', (& $fmtStat $st['DbQuery'])))
    $summary.Add(@($null, 'DB プール借り受け', $borrowText))
    $connectRowOffset = $summary.Count
    $summary.Add(@($null, 'DB 初期接続', $connectText))
    $summary.Add(@($null, 'LimitExceeded (一部欠落)', (ConvertTo-ScalarText $Model.LimitExceeded)))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $summary -AsText)
    $sLast = $row + $summary.Count - 1
    Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -R2 $sLast -C2 2 -FontColor $T.Sub
    Set-XRayHairlines $Ws $row 2 $sLast ($after - 1) $T -NoBottom
    $sr = $row + $statusRowOffset
    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) {
        Set-XlsxStyle -Sheet $Ws -R1 $sr -C1 3 -Bold $true -FillColor $T.StatusFill[$overall] -FontColor $T.White -HAlign 'center'
    } else {
        Set-XlsxStyle -Sheet $Ws -R1 $sr -C1 3 -Bold $true
    }
    if ($rootStatusOffset -ge 0) {
        $rr = $row + $rootStatusOffset
        if ($rootNode.Status -ne 'OK' -and $T.StatusFill.ContainsKey($rootNode.Status)) {
            Set-XlsxStyle -Sheet $Ws -R1 $rr -C1 3 -Bold $true -HAlign 'center' -FillColor $T.StatusFill[$rootNode.Status] -FontColor $T.White
        } else {
            Set-XlsxStyle -Sheet $Ws -R1 $rr -C1 3 -Bold $true -HAlign 'center' -FontColor $T.Faint
        }
    }
    if ($st['DbConnect'].Events -gt 0) {
        $d = Get-XRayCategoryDef 'DbConnect'
        Set-XlsxStyle -Sheet $Ws -R1 ($row + $connectRowOffset) -C1 3 -Bold $true -FontColor (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2])
    }
    $row = $sLast + 2

    # ---- 処理時間の内訳 (自己時間)
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text '処理時間の内訳 (自己時間)' -Note '自己時間 = 所要時間から子ノードの区間を除いた時間 (並行処理時は合計が全体所要を超えることがあります)。件数 = ノード数。最大所要 = 1 回の所要時間 (自己時間ではない) の最大。バーは割合。' -LastCol $lastCol -Theme $T
    $row++
    $bh = [System.Collections.Generic.List[object]]::new()
    $bh.Add(@($null, '内容', '分類', $null, '件数', '自己[ms]', '割合', '最大所要[ms]', '自己時間の割合'))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $bh -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 ($after - 1) -Theme $T
    $row++
    $bFirst = $row
    $brows = [System.Collections.Generic.List[object]]::new()
    $selfTotal = [double]$an.SelfTotalMs
    $hasSelfTime = $an.SelfMissing -lt $nodes.Count
    foreach ($d in (Get-XRayCategoryDefs)) {
        $s = $st[$d.Key]
        $pct = $null
        $selfMs = $null
        if ($s.SelfCount -gt 0) {
            $selfMs = [math]::Round($s.SelfMs, 3)
            if ($selfTotal -gt 0) { $pct = $s.SelfMs / $selfTotal }
        }
        $maxMs = $null
        if ($null -ne $s.MaxMs) { $maxMs = [math]::Round($s.MaxMs, 3) }
        $line = [System.Collections.Generic.List[object]]::new()
        $line.Add($null); $line.Add($d.Description); $line.Add($d.Label); $line.Add($null)
        $line.Add($s.Count)
        $line.Add($selfMs); $line.Add($pct); $line.Add($maxMs)
        $n = 0
        if ($null -ne $pct) { $n = [int][math]::Round($pct * $NB) }
        if ($n -eq 0 -and $s.SelfMs -gt 0) { $n = 1 }
        for ($b = 0; $b -lt $NB; $b++) { if ($b -lt $n) { $line.Add($d.Code) } else { $line.Add($null) } }
        $brows.Add($line.ToArray())
    }
    $totPct = $null; if ($selfTotal -gt 0) { $totPct = 1.0 }
    $totalValue = $null
    if ($hasSelfTime) { $totalValue = [math]::Round($selfTotal, 3) }
    $brows.Add(@($null, $breakdownTotalLabel, $null, $null, $nodes.Count, $totalValue, $totPct, $null))
    [void](Write-XlsxRows -Sheet $Ws -Row $bFirst -Col 1 -Rows $brows -AsText)
    $bLast = $bFirst + $brows.Count - 1
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 $script:ColTimeline -R2 $bLast -C2 ($after - 1) -NumFmt ';;;'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 2 -R2 ($bLast - 1) -C2 2 -FontColor $T.Sub
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 5 -R2 $bLast -C2 5 -NumFmt '0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 6 -R2 $bLast -C2 6 -NumFmt '#,##0.0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 7 -R2 $bLast -C2 7 -NumFmt '0.0%_)'
    Set-XlsxStyle -Sheet $Ws -R1 $bFirst -C1 8 -R2 $bLast -C2 8 -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws ($bFirst - 1) 5 8
    Set-XlsxStyle -Sheet $Ws -R1 ($bFirst - 1) -C1 $script:ColTimeline -Indent 1
    Set-XlsxStyle -Sheet $Ws -R1 ($bFirst - 1) -C1 3 -R2 $bLast -C2 3 -HAlign 'center'
    Set-XRayHairlines $Ws $bFirst 1 $bLast ($after - 1) $T
    Set-XlsxStyle -Sheet $Ws -R1 $bLast -C1 1 -R2 $bLast -C2 ($after - 1) -Bold $true
    Set-XlsxBorder -Sheet $Ws -R1 $bLast -C1 1 -R2 $bLast -C2 ($after - 1) -EdgeMask 4 -Style 'thin' -Color $T.Rule
    $catAreas = [System.Collections.Generic.List[object]]::new()
    $statusAreas = [System.Collections.Generic.List[object]]::new()
    $barAreas = [System.Collections.Generic.List[object]]::new()
    $catAreas.Add([int[]]@($bFirst, $script:ColCat, ($bLast - 1), $script:ColCat))
    $barAreas.Add([int[]]@($bFirst, $script:ColTimeline, ($bLast - 1), ($after - 1)))
    $row = $bLast + 2

    # ---- DB 接続イベント
    $dbSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'DB 接続イベント (プール借り受け・初期接続)' -Note 'トレースに記録された getConnection / connect などのサブセグメントのみ。推測で作り出さない。' -LastCol $lastCol -Theme $T
    $row++
    $evRows = [System.Collections.Generic.List[object]]::new()
    foreach ($n in $an.DbEvents) { $evRows.Add((Get-XRayTimelineRow $n $Model $NB)) }
    if ($evRows.Count -eq 0) {
        $none = [System.Collections.Generic.List[object]]::new()
        $none.Add(@($null, '検出なし'))
        $none.Add(@($null, 'このトレースには DB プール借り受け (getConnection など) や物理接続 (connect など) のサブセグメントがありません。'))
        $none.Add(@($null, 'X-Ray SDK for Java の SQL 計装はクエリだけを記録します。借り受け・初期接続の表示にはアプリ側の計装が必要です (README「DB 接続の表示」)。'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $none -AsText)
        Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -Bold $true
        Set-XlsxStyle -Sheet $Ws -R1 ($row + 1) -C1 2 -R2 ($row + 2) -C2 2 -FontColor $T.Sub
        $row = $row + 4
    } else {
        $ev = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $evRows -Model $Model -Buckets $NB -Theme $T -NameTitle '名前'
        $catAreas.Add([int[]]@($ev.First, $script:ColCat, $ev.Last, $script:ColCat))
        $statusAreas.Add([int[]]@($ev.First, $script:ColStatus, $ev.Last, $script:ColStatus))
        $barAreas.Add([int[]]@($ev.First, $script:ColTimeline, $ev.Last, ($after - 1)))
        $row = $ev.Last + 2
    }

    # ---- タイムライン
    $timelineSection = $row
    $catNames = (@(Get-XRayCategoryDefs) | ForEach-Object { $_.Label }) -join '・'
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'セグメント タイムライン' -Note ('色 = 分類 ({0})。薄いグレー = 処理中。' -f $catNames) -LastCol $lastCol -Theme $T
    $row++
    $tlRows = [System.Collections.Generic.List[object]]::new()
    $comp = Get-XRayCompositeCodes $Model $NB
    $cline = [System.Collections.Generic.List[object]]::new()
    $compStart = if ($null -ne $Model.TraceStart) { 0.0 } else { $null }
    foreach ($x in @($null, '全体 (各時点で最も時間を占めた処理)', $null, $null, $null, $compStart, $measuredMs, $null)) { $cline.Add($x) }
    for ($b = 0; $b -lt $NB; $b++) { if ($comp[$b] -gt 0) { $cline.Add($comp[$b]) } else { $cline.Add($null) } }
    $tlRows.Add($cline.ToArray())
    foreach ($n in $nodes) { $tlRows.Add((Get-XRayTimelineRow $n $Model $NB)) }
    $tl = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $tlRows -Model $Model -Buckets $NB -Theme $T -Composite
    $tlHeaderRow = $row
    Set-XlsxBorder -Sheet $Ws -R1 $tl.First -C1 1 -R2 $tl.First -C2 $lastCol -EdgeMask 8 -Style 'thin' -Color $T.Rule
    $catAreas.Add([int[]]@($tl.First, $script:ColCat, $tl.Last, $script:ColCat))
    $statusAreas.Add([int[]]@($tl.First, $script:ColStatus, $tl.Last, $script:ColStatus))
    $barAreas.Add([int[]]@($tl.First, $script:ColTimeline, $tl.Last, ($after - 1)))
    $row = $tl.Last + 2

    # ---- エラー / 例外
    $errorSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'エラー / 例外' -Note 'Fault・Error・Throttle のノードと、例外 (cause) が記録されたノード。No はタイムラインの No。' -LastCol $lastCol -Theme $T
    $row++
    $eh = [System.Collections.Generic.List[object]]::new()
    $eh.Add(@('No', '名前', '分類', '状態', '例外タイプ : メッセージ  (次の行: スタック 上位32。残りは詳細属性の cause)'))
    [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $eh -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 $lastCol -Theme $T
    $row++
    $errRows = [System.Collections.Generic.List[object]]::new()
    $IDict = [System.Collections.IDictionary]
    $exIndex = Get-XRayExceptionIndex $nodes
    foreach ($n in $nodes) {
        $nodeCause = $n.Doc['cause']
        if (($n.Status -eq 'OK' -or $n.Status -eq 'Pending') -and $nodeCause -isnot $IDict -and $nodeCause -isnot [string]) { continue }
        foreach ($e in @(Get-NodeErrorRows $n $exIndex)) {
            $msg = $e.Type
            if ($e.Message) { $msg = '{0} : {1}' -f $e.Type, $e.Message }
            $errRows.Add(@($n.Row, (ConvertTo-CellText $n.Name -SingleLine), $byKey[$n.Category].Label, $n.Status, (ConvertTo-CellText $msg -SingleLine)))
            if ($e.Stack) { $errRows.Add(@($null, $null, $null, $null, $null, (ConvertTo-CellText ('at ' + $e.Stack) -SingleLine))) }
        }
    }
    $eFirst = $row
    if ($errRows.Count -eq 0) {
        $errRows.Add(@($null, 'エラー・例外はありません'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        Set-XlsxStyle -Sheet $Ws -R1 $row -C1 2 -FontColor $T.Sub
    } else {
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        $eLast = $row + $errRows.Count - 1
        Set-XRayHairlines $Ws $eFirst 1 $eLast $lastCol $T
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 6 -R2 $eLast -C2 6 -FontColor $T.Sub -FontSize 9 -Italic $true
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 3 -R2 $eLast -C2 4 -HAlign 'center'
        Set-XlsxStyle -Sheet $Ws -R1 $eFirst -C1 1 -R2 $eLast -C2 1 -HAlign 'center'
        $catAreas.Add([int[]]@($eFirst, 3, $eLast, 3))
        $statusAreas.Add([int[]]@($eFirst, 4, $eLast, 4))
    }
    $row += $errRows.Count + 1

    # ---- 詳細属性
    $detailSection = $row
    if ($NoDetails) {
        Write-XRaySectionTitle -Ws $Ws -Row $row -Text '詳細属性 (省略)' -Note '完全な属性は元の Raw data で確認してください。' -LastCol $lastCol -Theme $T
    } else {
        Write-XRaySectionTitle -Ws $Ws -Row $row -Text '詳細属性' -Note 'http / aws / sql / annotations / metadata など全属性を キー.パス 形式で展開。No はタイムラインの No。' -LastCol $lastCol -Theme $T
        $row++
        $dh = [System.Collections.Generic.List[object]]::new()
        $dh.Add(@('No', '名前', '分類', 'キー', $null, $null, $null, $null, '値'))
        [void](Write-XlsxRows -Sheet $Ws -Row $row -Col 1 -Rows $dh -AsText -HeaderRows 1)
        Set-XRayHeaderRow -Ws $Ws -Row $row -C1 1 -C2 $lastCol -Theme $T
        $row++
        $detailRows = [System.Collections.Generic.List[object]]::new()
        $groupRows = [System.Collections.Generic.List[int]]::new()
        # D〜H に 1 行で入らないキーの行 (detailRows の位置) と折り返した行数。値 (I 列から右へ表示) の手前でキーが切れないよう、D〜H を結合して折り返す
        $wrapRows = [System.Collections.Generic.List[int]]::new()
        $wrapLines = [System.Collections.Generic.List[int]]::new()
        for ($ni = 0; $ni -lt $nodes.Count; $ni++) {
            $n = $nodes[$ni]
            $kvs = $detailByNode[$ni]
            $firstOfNode = $true
            foreach ($kv in $kvs) {
                $key = [string]$kv[0]; $val = [string]$kv[1]
                if ($key.Length -gt 32000 -or $rx.IsMatch($key)) { $key = ConvertTo-CellText $key -SingleLine }
                if ($val.Length -gt 32000 -or $rx.IsMatch($val)) { $val = ConvertTo-CellText $val -SingleLine }
                $kw = 0.0
                if (-not $keyWidths.TryGetValue($key, [ref]$kw)) { $kw = Get-XRayTextWidth $key }
                if ($kw -gt $keyAvail) {
                    $wrapRows.Add($detailRows.Count)
                    $wrapLines.Add([int][math]::Min($script:XRayDetailKeyMaxLines, [math]::Ceiling($kw / $keyAvail)))
                }
                if ($firstOfNode) {
                    $nm = [string]$n.Name
                    if ($nm.Length -gt 32000 -or $rx.IsMatch($nm)) { $nm = ConvertTo-CellText $nm -SingleLine }
                    $groupRows.Add($detailRows.Count)
                    $detailRows.Add(@($n.Row, $nm, $byKey[$n.Category].Label, $key, $null, $null, $null, $null, $val))
                    $firstOfNode = $false
                } else {
                    $detailRows.Add(@($null, $null, $null, $key, $null, $null, $null, $null, $val))
                }
            }
        }
        if ($detailRows.Count -gt 0) {
            $dFirst = $row
            [void](Write-XlsxRows -Sheet $Ws -Row $dFirst -Col 1 -Rows $detailRows -AsText)
            $dLast = $dFirst + $detailRows.Count - 1
            Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 2 -R2 $dLast -C2 2 -Bold $true
            Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 4 -R2 $dLast -C2 4 -FontColor $T.Sub
            Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 3 -R2 $dLast -C2 3 -HAlign 'center'
            Set-XlsxStyle -Sheet $Ws -R1 $dFirst -C1 1 -R2 $dLast -C2 1 -HAlign 'center'
            $catAreas.Add([int[]]@($dFirst, 3, $dLast, 3))
            # ノード間の区切り線 (OpenXML 直接生成では件数上限なく高速に適用できる)
            $sepRows = [System.Collections.Generic.List[int]]::new()
            foreach ($g in $groupRows) { if ($g -gt 0) { $sepRows.Add($dFirst + $g) } }
            if ($sepRows.Count -gt 0) {
                Set-XlsxBorder -Sheet $Ws -Rows $sepRows.ToArray() -C1 1 -C2 $lastCol -EdgeMask 4 -Style 'hair' -Color $T.Hair
            }
            # 長いキー: D〜H を結合して折り返し、行の高さを折り返した行数に合わせる (結合したセルは Excel が高さを自動で合わせない)。
            # 行数は XRayDetailKeyMaxLines までにし、それを超える分はセルの中に残す (セルの値は常に全文)
            if ($wrapRows.Count -gt 0) {
                $wrapAbs = [int[]]::new($wrapRows.Count)
                for ($wi = 0; $wi -lt $wrapRows.Count; $wi++) {
                    $wr = $dFirst + $wrapRows[$wi]
                    $wrapAbs[$wi] = $wr
                    Add-XlsxMergeCell -Sheet $Ws -R1 $wr -C1 $script:ColStatus -C2 $script:ColSelf
                    Set-XlsxRowHeight -Sheet $Ws -Row $wr -Height ([math]::Max(15.0, $wrapLines[$wi] * $script:XRayWrapLinePt))
                }
                Set-XlsxStyle -Sheet $Ws -Rows $wrapAbs -C1 1 -C2 $script:ColTimeline -VAlign 'top'
                Set-XlsxStyle -Sheet $Ws -Rows $wrapAbs -C1 $script:ColStatus -C2 $script:ColStatus -WrapText $true
            }
        }
    }

    # 条件付き書式 (各セクションの範囲をまとめて 1 グループとして設定)
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $catAreas -Rules (Get-XRayCategoryRules $T)
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $statusAreas -Rules (Get-XRayStatusRules $T)
    Add-XlsxConditionalFormat -Sheet $Ws -Areas $barAreas -Rules (Get-XRayBarRules $T)

    # 上部のリンク (Index へ戻る・各セクションへ移動・コンソール)
    $sheetRef = "#'" + $Ws.Name.Replace("'", "''") + "'!A"
    $links = [System.Collections.Generic.List[object]]::new()
    if (-not $NoIndex) { $links.Add((New-XRayLinkFormula "#'Index'!A1" 'Index に戻る')) } else { $links.Add($null) }
    $links.Add((New-XRayLinkFormula ($sheetRef + $timelineSection) 'タイムライン'))
    $links.Add((New-XRayLinkFormula ($sheetRef + $dbSection) 'DB接続'))
    $links.Add((New-XRayLinkFormula ($sheetRef + $errorSection) '例外'))
    if (-not $NoDetails) { $links.Add((New-XRayLinkFormula ($sheetRef + $detailSection) '詳細属性')) } else { $links.Add($null) }
    $consoleUrl = Get-XRayConsoleTraceUrl $Region $Model.TraceId
    if ($consoleUrl) { $links.Add((New-XRayLinkFormula $consoleUrl 'コンソール')) }
    $formulaCols = [int[]]::new($links.Count)
    for ($li = 0; $li -lt $links.Count; $li++) { $formulaCols[$li] = $li }
    $linkRows = [System.Collections.Generic.List[object]]::new()
    $linkRows.Add($links.ToArray())
    [void](Write-XlsxRows -Sheet $Ws -Row 4 -Col 2 -Rows $linkRows -AsText -FormulaColumns $formulaCols)

    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) {
        $Ws.TabColor = ConvertTo-XlsxRgbHex $T.StatusFill[$overall]
    }
    Set-XlsxView -Sheet $Ws -SplitRow $freezeRow -SplitColumn 2

    # Index の分類ごとの自己時間 (3 桁に丸める)。ノードが 0 件の分類は 0、ノードはあるが自己時間を算出できない分類は空欄 ($null)
    $indexSelfMs = @{}
    foreach ($d in (Get-XRayCategoryDefs)) {
        $s = $st[$d.Key]
        $indexSelfMs[$d.Key] = $null
        if ($s.Count -eq 0 -or $s.SelfCount -gt 0) { $indexSelfMs[$d.Key] = [math]::Round($s.SelfMs, 3) }
    }
    return [pscustomobject]@{
        TraceId = $Model.TraceId; Start = (ConvertTo-LocalTimeText $Model.TraceStart); TotalMs = $measuredMs
        Segments = $segCount; Subsegments = $subCount; Faults = $faults; Errors = $errors; Throttles = $throttles; Pendings = $pendings
        Status = $overall; RootUrl = $(if ($null -ne $rootNode) { ConvertTo-CellText $rootNode.Resource -SingleLine } else { '' })
        SelfMs = $indexSelfMs; DbConnects = $st['DbConnect'].Events
        TimelineRow = $tlHeaderRow
    }
}

function Write-IndexSheet {
    param($Wb, $Ws, $IndexRows, $Theme, [string]$Region)
    $T = $Theme
    Set-XlsxCell -Sheet $Ws -Row 1 -Col 1 -Value 'AWS X-RAY  トレース一覧' -AsText
    Set-XlsxStyle -Sheet $Ws -R1 1 -C1 1 -FontSize 9 -FontColor $T.Sub -Bold $true
    Set-XlsxCell -Sheet $Ws -Row 2 -Col 1 -Value ('{0} トレース' -f $IndexRows.Count) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 2 -C1 1 -FontSize 18 -Bold $true
    Set-XlsxRowHeight -Sheet $Ws -Row 2 -Height 30
    Set-XlsxCell -Sheet $Ws -Row 3 -Col 1 -Value ('作成 {0:yyyy-MM-dd HH:mm}   ·   シート名をクリックすると各トレースへ移動   ·   所要[ms] は経過時間。分類の [ms] は自己時間の合計。空欄はその分類のノードはあるが自己時間を算出できない。DB初期接続[件] は件数。' -f (Get-Date)) -AsText
    Set-XlsxStyle -Sheet $Ws -R1 3 -C1 1 -FontColor $T.Sub

    # 列: トレースの情報 → 分類ごとの自己時間 (分類の定義 XRayCategoryDefs の順。見出しは IndexTitle) → DB 初期接続の件数 → ノード数 → URL・ファイル
    $noW = 5.0
    if ($IndexRows.Count -ge 1000) { $noW = 7.0 } elseif ($IndexRows.Count -ge 100) { $noW = 6.0 }
    $urlW = Get-XRayFitWidth (@('ルート URL') + @($IndexRows | ForEach-Object { $_.RootUrl })) 30 110 3
    $srcW = Get-XRayFitWidth (@('ソースファイル') + @($IndexRows | ForEach-Object { $_.Source })) 20 60 3
    $shW = Get-XRayFitWidth (@('シート') + @($IndexRows | ForEach-Object { $_.Sheet })) 16 34 3
    $heads = [System.Collections.Generic.List[string]]::new()
    $iw = [System.Collections.Generic.List[double]]::new()
    foreach ($h in @(@('No', $noW), @('シート', $shW), @('トレースID', 38), @('開始時刻 (ローカル)', 23), @('所要[ms]', 11), @('状態', 9))) { $heads.Add($h[0]); $iw.Add($h[1]) }
    $defs = @(Get-XRayCategoryDefs)
    $selfCol1 = $heads.Count + 1
    foreach ($d in $defs) { $heads.Add($d.IndexTitle); $iw.Add(12) }
    $selfCol2 = $heads.Count
    $connectCol = $heads.Count + 1
    $heads.Add('DB初期接続[件]'); $iw.Add(12)
    foreach ($h in @(@('Seg', 6), @('Sub', 6), @('Fault', 7), @('Error', 7), @('Throttle', 9), @('処理中', 8))) { $heads.Add($h[0]); $iw.Add($h[1]) }
    $faultCol = $heads.Count - 3
    $pendingCol = $heads.Count
    $heads.Add('ルート URL'); $iw.Add($urlW)
    $heads.Add('ソースファイル'); $iw.Add($srcW)
    $ncol = $heads.Count

    $hr = 5
    $hdr = [System.Collections.Generic.List[object]]::new()
    $hdr.Add($heads.ToArray())
    [void](Write-XlsxRows -Sheet $Ws -Row $hr -Col 1 -Rows $hdr -AsText -HeaderRows 1)
    Set-XRayHeaderRow -Ws $Ws -Row $hr -C1 1 -C2 $ncol -Theme $T
    Set-XlsxRowHeight -Sheet $Ws -Row $hr -Height 22
    for ($k = 0; $k -lt $iw.Count; $k++) { $iw[$k] = [math]::Max([double]$iw[$k], (Get-XRayHeaderWidth $heads[$k])) }
    for ($k = 0; $k -lt $iw.Count; $k++) { Set-XlsxColumnWidth -Sheet $Ws -Col ($k + 1) -Width ([double]$iw[$k]) }
    if ($IndexRows.Count -eq 0) {
        Set-XlsxView -Sheet $Ws -SplitRow $hr
        return
    }
    $rows = [System.Collections.Generic.List[object]]::new()
    $n = 1
    foreach ($i in $IndexRows) {
        $sheetLink = New-XRayLinkFormula ("#'" + ([string]$i.Sheet).Replace("'", "''") + "'!A1") ([string]$i.Sheet)
        if (-not $sheetLink) { $sheetLink = [string]$i.Sheet }
        $idText = ConvertTo-CellText $i.TraceId -SingleLine
        $idCell = [string]$idText
        $traceUrl = Get-XRayConsoleTraceUrl $Region $i.TraceId
        if ($traceUrl) {
            $idLink = New-XRayLinkFormula $traceUrl $idText
            if ($idLink) { $idCell = $idLink }
        }
        $line = [System.Collections.Generic.List[object]]::new()
        foreach ($v in @($n, $sheetLink, $idCell, $i.Start, $i.TotalMs, $i.Status)) { $line.Add($v) }
        foreach ($d in $defs) { $line.Add($i.SelfMs[$d.Key]) }
        $line.Add($i.DbConnects)
        foreach ($v in @($i.Segments, $i.Subsegments, $i.Faults, $i.Errors, $i.Throttles, $i.Pendings)) { $line.Add($v) }
        $line.Add((ConvertTo-CellText $i.RootUrl -SingleLine))
        $line.Add((ConvertTo-CellText $i.Source -SingleLine))
        $rows.Add($line.ToArray())
        $n++
    }
    $first = $hr + 1
    [void](Write-XlsxRows -Sheet $Ws -Row $first -Col 1 -Rows $rows -AsText -FormulaColumns @(1, 2))
    $last = $first + $rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $ncol $T
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 2 -R2 $last -C2 2 -FontColor $T.Ink
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 5 -R2 $last -C2 5 -NumFmt '#,##0.0_)'
    Set-XlsxStyle -Sheet $Ws -R1 $first -C1 $selfCol1 -R2 $last -C2 $selfCol2 -NumFmt '#,##0.0_)'
    Set-XRayNumericHeader $Ws $hr 5 5
    Set-XRayNumericHeader $Ws $hr $selfCol1 $selfCol2
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 1 -R2 $last -C2 1 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 6 -R2 $last -C2 6 -HAlign 'center'
    Set-XlsxStyle -Sheet $Ws -R1 $hr -C1 $connectCol -R2 $last -C2 $pendingCol -HAlign 'center'
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, 6, $last, 6)) -Rules (Get-XRayStatusRules $T)
    # 初期接続が 1 件以上なら紫 (件数の列)
    $d = Get-XRayCategoryDef 'DbConnect'
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $connectCol, $last, $connectCol)) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]); FontColor = $T.White; Bold = $true }
    )
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $faultCol, $last, ($faultCol + 2))) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
    )
    Add-XlsxConditionalFormat -Sheet $Ws -Areas @([int[]]@($first, $pendingCol, $last, $pendingCol)) -Rules @(
        [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Pending']; Bold = $true }
    )
    Set-XlsxAutoFilter -Sheet $Ws -R1 $hr -C1 1 -R2 $last -C2 $ncol
    Set-XlsxView -Sheet $Ws -SplitRow $hr
}

function Export-XRayTraceWorkbook {
    # Models: @{ SheetBase; Model } の一覧。OpenXML (.xlsx) として OutputPath へ書き出す。
    param($Models, [string]$OutputPath, [int]$Buckets, [switch]$NoIndex, [switch]$NoDetails, [string]$Region, [switch]$ForcePowerShell, [switch]$NoTraceMap)
    $T = Get-XRayTheme
    $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $indexRows = [System.Collections.Generic.List[object]]::new()
    $indexSheet = $null
    if (-not $NoIndex) {
        $indexSheet = Add-XlsxWorksheet -Workbook $wb -Name 'Index'
        [void]$used.Add('index')
    }

    foreach ($item in $Models) {
        $sheetName = ConvertTo-SafeSheetName -Name $item.SheetBase -Used $used
        $ws = Add-XlsxWorksheet -Workbook $wb -Name $sheetName
        $info = Write-TraceSheet -Wb $wb -Ws $ws -Model $item.Model -BucketCount $Buckets -Theme $T -NoDetails:$NoDetails -NoIndex:$NoIndex -Region $Region -NoTraceMap:$NoTraceMap
        $info | Add-Member -NotePropertyName Sheet -NotePropertyValue $sheetName
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $item.Model.SourceName
        $indexRows.Add($info)
        Write-Host ("  [出力] シート '{0}' : {1}" -f $sheetName, $item.Model.TraceId)
    }
    if ($null -ne $indexSheet) { Write-IndexSheet -Wb $wb -Ws $indexSheet -IndexRows $indexRows -Theme $T -Region $Region }
    $wb.ActiveSheetIndex = 0
    Save-XlsxWorkbook -Workbook $wb -Path $OutputPath -ForcePowerShell:$ForcePowerShell
    return $wb
}
