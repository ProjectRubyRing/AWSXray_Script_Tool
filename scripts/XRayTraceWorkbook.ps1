# XRayTraceWorkbook.ps1 - Raw data JSON の解析結果を Excel (COM) に書き出す
# ConvertTo-XRayExcel.ps1 から dot-source される。Excel オブジェクトは引数で受け取る (テストでは模擬オブジェクトを渡す)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 書式の方針
#  - モノトーン基調 (黒・グレー・白)。色は「分類」と「異常ステータス」だけに使う。
#  - 行ごとの書式設定は行わず、範囲単位の書式と条件付き書式で色を付ける (数千ノードのトレースでも COM 呼び出しが一定)。

# 列の配置 (トレースシート)
$script:ColNo = 1; $script:ColName = 2; $script:ColCat = 3; $script:ColStatus = 4; $script:ColHttp = 5
$script:ColStart = 6; $script:ColDur = 7; $script:ColSelf = 8; $script:ColTimeline = 9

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

# Get-XRayCell / Get-XRayRange / Get-XRayAreaRanges (A1 形式の番地で Range を 1 回で取得) は XRayCommon.ps1 にある

function Set-XRayHairlines {
    # 範囲 (R1..R2, C1..C2) の行間に淡い横罫線、下端に濃い罫線を引く
    param($Ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2, $Theme, [switch]$NoBottom)
    $Range = Get-XRayRange $Ws $R1 $C1 $R2 $C2
    if ($R2 -gt $R1) {
        $h = $Range.Borders.Item(12)       # xlInsideHorizontal (1 行だけの範囲には設定しない)
        $h.LineStyle = 1; $h.Weight = 1; $h.Color = $Theme.Hair
    }
    if (-not $NoBottom) {
        $b = $Range.Borders.Item(9)        # xlEdgeBottom
        $b.LineStyle = 1; $b.Weight = 2; $b.Color = $Theme.Rule
    }
}

function Set-XRayHeaderRow {
    param($Range, $Theme)
    $Range.Interior.Color = $Theme.HeaderFill
    $font = $Range.Font   # Font の取得も COM 呼び出しなので 1 回にする
    $font.Color = $Theme.White
    $font.Bold = $true
    $Range.VerticalAlignment = -4108   # xlCenter
}

function Set-XRayNumericHeader {
    # 数値列の見出しを右寄せにして、値 (右に半角 1 つ分の余白: 書式 _)) と右端をそろえる
    param($Range)
    $Range.HorizontalAlignment = -4152   # xlRight
    $Range.IndentLevel = 1
}

function Write-XRaySectionTitle {
    # 見出し: 太字の黒文字 + 下に細い黒罫線 (塗りなし)
    param($Ws, [int]$Row, [string]$Text, [string]$Note, [int]$LastCol, $Theme)
    $c = Get-XRayCell $Ws $Row 1
    $c.Value2 = $Text
    $font = $c.Font
    $font.Bold = $true
    $font.Size = 12
    if ($Note) {
        $n = Get-XRayCell $Ws $Row $script:ColTimeline
        $n.NumberFormat = '@'
        $n.Value2 = $Note
        $font = $n.Font
        $font.Color = $Theme.Sub
        $font.Size = 9
    }
    $line = (Get-XRayRange $Ws $Row 1 $Row $LastCol).Borders.Item(9)
    $line.LineStyle = 1; $line.Weight = 2; $line.Color = $Theme.Ink
    $Ws.Rows.Item($Row).RowHeight = 22
}

function Add-XRayCategoryFormats {
    # 分類ラベル (チップ) の条件付き書式: 分類色の塗り + 白文字
    param($Range, $Theme)
    foreach ($d in (Get-XRayCategoryDefs)) {
        $fill = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        $font = $Theme.White
        if ($d.Key -eq 'Remote') { $font = $Theme.Ink }
        [void](Add-XRayValueFormat -Range $Range -Value $d.Label -Fill $fill -FontColor $font -Bold)
    }
}

function Add-XRayStatusFormats {
    param($Range, $Theme)
    foreach ($k in @('Fault', 'Error', 'Throttle', 'Pending')) {
        [void](Add-XRayValueFormat -Range $Range -Value $k -Fill $Theme.StatusFill[$k] -FontColor $Theme.White -Bold)
    }
    [void](Add-XRayValueFormat -Range $Range -Value 'OK' -Fill $null -FontColor $Theme.Faint)
}

function Add-XRayBarFormats {
    # タイムラインのセル値 (分類コード) に分類色を付ける。値そのものは表示形式 ;;; で隠す。
    param($Range, $Theme)
    foreach ($d in (Get-XRayCategoryDefs)) {
        $col = ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]
        [void](Add-XRayValueFormat -Range $Range -Value $d.Code -Fill $col -FontColor $col)
    }
    [void](Add-XRayValueFormat -Range $Range -Value $script:XRayInProgressCode -Fill $Theme.InProgress -FontColor $Theme.InProgress)
}

function Get-XRayTimelineRow {
    # タイムライン 1 行分の値 (左表 + バー + 右表)
    # 性能: ノードごとに呼ぶため、ConvertTo-CellText / Get-XRayBucketRange / Get-XRayCategoryDef を呼ばずに同じ処理をここで行う
    # (Windows PowerShell 5.1 では関数呼び出しが 1 回 0.1 ms 前後かかり、4,000 ノードで数秒になっていた)。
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
        # 右端の目盛りが隣の「注記」見出しと衝突して切れないよう、残り 3 列未満の位置は省略する
        if ($b % $step -eq 0 -and ($Buckets - $b) -ge 3) { $line.Add((Format-XRayMs ($TotalMs * $b / $Buckets))) } else { $line.Add($null) }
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
    $hr = Write-Rows -Ws $Ws -Row $Row -Col 1 -Rows $hdr -AsText -HeaderRows 1
    Set-XRayHeaderRow $hr $Theme
    $ticks = Get-XRayRange $Ws $Row $script:ColTimeline $Row ($script:ColTimeline + $Buckets - 1)
    $ticks.Font.Bold = $false; $ticks.Font.Size = 8
    $Ws.Rows.Item($Row).RowHeight = 20
    $first = $Row + 1
    if ($Rows.Count -eq 0) { return [pscustomobject]@{ First = $first; Last = $Row } }
    [void](Write-Rows -Ws $Ws -Row $first -Col 1 -Rows $Rows -AsText)
    $last = $first + $Rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $lastCol $Theme
    (Get-XRayRange $Ws $first $script:ColStart $last $script:ColSelf).NumberFormat = '#,##0.0_)'
    Set-XRayNumericHeader (Get-XRayRange $Ws $Row $script:ColStart $Row $script:ColSelf)
    (Get-XRayRange $Ws $Row $script:ColCat $last $script:ColHttp).HorizontalAlignment = -4108
    (Get-XRayRange $Ws $Row 1 $last 1).HorizontalAlignment = -4108
    $tl = Get-XRayRange $Ws $first $script:ColTimeline $last ($script:ColTimeline + $Buckets - 1)
    $tl.NumberFormat = ';;;'   # 分類コードは色だけで見せる
    # 目盛り線
    $step = 5; if ($Buckets -gt 60) { $step = 10 }
    for ($b = 0; $b -lt $Buckets; $b += $step) {
        $t = (Get-XRayRange $Ws $first ($script:ColTimeline + $b) $last ($script:ColTimeline + $b)).Borders.Item(7)
        $t.LineStyle = 1; $t.Weight = 1; $t.Color = $Theme.Rule
    }
    $e = $tl.Borders.Item(10); $e.LineStyle = 1; $e.Weight = 1; $e.Color = $Theme.Rule
    $after = $script:ColTimeline + $Buckets
    $note = Get-XRayRange $Ws $first $after $last $after
    $note.Font.Color = (ConvertTo-ExcelColor 90 90 90)
    $sub = Get-XRayRange $Ws $first ($after + 4) $last ($after + 5)
    $sub.Font.Color = $Theme.Sub
    $sub.Font.Size = 9
    # セグメント行 (サービスの区切り) は太字 + 淡いグレー。連続する行は 1 つの範囲にし、離れた範囲は複数範囲の番地にまとめて
    # 書式を設定する (行ごとに設定すると、セグメントの多いトレースで COM 呼び出しが行数に比例して増える)
    $segAreas = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        if ($Composite -and $i -eq 0) { continue }
        $r = $Rows[$i]
        if ($r.Count -eq 0 -or $null -eq $r[0]) { continue }
        if ($Model.Nodes[[int]$r[0] - 1].Kind -ne 'Segment') { continue }
        $rowNo = $first + $i
        if ($segAreas.Count -gt 0 -and $segAreas[$segAreas.Count - 1][2] -eq $rowNo - 1) { $segAreas[$segAreas.Count - 1][2] = $rowNo }
        else { $segAreas.Add([int[]]@($rowNo, 1, $rowNo, $script:ColSelf)) }
    }
    foreach ($rr in (Get-XRayAreaRanges $Ws $segAreas)) {
        $rr.Interior.Color = $Theme.GroupFill
        $rr.Font.Bold = $true
    }
    if ($Composite) {
        $font = (Get-XRayRange $Ws $first 1 $first $script:ColSelf).Font
        $font.Italic = $true; $font.Color = $Theme.Sub
    }
    return [pscustomobject]@{ First = $first; Last = $last }
}

function Write-TraceSheet {
    param($Wb, $Ws, $Model, [int]$BucketCount, $Theme, [switch]$NoDetails, [switch]$NoIndex, [string]$Region)
    $T = $Theme
    $NB = $BucketCount
    $nodes = $Model.Nodes.ToArray()
    $an = $Model.Analysis
    $byKey = $script:XRayCategoryByKey
    $rx = $script:XRayAnyCtrlRegex
    $rootNode = $null
    $segRoots = @($Model.Roots | Where-Object { $_.Kind -eq 'Segment' -and $null -ne $_.Start } | Sort-Object Start)
    if ($segRoots.Count -gt 0) { $rootNode = $segRoots[0] } elseif ($nodes.Count -gt 0) { $rootNode = $nodes[0] }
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
    # 性能: Where-Object / ForEach-Object のパイプラインと ConvertTo-CellText をノード数 x 項目数だけ回さない (4,000 ノードで数秒かかっていた)
    $segCount = 0; $faults = 0; $errors = 0; $throttles = 0; $pendings = 0
    $serviceSeen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # Select-Object -Unique と同じく大文字小文字を区別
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
        # ConvertTo-CellText -SingleLine と同じ (整形が必要な値だけ関数を呼ぶ)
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
    # Get-OverallStatus と同じ順 (Fault > Throttle > Error > Pending > OK)
    $overall = 'OK'
    if ($faults -gt 0) { $overall = 'Fault' } elseif ($throttles -gt 0) { $overall = 'Throttle' } elseif ($errors -gt 0) { $overall = 'Error' } elseif ($pendings -gt 0) { $overall = 'Pending' }
    $services = $serviceNames -join ', '

    # ---- 列幅: 名前・注記・Origin・URL/SQL は内容の長さに合わせる (長い DB エンドポイントや注記が切れないように)
    $noW = 5.0
    if ($nodes.Count -ge 1000) { $noW = 7.0 } elseif ($nodes.Count -ge 100) { $noW = 6.0 }
    $nameW = Get-XRayFitWidth $nameTexts 38 110 3 -Bold
    $noteW = Get-XRayFitWidth $noteTexts 20 90 3
    $originW = Get-XRayFitWidth $originTexts 20 44 3
    $resW = Get-XRayFitWidth $resTexts 30 110 3
    # 詳細属性の「キー」は D〜H 列にまたがって表示する。タイムラインの「自己[ms]」列が間延びしないよう H 列の上限は 18 に抑える
    # 詳細属性の展開は重い (属性ごとに並べ替え) ため 1 回だけ行い、列幅の計算と「詳細属性」セクションで使い回す
    $detailByNode = [System.Collections.Generic.List[object]]::new()
    $keyMax = 0.0
    $keySeen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    if (-not $NoDetails) {
        foreach ($n in $nodes) {
            $kvs = @(Get-NodeDetailRows $n)
            $detailByNode.Add($kvs)
            foreach ($kv in $kvs) {
                # 同じキー (metadata.default.xxx など) はノード間で繰り返すため、幅は初出のキーだけ測る
                if (-not $keySeen.Add([string]$kv[0])) { continue }
                $w = Get-XRayTextWidth ([string]$kv[0]); if ($w -gt $keyMax) { $keyMax = $w }
            }
        }
    }
    $hW = 11.0
    $spanBase = 9 + 7 + 11 + 11   # D〜G
    if ($keyMax + 3 -gt $spanBase + $hW) { $hW = [math]::Min(18.0, [math]::Ceiling($keyMax + 3 - $spanBase)) }
    $widths = @($noW, $nameW, 13, 9, 7, 11, 11, $hW)
    for ($i = 0; $i -lt $widths.Count; $i++) { $Ws.Columns.Item($i + 1).ColumnWidth = [double]$widths[$i] }
    (Get-XRayRange $Ws 1 $script:ColTimeline 1 ($after - 1)).ColumnWidth = 1.9
    $tailW = @($noteW, $originW, 8, $resW, 18, 18)
    for ($i = 0; $i -lt $tailW.Count; $i++) { $Ws.Columns.Item($after + $i).ColumnWidth = [double]$tailW[$i] }

    # ---- タイトル
    $c = Get-XRayCell $Ws 1 1
    $c.Value2 = 'AWS X-RAY  トレース詳細'
    $font = $c.Font; $font.Size = 9; $font.Color = $T.Sub; $font.Bold = $true
    $c = Get-XRayCell $Ws 2 1
    $c.NumberFormat = '@'
    $c.Value2 = [string](ConvertTo-CellText $Model.TraceId -SingleLine)
    $font = $c.Font; $font.Size = 18; $font.Bold = $true; $font.Color = $T.Ink
    $Ws.Rows.Item(2).RowHeight = 30
    $rootText = ''
    if ($null -ne $rootNode) { $rootText = ('{0} {1}' -f $rootNode.Method, (ConvertTo-CellText $rootNode.Resource -SingleLine)).Trim() }
    # 文中の ms はセルと同じ丸め (Format-XRayMsText)。'{0:#,##0.0}' -f では Index・タイムラインのセルと 0.1 ms ずれることがある
    $subtitle = @((ConvertTo-LocalTimeText $Model.TraceStart), $durationText, $overall, $rootText) | Where-Object { $_ }
    $c = Get-XRayCell $Ws 3 1
    $c.NumberFormat = '@'
    $c.Value2 = [string](ConvertTo-CellText ($subtitle -join '   ·   ') -SingleLine)
    $c.Font.Color = $T.Sub

    # ---- サマリ
    $row = 5
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'サマリ' -LastCol $lastCol -Theme $T
    $row++
    $jsonDur = '(JSON に Duration なし)'
    if ($null -ne $Model.JsonDuration) { $jsonDur = (Format-XRayMsText ($Model.JsonDuration * 1000.0)) + ' ms' }
    $st = $an.Stats
    $fmtStat = {
        param($s)
        # 件数・合計は同じ分類の入れ子を除いた回数 (例: ラッパーの getConnection の内側の getConnection は 1 回と数える)
        if ($s.Events -eq 0) { return '検出なし' }
        if ($s.TimedEvents -eq 0) { return ('{0} 件   所要時間の記録なし' -f $s.Events) }
        $text = '{0} 件   合計 {1} ms   最大 {2} ms' -f $s.Events, (Format-XRayMsText $s.DurationMs), (Format-XRayMsText $s.MaxMs)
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
    # 一覧のバッジは入口セグメントの結果。配下の Fault があると上のステータス (最も重いノード) と食い違う。
    $rootStatusOffset = -1
    if ($null -ne $rootNode -and $rootNode.Status -ne $overall) {
        $rootStatusOffset = $summary.Count
        $summary.Add(@($null, '入口セグメントのステータス', $rootNode.Status))
    }
    if ($an.SelfMissing -gt 0) { $summary.Add(@($null, '自己時間の集計範囲', ('時間範囲が不明な {0} ノードを除外' -f $an.SelfMissing))) }
    $summary.Add(@($null, 'セグメント / サブセグメント', "$segCount / $subCount"))
    $summary.Add(@($null, 'Fault / Error / Throttle (ノード数)', "$faults / $errors / $throttles"))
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
    [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $summary -AsText)
    $sLast = $row + $summary.Count - 1
    $lbl = Get-XRayRange $Ws $row 2 $sLast 2
    $lbl.Font.Color = $T.Sub
    # 値が長い行 (ルートなど) でも罫線が途中で切れないよう、タイムライン表と同じ幅まで引く
    Set-XRayHairlines $Ws $row 2 $sLast ($after - 1) $T -NoBottom
    $statusCell = Get-XRayCell $Ws ($row + $statusRowOffset) 3
    $statusCell.Font.Bold = $true
    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) {
        $statusCell.Interior.Color = $T.StatusFill[$overall]; $statusCell.Font.Color = $T.White
        $statusCell.HorizontalAlignment = -4108
    }
    if ($rootStatusOffset -ge 0) {
        $rootCell = Get-XRayCell $Ws ($row + $rootStatusOffset) 3
        $rootCell.Font.Bold = $true
        $rootCell.HorizontalAlignment = -4108
        if ($rootNode.Status -ne 'OK' -and $T.StatusFill.ContainsKey($rootNode.Status)) {
            $rootCell.Interior.Color = $T.StatusFill[$rootNode.Status]
            $rootCell.Font.Color = $T.White
        } else {
            $rootCell.Font.Color = $T.Faint
        }
    }
    if ($st['DbConnect'].Events -gt 0) {
        $d = Get-XRayCategoryDef 'DbConnect'
        $cc = Get-XRayCell $Ws ($row + $connectRowOffset) 3
        $cc.Font.Bold = $true; $cc.Font.Color = (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2])
    }
    $row = $sLast + 2

    # ---- 処理時間の内訳 (自己時間)
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text '処理時間の内訳 (自己時間)' -Note '自己時間 = 所要時間から子ノードの区間を除いた時間 (並行処理時は合計が全体所要を超えることがあります)。件数 = ノード数。最大 = 1 回の所要時間 (自己時間ではない) の最大。バーは割合。' -LastCol $lastCol -Theme $T
    $row++
    $bh = [System.Collections.Generic.List[object]]::new()
    $bline = @($null, '内容', '分類', $null, '件数', '自己[ms]', '割合', '最大[ms]', '自己時間の割合')
    $bh.Add($bline)
    $hr = Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $bh -AsText -HeaderRows 1
    Set-XRayHeaderRow (Get-XRayRange $Ws $row 1 $row ($after - 1)) $T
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
        # 最大 (1 回の所要時間の最大) もタイムラインの所要[ms] と同じく 3 桁に丸める。丸めないと同じノードの所要と表示が 0.1 ms ずれることがある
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
    [void](Write-Rows -Ws $Ws -Row $bFirst -Col 1 -Rows $brows -AsText)
    $bLast = $bFirst + $brows.Count - 1
    (Get-XRayRange $Ws $bFirst $script:ColTimeline $bLast ($after - 1)).NumberFormat = ';;;'
    (Get-XRayRange $Ws $bFirst 2 ($bLast - 1) 2).Font.Color = $T.Sub
    (Get-XRayRange $Ws $bFirst 5 $bLast 5).NumberFormat = '0_)'
    (Get-XRayRange $Ws $bFirst 6 $bLast 6).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $Ws $bFirst 7 $bLast 7).NumberFormat = '0.0%_)'
    (Get-XRayRange $Ws $bFirst 8 $bLast 8).NumberFormat = '#,##0.0_)'
    Set-XRayNumericHeader (Get-XRayRange $Ws ($bFirst - 1) 5 ($bFirst - 1) 8)
    (Get-XRayCell $Ws ($bFirst - 1) $script:ColTimeline).IndentLevel = 1
    (Get-XRayRange $Ws ($bFirst - 1) 3 $bLast 3).HorizontalAlignment = -4108
    Set-XRayHairlines $Ws $bFirst 1 $bLast ($after - 1) $T
    $tot = Get-XRayRange $Ws $bLast 1 $bLast ($after - 1)
    $tot.Font.Bold = $true
    $tt = $tot.Borders.Item(8); $tt.LineStyle = 1; $tt.Weight = 2; $tt.Color = $T.Rule
    # 分類・状態・バーの条件付き書式は、各セクションの範囲を集めて最後にまとめて付ける (同じルールを範囲ごとに作らない)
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
        [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $none -AsText)
        (Get-XRayCell $Ws $row 2).Font.Bold = $true
        (Get-XRayRange $Ws ($row + 1) 2 ($row + 2) 2).Font.Color = $T.Sub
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
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'セグメント タイムライン' -Note '色 = 分類 (Java / DB クエリ / DB 借り受け / DB 初期接続 / 外部・AWS / 初期化)。薄いグレー = 処理中。' -LastCol $lastCol -Theme $T
    $row++
    $tlRows = [System.Collections.Generic.List[object]]::new()
    $comp = Get-XRayCompositeCodes $Model $NB
    $cline = [System.Collections.Generic.List[object]]::new()
    foreach ($x in @($null, '全体 (各時点で最も時間を占めた処理)', $null, $null, $null, 0.0, $measuredMs, $null)) { $cline.Add($x) }
    for ($b = 0; $b -lt $NB; $b++) { if ($comp[$b] -gt 0) { $cline.Add($comp[$b]) } else { $cline.Add($null) } }
    $tlRows.Add($cline.ToArray())
    foreach ($n in $nodes) { $tlRows.Add((Get-XRayTimelineRow $n $Model $NB)) }
    $tl = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $tlRows -Model $Model -Buckets $NB -Theme $T -Composite
    $tlHeaderRow = $row
    $compRow = Get-XRayRange $Ws $tl.First 1 $tl.First $lastCol
    $cb = $compRow.Borders.Item(9); $cb.LineStyle = 1; $cb.Weight = 2; $cb.Color = $T.Rule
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
    [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $eh -AsText -HeaderRows 1)
    Set-XRayHeaderRow (Get-XRayRange $Ws $row 1 $row $lastCol) $T
    $row++
    $errRows = [System.Collections.Generic.List[object]]::new()
    $IDict = [System.Collections.IDictionary]
    $exIndex = Get-XRayExceptionIndex $nodes
    foreach ($n in $nodes) {
        # Get-NodeErrorRows が行を返すのは、異常ステータスか cause (例外・例外 ID) のあるノードだけ。それ以外は関数を呼ばない (性能)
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
        [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        (Get-XRayCell $Ws $row 2).Font.Color = $T.Sub
    } else {
        [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $errRows -AsText)
        $eLast = $row + $errRows.Count - 1
        Set-XRayHairlines $Ws $eFirst 1 $eLast $lastCol $T
        $font = (Get-XRayRange $Ws $eFirst 6 $eLast 6).Font
        $font.Color = $T.Sub; $font.Size = 9; $font.Italic = $true
        (Get-XRayRange $Ws $eFirst 3 $eLast 4).HorizontalAlignment = -4108
        (Get-XRayRange $Ws $eFirst 1 $eLast 1).HorizontalAlignment = -4108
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
        $dhl = [System.Collections.Generic.List[object]]::new()
        foreach ($x in @('No', '名前', '分類', 'キー', $null, $null, $null, $null, '値')) { $dhl.Add($x) }
        $dh.Add($dhl.ToArray())
        [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $dh -AsText -HeaderRows 1)
        Set-XRayHeaderRow (Get-XRayRange $Ws $row 1 $row $lastCol) $T
        $row++
        $detailRows = [System.Collections.Generic.List[object]]::new()
        $groupRows = [System.Collections.Generic.List[int]]::new()
        for ($ni = 0; $ni -lt $nodes.Count; $ni++) {
            $n = $nodes[$ni]
            $kvs = $detailByNode[$ni]
            $firstOfNode = $true
            foreach ($kv in $kvs) {
                # 性能: 整形が必要な値 (改行・制御文字・長文) だけ ConvertTo-CellText を呼ぶ
                $key = [string]$kv[0]; $val = [string]$kv[1]
                if ($key.Length -gt 32000 -or $rx.IsMatch($key)) { $key = ConvertTo-CellText $key -SingleLine }
                if ($val.Length -gt 32000 -or $rx.IsMatch($val)) { $val = ConvertTo-CellText $val -SingleLine }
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
            [void](Write-Rows -Ws $Ws -Row $dFirst -Col 1 -Rows $detailRows -AsText)
            $dLast = $dFirst + $detailRows.Count - 1
            (Get-XRayRange $Ws $dFirst 2 $dLast 2).Font.Bold = $true
            (Get-XRayRange $Ws $dFirst 4 $dLast 4).Font.Color = $T.Sub
            (Get-XRayRange $Ws $dFirst 3 $dLast 3).HorizontalAlignment = -4108
            (Get-XRayRange $Ws $dFirst 1 $dLast 1).HorizontalAlignment = -4108
            $catAreas.Add([int[]]@($dFirst, 3, $dLast, 3))
            # ノードの区切り線。離れた行を複数範囲の番地にまとめて引く (行ごとに引くと COM 呼び出しがノード数に比例する)。
            # それでも数が多いと時間がかかるため、2,000 ノードを超えるときは省略する
            if ($groupRows.Count -le 2000) {
                $gAreas = [System.Collections.Generic.List[object]]::new()
                foreach ($g in $groupRows) { if ($g -gt 0) { $gAreas.Add([int[]]@(($dFirst + $g), 1, ($dFirst + $g), $lastCol)) } }
                foreach ($gr in (Get-XRayAreaRanges $Ws $gAreas)) {
                    $gl = $gr.Borders.Item(8)
                    $gl.LineStyle = 1; $gl.Weight = 1; $gl.Color = $T.Hair
                }
            }
        }
    }

    # 分類・状態・バーの条件付き書式 (各セクションの範囲を複数範囲の番地にまとめて 1 ルールずつ付ける)
    foreach ($r in (Get-XRayAreaRanges $Ws $catAreas)) { Add-XRayCategoryFormats $r $T }
    foreach ($r in (Get-XRayAreaRanges $Ws $statusAreas)) { Add-XRayStatusFormats $r $T }
    foreach ($r in (Get-XRayAreaRanges $Ws $barAreas)) { Add-XRayBarFormats $r $T }

    # 上部のリンク (Index へ戻る・各セクションへ移動)。HYPERLINK 関数をまとめて書き込む (Hyperlinks.Add はリンクごとに COM 呼び出しが要る)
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
    [void](Write-Rows -Ws $Ws -Row 4 -Col 2 -Rows $linkRows -AsText -FormulaColumns $formulaCols)

    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) { try { $Ws.Tab.Color = $T.StatusFill[$overall] } catch { Write-Verbose $_.Exception.Message } }
    Set-XRaySheetView -Workbook $Wb -Ws $Ws -SplitRow 4 -SplitColumn 2

    $indexSelfMs = @{}
    foreach ($category in @('App', 'DbQuery', 'DbBorrow', 'Remote')) {
        $s = $st[$category]
        if ($s.Count -eq 0 -or $s.SelfCount -gt 0) { $indexSelfMs[$category] = [math]::Round($s.SelfMs, 3) }
    }
    return [pscustomobject]@{
        TraceId = $Model.TraceId; Start = (ConvertTo-LocalTimeText $Model.TraceStart); TotalMs = $measuredMs
        Segments = $segCount; Subsegments = $subCount; Faults = $faults; Errors = $errors; Throttles = $throttles
        Status = $overall; RootUrl = $(if ($null -ne $rootNode) { ConvertTo-CellText $rootNode.Resource -SingleLine } else { '' })
        AppMs = $indexSelfMs['App']; DbQueryMs = $indexSelfMs['DbQuery']; DbBorrowMs = $indexSelfMs['DbBorrow']
        DbConnects = $st['DbConnect'].Events; DbConnectMs = $st['DbConnect'].SelfMs; RemoteMs = $indexSelfMs['Remote']
        TimelineRow = $tlHeaderRow
    }
}

function Write-IndexSheet {
    param($Wb, $Ws, $IndexRows, $Theme, [string]$Region)
    $T = $Theme
    $c = Get-XRayCell $Ws 1 1
    $c.Value2 = 'AWS X-RAY  トレース一覧'
    $c.Font.Size = 9; $c.Font.Color = $T.Sub; $c.Font.Bold = $true
    $c = Get-XRayCell $Ws 2 1
    $c.NumberFormat = '@'
    $c.Value2 = ('{0} トレース' -f $IndexRows.Count)
    $c.Font.Size = 18; $c.Font.Bold = $true
    $Ws.Rows.Item(2).RowHeight = 30
    $c = Get-XRayCell $Ws 3 1
    $c.NumberFormat = '@'
    $c.Value2 = ('作成 {0:yyyy-MM-dd HH:mm}   ·   シート名をクリックすると各トレースへ移動   ·   [ms] は自己時間の合計' -f (Get-Date))
    $c.Font.Color = $T.Sub

    $hr = 5
    $hdr = [System.Collections.Generic.List[object]]::new()
    $hdr.Add(@('No', 'シート', 'トレースID', '開始時刻 (ローカル)', '所要[ms]', '状態', 'Java[ms]', 'DBクエリ[ms]', 'DB借り受け[ms]', 'DB初期接続', '外部/AWS[ms]', 'Seg', 'Sub', 'Fault', 'Error', 'Throttle', 'ルート URL', 'ソースファイル'))
    [void](Write-Rows -Ws $Ws -Row $hr -Col 1 -Rows $hdr -AsText -HeaderRows 1)
    $ncol = 18
    Set-XRayHeaderRow (Get-XRayRange $Ws $hr 1 $hr $ncol) $T
    $Ws.Rows.Item($hr).RowHeight = 22
    if ($IndexRows.Count -eq 0) {
        Set-XRaySheetView -Workbook $Wb -Ws $Ws -SplitRow $hr
        return
    }
    $rows = [System.Collections.Generic.List[object]]::new()
    $n = 1
    foreach ($i in $IndexRows) {
        # シート名の列は各トレースのシートへのリンク (HYPERLINK 関数をまとめて書き込む。Hyperlinks.Add はリンクごとに COM 呼び出しが要る)
        $sheetLink = New-XRayLinkFormula ("#'" + ([string]$i.Sheet).Replace("'", "''") + "'!A1") ([string]$i.Sheet)
        if (-not $sheetLink) { $sheetLink = [string]$i.Sheet }
        $idText = ConvertTo-CellText $i.TraceId -SingleLine
        $idCell = [string]$idText
        $traceUrl = Get-XRayConsoleTraceUrl $Region $i.TraceId
        if ($traceUrl) {
            $idLink = New-XRayLinkFormula $traceUrl $idText
            if ($idLink) { $idCell = $idLink }
        }
        $rows.Add(@($n, $sheetLink, $idCell, $i.Start, $i.TotalMs, $i.Status,
                $i.AppMs, $i.DbQueryMs, $i.DbBorrowMs, $i.DbConnects, $i.RemoteMs,
                $i.Segments, $i.Subsegments, $i.Faults, $i.Errors, $i.Throttles, (ConvertTo-CellText $i.RootUrl -SingleLine), (ConvertTo-CellText $i.Source -SingleLine)))
        $n++
    }
    $first = $hr + 1
    [void](Write-Rows -Ws $Ws -Row $first -Col 1 -Rows $rows -AsText -FormulaColumns @(1, 2))
    $last = $first + $rows.Count - 1
    Set-XRayHairlines $Ws $first 1 $last $ncol $T
    (Get-XRayRange $Ws $first 2 $last 2).Font.Color = $T.Ink
    (Get-XRayRange $Ws $first 5 $last 5).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $Ws $first 7 $last 9).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $Ws $first 11 $last 11).NumberFormat = '#,##0.0_)'
    foreach ($r in (Get-XRayAreaRanges $Ws @([int[]]@($hr, 5, $hr, 5), [int[]]@($hr, 7, $hr, 9), [int[]]@($hr, 11, $hr, 11)))) { Set-XRayNumericHeader $r }
    (Get-XRayRange $Ws $hr 1 $last 1).HorizontalAlignment = -4108
    (Get-XRayRange $Ws $hr 6 $last 6).HorizontalAlignment = -4108
    (Get-XRayRange $Ws $hr 10 $last 16).HorizontalAlignment = -4108
    Add-XRayStatusFormats (Get-XRayRange $Ws $first 6 $last 6) $T
    $d = Get-XRayCategoryDef 'DbConnect'
    [void](Add-XRayValueFormat -Range (Get-XRayRange $Ws $first 10 $last 10) -Value 0 -Operator 5 -Fill (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2]) -FontColor $T.White -Bold)   # 5 = xlGreater
    [void](Add-XRayValueFormat -Range (Get-XRayRange $Ws $first 14 $last 16) -Value 0 -Operator 5 -Fill $null -FontColor $T.StatusFill['Fault'] -Bold)
    [void](Get-XRayRange $Ws $hr 1 $last $ncol).AutoFilter()
    $noW = 5.0
    if ($IndexRows.Count -ge 1000) { $noW = 7.0 } elseif ($IndexRows.Count -ge 100) { $noW = 6.0 }
    $urlW = Get-XRayFitWidth (@('ルート URL') + @($IndexRows | ForEach-Object { $_.RootUrl })) 30 110 3
    $srcW = Get-XRayFitWidth (@('ソースファイル') + @($IndexRows | ForEach-Object { $_.Source })) 20 60 3
    $shW = Get-XRayFitWidth (@('シート') + @($IndexRows | ForEach-Object { $_.Sheet })) 16 34 3
    $iw = @($noW, $shW, 38, 23, 11, 9, 11, 13, 15, 12, 13, 6, 6, 7, 7, 9, $urlW, $srcW)
    # 見出しはオートフィルタのボタン・右寄せの字下げ・太字の分まで収める (固定幅だと「DB借り受け[ms]」などが切れる)
    for ($k = 0; $k -lt $iw.Count; $k++) { $iw[$k] = [math]::Max([double]$iw[$k], (Get-XRayHeaderWidth ([string]$hdr[0][$k]))) }
    for ($k = 0; $k -lt $iw.Count; $k++) { $Ws.Columns.Item($k + 1).ColumnWidth = [double]$iw[$k] }
    Set-XRaySheetView -Workbook $Wb -Ws $Ws -SplitRow $hr
}

function Export-XRayTraceWorkbook {
    # Models: @{ SheetBase; Model } の一覧。Excel: Excel.Application (COM) またはテスト用の模擬。
    param($Excel, $Models, [string]$OutputPath, [int]$Buckets, [switch]$NoIndex, [switch]$NoDetails, [string]$Region)
    $T = Get-XRayTheme
    $wb = New-XRayWorkbook $Excel 1
    Set-XRayWorkbookFont $wb $T
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $indexRows = [System.Collections.Generic.List[object]]::new()
    $firstSheet = $wb.Worksheets.Item(1)
    $indexSheet = $null
    if (-not $NoIndex) { $indexSheet = $firstSheet; $indexSheet.Name = 'Index'; [void]$used.Add('index') }

    $k = 0
    foreach ($item in $Models) {
        if ($k -eq 0 -and $NoIndex) {
            $ws = $firstSheet
        } else {
            $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        }
        $sheetName = ConvertTo-SafeSheetName -Name $item.SheetBase -Used $used
        $ws.Name = $sheetName
        $info = Write-TraceSheet -Wb $wb -Ws $ws -Model $item.Model -BucketCount $Buckets -Theme $T -NoDetails:$NoDetails -NoIndex:$NoIndex -Region $Region
        $info | Add-Member -NotePropertyName Sheet -NotePropertyValue $sheetName
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $item.Model.SourceName
        $indexRows.Add($info)
        Write-Host ("  [出力] シート '{0}' : {1}" -f $sheetName, $item.Model.TraceId)
        $k++
    }
    if ($null -ne $indexSheet) { Write-IndexSheet -Wb $wb -Ws $indexSheet -IndexRows $indexRows -Theme $T -Region $Region }
    $wb.Worksheets.Item(1).Activate()
    $wb.SaveAs($OutputPath, 51)
    return , $wb
}
