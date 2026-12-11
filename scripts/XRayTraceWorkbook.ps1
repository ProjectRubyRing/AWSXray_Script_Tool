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
    param($Nodes)
    $order = @('Fault', 'Throttle', 'Error', 'Pending')
    foreach ($s in $order) { if (@($Nodes | Where-Object { $_.Status -eq $s }).Count -gt 0) { return $s } }
    return 'OK'
}

function Get-XRayCell { param($Ws, [int]$R, [int]$C) return , $Ws.Cells.Item($R, $C) }
function Get-XRayRange { param($Ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2) return , $Ws.Range($Ws.Cells.Item($R1, $C1), $Ws.Cells.Item($R2, $C2)) }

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
    $Range.Font.Color = $Theme.White
    $Range.Font.Bold = $true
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
    $c.Font.Bold = $true
    $c.Font.Size = 12
    if ($Note) {
        $n = Get-XRayCell $Ws $Row $script:ColTimeline
        $n.NumberFormat = '@'
        $n.Value2 = $Note
        $n.Font.Color = $Theme.Sub
        $n.Font.Size = 9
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
    param($Node, $Model, [int]$Buckets)
    $total = [double]$Model.TotalMs
    $def = Get-XRayCategoryDef $Node.Category
    $startMs = $null
    # バーの位置は表示用の丸め前の区間で決める。
    if ($null -ne $Model.TraceStart -and $null -ne $Node.Start) { $startMs = ($Node.Start - $Model.TraceStart) * 1000.0 }
    $durMs = $null; if ($null -ne $Node.DurationMs) { $durMs = [math]::Round($Node.DurationMs, 3) }
    $selfMs = $null; if ($null -ne $Node.SelfMs) { $selfMs = [math]::Round($Node.SelfMs, 3) }
    $prefix = ''
    if ($Node.Depth -gt 0) { $prefix = ('  ' * ($Node.Depth - 1)) + '└ ' }
    $http = $null; if ($null -ne $Node.HttpStatus) { $http = [string]$Node.HttpStatus }
    $vals = [System.Collections.Generic.List[object]]::new()
    $vals.Add($Node.Row)
    $vals.Add((ConvertTo-CellText ($prefix + $Node.Name) -SingleLine))
    $vals.Add($def.Label)
    $vals.Add($Node.Status)
    $vals.Add($http)
    if ($null -eq $startMs) { $vals.Add($null) } else { $vals.Add([math]::Round($startMs, 3)) }
    $vals.Add($durMs); $vals.Add($selfMs)

    $bars = [object[]]::new($Buckets)
    if ($null -ne $startMs -and ($null -eq $Node.End -or $null -ne $Node.DurationMs)) {
        if ($total -gt 0) {
            if ($null -ne $durMs) {
                $r = Get-XRayBucketRange $startMs (($Node.End - $Model.TraceStart) * 1000.0) $total $Buckets
                for ($b = $r[0]; $b -le $r[1]; $b++) { $bars[$b] = $def.Code }
            } else {
                # 処理中 (end_time なし): 開始列は分類色、以降トレース終端まで薄色
                $r = Get-XRayBucketRange $startMs $total $total $Buckets
                $bars[$r[0]] = $def.Code
                for ($b = $r[0] + 1; $b -le $r[1]; $b++) { $bars[$b] = $script:XRayInProgressCode }
            }
        } else {
            $bars[0] = $def.Code
        }
    }
    foreach ($x in $bars) { $vals.Add($x) }
    $vals.Add((ConvertTo-CellText $Node.Note -SingleLine))
    $vals.Add((ConvertTo-CellText $Node.Origin -SingleLine))
    $vals.Add((ConvertTo-CellText $Node.Method -SingleLine))
    $vals.Add((ConvertTo-CellText $Node.Resource -SingleLine))
    $vals.Add((ConvertTo-CellText $Node.Id -SingleLine))
    $vals.Add((ConvertTo-CellText $Node.ParentId -SingleLine))
    return , $vals.ToArray()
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
    # セグメント行 (サービスの区切り) は太字 + 淡いグレー
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $kind = $null
        if ($Composite -and $i -eq 0) { $kind = 'Composite' }
        elseif ($Rows[$i].Count -gt 0 -and $null -ne $Rows[$i][0]) {
            $n = $Model.Nodes[[int]$Rows[$i][0] - 1]
            if ($n.Kind -eq 'Segment') { $kind = 'Segment' }
        }
        if ($kind) {
            $rr = Get-XRayRange $Ws ($first + $i) 1 ($first + $i) $script:ColSelf
            if ($kind -eq 'Segment') { $rr.Interior.Color = $Theme.GroupFill; $rr.Font.Bold = $true }
            else { $rr.Font.Italic = $true; $rr.Font.Color = $Theme.Sub }
        }
    }
    return [pscustomobject]@{ First = $first; Last = $last }
}

function Write-TraceSheet {
    param($Wb, $Ws, $Model, [int]$BucketCount, $Theme, [switch]$NoDetails, [switch]$NoIndex)
    $T = $Theme
    $NB = $BucketCount
    $nodes = $Model.Nodes.ToArray()
    $an = $Model.Analysis
    $segCount = @($nodes | Where-Object { $_.Kind -eq 'Segment' }).Count
    $subCount = $nodes.Count - $segCount
    $faults = @($nodes | Where-Object { $_.Status -eq 'Fault' }).Count
    $errors = @($nodes | Where-Object { $_.Status -eq 'Error' }).Count
    $throttles = @($nodes | Where-Object { $_.Status -eq 'Throttle' }).Count
    $overall = Get-OverallStatus $nodes
    $rootNode = $null
    $segRoots = @($Model.Roots | Where-Object { $_.Kind -eq 'Segment' -and $null -ne $_.Start } | Sort-Object Start)
    if ($segRoots.Count -gt 0) { $rootNode = $segRoots[0] } elseif ($nodes.Count -gt 0) { $rootNode = $nodes[0] }
    $services = (@($nodes | Where-Object { $_.Kind -eq 'Segment' } | ForEach-Object { $_.Name } | Select-Object -Unique) -join ', ')
    $total = [double]$Model.TotalMs
    $after = $script:ColTimeline + $NB
    $lastCol = $after + 5

    # ---- 列幅: 名前・注記・Origin・URL/SQL は内容の長さに合わせる (長い DB エンドポイントや注記が切れないように)
    $breakdownTotalLabel = '合計 (自己時間の和)'
    $nameTexts = [System.Collections.Generic.List[string]]::new()
    $nameTexts.Add('名前 (親子関係を └ で表示)')
    $nameTexts.Add($breakdownTotalLabel)
    foreach ($d in (Get-XRayCategoryDefs)) { $nameTexts.Add($d.Description) }
    foreach ($n in $nodes) {
        $pf = ''; if ($n.Depth -gt 0) { $pf = ('  ' * ($n.Depth - 1)) + '└ ' }
        $nameTexts.Add((ConvertTo-CellText ($pf + $n.Name) -SingleLine))
    }
    $noW = 5.0
    if ($nodes.Count -ge 1000) { $noW = 7.0 } elseif ($nodes.Count -ge 100) { $noW = 6.0 }
    $nameW = Get-XRayFitWidth $nameTexts 38 110 3 -Bold
    $noteW = Get-XRayFitWidth (@('注記') + @($nodes | ForEach-Object { ConvertTo-CellText $_.Note -SingleLine })) 20 90 3
    $originW = Get-XRayFitWidth (@('Origin / Namespace') + @($nodes | ForEach-Object { ConvertTo-CellText $_.Origin -SingleLine })) 20 44 3
    $resW = Get-XRayFitWidth (@('URL / SQL / 操作') + @($nodes | ForEach-Object { ConvertTo-CellText $_.Resource -SingleLine })) 30 110 3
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
    $c.Font.Size = 9; $c.Font.Color = $T.Sub; $c.Font.Bold = $true
    $c = Get-XRayCell $Ws 2 1
    $c.NumberFormat = '@'
    $c.Value2 = [string](ConvertTo-CellText $Model.TraceId -SingleLine)
    $c.Font.Size = 18; $c.Font.Bold = $true; $c.Font.Color = $T.Ink
    $Ws.Rows.Item(2).RowHeight = 30
    $rootText = ''
    if ($null -ne $rootNode) { $rootText = ('{0} {1}' -f $rootNode.Method, (ConvertTo-CellText $rootNode.Resource -SingleLine)).Trim() }
    $subtitle = @((ConvertTo-LocalTimeText $Model.TraceStart), ('{0:#,##0.0} ms' -f $total), $overall, $rootText) | Where-Object { $_ }
    $c = Get-XRayCell $Ws 3 1
    $c.NumberFormat = '@'
    $c.Value2 = [string](ConvertTo-CellText ($subtitle -join '   ·   ') -SingleLine)
    $c.Font.Color = $T.Sub

    # ---- サマリ
    $row = 5
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'サマリ' -LastCol $lastCol -Theme $T
    $row++
    $jsonDur = '(JSON に Duration なし)'
    if ($null -ne $Model.JsonDuration) { $jsonDur = '{0:#,##0.0} ms' -f ($Model.JsonDuration * 1000.0) }
    $st = $an.Stats
    $fmtStat = {
        param($s)
        # 件数・合計は同じ分類の入れ子を除いた回数 (例: ラッパーの getConnection の内側の getConnection は 1 回と数える)
        if ($s.Events -eq 0) { return '検出なし' }
        if ($s.TimedEvents -eq 0) { return ('{0} 件   所要時間の記録なし' -f $s.Events) }
        $text = '{0} 件   合計 {1:#,##0.0} ms   最大 {2:#,##0.0} ms' -f $s.Events, $s.DurationMs, $s.MaxMs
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
    $summary.Add(@($null, '所要時間 (セグメントから算出)', ('{0:#,##0.0} ms' -f $total)))
    $summary.Add(@($null, '所要時間 (JSON の Duration)', $jsonDur))
    $statusRowOffset = $summary.Count
    $summary.Add(@($null, 'ステータス', $overall))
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
    if ($st['DbConnect'].Events -gt 0) {
        $d = Get-XRayCategoryDef 'DbConnect'
        $cc = Get-XRayCell $Ws ($row + $connectRowOffset) 3
        $cc.Font.Bold = $true; $cc.Font.Color = (ConvertTo-ExcelColor $d.Rgb[0] $d.Rgb[1] $d.Rgb[2])
    }
    $row = $sLast + 2

    # ---- 処理時間の内訳 (自己時間)
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text '処理時間の内訳 (自己時間)' -Note '自己時間 = 所要時間から子ノードの区間を除いた時間 (並行処理時は合計が全体所要を超えることがあります)。件数 = ノード数。バーは割合。' -LastCol $lastCol -Theme $T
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
        $line = [System.Collections.Generic.List[object]]::new()
        $line.Add($null); $line.Add($d.Description); $line.Add($d.Label); $line.Add($null)
        $line.Add($s.Count)
        $line.Add($selfMs); $line.Add($pct); $line.Add($s.MaxMs)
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
    Add-XRayCategoryFormats (Get-XRayRange $Ws $bFirst $script:ColCat ($bLast - 1) $script:ColCat) $T
    Add-XRayBarFormats (Get-XRayRange $Ws $bFirst $script:ColTimeline ($bLast - 1) ($after - 1)) $T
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
        Add-XRayCategoryFormats (Get-XRayRange $Ws $ev.First $script:ColCat $ev.Last $script:ColCat) $T
        Add-XRayStatusFormats (Get-XRayRange $Ws $ev.First $script:ColStatus $ev.Last $script:ColStatus) $T
        Add-XRayBarFormats (Get-XRayRange $Ws $ev.First $script:ColTimeline $ev.Last ($after - 1)) $T
        $row = $ev.Last + 2
    }

    # ---- タイムライン
    $timelineSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'セグメント タイムライン' -Note '色 = 分類 (Java / DB クエリ / DB 借り受け / DB 初期接続 / 外部・AWS / 初期化)。薄いグレー = 処理中。' -LastCol $lastCol -Theme $T
    $row++
    $tlRows = [System.Collections.Generic.List[object]]::new()
    $comp = Get-XRayCompositeCodes $Model $NB
    $cline = [System.Collections.Generic.List[object]]::new()
    foreach ($x in @($null, '全体 (各時点で最も時間を占めた処理)', $null, $null, $null, 0.0, [math]::Round($total, 3), $null)) { $cline.Add($x) }
    for ($b = 0; $b -lt $NB; $b++) { if ($comp[$b] -gt 0) { $cline.Add($comp[$b]) } else { $cline.Add($null) } }
    $tlRows.Add($cline.ToArray())
    foreach ($n in $nodes) { $tlRows.Add((Get-XRayTimelineRow $n $Model $NB)) }
    $tl = Write-XRayTimelineTable -Ws $Ws -Row $row -Rows $tlRows -Model $Model -Buckets $NB -Theme $T -Composite
    $tlHeaderRow = $row
    $compRow = Get-XRayRange $Ws $tl.First 1 $tl.First $lastCol
    $cb = $compRow.Borders.Item(9); $cb.LineStyle = 1; $cb.Weight = 2; $cb.Color = $T.Rule
    Add-XRayCategoryFormats (Get-XRayRange $Ws $tl.First $script:ColCat $tl.Last $script:ColCat) $T
    Add-XRayStatusFormats (Get-XRayRange $Ws $tl.First $script:ColStatus $tl.Last $script:ColStatus) $T
    Add-XRayBarFormats (Get-XRayRange $Ws $tl.First $script:ColTimeline $tl.Last ($after - 1)) $T
    $row = $tl.Last + 2

    # ---- エラー / 例外
    $errorSection = $row
    Write-XRaySectionTitle -Ws $Ws -Row $row -Text 'エラー / 例外' -Note 'Fault・Error・Throttle のノードと、例外 (cause) が記録されたノード。No はタイムラインの No。' -LastCol $lastCol -Theme $T
    $row++
    $eh = [System.Collections.Generic.List[object]]::new()
    $eh.Add(@('No', '名前', '分類', '状態', '例外タイプ : メッセージ  (次の行: スタック 上位8)'))
    [void](Write-Rows -Ws $Ws -Row $row -Col 1 -Rows $eh -AsText -HeaderRows 1)
    Set-XRayHeaderRow (Get-XRayRange $Ws $row 1 $row $lastCol) $T
    $row++
    $errRows = [System.Collections.Generic.List[object]]::new()
    foreach ($n in $nodes) {
        foreach ($e in @(Get-NodeErrorRows $n)) {
            $msg = $e.Type
            if ($e.Message) { $msg = '{0} : {1}' -f $e.Type, $e.Message }
            $errRows.Add(@($n.Row, (ConvertTo-CellText $n.Name -SingleLine), (Get-XRayCategoryDef $n.Category).Label, $n.Status, (ConvertTo-CellText $msg -SingleLine)))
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
        $stk = Get-XRayRange $Ws $eFirst 6 $eLast 6
        $stk.Font.Color = $T.Sub; $stk.Font.Size = 9; $stk.Font.Italic = $true
        (Get-XRayRange $Ws $eFirst 3 $eLast 4).HorizontalAlignment = -4108
        (Get-XRayRange $Ws $eFirst 1 $eLast 1).HorizontalAlignment = -4108
        Add-XRayCategoryFormats (Get-XRayRange $Ws $eFirst 3 $eLast 3) $T
        Add-XRayStatusFormats (Get-XRayRange $Ws $eFirst 4 $eLast 4) $T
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
                if ($key.Length -gt 32000 -or $script:XRayAnyCtrlRegex.IsMatch($key)) { $key = ConvertTo-CellText $key -SingleLine }
                if ($val.Length -gt 32000 -or $script:XRayAnyCtrlRegex.IsMatch($val)) { $val = ConvertTo-CellText $val -SingleLine }
                if ($firstOfNode) {
                    $groupRows.Add($detailRows.Count)
                    $detailRows.Add(@($n.Row, (ConvertTo-CellText $n.Name -SingleLine), (Get-XRayCategoryDef $n.Category).Label, $key, $null, $null, $null, $null, $val))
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
            Add-XRayCategoryFormats (Get-XRayRange $Ws $dFirst 3 $dLast 3) $T
            # ノードの区切り線 (ノード数が多いときは COM 呼び出しを抑えるため省略)
            if ($groupRows.Count -le 400) {
                foreach ($g in $groupRows) {
                    if ($g -eq 0) { continue }
                    $gl = (Get-XRayRange $Ws ($dFirst + $g) 1 ($dFirst + $g) $lastCol).Borders.Item(8)
                    $gl.LineStyle = 1; $gl.Weight = 1; $gl.Color = $T.Hair
                }
            }
        }
    }

    $sheetAddress = "'" + $Ws.Name.Replace("'", "''") + "'!"
    if (-not $NoIndex) {
        [void]$Ws.Hyperlinks.Add((Get-XRayCell $Ws 4 2), '', "'Index'!A1", 'トレース一覧へ戻る', 'Index に戻る')
    }
    $sectionLinks = @(
        @{ Column = 3; Row = $timelineSection; Label = 'タイムライン' },
        @{ Column = 4; Row = $dbSection; Label = 'DB接続' },
        @{ Column = 5; Row = $errorSection; Label = '例外' }
    )
    if (-not $NoDetails) { $sectionLinks += @{ Column = 6; Row = $detailSection; Label = '詳細属性' } }
    foreach ($section in $sectionLinks) {
        [void]$Ws.Hyperlinks.Add((Get-XRayCell $Ws 4 $section.Column), '', ($sheetAddress + 'A' + $section.Row), $section.Label, $section.Label)
    }

    if ($overall -ne 'OK' -and $T.StatusFill.ContainsKey($overall)) { try { $Ws.Tab.Color = $T.StatusFill[$overall] } catch { Write-Verbose $_.Exception.Message } }
    Set-XRaySheetView -Workbook $Wb -Ws $Ws -SplitRow 4 -SplitColumn 2

    $indexSelfMs = @{}
    foreach ($category in @('App', 'DbQuery', 'DbBorrow', 'Remote')) {
        $s = $st[$category]
        if ($s.Count -eq 0 -or $s.SelfCount -gt 0) { $indexSelfMs[$category] = [math]::Round($s.SelfMs, 3) }
    }
    return [pscustomobject]@{
        TraceId = $Model.TraceId; Start = (ConvertTo-LocalTimeText $Model.TraceStart); TotalMs = [math]::Round($total, 3)
        Segments = $segCount; Subsegments = $subCount; Faults = $faults; Errors = $errors; Throttles = $throttles
        Status = $overall; RootUrl = $(if ($null -ne $rootNode) { ConvertTo-CellText $rootNode.Resource -SingleLine } else { '' })
        AppMs = $indexSelfMs['App']; DbQueryMs = $indexSelfMs['DbQuery']; DbBorrowMs = $indexSelfMs['DbBorrow']
        DbConnects = $st['DbConnect'].Events; DbConnectMs = $st['DbConnect'].SelfMs; RemoteMs = $indexSelfMs['Remote']
        TimelineRow = $tlHeaderRow
    }
}

function Write-IndexSheet {
    param($Wb, $Ws, $IndexRows, $Theme)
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
        $rows.Add(@($n, $i.Sheet, (ConvertTo-CellText $i.TraceId -SingleLine), $i.Start, $i.TotalMs, $i.Status,
                $i.AppMs, $i.DbQueryMs, $i.DbBorrowMs, $i.DbConnects, $i.RemoteMs,
                $i.Segments, $i.Subsegments, $i.Faults, $i.Errors, $i.Throttles, (ConvertTo-CellText $i.RootUrl -SingleLine), (ConvertTo-CellText $i.Source -SingleLine)))
        $n++
    }
    $first = $hr + 1
    [void](Write-Rows -Ws $Ws -Row $first -Col 1 -Rows $rows -AsText)
    $last = $first + $rows.Count - 1
    for ($j = 0; $j -lt $IndexRows.Count; $j++) {
        $target = ("'{0}'!A{1}" -f $IndexRows[$j].Sheet.Replace("'", "''"), 1)
        [void]$Ws.Hyperlinks.Add((Get-XRayCell $Ws ($first + $j) 2), '', $target, 'このトレースのシートを開く', [string]$IndexRows[$j].Sheet)
    }
    Set-XRayHairlines $Ws $first 1 $last $ncol $T
    (Get-XRayRange $Ws $first 2 $last 2).Font.Color = $T.Ink
    (Get-XRayRange $Ws $first 5 $last 5).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $Ws $first 7 $last 9).NumberFormat = '#,##0.0_)'
    (Get-XRayRange $Ws $first 11 $last 11).NumberFormat = '#,##0.0_)'
    foreach ($c in @(5, 7, 8, 9, 11)) { Set-XRayNumericHeader (Get-XRayCell $Ws $hr $c) }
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
    param($Excel, $Models, [string]$OutputPath, [int]$Buckets, [switch]$NoIndex, [switch]$NoDetails)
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
        $info = Write-TraceSheet -Wb $wb -Ws $ws -Model $item.Model -BucketCount $Buckets -Theme $T -NoDetails:$NoDetails -NoIndex:$NoIndex
        $info | Add-Member -NotePropertyName Sheet -NotePropertyValue $sheetName
        $info | Add-Member -NotePropertyName Source -NotePropertyValue $item.Model.SourceName
        $indexRows.Add($info)
        Write-Host ("  [出力] シート '{0}' : {1}" -f $sheetName, $item.Model.TraceId)
        $k++
    }
    if ($null -ne $indexSheet) { Write-IndexSheet -Wb $wb -Ws $indexSheet -IndexRows $indexRows -Theme $T }
    $wb.Worksheets.Item(1).Activate()
    $wb.SaveAs($OutputPath, 51)
    return , $wb
}
