# XRayCommon.ps1 - X-Ray調査ツール共通関数 (dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)

function Get-ToolRoot {
    return (Split-Path -Parent $PSScriptRoot)
}

function Get-ToolConfig {
    $cfg = @{ Region = 'ap-northeast-1'; TimelineBuckets = 40 }
    $path = Join-Path (Get-ToolRoot) 'config.psd1'
    if (Test-Path -LiteralPath $path) {
        $user = Import-PowerShellDataFile -LiteralPath $path
        foreach ($k in $user.Keys) { $cfg[$k] = $user[$k] }
    }
    return $cfg
}

# ---------------------------------------------------------------- JSON
function ConvertFrom-JsonText {
    # JavaScriptSerializer を使用: 大文字小文字違いのキーや巨大JSONでも失敗しにくい
    param([Parameter(Mandatory)][string]$Text)
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = [int]::MaxValue
    $ser.RecursionLimit = 1000
    return , $ser.DeserializeObject($Text)
}

function Get-Val {
    param($Dict, [string]$Key)
    if (($Dict -is [System.Collections.IDictionary]) -and $Dict.ContainsKey($Key)) { return $Dict[$Key] }
    return $null
}

function Test-Truthy {
    param($Value)
    if ($Value -is [bool]) { return $Value }
    return $false
}

function ConvertTo-Double {
    param($Value)
    if ($null -eq $Value) { return $null }
    try { return [double]$Value } catch { return $null }
}

function ConvertTo-ScalarText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { if ($Value) { return 'true' } else { return 'false' } }
    if ($Value -is [System.IFormattable]) { return $Value.ToString($null, [System.Globalization.CultureInfo]::InvariantCulture) }
    return [string]$Value
}

# ---------------------------------------------------------------- X-Ray モデル
function Get-TraceObjects {
    # 入力JSON(ルート)から トレース単位の情報を取り出す
    # 対応形式: Raw data({Id,Duration,Segments:[{Id,Document}]}) / BatchGetTraces({Traces:[...]}) / セグメントドキュメント単体 / それらの配列
    param($Root)
    $result = New-Object System.Collections.Generic.List[object]

    $addTrace = {
        param($t)
        $docs = New-Object System.Collections.Generic.List[object]
        foreach ($seg in @(Get-Val $t 'Segments')) {
            if ($null -eq $seg) { continue }
            $d = Get-Val $seg 'Document'
            if ($null -eq $d) { $d = $seg }
            if ($d -is [string]) { $d = ConvertFrom-JsonText $d }
            if ($d -is [System.Collections.IDictionary]) { $docs.Add($d) }
        }
        $result.Add([pscustomobject]@{
                TraceId       = [string](Get-Val $t 'Id')
                Duration      = ConvertTo-Double (Get-Val $t 'Duration')
                LimitExceeded = (Get-Val $t 'LimitExceeded')
                Docs          = $docs
            })
    }

    $items = @($Root)

    $looseDocs = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) {
        if ($item -isnot [System.Collections.IDictionary]) { continue }
        if ($item.ContainsKey('Traces')) {
            foreach ($t in @($item['Traces'])) { & $addTrace $t }
        } elseif ($item.ContainsKey('Segments')) {
            & $addTrace $item
        } elseif ($item.ContainsKey('start_time') -or $item.ContainsKey('trace_id')) {
            $looseDocs.Add($item)
        }
    }
    if ($looseDocs.Count -gt 0) {
        $tid = [string](Get-Val $looseDocs[0] 'trace_id')
        $result.Add([pscustomobject]@{ TraceId = $tid; Duration = $null; LimitExceeded = $null; Docs = $looseDocs })
    }
    if ($result.Count -eq 0) { throw 'X-Rayトレース形式(Segments / Traces / セグメントドキュメント)として認識できません。' }
    return , $result
}

function New-XRayNode {
    param($Doc, [string]$Kind, $Parent, $Nodes)

    $http = Get-Val $Doc 'http'
    $req = Get-Val $http 'request'
    $resp = Get-Val $http 'response'
    $httpStatus = $null
    $rawStatus = Get-Val $resp 'status'
    if ($null -ne $rawStatus) { try { $httpStatus = [int]$rawStatus } catch { $httpStatus = $null } }

    $fault = Test-Truthy (Get-Val $Doc 'fault')
    $err = Test-Truthy (Get-Val $Doc 'error')
    $thr = Test-Truthy (Get-Val $Doc 'throttle')
    if ($Kind -eq 'Segment' -and $null -ne $httpStatus) {
        if ($httpStatus -ge 500) { $fault = $true }
        elseif ($httpStatus -eq 429) { $thr = $true; $err = $true }
        elseif ($httpStatus -ge 400) { $err = $true }
    }
    $status = 'OK'
    if ($fault) { $status = 'Fault' } elseif ($thr) { $status = 'Throttle' } elseif ($err) { $status = 'Error' }

    $origin = Get-Val $Doc 'origin'
    if (-not $origin) { $origin = Get-Val $Doc 'namespace' }

    $aws = Get-Val $Doc 'aws'
    $resource = Get-Val $req 'url'
    if (-not $resource) {
        $op = Get-Val $aws 'operation'
        if ($op) {
            $target = Get-Val $aws 'table_name'
            if (-not $target) { $target = Get-Val $aws 'queue_url' }
            if (-not $target) { $target = Get-Val $aws 'bucket_name' }
            if (-not $target) { $target = Get-Val $aws 'function_name' }
            $resource = [string]$op
            if ($target) { $resource = "$op ($target)" }
        }
    }
    if (-not $resource) { $resource = Get-Val (Get-Val $Doc 'sql') 'sanitized_query' }
    if (-not $resource) { $resource = Get-Val (Get-Val $Doc 'sql') 'url' }
    if (-not $resource) { $resource = Get-Val $Doc 'resource_arn' }

    $node = [pscustomobject]@{
        Id         = [string](Get-Val $Doc 'id')
        ParentId   = [string](Get-Val $Doc 'parent_id')
        Name       = [string](Get-Val $Doc 'name')
        Kind       = $Kind
        Origin     = [string]$origin
        Start      = ConvertTo-Double (Get-Val $Doc 'start_time')
        End        = ConvertTo-Double (Get-Val $Doc 'end_time')
        InProgress = (Test-Truthy (Get-Val $Doc 'in_progress'))
        Status     = $status
        Method     = [string](Get-Val $req 'method')
        HttpStatus = $httpStatus
        Resource   = [string]$resource
        Doc        = $Doc
        Children   = (New-Object System.Collections.Generic.List[object])
        Parent     = $Parent
        Depth      = 0
    }
    $Nodes.Add($node)
    foreach ($sub in @(Get-Val $Doc 'subsegments')) {
        if ($sub -is [System.Collections.IDictionary]) {
            $child = New-XRayNode -Doc $sub -Kind 'Subsegment' -Parent $node -Nodes $Nodes
            $node.Children.Add($child)
        }
    }
    return $node
}

function Add-FlatNode {
    param($Node, [int]$Depth, $Out, $Visited)
    if (-not $Visited.Add($Node)) { return }
    $Node.Depth = $Depth
    $Out.Add($Node)
    foreach ($c in @($Node.Children | Sort-Object Start)) { Add-FlatNode -Node $c -Depth ($Depth + 1) -Out $Out -Visited $Visited }
}

function New-XRayTraceModel {
    param($TraceInfo, [string]$SourceName)

    $nodes = New-Object System.Collections.Generic.List[object]
    $tops = New-Object System.Collections.Generic.List[object]
    foreach ($doc in $TraceInfo.Docs) {
        $kind = 'Segment'
        if ((Get-Val $doc 'type') -eq 'subsegment') { $kind = 'Subsegment' }
        $tops.Add((New-XRayNode -Doc $doc -Kind $kind -Parent $null -Nodes $nodes))
    }

    $idMap = @{}
    foreach ($n in $nodes) { if ($n.Id -and -not $idMap.ContainsKey($n.Id)) { $idMap[$n.Id] = $n } }

    $roots = New-Object System.Collections.Generic.List[object]
    foreach ($t in $tops) {
        if ($t.ParentId -and $idMap.ContainsKey($t.ParentId) -and -not [object]::ReferenceEquals($idMap[$t.ParentId], $t)) {
            $p = $idMap[$t.ParentId]
            $t.Parent = $p
            $p.Children.Add($t)
        } else {
            $roots.Add($t)
        }
    }

    $flat = New-Object System.Collections.Generic.List[object]
    $visited = New-Object 'System.Collections.Generic.HashSet[object]'
    foreach ($r in @($roots | Sort-Object Start)) { Add-FlatNode -Node $r -Depth 0 -Out $flat -Visited $visited }
    foreach ($n in $nodes) { if (-not $visited.Contains($n)) { Add-FlatNode -Node $n -Depth 0 -Out $flat -Visited $visited } }

    $starts = @($flat | Where-Object { $null -ne $_.Start } | ForEach-Object { $_.Start })
    $ends = @($flat | ForEach-Object { if ($null -ne $_.End) { $_.End } elseif ($null -ne $_.Start) { $_.Start } } | Where-Object { $null -ne $_ })
    $traceStart = $null; $traceEnd = $null
    if ($starts.Count -gt 0) { $traceStart = ($starts | Measure-Object -Minimum).Minimum }
    if ($ends.Count -gt 0) { $traceEnd = ($ends | Measure-Object -Maximum).Maximum }
    $totalMs = 0.0
    if ($null -ne $traceStart -and $null -ne $traceEnd) { $totalMs = ($traceEnd - $traceStart) * 1000.0 }

    $traceId = $TraceInfo.TraceId
    if (-not $traceId) { $traceId = [string](Get-Val $TraceInfo.Docs[0] 'trace_id') }

    return [pscustomobject]@{
        SourceName    = $SourceName
        TraceId       = $traceId
        JsonDuration  = $TraceInfo.Duration
        LimitExceeded = $TraceInfo.LimitExceeded
        Nodes         = $flat
        Roots         = $roots
        TraceStart    = $traceStart
        TotalMs       = $totalMs
    }
}

function ConvertTo-LocalTimeText {
    param($Epoch, [switch]$Utc)
    if ($null -eq $Epoch) { return '' }
    $dt = [DateTimeOffset]::FromUnixTimeMilliseconds([long][math]::Round($Epoch * 1000)).UtcDateTime
    if (-not $Utc) { $dt = $dt.ToLocalTime() }
    return $dt.ToString('yyyy-MM-dd HH:mm:ss.fff', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Add-FlatRows {
    # 辞書/配列を「キーパス, 値」の行へ展開する
    param([string]$Prefix, $Value, $Rows)
    if ($Value -is [System.Collections.IDictionary]) {
        if ($Value.Count -eq 0) { $Rows.Add(@($Prefix, '{}')); return }
        foreach ($k in $Value.Keys) {
            $p = [string]$k
            if ($Prefix) { $p = "$Prefix.$k" }
            Add-FlatRows -Prefix $p -Value $Value[$k] -Rows $Rows
        }
    } elseif (($Value -is [System.Collections.IEnumerable]) -and -not ($Value -is [string])) {
        $items = @($Value)
        if ($items.Count -eq 0) { $Rows.Add(@($Prefix, '[]')); return }
        $complex = @($items | Where-Object { ($_ -is [System.Collections.IDictionary]) -or (($_ -is [System.Collections.IEnumerable]) -and -not ($_ -is [string])) })
        if ($complex.Count -eq 0) {
            $Rows.Add(@($Prefix, (($items | ForEach-Object { ConvertTo-ScalarText $_ }) -join ', ')))
        } else {
            for ($i = 0; $i -lt $items.Count; $i++) { Add-FlatRows -Prefix "$Prefix[$i]" -Value $items[$i] -Rows $Rows }
        }
    } else {
        $Rows.Add(@($Prefix, (ConvertTo-ScalarText $Value)))
    }
}

function Get-NodeDetailRows {
    param($Node)
    $skip = @('id', 'parent_id', 'name', 'start_time', 'end_time', 'subsegments', 'trace_id', 'type', 'cause')
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($k in $Node.Doc.Keys) {
        if ($skip -contains [string]$k) { continue }
        Add-FlatRows -Prefix ([string]$k) -Value $Node.Doc[$k] -Rows $rows
    }
    return $rows
}

function Get-NodeErrorRows {
    # 戻り値: @{ Type; Message; Stack } の配列。異常ノードのみ。
    param($Node)
    $out = New-Object System.Collections.Generic.List[object]
    if ($Node.Status -eq 'OK') { return $out }
    $cause = Get-Val $Node.Doc 'cause'
    $found = $false
    if ($cause -is [System.Collections.IDictionary]) {
        foreach ($ex in @(Get-Val $cause 'exceptions')) {
            if ($ex -isnot [System.Collections.IDictionary]) { continue }
            $found = $true
            $frames = @()
            foreach ($f in @(Get-Val $ex 'stack' | Select-Object -First 8)) {
                if ($f -is [System.Collections.IDictionary]) {
                    $frames += ('{0} ({1}:{2})' -f (Get-Val $f 'label'), (Get-Val $f 'path'), (Get-Val $f 'line'))
                }
            }
            $type = [string](Get-Val $ex 'type')
            if (-not $type) { $type = $Node.Status }
            $message = [regex]::Replace([string](Get-Val $ex 'message'), '\s+', ' ')
            $out.Add([pscustomobject]@{
                    Type    = $type
                    Message = $message
                    Stack   = ($frames -join ' <- ')
                })
        }
    }
    if (-not $found) {
        $msg = ''
        if ($null -ne $Node.HttpStatus) { $msg = "HTTP $($Node.HttpStatus)" }
        if ($cause -is [string]) { $msg = ("$msg cause=$cause").Trim() }
        $out.Add([pscustomobject]@{ Type = $Node.Status; Message = $msg; Stack = '' })
    }
    return $out
}

# ---------------------------------------------------------------- Excel 共通
function New-ExcelApplication {
    try {
        $xl = New-Object -ComObject Excel.Application
    } catch {
        throw "Excelを起動できませんでした。Windows版Excelがインストールされているか確認してください。 詳細: $($_.Exception.Message)"
    }
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    return $xl
}

function Close-ExcelApplication {
    param($Excel, $Workbook)
    try { if ($null -ne $Workbook) { $Workbook.Close($false) } } catch { Write-Verbose $_.Exception.Message }
    try { if ($null -ne $Excel) { $Excel.Quit() } } catch { Write-Verbose $_.Exception.Message }
    if ($null -ne $Workbook) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Workbook) }
    if ($null -ne $Excel) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

function ConvertTo-CellText {
    # 長すぎないよう / 制御文字を除去してセル用文字列にする (数式化は Write-Rows -AsText で防止)
    param($Value)
    if ($null -eq $Value) { return '' }
    $s = [string]$Value
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    if ($s.Length -gt 32000) { $s = $s.Substring(0, 32000) + '...(truncated)' }
    return $s
}

function Write-Rows {
    # object[] の配列を (Row,Col) 起点で一括書き込みし、書き込んだ Range を返す
    param($Ws, [int]$Row, [int]$Col, $Rows, [switch]$AsText)
    # 注意: この環境では @(List[object]) が失敗するため ToArray() を使う
    if ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() } else { $list = @($Rows) }
    if ($list.Count -eq 0) { return $null }
    $maxC = 0
    foreach ($r in $list) { if ($r.Count -gt $maxC) { $maxC = $r.Count } }
    $arr = New-Object 'object[,]' $list.Count, $maxC
    for ($i = 0; $i -lt $list.Count; $i++) {
        $r = $list[$i]
        for ($j = 0; $j -lt $r.Count; $j++) {
            $v = $r[$j]
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal])) { $v = [double]$v }
            $arr[$i, $j] = $v
        }
    }
    $rng = $Ws.Range($Ws.Cells.Item($Row, $Col), $Ws.Cells.Item($Row + $list.Count - 1, $Col + $maxC - 1))
    # AsText: 日付・数値・TRUE/FALSE への自動変換を防ぐため、書き込み前に書式を文字列にする
    if ($AsText) { $rng.NumberFormat = '@' }
    $rng.Value2 = $arr
    return , $rng
}

function ConvertTo-ExcelColor {
    param([int]$R, [int]$G, [int]$B)
    return ($R + ($G * 256) + ($B * 65536))
}

function ConvertTo-SafeSheetName {
    param([string]$Name, $Used)
    $n = ($Name -replace '[\\/\?\*\[\]:'']', '_').Trim()
    if (-not $n) { $n = 'Sheet' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31) }
    $base = $n; $i = 2
    while ($Used -contains $n.ToLowerInvariant()) {
        $suffix = "_$i"
        $n = $base
        if ($n.Length + $suffix.Length -gt 31) { $n = $n.Substring(0, 31 - $suffix.Length) }
        $n = $n + $suffix
        $i++
    }
    [void]$Used.Add($n.ToLowerInvariant())
    return $n
}
