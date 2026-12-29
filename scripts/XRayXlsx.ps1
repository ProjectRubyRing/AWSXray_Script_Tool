# XRayXlsx.ps1 - 外部依存なしの OpenXML (.xlsx) 直接生成エンジン (XRayCommon.ps1 から dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 特徴:
#  - Excel COM (Excel.Application) を起動せず、.NET 標準の System.IO.Compression.ZipArchive で本物の .xlsx を生成する。
#  - Windows PowerShell 5.1 / PowerShell 7 のどちらでも同じ .xlsx を高速に生成でき、COM の 0x80080005・
#    他ブック編集中の RPC_E_CALL_REJECTED・ロケール依存書式・先頭アポストロフィ除去などの問題を根本解消する。
#  - シートデータの XML 書き出しには C# (XRayNative.ps1) の高速シリアライザを使用し、C# コンパイルが制限された
#    環境 (AppLocker 等) でも純 PowerShell (.NET BCL のみ) へ自動でフォールバックして同一の .xlsx を生成する。

# 性能: Add-Type -AssemblyName は 1 回目に 0.2〜0.3 秒かかる (コンパイラなどの読み込み)。必要なのは .NET 標準のアセンブリだけなので直接読み込む。
# PowerShell 7 は型名から自動で読み込むので、この行では何もしない
if (-not ('System.IO.Compression.ZipArchive' -as [type])) {
    [void][System.Reflection.Assembly]::Load('System.IO.Compression, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')
}

$script:XlsxXmlEscapeRx = [regex]::new('_x([0-9A-Fa-f]{4})_')
# XML 1.0 で使えない文字 (制御文字・U+FFFE / U+FFFF・片方だけのサロゲート)
$script:XlsxInvalidCharRx = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:XlsxHexCache = @{}   # 色 (Excel の整数値) → "RRGGBB"。図形・書式で同じ十数色を何度も使う
$script:XlsxSerializerReady = $null

# ---------------------------------------------------------------- 図形 (DrawingML)
# 位置はシート左上からのピクセル (96 dpi) で指定し、保存時に列幅・行の高さからセル + オフセットの位置へ換算する。
# 円や文字枠は左上のセルだけに固定して大きさを EMU で持つ (oneCellAnchor)。列幅の見積もりが実際と少し違っても円が楕円にならない。
$script:XlsxEmuPerPx = 9525
# 列幅 (文字数) → ピクセルの換算に使う、ブックの標準フォントの最大数字幅 (Excel の定義: 数字 0〜9 の幅の最大。96 dpi の整数ピクセル)。
# フォントの数字の幅 (1 em に対する割合) から求める。System.Drawing で実測しないので、実行する PC のフォントで出力が変わらない。
#  Meiryo UI: 0.621 em (図の字幅表 XRayMapGlyphW の数字と同じ)。10 pt (13.33 px) で 8.28 → 8 px
#  Calibri:   0.507 em。11 pt (14.67 px) で 7.44 → 7 px (Excel の既定のブックと同じ)
# 数字の幅が分からないフォントは 8 px とする。
$script:XlsxDigitEm = @{ 'Meiryo UI' = 0.621; 'Calibri' = 0.507 }
$script:XlsxMaxDigitWidth = 8

function Get-XlsxMaxDigitWidth {
    param([string]$FontName, [double]$FontSize)
    $em = $script:XlsxDigitEm[[string]$FontName]
    if ($null -eq $em -or $FontSize -le 0) { return [double]$script:XlsxMaxDigitWidth }
    return [double][math]::Max(1.0, [math]::Round($em * $FontSize * 96.0 / 72.0, [MidpointRounding]::AwayFromZero))
}

function Get-XlsxColumnPixels {
    # 列幅 (文字数) → ピクセル。OOXML の列幅 (表示幅 + 0.71) を Excel と同じ式で換算する (最大数字幅はブックの標準フォントから求めた値)
    param($Sheet, [int]$Col)
    $mdw = $script:XlsxMaxDigitWidth
    if ($null -ne $Sheet.Workbook -and $Sheet.Workbook.MaxDigitWidth -gt 0) { $mdw = [double]$Sheet.Workbook.MaxDigitWidth }
    $w = 8.43
    if ($Sheet.ColWidths.ContainsKey($Col)) { $w = [double]$Sheet.ColWidths[$Col] + 0.71 }
    return [double][math]::Truncate(((256.0 * $w + [math]::Truncate(128.0 / $mdw)) / 256.0) * $mdw)
}

function Get-XlsxRowPixels {
    param($Sheet, [int]$Row)
    $pt = 15.0
    if ($Sheet.RowHeights.ContainsKey($Row)) { $pt = [double]$Sheet.RowHeights[$Row] }
    return $pt * 96.0 / 72.0
}

function New-XlsxAnchorGrid {
    # 列の左端・行の上端のピクセル位置 (見積もり) を、MaxX / MaxY を超えるところまで前もって求める
    param($Sheet, [double]$MaxX, [double]$MaxY)
    $cols = [System.Collections.Generic.List[double]]::new(); $cols.Add(0.0)
    $acc = 0.0; $c = 1
    while ($acc -le $MaxX -and $c -le 16384) { $acc += Get-XlsxColumnPixels $Sheet $c; $cols.Add($acc); $c++ }
    $rows = [System.Collections.Generic.List[double]]::new(); $rows.Add(0.0)
    $acc = 0.0; $r = 1
    while ($acc -le $MaxY -and $r -le 1048576) { $acc += Get-XlsxRowPixels $Sheet $r; $rows.Add($acc); $r++ }
    return [pscustomobject]@{ Cols = $cols.ToArray(); Rows = $rows.ToArray() }
}

function Get-XlsxGridIndex {
    # Edges (昇順の境界) のうち、Value を含む区間の番号 (0 始まり) を二分探索で求める
    param([double[]]$Edges, [double]$Value)
    $lo = 0; $hi = $Edges.Count - 2
    if ($hi -lt 0) { return 0 }
    if ($Value -ge $Edges[$hi + 1]) { return $hi }
    while ($lo -lt $hi) {
        $mid = [int][math]::Floor(($lo + $hi + 1) / 2)
        if ($Edges[$mid] -le $Value) { $lo = $mid } else { $hi = $mid - 1 }
    }
    return $lo
}

function ConvertTo-XlsxAnchor {
    # シート上のピクセル位置 → @(列 0 始まり, 列内オフセット EMU, 行 0 始まり, 行内オフセット EMU)
    param($Sheet, [double]$X, [double]$Y, $Grid = $null)
    if ($X -lt 0) { $X = 0 }
    if ($Y -lt 0) { $Y = 0 }
    if ($null -eq $Grid) { $Grid = New-XlsxAnchorGrid $Sheet $X $Y }
    $ci = Get-XlsxGridIndex $Grid.Cols $X
    $ri = Get-XlsxGridIndex $Grid.Rows $Y
    $colOff = [long][math]::Round(($X - $Grid.Cols[$ci]) * $script:XlsxEmuPerPx)
    $rowOff = [long][math]::Round(($Y - $Grid.Rows[$ri]) * $script:XlsxEmuPerPx)
    return @($ci, $colOff, $ri, $rowOff)
}

function Get-XlsxColumnLeft {
    # 列 (1 始まり) の左端のピクセル位置 (見積もり)。性能: 幅の計算は列ごとに Get-XlsxColumnPixels を呼ばず、同じ幅は 1 回だけ計算する
    param($Sheet, [int]$Col)
    $acc = 0.0
    $widths = $Sheet.ColWidths
    $known = @{}
    for ($c = 1; $c -lt $Col; $c++) {
        $w = $widths[$c]
        if ($null -eq $w) { $w = -1.0 }
        $px = $known[$w]
        if ($null -eq $px) { $px = Get-XlsxColumnPixels $Sheet $c; $known[$w] = $px }
        $acc += $px
    }
    return $acc
}

function Get-XlsxRowTop {
    param($Sheet, [int]$Row)
    $acc = 0.0
    for ($r = 1; $r -lt $Row; $r++) { $acc += Get-XlsxRowPixels $Sheet $r }
    return $acc
}

function Add-XlsxShapeGroup {
    # 図形のグループを追加する。グループ全体を 1 つのセル (Col, Row: 1 始まり) の左上 + オフセット (ピクセル) に固定し、大きさを EMU で持つ。
    # 子の図形は -Sheet にこのグループを渡して Add-XlsxShape / Add-XlsxPath / Add-XlsxConnector で追加し、位置はグループの左上からのピクセルで指定する。
    # 子どうしの位置関係は列幅・行の高さの見積もりに左右されない (Excel の実際の列幅・表示倍率・DPI が見積もりと違っても、円と矢印がずれない)。
    param($Sheet, [int]$Col = 1, [int]$Row = 1, [double]$OffsetX = 0, [double]$OffsetY = 0, [double]$Width = 0, [double]$Height = 0,
        [string]$Name = 'Group', [string]$Description = '')
    if ($Sheet.Kind -eq 'Group') { throw 'グループの入れ子には対応していません。' }
    if ($Col -lt 1 -or $Col -gt 16384 -or $Row -lt 1 -or $Row -gt 1048576) { throw ('Excel のセル範囲外です: ({0},{1})' -f $Row, $Col) }
    $g = [pscustomobject]@{
        Kind = 'Group'; Col = $Col; Row = $Row; OffsetX = [math]::Max(0.0, $OffsetX); OffsetY = [math]::Max(0.0, $OffsetY)
        Width = $Width; Height = $Height; Name = $Name; Description = $Description
        Shapes = [System.Collections.Generic.List[object]]::new()
    }
    $Sheet.Shapes.Add($g)
    return $g
}

function New-XlsxShapeObject {
    # 図形 1 つの入れ物。C# の型 (XRayNative.ps1 の XRayTool.XlsxShape) を使えるときはその型、使えない環境では同じ項目を持つ [pscustomobject]。
    # 位置と大きさは入れ物 (シートまたはグループ) の左上からのピクセル
    param([string]$Kind, [string]$Name, [string]$Description)
    if ($script:XlsxSerializerReady) {
        $s = [XRayTool.XlsxShape]::new()
        $s.Kind = $Kind; $s.Name = $Name; $s.Description = $Description
        return $s
    }
    return [pscustomobject]@{
        Kind = $Kind; Name = $Name; Description = $Description
        X = 0.0; Y = 0.0; Width = 0.0; Height = 0.0; Geometry = ''; Adjust = $null                 # Shape: 図形の種類と調整値 @(名前, 値, 名前, 値, …)
        FillRgb = $null; FillAlpha = 1.0; LineRgb = $null; LineWidth = 1.0; LineDash = $false; Arrow = $false
        Ops = $null; Pts = $null                                                                   # Path / Bars / Connector: 命令 (M L C Z) と座標の並び
        RunTexts = $null; RunSizes = $null; RunBolds = $null; RunRgbs = $null; RunLines = $null    # 文字の並び (RunLines: 何行目か)
        LineCount = 0; LineSpacing = 0.0; HAlign = 'ctr'; VAnchor = 'ctr'; FontName = ''
    }
}

function Add-XlsxShape {
    # 図形 (楕円・四角・角丸四角・円弧の帯) を追加する。Sheet はシート、または Add-XlsxShapeGroup のグループ (位置はグループの左上から)。
    # FillColor / LineColor が $null なら塗り・線なし。FillAlpha: 塗りの不透明度 (0〜1)。
    # Adjust: 図形の調整値 (名前 → 値)。例: blockArc (円弧の帯) は adj1 = 開始角、adj2 = 終了角 (1/60000 度。3 時の方向が 0 で時計回り)、
    #   adj3 = 帯の太さ (図形の短辺に対する割合 × 100000)。
    # Paragraphs: 1 要素 = 1 行。@{ Text; Size (pt); Bold; Color }、または 1 行に色や太さの違う文字を並べる @{ Runs = @(@{ Text; Size; Bold; Color }, ...) }
    # LineSpacing: 行の間隔 (ポイント。0 ならフォントに任せる)。隣の図形と行の高さをそろえる表に使う
    param($Sheet, [double]$X, [double]$Y, [double]$Width, [double]$Height, [string]$Geometry = 'rect',
        $FillColor = $null, [double]$FillAlpha = 1.0, $LineColor = $null, [double]$LineWidth = 1.0, [switch]$LineDash,
        $Adjust = $null,
        $Paragraphs = @(), [string]$HAlign = 'ctr', [string]$VAnchor = 'ctr', [string]$FontName = '', [double]$LineSpacing = 0,
        [string]$Name = 'Shape', [string]$Description = '')
    $hexOf = $script:XlsxHexCache
    $s = New-XlsxShapeObject 'Shape' $Name $Description
    $s.X = $X; $s.Y = $Y; $s.Width = $Width; $s.Height = $Height
    if ($Geometry -notin @('rect', 'ellipse', 'roundRect', 'blockArc')) { $Geometry = 'rect' }
    $s.Geometry = $Geometry
    if ($null -ne $Adjust) {
        # 保存する XML の順序を決定的にする (Hashtable の列挙順に依存しない)
        $keys = [string[]]@($Adjust.Keys)
        [Array]::Sort($keys, [StringComparer]::Ordinal)
        $s.Adjust = [object[]]@(foreach ($k in $keys) { $k; [long]$Adjust[$k] })
    }
    if ($null -ne $FillColor) { $hex = $hexOf[$FillColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $FillColor }; $s.FillRgb = $hex; $s.FillAlpha = $FillAlpha }
    if ($null -ne $LineColor) { $hex = $hexOf[$LineColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $LineColor }; $s.LineRgb = $hex; $s.LineWidth = $LineWidth; $s.LineDash = [bool]$LineDash }
    $lines = @($Paragraphs)
    if ($lines.Count -gt 0) {
        $runTotal = 0
        for ($li = 0; $li -lt $lines.Count; $li++) {
            $p = $lines[$li]
            $runs = $p.Runs
            if ($null -eq $runs) { $runTotal++ } else { $runTotal += @($runs).Count }
        }
        $texts = [string[]]::new($runTotal); $sizes = [double[]]::new($runTotal)
        $bolds = [bool[]]::new($runTotal); $rgbs = [string[]]::new($runTotal); $at = [int[]]::new($runTotal)
        $ri = 0
        for ($li = 0; $li -lt $lines.Count; $li++) {
            # 1 行の文字の並び。Runs が無ければ行そのものを 1 つの並びとみなす
            $p = $lines[$li]
            $runs = $p.Runs; if ($null -eq $runs) { $runs = @($p) }
            foreach ($r in $runs) {
                $size = 9.0; if ($r.Size) { $size = [double]$r.Size } elseif ($p.Size) { $size = [double]$p.Size }
                $hex = $null
                if ($null -ne $r.Color) { $hex = $hexOf[$r.Color]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $r.Color } }
                $texts[$ri] = [string]$r.Text; $sizes[$ri] = $size; $bolds[$ri] = [bool]$r.Bold; $rgbs[$ri] = $hex; $at[$ri] = $li
                $ri++
            }
        }
        $s.RunTexts = $texts; $s.RunSizes = $sizes; $s.RunBolds = $bolds; $s.RunRgbs = $rgbs; $s.RunLines = $at
        $s.LineCount = $lines.Count; $s.LineSpacing = $LineSpacing
        if ($HAlign -notin @('l', 'ctr', 'r')) { $HAlign = 'ctr' }
        if ($VAnchor -notin @('t', 'ctr', 'b')) { $VAnchor = 'ctr' }
        $s.HAlign = $HAlign; $s.VAnchor = $VAnchor; $s.FontName = $FontName
    }
    $Sheet.Shapes.Add($s)
}

function Add-XlsxConnector {
    # 直線の矢印 (X1,Y1 → X2,Y2。終点に矢じり) を追加する
    param($Sheet, [double]$X1, [double]$Y1, [double]$X2, [double]$Y2, $LineColor = 0, [double]$LineWidth = 1.0,
        [switch]$NoArrow, [string]$Name = 'Connector', [string]$Description = '')
    $s = New-XlsxShapeObject 'Connector' $Name $Description
    $s.Pts = [double[]]@($X1, $Y1, $X2, $Y2); $s.LineRgb = ConvertTo-XlsxRgbHex $LineColor; $s.LineWidth = $LineWidth; $s.Arrow = -not $NoArrow
    $Sheet.Shapes.Add($s)
}

function Add-XlsxPath {
    # 線 (直線と 3 次ベジェ曲線の連なり) を追加する。終点に矢じりを付ける (-NoArrow で付けない)。
    # Commands: @('M', x, y) / @('L', x, y) / @('C', x1, y1, x2, y2, x, y) / @('Z') の並び (ピクセル。先頭は M)。List[object] などの入れ物に入れて渡す。
    # FillColor を渡すと、Z で閉じた形を塗りつぶす。LineColor が $null なら輪郭線を描かない
    param($Sheet, $Commands, $LineColor = 0, [double]$LineWidth = 1.0, [switch]$NoArrow, [switch]$LineDash, $FillColor = $null,
        [string]$Name = 'Path', [string]$Description = '')
    if ($script:XlsxSerializerReady -and $Commands -is [System.Collections.IList]) {
        $lHex = $null
        if ($null -ne $LineColor) { $lHex = $script:XlsxHexCache[$LineColor]; if ($null -eq $lHex) { $lHex = ConvertTo-XlsxRgbHex $LineColor } }
        $fHex = $null
        if ($null -ne $FillColor) { $fHex = $script:XlsxHexCache[$FillColor]; if ($null -eq $fHex) { $fHex = ConvertTo-XlsxRgbHex $FillColor } }
        $Sheet.Shapes.Add([XRayTool.XlsxShape]::CreatePath($Commands, $lHex, $LineWidth, (-not $NoArrow), [bool]$LineDash, $fHex, $Name, $Description))
        return
    }
    $ops = ''
    $pts = [double[]]@(foreach ($c in $Commands) {
            $op = [string]$c[0]
            $n = switch ($op) { 'M' { 2 } 'L' { 2 } 'C' { 6 } 'Z' { 0 } default { -1 } }
            if ($n -lt 0 -or $c.Count -ne $n + 1) { throw ('線の指定が正しくありません: {0}' -f ($c -join ' ')) }
            if ($ops -eq '' -and $op -ne 'M') { throw '線の指定は M (始点) から始めてください。' }
            $ops += $op
            for ($i = 1; $i -le $n; $i++) { [double]$c[$i] }
        })
    if ($ops.Length -lt 2) { throw '線には始点と 1 つ以上の線分が必要です。' }
    $s = New-XlsxShapeObject 'Path' $Name $Description
    $s.Ops = $ops; $s.Pts = $pts; $s.Arrow = -not $NoArrow
    if ($null -ne $LineColor) { $hex = $script:XlsxHexCache[$LineColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $LineColor }; $s.LineRgb = $hex; $s.LineWidth = $LineWidth; $s.LineDash = [bool]$LineDash }
    if ($null -ne $FillColor) { $hex = $script:XlsxHexCache[$FillColor]; if ($null -eq $hex) { $hex = ConvertTo-XlsxRgbHex $FillColor }; $s.FillRgb = $hex }
    $Sheet.Shapes.Add($s)
}

function Add-XlsxBars {
    # 塗りつぶした四角をまとめて 1 つの図形として追加する (輪郭線・文字なし)。Rects: 左, 上, 右, 下 の並び (ピクセル)。
    # 性能: 四角が何百あっても図形は 1 つで、四角ごとのオブジェクトを作らない
    param($Sheet, [double[]]$Rects, $FillColor, [string]$Name = 'Bars', [string]$Description = '')
    if ($Rects.Count -lt 4 -or $Rects.Count % 4 -ne 0) { throw '四角は 左, 上, 右, 下 の 4 つの値の並びで指定してください。' }
    $s = New-XlsxShapeObject 'Bars' $Name $Description
    $s.Pts = $Rects; $s.FillRgb = ConvertTo-XlsxRgbHex $FillColor
    $Sheet.Shapes.Add($s)
}

function Get-XlsxShapeBounds {
    # 図形の外接矩形 @(左, 上, 右, 下) (入れ物の左上からのピクセル)。線は制御点も含める (曲線は制御点の凸包の内側にある)
    param($Shape)
    if ($Shape.Kind -eq 'Shape') { return @($Shape.X, $Shape.Y, ($Shape.X + $Shape.Width), ($Shape.Y + $Shape.Height)) }
    $pts = $Shape.Pts
    $l = $pts[0]; $t = $pts[1]; $r = $l; $b = $t
    for ($i = 2; $i -lt $pts.Count; $i += 2) {
        $x = $pts[$i]; $y = $pts[$i + 1]
        if ($x -lt $l) { $l = $x } elseif ($x -gt $r) { $r = $x }
        if ($y -lt $t) { $t = $y } elseif ($y -gt $b) { $b = $y }
    }
    if ($Shape.Kind -eq 'Path' -and $null -ne $Shape.LineRgb) {
        # 水平・垂直の線でも大きさが 0 にならないよう、線の太さの分だけ広げる (輪郭線の無い塗りだけの形は広げない)
        $pad = [math]::Max(2.0, [double]$Shape.LineWidth * 96.0 / 72.0)
        return @(($l - $pad), ($t - $pad), ($r + $pad), ($b + $pad))
    }
    return @($l, $t, $r, $b)
}

function Get-XlsxLineXml {
    param([string]$Rgb, [double]$Width, [bool]$Dash, [bool]$Arrow, [bool]$Round)
    if (-not $Rgb) { return '<a:ln><a:noFill/></a:ln>' }
    $x = '<a:ln w="' + [long]($Width * 12700) + '"'
    if ($Round) { $x += ' cap="rnd"' }
    $x += '><a:solidFill><a:srgbClr val="' + $Rgb + '"/></a:solidFill>'
    if ($Dash) { $x += '<a:prstDash val="dash"/>' }
    if ($Round) { $x += '<a:round/>' }
    if ($Arrow) { $x += '<a:tailEnd type="triangle" w="med" len="med"/>' }
    return $x + '</a:ln>'
}

function Get-XlsxFillXml {
    param([string]$Rgb, [double]$Alpha = 1.0)
    if (-not $Rgb) { return '<a:noFill/>' }
    if ($Alpha -lt 1.0) { return '<a:solidFill><a:srgbClr val="' + $Rgb + '"><a:alpha val="' + [long]([math]::Max(0.0, $Alpha) * 100000) + '"/></a:srgbClr></a:solidFill>' }
    return '<a:solidFill><a:srgbClr val="' + $Rgb + '"/></a:solidFill>'
}

function Get-XlsxAnchorXml {
    # A: @(列 0 始まり, 列内オフセット EMU, 行 0 始まり, 行内オフセット EMU)
    param([string]$Tag, $A)
    return '<xdr:' + $Tag + '><xdr:col>' + $A[0] + '</xdr:col><xdr:colOff>' + $A[1] + '</xdr:colOff><xdr:row>' + $A[2] + '</xdr:row><xdr:rowOff>' + $A[3] + '</xdr:rowOff></xdr:' + $Tag + '>'
}

function Get-XlsxShapeXml {
    # 図形 1 つ (xdr:sp / xdr:cxnSp) の XML。C# の XlsxDrawingWriter.Append と同じ XML を作る (C# をコンパイルできない環境用。同じになることをテストで確かめる)。
    # BaseX / BaseY: 図形の座標の原点 (シートまたはグループの左上) のシート上のピクセル位置 (a:xfrm の値にだけ使う)
    # [long]$x は最も近い整数への丸め (中間は偶数。C# の Convert.ToInt64 と同じ)
    param($Shape, [double]$BaseX, [double]$BaseY, [int]$Id)
    $emu = $script:XlsxEmuPerPx
    $kind = $Shape.Kind
    $props = '<xdr:cNvPr id="' + $Id + '" name="' + (ConvertTo-XlsxXmlText $Shape.Name -Attribute) + '" descr="' + (ConvertTo-XlsxXmlText $Shape.Description -Attribute) + '"/>'
    $bd = Get-XlsxShapeBounds $Shape
    $left = $bd[0]; $top = $bd[1]
    $cx = [long](($bd[2] - $left) * $emu); $cy = [long](($bd[3] - $top) * $emu)
    $frame = '<a:off x="' + [long](($BaseX + $left) * $emu) + '" y="' + [long](($BaseY + $top) * $emu) + '"/><a:ext cx="' + $cx + '" cy="' + $cy + '"/></a:xfrm>'
    $pts = $Shape.Pts
    if ($kind -eq 'Connector') {
        $flip = ''
        if ($pts[2] -lt $pts[0]) { $flip += ' flipH="1"' }
        if ($pts[3] -lt $pts[1]) { $flip += ' flipV="1"' }
        return '<xdr:cxnSp macro=""><xdr:nvCxnSpPr>' + $props + '<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm' + $flip + '>' + $frame +
            '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>' + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $false $Shape.Arrow $false) + '</xdr:spPr></xdr:cxnSp>'
    }
    $x = '<xdr:sp macro="" textlink=""><xdr:nvSpPr>' + $props + '<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm>' + $frame
    if ($kind -ne 'Shape') {
        # 線・塗りの形: 座標は外接矩形の左上からの EMU (パスの座標系 = 図形の大きさ)。塗りがなければ開いた線 (fill="none")
        $pathFill = ' fill="none"'; if ($Shape.FillRgb) { $pathFill = '' }
        $x += '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="' + $cx + '" h="' + $cy + '"' + $pathFill + '>'
        if ($kind -eq 'Bars') {
            for ($i = 0; $i -lt $pts.Count; $i += 4) {
                $x0 = [string][long](($pts[$i] - $left) * $emu); $y0 = [string][long](($pts[$i + 1] - $top) * $emu)
                $x1 = [string][long](($pts[$i + 2] - $left) * $emu); $y1 = [string][long](($pts[$i + 3] - $top) * $emu)
                $x += '<a:moveTo><a:pt x="' + $x0 + '" y="' + $y0 + '"/></a:moveTo><a:lnTo><a:pt x="' + $x1 + '" y="' + $y0 + '"/></a:lnTo><a:lnTo><a:pt x="' + $x1 + '" y="' + $y1 +
                    '"/></a:lnTo><a:lnTo><a:pt x="' + $x0 + '" y="' + $y1 + '"/></a:lnTo><a:close/>'
            }
        } else {
            $i = 0
            foreach ($op in $Shape.Ops.ToCharArray()) {
                if ($op -eq 'Z') { $x += '<a:close/>'; continue }
                $tag = 'lnTo'; $n = 1
                if ($op -eq 'M') { $tag = 'moveTo' } elseif ($op -eq 'C') { $tag = 'cubicBezTo'; $n = 3 }
                $x += '<a:' + $tag + '>'
                for ($k = 0; $k -lt $n; $k++) { $x += '<a:pt x="' + [long](($pts[$i] - $left) * $emu) + '" y="' + [long](($pts[$i + 1] - $top) * $emu) + '"/>'; $i += 2 }
                $x += '</a:' + $tag + '>'
            }
        }
        return $x + '</a:path></a:pathLst></a:custGeom>' + (Get-XlsxFillXml $Shape.FillRgb) + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $Shape.LineDash $Shape.Arrow $true) + '</xdr:spPr></xdr:sp>'
    }
    $x += '<a:prstGeom prst="' + $Shape.Geometry + '"><a:avLst>'
    if ($null -ne $Shape.Adjust) { for ($i = 0; $i -lt $Shape.Adjust.Count; $i += 2) { $x += '<a:gd name="' + $Shape.Adjust[$i] + '" fmla="val ' + $Shape.Adjust[$i + 1] + '"/>' } }
    $x += '</a:avLst></a:prstGeom>' + (Get-XlsxFillXml $Shape.FillRgb $Shape.FillAlpha) + (Get-XlsxLineXml $Shape.LineRgb $Shape.LineWidth $Shape.LineDash $false $false) + '</xdr:spPr>'
    if ($Shape.LineCount -gt 0) {
        $x += '<xdr:txBody><a:bodyPr vertOverflow="overflow" horzOverflow="overflow" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="' + $Shape.VAnchor + '" anchorCtr="0" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
        $font = ''
        if ($Shape.FontName) {
            $face = ConvertTo-XlsxXmlText $Shape.FontName -Attribute
            $font = '<a:latin typeface="' + $face + '"/><a:ea typeface="' + $face + '"/><a:cs typeface="' + $face + '"/>'
        }
        $paraHead = '<a:p><a:pPr algn="' + $Shape.HAlign + '"/>'
        if ($Shape.LineSpacing -gt 0) { $paraHead = '<a:p><a:pPr algn="' + $Shape.HAlign + '"><a:lnSpc><a:spcPts val="' + [long]($Shape.LineSpacing * 100) + '"/></a:lnSpc></a:pPr>' }
        $i = 0
        for ($li = 0; $li -lt $Shape.LineCount; $li++) {
            $x += $paraHead
            $size = 9.0
            while ($i -lt $Shape.RunTexts.Count -and $Shape.RunLines[$i] -eq $li) {
                $size = $Shape.RunSizes[$i]
                if ($Shape.RunTexts[$i]) {
                    $x += '<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="' + [long]($size * 100) + '"'
                    if ($Shape.RunBolds[$i]) { $x += ' b="1"' }
                    $x += '>'
                    if ($Shape.RunRgbs[$i]) { $x += '<a:solidFill><a:srgbClr val="' + $Shape.RunRgbs[$i] + '"/></a:solidFill>' }
                    $x += $font + '</a:rPr><a:t>' + (ConvertTo-XlsxXmlText $Shape.RunTexts[$i]) + '</a:t></a:r>'
                }
                $i++
            }
            $x += '<a:endParaRPr lang="ja-JP" altLang="en-US" sz="' + [long]($size * 100) + '"/></a:p>'
        }
        $x += '</xdr:txBody>'
    }
    return $x + '</xdr:sp>'
}

function Get-XlsxDrawingXml {
    # シートの図形を DrawingML (xl/drawings/drawingN.xml) にする。Native: 図形の XML を C# (XRayTool.XlsxDrawingWriter) で書く
    param($Sheet, [switch]$Native)
    $emu = $script:XlsxEmuPerPx
    $sb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">')
    $id = 2
    # グループ以外の図形は、シート上のピクセル位置を列幅・行の高さの見積もりからセル + オフセットへ換算する
    $maxX = 0.0; $maxY = 0.0
    foreach ($sh in $Sheet.Shapes) {
        if ($sh.Kind -eq 'Group') { continue }
        $bd = Get-XlsxShapeBounds $sh
        if ($bd[2] -gt $maxX) { $maxX = $bd[2] }
        if ($bd[3] -gt $maxY) { $maxY = $bd[3] }
    }
    $grid = New-XlsxAnchorGrid $Sheet $maxX $maxY
    foreach ($sh in $Sheet.Shapes) {
        if ($sh.Kind -eq 'Group') {
            # グループは左上のセルにだけ固定する (oneCellAnchor)。子の座標系 (chOff / chExt) はグループの大きさと同じにして拡大縮小しない
            $w = [double]$sh.Width; $h = [double]$sh.Height
            $typed = $null
            if ($Native) {
                $typed = [XRayTool.XlsxShape[]]$sh.Shapes.ToArray()
                $ext = [XRayTool.XlsxDrawingWriter]::Extent($typed, $w, $h); $w = $ext[0]; $h = $ext[1]
            } else {
                foreach ($child in $sh.Shapes) {
                    $bd = Get-XlsxShapeBounds $child
                    if ($bd[2] -gt $w) { $w = $bd[2] }
                    if ($bd[3] -gt $h) { $h = $bd[3] }
                }
            }
            $gx = (Get-XlsxColumnLeft $Sheet $sh.Col) + $sh.OffsetX
            $gy = (Get-XlsxRowTop $Sheet $sh.Row) + $sh.OffsetY
            $ext = 'cx="' + [long]($w * $emu) + '" cy="' + [long]($h * $emu) + '"'
            $off = 'x="' + [long]($gx * $emu) + '" y="' + [long]($gy * $emu) + '"'
            [void]$sb.Append('<xdr:oneCellAnchor>' + (Get-XlsxAnchorXml 'from' @(($sh.Col - 1), [long]($sh.OffsetX * $emu), ($sh.Row - 1), [long]($sh.OffsetY * $emu))) +
                '<xdr:ext ' + $ext + '/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="' + $id + '" name="' + (ConvertTo-XlsxXmlText ([string]$sh.Name) -Attribute) +
                '" descr="' + (ConvertTo-XlsxXmlText ([string]$sh.Description) -Attribute) + '"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
                '<xdr:grpSpPr><a:xfrm><a:off ' + $off + '/><a:ext ' + $ext + '/><a:chOff ' + $off + '/><a:chExt ' + $ext + '/></a:xfrm></xdr:grpSpPr>')
            $id++
            if ($Native) { [XRayTool.XlsxDrawingWriter]::Append($sb, $typed, $gx, $gy, $id); $id += $typed.Count }
            else { foreach ($child in $sh.Shapes) { [void]$sb.Append((Get-XlsxShapeXml $child $gx $gy $id)); $id++ } }
            [void]$sb.Append('</xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>')
            continue
        }
        if ($sh.Kind -ne 'Shape') {
            $bd = Get-XlsxShapeBounds $sh
            [void]$sb.Append('<xdr:twoCellAnchor editAs="oneCell">' + (Get-XlsxAnchorXml 'from' (ConvertTo-XlsxAnchor $Sheet $bd[0] $bd[1] $grid)) +
                (Get-XlsxAnchorXml 'to' (ConvertTo-XlsxAnchor $Sheet $bd[2] $bd[3] $grid)) + (Get-XlsxShapeXml $sh 0 0 $id) + '<xdr:clientData/></xdr:twoCellAnchor>')
            $id++
            continue
        }
        [void]$sb.Append('<xdr:oneCellAnchor>' + (Get-XlsxAnchorXml 'from' (ConvertTo-XlsxAnchor $Sheet $sh.X $sh.Y $grid)) +
            '<xdr:ext cx="' + [long]($sh.Width * $emu) + '" cy="' + [long]($sh.Height * $emu) + '"/>' + (Get-XlsxShapeXml $sh 0 0 $id) + '<xdr:clientData/></xdr:oneCellAnchor>')
        $id++
    }
    [void]$sb.Append('</xdr:wsDr>')
    return $sb.ToString()
}

function Initialize-XlsxSerializer {
    param([switch]$ForcePowerShell)
    if ($ForcePowerShell) { return $false }
    if ($null -ne $script:XlsxSerializerReady) { return $script:XlsxSerializerReady }
    Wait-XRayNativeCompile
    try {
        if (-not ('XRayTool.XlsxSheetWriter' -as [type])) {
            Add-Type -TypeDefinition $script:XlsxSerializerSource -ErrorAction Stop
        }
        $script:XlsxSerializerReady = $true
    } catch {
        Write-Verbose ('C# OpenXML シリアライザを使えないため PowerShell 実装を使用します: {0}' -f $_.Exception.Message)
        $script:XlsxSerializerReady = $false
    }
    return $script:XlsxSerializerReady
}

function ConvertTo-XlsxRgbHex {
    param($Color)
    if ($null -eq $Color) { return $null }
    if ($Color -is [string]) {
        $s = $Color.Trim().TrimStart('#')
        if ($s.Length -eq 8) { $s = $s.Substring(2) }
        if ($s.Length -eq 6) { return $s.ToUpperInvariant() }
        return $null
    }
    $v = [int]$Color
    if ($v -lt 0) { return $null }
    $hex = $script:XlsxHexCache[$v]
    if ($null -eq $hex) {
        $hex = '{0:X2}{1:X2}{2:X2}' -f ($v -band 0xFF), (($v -shr 8) -band 0xFF), (($v -shr 16) -band 0xFF)
        $script:XlsxHexCache[$v] = $hex
    }
    return $hex
}

function ConvertTo-XlsxXmlText {
    # XML 1.0 で使えない文字を除き、& < > (属性は " も) をエスケープする (C# の CleanXmlText / EscapeXml / EscapeSharedString と同じ結果)
    # 性能: 1 文字ずつ調べない (ほとんどの文字列は書き換えが要らない)
    param([string]$Text, [switch]$Attribute, [switch]$SharedString)
    if (-not $Text) { return '' }
    $s = $Text
    if ($s -match $script:XlsxInvalidCharRx) { $s = $script:XlsxInvalidCharRx.Replace($s, '') }
    if ($SharedString -and $s.IndexOf('_x', [StringComparison]::Ordinal) -ge 0) {
        $s = $script:XlsxXmlEscapeRx.Replace($s, '_x005F_x$1_')
    }
    if ($s -match '[&<>"]') {
        $s = $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
        if ($Attribute) { $s = $s.Replace('"', '&quot;') }
    }
    return $s
}

function New-XlsxWorkbook {
    param([string]$DefaultFontName = 'Meiryo UI', [double]$DefaultFontSize = 10)
    [void](Initialize-XlsxSerializer)   # 書式の操作を最初から C# の型で作れるようにする
    return [pscustomobject]@{
        DefaultFontName  = $DefaultFontName
        DefaultFontSize  = $DefaultFontSize
        # 列幅のピクセル換算に使う最大数字幅 (ブックを作るときに 1 回だけ決める)
        MaxDigitWidth    = (Get-XlsxMaxDigitWidth $DefaultFontName $DefaultFontSize)
        Sheets           = [System.Collections.Generic.List[object]]::new()
        ActiveSheetIndex = 0
    }
}

function Add-XlsxWorksheet {
    param($Workbook, [Parameter(Mandatory)][string]$Name)
    if ($Name.Length -gt 31) { throw ('シート名が 31 文字を超えています: {0}' -f $Name) }
    $ws = [pscustomobject]@{
        Workbook           = $Workbook
        Name               = $Name
        TabColor           = $null
        ShowGridLines      = $false
        SplitRow           = 0
        SplitColumn        = 0
        FreezePanes        = $false
        ColWidths          = [System.Collections.Generic.Dictionary[int, double]]::new()
        RowHeights         = [System.Collections.Generic.Dictionary[int, double]]::new()
        CustomHeightRows   = [System.Collections.Generic.HashSet[int]]::new()
        RowBlocks          = [System.Collections.Generic.List[object]]::new()
        SingleCells        = [System.Collections.Generic.List[object]]::new()
        StyleOps           = [System.Collections.Generic.List[object]]::new()
        BorderOps          = [System.Collections.Generic.List[object]]::new()
        ConditionalFormats = [System.Collections.Generic.List[object]]::new()
        Tables             = [System.Collections.Generic.List[object]]::new()
        AutoFilterRef      = $null
        MergeCells         = [System.Collections.Generic.List[string]]::new()
        Shapes             = [System.Collections.Generic.List[object]]::new()
        MaxRow             = 0
        MaxCol             = 0
    }
    $Workbook.Sheets.Add($ws)
    return $ws
}

function Set-XlsxColumnWidth {
    param($Sheet, [int]$Col, [double]$Width, [int]$EndCol = 0)
    if ($EndCol -le 0) { $EndCol = $Col }
    for ($c = $Col; $c -le $EndCol; $c++) {
        $Sheet.ColWidths[$c] = $Width
    }
}

function Set-XlsxRowHeight {
    param($Sheet, [int]$Row, [double]$Height, [bool]$CustomHeight = $true)
    $Sheet.RowHeights[$Row] = $Height
    if ($CustomHeight) { [void]$Sheet.CustomHeightRows.Add($Row) }
    else { [void]$Sheet.CustomHeightRows.Remove($Row) }
    if ($Row -gt $Sheet.MaxRow) { $Sheet.MaxRow = $Row }
}

function Set-XlsxRowHeights {
    # 連続する行に同じ高さを付ける (Set-XlsxRowHeight を行ごとに呼ばない)
    param($Sheet, [int]$R1, [int]$R2, [double]$Height)
    $heights = $Sheet.RowHeights; $custom = $Sheet.CustomHeightRows
    for ($r = $R1; $r -le $R2; $r++) { $heights[$r] = $Height; [void]$custom.Add($r) }
    if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
}

function Set-XlsxView {
    param($Sheet, [int]$SplitRow = 0, [int]$SplitColumn = 0, [bool]$ShowGridLines = $false)
    $Sheet.ShowGridLines = $ShowGridLines
    $Sheet.SplitRow = $SplitRow
    $Sheet.SplitColumn = $SplitColumn
    $Sheet.FreezePanes = ($SplitRow -gt 0 -or $SplitColumn -gt 0)
}

function Set-XlsxCell {
    param($Sheet, [int]$Row, [int]$Col, $Value, [switch]$AsText)
    if ($Row -lt 1 -or $Row -gt 1048576 -or $Col -lt 1 -or $Col -gt 16384) { throw ('Excel のセル範囲外です: ({0},{1})' -f $Row, $Col) }
    if ($Row -gt $Sheet.MaxRow) { $Sheet.MaxRow = $Row }
    if ($Col -gt $Sheet.MaxCol) { $Sheet.MaxCol = $Col }
    if ($null -eq $Value) { return }
    $kind = [byte]1; $str = $null; $num = 0.0; $disp = $null
    if ($Value -is [string]) {
        $str = $Value
        if ($str.Length -gt 32000 -or $str -match $script:XRayCtrlRegex) { $str = ConvertTo-CellText $str }
    } elseif (($script:XlsxSerializerReady -and $Value -is [XRayTool.LinkFormula]) -or $Value.PSObject.TypeNames[0] -eq 'XRay.LinkFormula') {
        $kind = [byte]3
        $f = [string]$Value.Formula
        if ($f.StartsWith('=')) { $f = $f.Substring(1) }
        $str = $f
        $disp = [string]$Value.Text
    } else {
        $v = $Value
        if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
        if (-not $AsText -and (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single]))) {
            $d = [double]$v
            if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return }
            $kind = [byte]2
            $num = $d
        } else {
            $kind = [byte]1
            $str = ConvertTo-CellText (ConvertTo-ScalarText $v)
        }
    }
    $Sheet.SingleCells.Add([pscustomobject]@{
        Row = $Row; Col = $Col; Kind = $kind; Str = $str; Num = $num; Display = $disp
    })
    if ($AsText -and $kind -eq 1) {
        Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 $Row -C2 $Col -NumFmt '@'
    }
}

function Write-XlsxRows {
    # object[] の配列を (Row, Col) 起点でシートに追加する。戻り値: @{ R1; C1; R2; C2; Ref }
    param($Sheet, [int]$Row, [int]$Col, $Rows, [switch]$AsText, [int]$HeaderRows = 0, [int[]]$FormulaColumns)
    if ($Rows -is [object[]]) { $list = $Rows }
    elseif ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() }
    else { $list = @($Rows) }
    $rowCount = $list.Count
    if ($rowCount -eq 0) { return $null }

    # 性能: C# が使えるときは最大列数・セルの走査・型判定・ブロック構築を 1 回の C# 呼び出しで行う (数万行で数十倍高速)。
    # PowerShell の PSCustomObject が混在したときは null を返し、下の PowerShell 実装へフォールバックする。
    $built = $null
    if ($script:XlsxSerializerReady) {
        $built = [XRayTool.XlsxRowBlockBuilder]::Build($list, $Row, $Col, [bool]$AsText, $HeaderRows, $FormulaColumns)
    }
    if ($null -ne $built) {
        $maxC = $built.Block.ColCount
        $lastRow = $Row + $rowCount - 1
        $lastCol = $Col + $maxC - 1
        if ($AsText) {
            $dataRow = $Row + $HeaderRows
            if ($HeaderRows -gt 0) {
                Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 ($dataRow - 1) -C2 $lastCol -NumFmt '@'
            }
            if ($dataRow -le $lastRow) {
                $ck = $built.ColKinds
                $j = 0
                while ($j -lt $maxC) {
                    $k = $j
                    while ($k + 1 -lt $maxC -and $ck[$k + 1] -eq $ck[$j]) { $k++ }
                    $nf = if ($ck[$j] -eq 0) { '@' } else { 'General' }
                    Set-XlsxStyle -Sheet $Sheet -R1 $dataRow -C1 ($Col + $j) -R2 $lastRow -C2 ($Col + $k) -NumFmt $nf
                    $j = $k + 1
                }
            }
        }
        $Sheet.RowBlocks.Add($built.Block)
        if ($lastRow -gt $Sheet.MaxRow) { $Sheet.MaxRow = $lastRow }
        if ($lastCol -gt $Sheet.MaxCol) { $Sheet.MaxCol = $lastCol }
        return [pscustomobject]@{
            R1 = $Row; C1 = $Col; R2 = $lastRow; C2 = $lastCol
            Ref = Get-XRayAddress $Row $Col $lastRow $lastCol
        }
    }

    $maxC = 0
    foreach ($r in $list) { if ($r.Count -gt $maxC) { $maxC = $r.Count } }
    if ($maxC -eq 0) { return $null }
    if ($Row -lt 1 -or $Col -lt 1 -or ([long]$Row + $rowCount - 1) -gt 1048576 -or ([long]$Col + $maxC - 1) -gt 16384) {
        throw 'Excel の行数・列数上限を超えています。入力を分割してください。'
    }
    $isFormula = [bool[]]::new($maxC)
    if ($null -ne $FormulaColumns) { foreach ($fc in $FormulaColumns) { if ($fc -ge 0 -and $fc -lt $maxC) { $isFormula[$fc] = $true } } }
    $hasNum = [bool[]]::new($maxC); $hasStr = [bool[]]::new($maxC); $hasObj = [bool[]]::new($maxC)

    $kinds = [byte[,]]::new($rowCount, $maxC)
    $strs = [string[,]]::new($rowCount, $maxC)
    $nums = [double[,]]::new($rowCount, $maxC)
    $disps = [string[,]]::new($rowCount, $maxC)
    $ctrl = $script:XRayCtrlRegex
    $minDouble = [double]::MinValue; $maxDouble = [double]::MaxValue

    # 性能: セルの数だけ回るので、関数もメソッドも呼ばない (PowerShell 7 はメソッド呼び出しが 1 回 数〜十数 µs かかる)
    for ($i = 0; $i -lt $rowCount; $i++) {
        $r = $list[$i]
        $isData = $i -ge $HeaderRows
        $n = $r.Count
        for ($j = 0; $j -lt $n; $j++) {
            $v = $r[$j]
            if ($null -eq $v) { continue }
            if ($isData -and $isFormula[$j] -and (($script:XlsxSerializerReady -and $v -is [XRayTool.LinkFormula]) -or $v.PSObject.TypeNames[0] -eq 'XRay.LinkFormula')) {
                $f = [string]$v.Formula
                if ($f.StartsWith('=')) { $f = $f.Substring(1) }
                $kinds[$i, $j] = [byte]3
                $strs[$i, $j] = $f
                $disps[$i, $j] = [string]$v.Text
                continue
            }
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [string]) {
                if ($v.Length -gt 32000 -or $v -match $ctrl) { $v = ConvertTo-CellText $v }
                $kinds[$i, $j] = [byte]1
                $strs[$i, $j] = $v
                if ($isData -and -not $isFormula[$j]) { $hasStr[$j] = $true }
            } elseif (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single])) {
                $d = [double]$v
                if ($d -ge $minDouble -and $d -le $maxDouble) {   # NaN と無限大は空のセルにする
                    $kinds[$i, $j] = [byte]2
                    $nums[$i, $j] = $d
                    if ($isData) { $hasNum[$j] = $true }
                }
            } else {
                $kinds[$i, $j] = [byte]1
                $strs[$i, $j] = ConvertTo-CellText (ConvertTo-ScalarText $v)
                if ($isData) { $hasObj[$j] = $true }
            }
        }
    }

    $lastRow = $Row + $rowCount - 1
    $lastCol = $Col + $maxC - 1
    if ($AsText) {
        $colKinds = [string[]]::new($maxC)
        for ($j = 0; $j -lt $maxC; $j++) {
            if ($isFormula[$j]) { $colKinds[$j] = 'formula' }
            elseif ($hasNum[$j] -and -not $hasStr[$j] -and -not $hasObj[$j]) { $colKinds[$j] = 'num' }
            else { $colKinds[$j] = 'text' }
            $upto = $HeaderRows
            if ($colKinds[$j] -eq 'text' -and $hasNum[$j]) { $upto = $rowCount }
            if ($upto -gt $rowCount) { $upto = $rowCount }
            for ($i = 0; $i -lt $upto; $i++) {
                if ($kinds[$i, $j] -eq 2) {
                    $kinds[$i, $j] = [byte]1
                    $strs[$i, $j] = ConvertTo-ScalarText $nums[$i, $j]
                    $nums[$i, $j] = 0.0
                }
            }
        }
        $dataRow = $Row + $HeaderRows
        if ($HeaderRows -gt 0) {
            Set-XlsxStyle -Sheet $Sheet -R1 $Row -C1 $Col -R2 ($dataRow - 1) -C2 $lastCol -NumFmt '@'
        }
        if ($dataRow -le $lastRow) {
            $j = 0
            while ($j -lt $maxC) {
                $k = $j
                while ($k + 1 -lt $maxC -and $colKinds[$k + 1] -eq $colKinds[$j]) { $k++ }
                $nf = if ($colKinds[$j] -eq 'text') { '@' } else { 'General' }
                Set-XlsxStyle -Sheet $Sheet -R1 $dataRow -C1 ($Col + $j) -R2 $lastRow -C2 ($Col + $k) -NumFmt $nf
                $j = $k + 1
            }
        }
    }

    $Sheet.RowBlocks.Add([pscustomobject]@{
        Row = $Row; Col = $Col; RowCount = $rowCount; ColCount = $maxC
        Kinds = $kinds; Strs = $strs; Nums = $nums; Displays = $disps
    })
    if ($lastRow -gt $Sheet.MaxRow) { $Sheet.MaxRow = $lastRow }
    if ($lastCol -gt $Sheet.MaxCol) { $Sheet.MaxCol = $lastCol }
    return [pscustomobject]@{
        R1 = $Row; C1 = $Col; R2 = $lastRow; C2 = $lastCol
        Ref = Get-XRayAddress $Row $Col $lastRow $lastCol
    }
}

function Set-XlsxStyle {
    param(
        $Sheet,
        [int]$R1 = 0, [int]$C1 = 1, [int]$R2 = 0, [int]$C2 = 0,
        [int[]]$Rows,
        [string]$FontName = $null,
        [double]$FontSize = 0,
        $Bold = $null,
        $Italic = $null,
        $Underline = $null,
        $FontColor = $null,
        $FillColor = $null,
        [string]$NumFmt = $null,
        [string]$HAlign = $null,
        [string]$VAlign = $null,
        $WrapText = $null,
        [int]$Indent = -1
    )
    $rowSet = $null
    if ($C1 -lt 1) { $C1 = 1 }
    if ($C2 -le 0) { $C2 = $C1 }
    if ($PSBoundParameters.ContainsKey('Rows')) {
        if ($null -eq $Rows -or $Rows.Count -eq 0) { return }
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            if ($rr -lt 1) { continue }
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        if ($rowSet.Count -eq 0) { return }
        $R1 = 0; $R2 = 0
    } else {
        if ($R1 -lt 1) { return }
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    # -1 = 指定なし (前の操作のまま)、0 = なし、1 = あり
    $boldInt = -1; if ($null -ne $Bold) { $boldInt = [int][bool]$Bold }
    $italInt = -1; if ($null -ne $Italic) { $italInt = [int][bool]$Italic }
    $undInt = -1; if ($null -ne $Underline) { $undInt = [int][bool]$Underline }
    $wrapInt = -1; if ($null -ne $WrapText) { $wrapInt = [int][bool]$WrapText }
    # 性能: 1 シートで 100 回ほど呼ばれる。色の 16 進表記は計算済みのもの (XlsxHexCache) を使う
    $fontRgb = $null
    if ($null -ne $FontColor) { $fontRgb = $script:XlsxHexCache[$FontColor]; if ($null -eq $fontRgb) { $fontRgb = ConvertTo-XlsxRgbHex $FontColor } }
    $fillRgb = $null
    if ($null -ne $FillColor) { $fillRgb = $script:XlsxHexCache[$FillColor]; if ($null -eq $fillRgb) { $fillRgb = ConvertTo-XlsxRgbHex $FillColor } }
    # 空文字 (指定なし) はそのまま残す (書き出すときに $null と同じ「指定なし」として扱う)
    if ($script:XlsxSerializerReady) {
        # 性能: C# の型を使えるときは最初からその型で作る (保存するときに作り直さない)
        $op = [XRayTool.XlsxStyleOp]::new()
        $op.R1 = $R1; $op.C1 = $C1; $op.R2 = $R2; $op.C2 = $C2; $op.RowSet = $rowSet
        $op.FontName = $FontName; $op.FontSize = $FontSize; $op.Bold = $boldInt; $op.Italic = $italInt; $op.Underline = $undInt
        $op.FontRgb = $fontRgb; $op.FillRgb = $fillRgb; $op.NumFmt = $NumFmt; $op.HAlign = $HAlign; $op.VAlign = $VAlign; $op.Wrap = $wrapInt; $op.Indent = $Indent
        $Sheet.StyleOps.Add($op)
        return
    }
    $Sheet.StyleOps.Add([pscustomobject]@{
        R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet
        FontName = $FontName; FontSize = $FontSize; Bold = $boldInt; Italic = $italInt; Underline = $undInt
        FontRgb = $fontRgb; FillRgb = $fillRgb; NumFmt = $NumFmt; HAlign = $HAlign; VAlign = $VAlign; Wrap = $wrapInt; Indent = $Indent
    })
}

function Set-XlsxBorder {
    # EdgeMask: 1=Left, 2=Right, 4=Top, 8=Bottom, 16=InsideHorizontal, 32=InsideVertical
    param(
        $Sheet,
        [int]$R1 = 0, [int]$C1 = 1, [int]$R2 = 0, [int]$C2 = 0,
        [int[]]$Rows,
        [int]$EdgeMask,
        [string]$Style = 'hair',
        $Color
    )
    $rowSet = $null
    if ($C1 -lt 1) { $C1 = 1 }
    if ($C2 -le 0) { $C2 = $C1 }
    if ($PSBoundParameters.ContainsKey('Rows')) {
        if ($null -eq $Rows -or $Rows.Count -eq 0) { return }
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            if ($rr -lt 1) { continue }
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        if ($rowSet.Count -eq 0) { return }
        $R1 = 0; $R2 = 0
    } else {
        if ($R1 -lt 1) { return }
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    $rgb = $null
    if ($null -ne $Color) { $rgb = $script:XlsxHexCache[$Color]; if ($null -eq $rgb) { $rgb = ConvertTo-XlsxRgbHex $Color } }
    if ($script:XlsxSerializerReady) {
        $op = [XRayTool.XlsxBorderOp]::new()
        $op.R1 = $R1; $op.C1 = $C1; $op.R2 = $R2; $op.C2 = $C2; $op.RowSet = $rowSet; $op.EdgeMask = $EdgeMask; $op.Style = $Style; $op.Rgb = $rgb
        $Sheet.BorderOps.Add($op)
        return
    }
    $Sheet.BorderOps.Add([pscustomobject]@{ R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet; EdgeMask = $EdgeMask; Style = $Style; Rgb = $rgb })
}

function ConvertTo-XlsxCfRules {
    # 条件付き書式の規則 @{ Operator; Value; Fill; FontColor; Bold } の一覧を、書き出す形 @{ Operator; Formula; FillRgb; FontRgb; Bold } にする
    param($Rules)
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($rule in $Rules) {
        $opName = switch ($rule.Operator) {
            3 { 'equal' }
            5 { 'greaterThan' }
            7 { 'greaterThanOrEqual' }
            default { [string]$rule.Operator }
        }
        $v = $rule.Value
        $formula = if ($v -is [string]) { '"' + $v.Replace('"', '""') + '"' } else { ConvertTo-ScalarText $v }
        $list.Add([pscustomobject]@{ Operator = $opName; Formula = $formula; FillRgb = (ConvertTo-XlsxRgbHex $rule.Fill); FontRgb = (ConvertTo-XlsxRgbHex $rule.FontColor); Bold = [bool]$rule.Bold })
    }
    return , $list
}

function Add-XlsxConditionalFormat {
    # Areas: @(r1, c1, r2, c2) の 1 範囲、またはその一覧。Rules: @{ Operator; Value; Fill; FontColor; Bold } の一覧、または ConvertTo-XlsxCfRules の結果
    # (同じ規則を多くのシートに付けるときは、変換した結果を渡して使い回す)
    param($Sheet, $Areas, $Rules)
    if ($null -eq $Areas -or $Areas.Count -eq 0 -or $null -eq $Rules -or $Rules.Count -eq 0) { return }
    $refs = [System.Collections.Generic.List[string]]::new()
    if ($Areas[0] -is [int] -or $Areas[0] -is [long]) {
        $refs.Add((Get-XRayAddress $Areas[0] $Areas[1] $Areas[2] $Areas[3]))
    } else {
        foreach ($a in $Areas) { $refs.Add((Get-XRayAddress $a[0] $a[1] $a[2] $a[3])) }
    }
    $ruleList = $Rules
    if ($null -eq $Rules[0].Formula) { $ruleList = ConvertTo-XlsxCfRules $Rules }
    $Sheet.ConditionalFormats.Add([pscustomobject]@{
        SqRef = ($refs -join ' ')
        Rules = $ruleList
    })
}

function Add-XlsxTable {
    param($Sheet, [string]$Name, [int]$R1, [int]$C1, [int]$R2, [int]$C2, [string[]]$ColumnNames, [string]$Style = 'TableStyleMedium1', [bool]$RowStripes = $true)
    $Sheet.Tables.Add([pscustomobject]@{
        Name        = $Name
        R1          = $R1; C1 = $C1; R2 = $R2; C2 = $C2
        Ref         = (Get-XRayAddress $R1 $C1 $R2 $C2)
        ColumnNames = $ColumnNames
        Style       = $Style
        RowStripes  = $RowStripes
    })
}

function Set-XlsxAutoFilter {
    param($Sheet, [int]$R1, [int]$C1, [int]$R2, [int]$C2)
    $Sheet.AutoFilterRef = Get-XRayAddress $R1 $C1 $R2 $C2
}

function Add-XlsxMergeCell {
    # セル範囲を結合する。表示されるのは左上のセルの値と書式 (範囲の他のセルには値を書かない)。
    # 結合した範囲は Excel が行の高さを自動で合わせないため、折り返す文字を入れるときは行の高さを指定する。
    param($Sheet, [int]$R1, [int]$C1, [int]$R2 = 0, [int]$C2 = 0)
    if ($R2 -lt $R1) { $R2 = $R1 }
    if ($C2 -lt $C1) { $C2 = $C1 }
    if ($R1 -eq $R2 -and $C1 -eq $C2) { return }
    if ($R1 -lt 1 -or $C1 -lt 1 -or $R2 -gt 1048576 -or $C2 -gt 16384) { throw ('Excel のセル範囲外です: ({0},{1})-({2},{3})' -f $R1, $C1, $R2, $C2) }
    $Sheet.MergeCells.Add((Get-XRayAddress $R1 $C1 $R2 $C2))
    if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
}

# ---------------------------------------------------------------- PowerShell フォールバック用スタイルレジストリ & シートライタ
function New-PsStyleRegistry {
    param([string]$DefaultFontName, [double]$DefaultFontSize)
    $reg = [pscustomobject]@{
        DefaultFontName   = $(if ($DefaultFontName) { $DefaultFontName } else { 'Meiryo UI' })
        DefaultFontSize   = $(if ($DefaultFontSize -gt 0) { $DefaultFontSize } else { 10.0 })
        CustomNumFmts     = [System.Collections.Generic.List[object]]::new()
        NumFmtMap         = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        NextNumFmtId      = 164
        FontXmls          = [System.Collections.Generic.List[string]]::new()
        FontMap           = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        FillXmls          = [System.Collections.Generic.List[string]]::new()
        FillMap           = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        BorderXmls        = [System.Collections.Generic.List[string]]::new()
        BorderMap         = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        XfXmls            = [System.Collections.Generic.List[string]]::new()
        XfMap             = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        DxfXmls           = [System.Collections.Generic.List[string]]::new()
        DxfMap            = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        SharedStrings     = [System.Collections.Generic.List[string]]::new()
        SsMap             = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        SharedStringCount = [long]0
    }
    $reg.NumFmtMap[''] = 0; $reg.NumFmtMap['General'] = 0; $reg.NumFmtMap['0'] = 1; $reg.NumFmtMap['@'] = 49
    [void](Get-PsFontId $reg $reg.DefaultFontName $reg.DefaultFontSize $false $false $false $null)
    $reg.FillXmls.Add('<fill><patternFill patternType="none"/></fill>')
    $reg.FillXmls.Add('<fill><patternFill patternType="gray125"/></fill>')
    $reg.FillMap[''] = 0
    $reg.BorderXmls.Add('<border><left/><right/><top/><bottom/><diagonal/></border>')
    $reg.BorderMap[''] = 0
    [void](Get-PsXfId $reg 0 0 0 0 $null $null $false 0)
    return $reg
}

function Get-PsNumFmtId {
    param($Reg, [string]$Fmt)
    if ([string]::IsNullOrEmpty($Fmt)) { return 0 }
    $id = 0
    if ($Reg.NumFmtMap.TryGetValue($Fmt, [ref]$id)) { return $id }
    $id = $Reg.NextNumFmtId++
    $Reg.NumFmtMap[$Fmt] = $id
    $Reg.CustomNumFmts.Add([pscustomobject]@{ Key = $id; Value = $Fmt })
    return $id
}

function Get-PsFontId {
    param($Reg, [string]$Name, [double]$Size, [bool]$Bold, [bool]$Italic, [bool]$Underline, [string]$Rgb)
    if ([string]::IsNullOrEmpty($Name)) { $Name = $Reg.DefaultFontName }
    if ($Size -le 0) { $Size = $Reg.DefaultFontSize }
    $szStr = $Size.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    $key = "$Name|$szStr|$([int]$Bold)$([int]$Italic)$([int]$Underline)|$Rgb"
    $id = 0
    if ($Reg.FontMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<font>')
    if ($Bold) { [void]$sb.Append('<b/>') }
    if ($Italic) { [void]$sb.Append('<i/>') }
    if ($Underline) { [void]$sb.Append('<u/>') }
    [void]$sb.Append('<sz val="').Append($szStr).Append('"/>')
    if ($Rgb) { [void]$sb.Append('<color rgb="FF').Append($Rgb).Append('"/>') }
    [void]$sb.Append('<name val="').Append((ConvertTo-XlsxXmlText $Name -Attribute)).Append('"/></font>')
    $id = $Reg.FontXmls.Count
    $Reg.FontMap[$key] = $id
    $Reg.FontXmls.Add($sb.ToString())
    return $id
}

function Get-PsFillId {
    param($Reg, [string]$Rgb)
    if ([string]::IsNullOrEmpty($Rgb)) { return 0 }
    $id = 0
    if ($Reg.FillMap.TryGetValue($Rgb, [ref]$id)) { return $id }
    $id = $Reg.FillXmls.Count
    $Reg.FillMap[$Rgb] = $id
    $Reg.FillXmls.Add('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $Rgb + '"/><bgColor indexed="64"/></patternFill></fill>')
    return $id
}

function Get-PsBorderId {
    param($Reg, [string]$Ls, [string]$Lc, [string]$Rs, [string]$Rc, [string]$Ts, [string]$Tc, [string]$Bs, [string]$Bc)
    if (-not $Ls -and -not $Rs -and -not $Ts -and -not $Bs) { return 0 }
    $key = "${Ls}:${Lc}|${Rs}:${Rc}|${Ts}:${Tc}|${Bs}:${Bc}"
    $id = 0
    if ($Reg.BorderMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<border>')
    foreach ($side in @(@('left', $Ls, $Lc), @('right', $Rs, $Rc), @('top', $Ts, $Tc), @('bottom', $Bs, $Bc))) {
        if (-not $side[1]) { [void]$sb.Append('<').Append($side[0]).Append('/>') }
        else {
            [void]$sb.Append('<').Append($side[0]).Append(' style="').Append($side[1]).Append('">')
            if ($side[2]) { [void]$sb.Append('<color rgb="FF').Append($side[2]).Append('"/>') }
            [void]$sb.Append('</').Append($side[0]).Append('>')
        }
    }
    [void]$sb.Append('<diagonal/></border>')
    $id = $Reg.BorderXmls.Count
    $Reg.BorderMap[$key] = $id
    $Reg.BorderXmls.Add($sb.ToString())
    return $id
}

function Get-PsXfId {
    param($Reg, [int]$NumFmtId, [int]$FontId, [int]$FillId, [int]$BorderId, [string]$HAlign, [string]$VAlign, [bool]$Wrap, [int]$Indent)
    $key = "$NumFmtId|$FontId|$FillId|$BorderId|$HAlign|$VAlign|$([int]$Wrap)|$Indent"
    $id = 0
    if ($Reg.XfMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<xf numFmtId="')
    [void]$sb.Append($NumFmtId).Append('" fontId="').Append($FontId).Append('" fillId="').Append($FillId).Append('" borderId="').Append($BorderId).Append('" xfId="0"')
    if ($NumFmtId -ne 0) { [void]$sb.Append(' applyNumberFormat="1"') }
    if ($FontId -ne 0) { [void]$sb.Append(' applyFont="1"') }
    if ($FillId -ne 0) { [void]$sb.Append(' applyFill="1"') }
    if ($BorderId -ne 0) { [void]$sb.Append(' applyBorder="1"') }
    $hasAlign = (-not [string]::IsNullOrEmpty($HAlign)) -or (-not [string]::IsNullOrEmpty($VAlign)) -or $Wrap -or ($Indent -gt 0)
    if ($hasAlign) {
        [void]$sb.Append(' applyAlignment="1"><alignment')
        if ($HAlign) { [void]$sb.Append(' horizontal="').Append($HAlign).Append('"') }
        if ($VAlign) { [void]$sb.Append(' vertical="').Append($VAlign).Append('"') }
        if ($Wrap) { [void]$sb.Append(' wrapText="1"') }
        if ($Indent -gt 0) { [void]$sb.Append(' indent="').Append($Indent).Append('"') }
        [void]$sb.Append('/></xf>')
    } else {
        [void]$sb.Append('/>')
    }
    $id = $Reg.XfXmls.Count
    $Reg.XfMap[$key] = $id
    $Reg.XfXmls.Add($sb.ToString())
    return $id
}

function Get-PsDxfId {
    param($Reg, [string]$FillRgb, [string]$FontRgb, [bool]$Bold)
    $key = "$FillRgb|$FontRgb|$([int]$Bold)"
    $id = 0
    if ($Reg.DxfMap.TryGetValue($key, [ref]$id)) { return $id }
    $sb = [Text.StringBuilder]::new('<dxf>')
    if ($Bold -or $FontRgb) {
        [void]$sb.Append('<font>')
        if ($Bold) { [void]$sb.Append('<b/><i val="0"/>') }
        if ($FontRgb) { [void]$sb.Append('<color rgb="FF').Append($FontRgb).Append('"/>') }
        [void]$sb.Append('</font>')
    }
    if ($FillRgb) { [void]$sb.Append('<fill><patternFill><bgColor rgb="FF').Append($FillRgb).Append('"/></patternFill></fill>') }
    [void]$sb.Append('</dxf>')
    $id = $Reg.DxfXmls.Count
    $Reg.DxfMap[$key] = $id
    $Reg.DxfXmls.Add($sb.ToString())
    return $id
}

function Get-PsOpRowLists {
    # 操作 (スタイル・罫線) の一覧から、行ごとに当たる操作の番号の一覧を作る (C# の WriteSheetData の前処理と同じ)。
    # 一覧の中は追加順のまま (後の操作が前の操作を上書きする順序を変えない)。行の範囲 (R1〜R2) か行の集合 (RowSet)
    param($Ops, [int]$MaxRow)
    $byRow = [object[]]::new($MaxRow + 1)
    for ($i = 0; $i -lt $Ops.Count; $i++) {
        $op = $Ops[$i]
        if ($null -ne $op.RowSet) {
            foreach ($rr in $op.RowSet) {
                if ($rr -lt 1 -or $rr -gt $MaxRow) { continue }
                $l = $byRow[$rr]
                if ($null -eq $l) { $l = [System.Collections.Generic.List[int]]::new(); $byRow[$rr] = $l }
                $l.Add($i)
            }
        } else {
            $r2 = [math]::Min($MaxRow, [int]$op.R2)
            for ($rr = [math]::Max(1, [int]$op.R1); $rr -le $r2; $rr++) {
                $l = $byRow[$rr]
                if ($null -eq $l) { $l = [System.Collections.Generic.List[int]]::new(); $byRow[$rr] = $l }
                $l.Add($i)
            }
        }
    }
    return , $byRow
}

function Resolve-PsXfId {
    # 行 Row の列 Col のセルのスタイル番号 (C# の ResolveXf と同じ)。当たる操作を追加順に重ねる (後の操作が前の操作を上書きする)
    param($Reg, [int]$Row, [int]$Col, [bool]$Formula, $RowStyles, $RowBorders, $StyleOps, $BorderOps)
    $fontName = $null; $fontSize = 0.0; $bold = $false; $italic = $false; $underline = $false
    $fontRgb = $null; $fillRgb = $null; $numFmt = $null; $hAlign = $null; $vAlign = $null
    $wrap = $false; $indent = 0
    if ($Formula) { $underline = $true; $fontRgb = '0563C1' }
    if ($null -ne $RowStyles) {
        foreach ($i in $RowStyles) {
            $op = $StyleOps[$i]
            if ($Col -lt $op.C1 -or $Col -gt $op.C2) { continue }
            if (-not [string]::IsNullOrEmpty($op.FontName)) { $fontName = $op.FontName }
            if ($op.FontSize -gt 0) { $fontSize = $op.FontSize }
            if ($op.Bold -ge 0) { $bold = ($op.Bold -eq 1) }
            if ($op.Italic -ge 0) { $italic = ($op.Italic -eq 1) }
            if ($op.Underline -ge 0) { $underline = ($op.Underline -eq 1) }
            if (-not [string]::IsNullOrEmpty($op.FontRgb)) { $fontRgb = $op.FontRgb }
            if (-not [string]::IsNullOrEmpty($op.FillRgb)) { $fillRgb = $op.FillRgb }
            if (-not [string]::IsNullOrEmpty($op.NumFmt)) { $numFmt = $op.NumFmt }
            if (-not [string]::IsNullOrEmpty($op.HAlign)) { $hAlign = $op.HAlign }
            if (-not [string]::IsNullOrEmpty($op.VAlign)) { $vAlign = $op.VAlign }
            if ($op.Wrap -ge 0) { $wrap = ($op.Wrap -eq 1) }
            if ($op.Indent -ge 0) { $indent = $op.Indent }
        }
    }
    $ls = $null; $lc = $null; $rs = $null; $rc = $null; $ts = $null; $tc = $null; $bs = $null; $bc = $null
    if ($null -ne $RowBorders) {
        foreach ($i in $RowBorders) {
            $op = $BorderOps[$i]
            if ($Col -lt $op.C1 -or $Col -gt $op.C2) { continue }
            $m = $op.EdgeMask
            if ((($m -band 1) -ne 0) -and $Col -eq $op.C1) { $ls = $op.Style; $lc = $op.Rgb }
            if ((($m -band 2) -ne 0) -and $Col -eq $op.C2) { $rs = $op.Style; $rc = $op.Rgb }
            if ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $Row -eq $op.R1)) { $ts = $op.Style; $tc = $op.Rgb }
            if ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $Row -eq $op.R2)) { $bs = $op.Style; $bc = $op.Rgb }
            if ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $Row -lt $op.R2) { $bs = $op.Style; $bc = $op.Rgb }
            if ((($m -band 32) -ne 0) -and $Col -lt $op.C2) { $rs = $op.Style; $rc = $op.Rgb }
        }
    }
    $nfId = Get-PsNumFmtId $Reg $numFmt
    $fId = Get-PsFontId $Reg $fontName $fontSize $bold $italic $underline $fontRgb
    $flId = Get-PsFillId $Reg $fillRgb
    $bId = Get-PsBorderId $Reg $ls $lc $rs $rc $ts $tc $bs $bc
    return (Get-PsXfId $Reg $nfId $fId $flId $bId $hAlign $vAlign $wrap $indent)
}

function Write-XlsxSheetDataPs {
    # C# の XlsxSheetWriter.WriteSheetData と同じ処理で、同じ XML を書く (C# をコンパイルできない環境用)
    param($Writer, $Reg, $Sheet)
    $maxRow = $Sheet.MaxRow
    $maxCol = $Sheet.MaxCol
    $singleByRow = [System.Collections.Generic.Dictionary[int, object]]::new()
    foreach ($sc in $Sheet.SingleCells) {
        $l = $null
        if (-not $singleByRow.TryGetValue($sc.Row, [ref]$l)) { $l = [System.Collections.Generic.List[object]]::new(); $singleByRow[$sc.Row] = $l }
        $l.Add($sc)
    }
    $styleOps = $Sheet.StyleOps.ToArray()
    $borderOps = $Sheet.BorderOps.ToArray()
    $inv = [Globalization.CultureInfo]::InvariantCulture

    # 性能: 行ごとに当たる行ブロック・スタイル操作・罫線操作を前もって一覧にする (各行で全操作を走査しない)
    $blocksByRow = [object[]]::new($maxRow + 1)
    foreach ($b in $Sheet.RowBlocks) {
        $r2 = [math]::Min($maxRow, $b.Row + $b.RowCount - 1)
        for ($rr = [math]::Max(1, $b.Row); $rr -le $r2; $rr++) {
            $l = $blocksByRow[$rr]
            if ($null -eq $l) { $l = [System.Collections.Generic.List[object]]::new(); $blocksByRow[$rr] = $l }
            $l.Add($b)
        }
    }
    $stylesByRow = Get-PsOpRowLists $styleOps $maxRow
    $bordersByRow = Get-PsOpRowLists $borderOps $maxRow

    # 性能: 当たる操作 (と上・下・内側の横罫線が付くか) が同じ行は、書き出す列と列ごとのスタイル番号を共有する (C# と同じ)
    $caches = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    $sig = [Text.StringBuilder]::new()
    $slotKind = [byte[]]::new($maxCol + 1)
    $slotStr = [string[]]::new($maxCol + 1)
    $slotNum = [double[]]::new($maxCol + 1)
    $slotDisp = [string[]]::new($maxCol + 1)
    $hasSlot = [bool[]]::new($maxCol + 1)
    # 性能: セルごとに関数を呼ばない (列名は前もって作り、共有文字列はその場で登録する)
    $colNames = [string[]]::new($maxCol + 1)
    for ($c = 1; $c -le $maxCol; $c++) { $colNames[$c] = Get-XRayColumnName $c }
    $ssMap = $Reg.SsMap
    $ssList = $Reg.SharedStrings
    $ssCount = 0

    $Writer.Write('<sheetData>')
    for ($r = 1; $r -le $maxRow; $r++) {
        $rStyles = $stylesByRow[$r]
        $rBorders = $bordersByRow[$r]
        [void]$sig.Clear()
        if ($null -ne $rStyles) { foreach ($i in $rStyles) { [void]$sig.Append($i).Append(',') } }
        [void]$sig.Append('|')
        if ($null -ne $rBorders) {
            foreach ($i in $rBorders) {
                $op = $borderOps[$i]
                $m = $op.EdgeMask
                $f = 0
                if ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R1)) { $f = $f -bor 1 }
                if ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R2)) { $f = $f -bor 2 }
                if ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $r -lt $op.R2) { $f = $f -bor 4 }
                [void]$sig.Append($i).Append(':').Append($f).Append(',')
            }
        }
        $key = $sig.ToString()
        $cache = $null
        if (-not $caches.TryGetValue($key, [ref]$cache)) {
            $act = [bool[]]::new($maxCol + 1)
            $cMin = $maxCol + 1; $cMax = 0
            $xfA = [int[]]::new($maxCol + 1); $xfB = [int[]]::new($maxCol + 1)
            for ($c = 0; $c -le $maxCol; $c++) { $xfA[$c] = -1; $xfB[$c] = -1 }
            if ($null -ne $rStyles) {
                foreach ($i in $rStyles) {
                    $op = $styleOps[$i]
                    if (-not [string]::IsNullOrEmpty($op.FillRgb)) {
                        for ($c = $op.C1; $c -le $op.C2; $c++) { $act[$c] = $true }
                        if ($op.C1 -lt $cMin) { $cMin = $op.C1 }
                        if ($op.C2 -gt $cMax) { $cMax = $op.C2 }
                    }
                }
            }
            if ($null -ne $rBorders) {
                foreach ($i in $rBorders) {
                    $op = $borderOps[$i]
                    $m = $op.EdgeMask
                    $horiz = ((($m -band 4) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R1)) -or
                             ((($m -band 8) -ne 0) -and ($null -ne $op.RowSet -or $r -eq $op.R2)) -or
                             ((($m -band 16) -ne 0) -and $null -eq $op.RowSet -and $r -lt $op.R2)
                    if ($horiz -or (($m -band 32) -ne 0)) {
                        for ($c = $op.C1; $c -le $op.C2; $c++) { $act[$c] = $true }
                        if ($op.C1 -lt $cMin) { $cMin = $op.C1 }
                        if ($op.C2 -gt $cMax) { $cMax = $op.C2 }
                    } else {
                        if (($m -band 1) -ne 0) { $act[$op.C1] = $true; if ($op.C1 -lt $cMin) { $cMin = $op.C1 }; if ($op.C1 -gt $cMax) { $cMax = $op.C1 } }
                        if (($m -band 2) -ne 0) { $act[$op.C2] = $true; if ($op.C2 -lt $cMin) { $cMin = $op.C2 }; if ($op.C2 -gt $cMax) { $cMax = $op.C2 } }
                    }
                }
            }
            $cache = [pscustomobject]@{ Active = $act; MinC = $cMin; MaxC = $cMax; Xf = $xfA; XfFormula = $xfB }
            $caches[$key] = $cache
        }
        $active = $cache.Active
        $xfPlain = $cache.Xf
        $xfFormula = $cache.XfFormula
        $rBlocks = $blocksByRow[$r]
        $rSingles = $null
        [void]$singleByRow.TryGetValue($r, [ref]$rSingles)

        $minC = $cache.MinC; $maxC = $cache.MaxC
        if ($null -ne $rBlocks) {
            foreach ($b in $rBlocks) {
                $ri = $r - $b.Row
                for ($j = 0; $j -lt $b.ColCount; $j++) {
                    $k = $b.Kinds[$ri, $j]
                    if ($k -eq 0) { continue }
                    $c = $b.Col + $j
                    $slotKind[$c] = $k; $slotStr[$c] = $b.Strs[$ri, $j]; $slotNum[$c] = $b.Nums[$ri, $j]; $slotDisp[$c] = $b.Displays[$ri, $j]
                    $hasSlot[$c] = $true
                    if ($c -lt $minC) { $minC = $c }
                    if ($c -gt $maxC) { $maxC = $c }
                }
            }
        }
        if ($null -ne $rSingles) {
            foreach ($sc in $rSingles) {
                $c = $sc.Col
                $slotKind[$c] = $sc.Kind; $slotStr[$c] = $sc.Str; $slotNum[$c] = $sc.Num; $slotDisp[$c] = $sc.Display
                $hasSlot[$c] = $true
                if ($c -lt $minC) { $minC = $c }
                if ($c -gt $maxC) { $maxC = $c }
            }
        }

        $ht = 0.0
        $hasHt = $Sheet.RowHeights.TryGetValue($r, [ref]$ht)
        if ($maxC -eq 0 -and -not $hasHt) { continue }

        $Writer.Write('<row r="'); $Writer.Write($r); $Writer.Write('"')
        if ($hasHt) {
            $Writer.Write(' ht="'); $Writer.Write($ht.ToString('R', $inv)); $Writer.Write('"')
            if ($Sheet.CustomHeightRows.Contains($r)) { $Writer.Write(' customHeight="1"') }
        }
        if ($maxC -eq 0) { $Writer.Write('/>'); continue }
        $Writer.Write('>')

        $rText = [string]$r
        for ($c = $minC; $c -le $maxC; $c++) {
            $has = $hasSlot[$c]
            if (-not $has -and -not $active[$c]) { continue }
            $kind = 0
            if ($has) { $kind = $slotKind[$c] }
            if ($kind -eq 3) { $xfs = $xfFormula } else { $xfs = $xfPlain }
            $xfId = $xfs[$c]
            if ($xfId -lt 0) {
                $xfId = Resolve-PsXfId -Reg $Reg -Row $r -Col $c -Formula ($kind -eq 3) -RowStyles $rStyles -RowBorders $rBorders -StyleOps $styleOps -BorderOps $borderOps
                $xfs[$c] = $xfId
            }
            if ($xfId -ne 0) { $head = '<c r="' + $colNames[$c] + $rText + '" s="' + $xfId + '"' } else { $head = '<c r="' + $colNames[$c] + $rText + '"' }
            if ($kind -eq 0) {
                $Writer.Write($head + '/>')
            } elseif ($kind -eq 1) {
                # 共有文字列の登録 (登録済みの文字列は同じ番号。出現回数は最後に SharedStringCount へ足す)
                $s = $slotStr[$c]
                if ($null -eq $s) { $s = '' }
                $ssCount++
                $ssId = 0
                if (-not $ssMap.TryGetValue($s, [ref]$ssId)) { $ssId = $ssList.Count; $ssMap[$s] = $ssId; $ssList.Add($s) }
                $Writer.Write($head + ' t="s"><v>' + $ssId + '</v></c>')
            } elseif ($kind -eq 2) {
                $d = $slotNum[$c]
                if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) {
                    $Writer.Write($head + '/>')
                } else {
                    if ($d -eq 0.0) { $d = 0.0 }
                    $Writer.Write($head + '><v>' + $d.ToString('R', $inv) + '</v></c>')
                }
            } elseif ($kind -eq 3) {
                $Writer.Write($head + ' t="str"><f>' + (ConvertTo-XlsxXmlText $slotStr[$c]) + '</f><v>' + (ConvertTo-XlsxXmlText ([string]$slotDisp[$c])) + '</v></c>')
            }
            $hasSlot[$c] = $false
        }
        $Writer.Write('</row>')
    }
    $Writer.Write('</sheetData>')
    $Reg.SharedStringCount += $ssCount
}

function Write-XlsxZipEntry {
    param($Zip, [string]$EntryName, [string]$Content)
    $entry = $Zip.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $sw = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
    try { $sw.Write($Content) } finally { $sw.Dispose() }
}

function Save-XlsxWorkbook {
    # ブックを Path のファイルに書き出す。Stream を渡すと、ファイルの代わりにそこへ書く (書き終えると閉じる)
    param($Workbook, [string]$Path, [switch]$ForcePowerShell, [IO.Stream]$Stream)
    if (-not $Path -and $null -eq $Stream) { throw 'ブックの保存先を指定してください。' }
    if ($Workbook.Sheets.Count -eq 0) { throw 'シートが 1 つもないブックは保存できません。' }
    $useCs = Initialize-XlsxSerializer -ForcePowerShell:$ForcePowerShell
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $reg = if ($useCs) { [XRayTool.XlsxStyleRegistry]::new($Workbook.DefaultFontName, $Workbook.DefaultFontSize) }
           else { New-PsStyleRegistry $Workbook.DefaultFontName $Workbook.DefaultFontSize }

    $tableOverrides = [System.Collections.Generic.List[string]]::new()
    $nextTableId = 1
    $nextDrawingId = 1

    $fs = $Stream
    if ($null -eq $fs) { $fs = [IO.File]::Create($Path) }
    try {
        $zip = [System.IO.Compression.ZipArchive]::new($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            # 1. 各シートとテーブルを先に書き出し、共有文字列・スタイル・dxf を確定させる
            $utf8NoBom = [Text.UTF8Encoding]::new($false)
            for ($si = 0; $si -lt $Workbook.Sheets.Count; $si++) {
                $ws = $Workbook.Sheets[$si]
                $sheetNo = $si + 1
                $pendingEntries = [System.Collections.Generic.List[object]]::new()
                $sheetEntry = $zip.CreateEntry("xl/worksheets/sheet$sheetNo.xml", [System.IO.Compression.CompressionLevel]::Optimal)
                $sw = [IO.StreamWriter]::new($sheetEntry.Open(), $utf8NoBom, 65536)
                try {
                    $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                    $sw.Write('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
                    if ($ws.TabColor) {
                        $sw.Write('<sheetPr><tabColor rgb="FF'); $sw.Write($ws.TabColor); $sw.Write('"/></sheetPr>')
                    }
                    $dimR = if ($ws.MaxRow -gt 0) { $ws.MaxRow } else { 1 }
                    $dimC = if ($ws.MaxCol -gt 0) { $ws.MaxCol } else { 1 }
                    $sw.Write('<dimension ref="A1:'); $sw.Write((Get-XRayAddress $dimR $dimC)); $sw.Write('"/>')

                    # sheetViews (目盛線・枠固定)
                    $sw.Write('<sheetViews><sheetView')
                    if (-not $ws.ShowGridLines) { $sw.Write(' showGridLines="0"') }
                    if ($si -eq $Workbook.ActiveSheetIndex) { $sw.Write(' tabSelected="1"') }
                    $sw.Write(' workbookViewId="0">')
                    if ($ws.FreezePanes) {
                        $tlCell = Get-XRayAddress ($ws.SplitRow + 1) ($ws.SplitColumn + 1)
                        if ($ws.SplitRow -gt 0 -and $ws.SplitColumn -gt 0) {
                            $sw.Write('<pane xSplit="'); $sw.Write($ws.SplitColumn); $sw.Write('" ySplit="'); $sw.Write($ws.SplitRow)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="bottomRight" state="frozen"/>')
                            $trCell = Get-XRayAddress 1 ($ws.SplitColumn + 1)
                            $blCell = Get-XRayAddress ($ws.SplitRow + 1) 1
                            $sw.Write('<selection pane="topRight" activeCell="'); $sw.Write($trCell); $sw.Write('" sqref="'); $sw.Write($trCell); $sw.Write('"/>')
                            $sw.Write('<selection pane="bottomLeft" activeCell="'); $sw.Write($blCell); $sw.Write('" sqref="'); $sw.Write($blCell); $sw.Write('"/>')
                            $sw.Write('<selection pane="bottomRight" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        } elseif ($ws.SplitRow -gt 0) {
                            $sw.Write('<pane ySplit="'); $sw.Write($ws.SplitRow)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="bottomLeft" state="frozen"/>')
                            $sw.Write('<selection pane="bottomLeft" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        } elseif ($ws.SplitColumn -gt 0) {
                            $sw.Write('<pane xSplit="'); $sw.Write($ws.SplitColumn)
                            $sw.Write('" topLeftCell="'); $sw.Write($tlCell); $sw.Write('" activePane="topRight" state="frozen"/>')
                            $sw.Write('<selection pane="topRight" activeCell="'); $sw.Write($tlCell); $sw.Write('" sqref="'); $sw.Write($tlCell); $sw.Write('"/>')
                        }
                    }
                    $sw.Write('</sheetView></sheetViews>')
                    $sw.Write('<sheetFormatPr defaultRowHeight="15"/>')

                    # cols (隣接する同じ幅をまとめる)
                    if ($ws.ColWidths.Count -gt 0) {
                        $colKeys = [int[]]::new($ws.ColWidths.Count)
                        $ws.ColWidths.Keys.CopyTo($colKeys, 0)
                        [Array]::Sort($colKeys)
                        $sw.Write('<cols>')
                        $ci = 0
                        while ($ci -lt $colKeys.Count) {
                            $cStart = $colKeys[$ci]
                            $cEnd = $cStart
                            $wVal = $ws.ColWidths[$cStart]
                            while ($ci + 1 -lt $colKeys.Count -and $colKeys[$ci + 1] -eq ($cEnd + 1) -and $ws.ColWidths[$colKeys[$ci + 1]] -eq $wVal) {
                                $ci++
                                $cEnd = $colKeys[$ci]
                            }
                            # Excel の OOXML 列幅は表示幅に余白 (~0.71) を足した値として解釈される
                            $ooW = ([math]::Round($wVal + 0.71, 4)).ToString('R', $inv)
                            $sw.Write('<col min="'); $sw.Write($cStart); $sw.Write('" max="'); $sw.Write($cEnd)
                            $sw.Write('" width="'); $sw.Write($ooW); $sw.Write('" customWidth="1"/>')
                            $ci++
                        }
                        $sw.Write('</cols>')
                    }

                    # sheetData
                    if ($useCs) {
                        $csBlocks = [XRayTool.XlsxRowBlock[]]::new($ws.RowBlocks.Count)
                        for ($i = 0; $i -lt $ws.RowBlocks.Count; $i++) {
                            $b = $ws.RowBlocks[$i]
                            if ($b -is [XRayTool.XlsxRowBlock]) { $csBlocks[$i] = $b; continue }
                            $cb = [XRayTool.XlsxRowBlock]::new()
                            $cb.Row = $b.Row; $cb.Col = $b.Col; $cb.RowCount = $b.RowCount; $cb.ColCount = $b.ColCount
                            $cb.Kinds = $b.Kinds; $cb.Strs = $b.Strs; $cb.Nums = $b.Nums; $cb.Displays = $b.Displays
                            $csBlocks[$i] = $cb
                        }
                        $csSingles = [XRayTool.XlsxSingleCell[]]::new($ws.SingleCells.Count)
                        for ($i = 0; $i -lt $ws.SingleCells.Count; $i++) {
                            $sc = $ws.SingleCells[$i]
                            $cs = [XRayTool.XlsxSingleCell]::new()
                            $cs.Row = $sc.Row; $cs.Col = $sc.Col; $cs.Kind = $sc.Kind; $cs.Str = $sc.Str; $cs.Num = $sc.Num; $cs.Display = $sc.Display
                            $csSingles[$i] = $cs
                        }
                        $csStyles = [XRayTool.XlsxStyleOp[]]::new($ws.StyleOps.Count)
                        for ($i = 0; $i -lt $ws.StyleOps.Count; $i++) {
                            $op = $ws.StyleOps[$i]
                            if ($op -is [XRayTool.XlsxStyleOp]) { $csStyles[$i] = $op; continue }
                            $co = [XRayTool.XlsxStyleOp]::new()
                            $co.R1 = $op.R1; $co.C1 = $op.C1; $co.R2 = $op.R2; $co.C2 = $op.C2; $co.RowSet = $op.RowSet
                            $co.FontName = $op.FontName; $co.FontSize = $op.FontSize
                            $co.Bold = $op.Bold; $co.Italic = $op.Italic; $co.Underline = $op.Underline
                            $co.FontRgb = $op.FontRgb; $co.FillRgb = $op.FillRgb; $co.NumFmt = $op.NumFmt
                            $co.HAlign = $op.HAlign; $co.VAlign = $op.VAlign; $co.Wrap = $op.Wrap; $co.Indent = $op.Indent
                            $csStyles[$i] = $co
                        }
                        $csBorders = [XRayTool.XlsxBorderOp[]]::new($ws.BorderOps.Count)
                        for ($i = 0; $i -lt $ws.BorderOps.Count; $i++) {
                            $op = $ws.BorderOps[$i]
                            if ($op -is [XRayTool.XlsxBorderOp]) { $csBorders[$i] = $op; continue }
                            $cb = [XRayTool.XlsxBorderOp]::new()
                            $cb.R1 = $op.R1; $cb.C1 = $op.C1; $cb.R2 = $op.R2; $cb.C2 = $op.C2; $cb.RowSet = $op.RowSet
                            $cb.EdgeMask = $op.EdgeMask; $cb.Style = $op.Style; $cb.Rgb = $op.Rgb
                            $csBorders[$i] = $cb
                        }
                        [XRayTool.XlsxSheetWriter]::WriteSheetData($sw, $reg, $ws.MaxRow, $ws.MaxCol, $csBlocks, $csSingles, $csStyles, $csBorders, $ws.RowHeights, $ws.CustomHeightRows)
                    } else {
                        Write-XlsxSheetDataPs -Writer $sw -Reg $reg -Sheet $ws
                    }

                    # autoFilter (テーブルが無いシートのみ)
                    if ($ws.AutoFilterRef -and $ws.Tables.Count -eq 0) {
                        $sw.Write('<autoFilter ref="'); $sw.Write($ws.AutoFilterRef); $sw.Write('"/>')
                    }

                    # mergeCells (スキーマの順序: autoFilter の後、conditionalFormatting の前)
                    if ($null -ne $ws.MergeCells -and $ws.MergeCells.Count -gt 0) {
                        $sw.Write('<mergeCells count="'); $sw.Write($ws.MergeCells.Count); $sw.Write('">')
                        foreach ($mref in $ws.MergeCells) { $sw.Write('<mergeCell ref="'); $sw.Write($mref); $sw.Write('"/>') }
                        $sw.Write('</mergeCells>')
                    }

                    # conditionalFormatting
                    $priority = 1
                    foreach ($cf in $ws.ConditionalFormats) {
                        $sw.Write('<conditionalFormatting sqref="'); $sw.Write($cf.SqRef); $sw.Write('">')
                        foreach ($rule in $cf.Rules) {
                            $dxfId = if ($useCs) { $reg.GetDxfId($rule.FillRgb, $rule.FontRgb, $rule.Bold) }
                                     else { Get-PsDxfId $reg $rule.FillRgb $rule.FontRgb $rule.Bold }
                            $sw.Write('<cfRule type="cellIs" dxfId="'); $sw.Write($dxfId)
                            $sw.Write('" priority="'); $sw.Write($priority)
                            $sw.Write('" stopIfTrue="1" operator="'); $sw.Write($rule.Operator); $sw.Write('"><formula>')
                            $sw.Write((ConvertTo-XlsxXmlText $rule.Formula))
                            $sw.Write('</formula></cfRule>')
                            $priority++
                        }
                        $sw.Write('</conditionalFormatting>')
                    }

                    $sw.Write('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
                    # 文字列として書いた数字 (HTTP ステータス・属性の値・ID など) に、Excel の「数値が文字列として保存されています」の印 (緑の三角) を付けない
                    $sw.Write('<ignoredErrors><ignoredError sqref="A1:'); $sw.Write((Get-XRayAddress $dimR $dimC)); $sw.Write('" numberStoredAsText="1"/></ignoredErrors>')

                    # drawing (図形) と tableParts。シートのリレーションは 1 つの .rels にまとめる
                    $relsSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
                    $relCount = 0
                    if ($ws.Shapes.Count -gt 0) {
                        $did = $nextDrawingId++
                        $relCount++
                        $drid = "rId$relCount"
                        $sw.Write('<drawing r:id="'); $sw.Write($drid); $sw.Write('"/>')
                        [void]$relsSb.Append('<Relationship Id="').Append($drid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing').Append($did).Append('.xml"/>')
                        $pendingEntries.Add(@("xl/drawings/drawing$did.xml", (Get-XlsxDrawingXml -Sheet $ws -Native:$useCs)))
                        $tableOverrides.Add('<Override PartName="/xl/drawings/drawing' + $did + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
                    }
                    if ($ws.Tables.Count -gt 0) {
                        $sw.Write('<tableParts count="'); $sw.Write($ws.Tables.Count); $sw.Write('">')
                        for ($ti = 0; $ti -lt $ws.Tables.Count; $ti++) {
                            $tb = $ws.Tables[$ti]
                            $tid = $nextTableId++
                            $relCount++
                            $rid = "rId$relCount"
                            $sw.Write('<tablePart r:id="'); $sw.Write($rid); $sw.Write('"/>')
                            [void]$relsSb.Append('<Relationship Id="').Append($rid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table').Append($tid).Append('.xml"/>')

                            $tbSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                            $tName = ConvertTo-XlsxXmlText $tb.Name -Attribute
                            [void]$tbSb.Append('<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="').Append($tid)
                            [void]$tbSb.Append('" name="').Append($tName).Append('" displayName="').Append($tName)
                            [void]$tbSb.Append('" ref="').Append($tb.Ref).Append('" totalsRowShown="0">')
                            [void]$tbSb.Append('<autoFilter ref="').Append($tb.Ref).Append('"/>')
                            [void]$tbSb.Append('<tableColumns count="').Append($tb.ColumnNames.Count).Append('">')
                            for ($tc = 0; $tc -lt $tb.ColumnNames.Count; $tc++) {
                                [void]$tbSb.Append('<tableColumn id="').Append($tc + 1).Append('" name="').Append((ConvertTo-XlsxXmlText $tb.ColumnNames[$tc] -Attribute)).Append('"/>')
                            }
                            [void]$tbSb.Append('</tableColumns>')
                            $stripes = if ($tb.RowStripes) { '1' } else { '0' }
                            [void]$tbSb.Append('<tableStyleInfo name="').Append((ConvertTo-XlsxXmlText $tb.Style -Attribute)).Append('" showFirstColumn="0" showLastColumn="0" showRowStripes="').Append($stripes).Append('" showColumnStripes="0"/></table>')
                            $pendingEntries.Add(@("xl/tables/table$tid.xml", $tbSb.ToString()))
                            $tableOverrides.Add('<Override PartName="/xl/tables/table' + $tid + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>')
                        }
                        $sw.Write('</tableParts>')
                    }
                    if ($relCount -gt 0) {
                        [void]$relsSb.Append('</Relationships>')
                        $pendingEntries.Add(@("xl/worksheets/_rels/sheet$sheetNo.xml.rels", $relsSb.ToString()))
                    }
                    $sw.Write('</worksheet>')
                } finally { $sw.Dispose() }
                foreach ($pe in $pendingEntries) {
                    Write-XlsxZipEntry $zip $pe[0] $pe[1]
                }
            }

            # 2. xl/sharedStrings.xml
            $ssEntry = $zip.CreateEntry('xl/sharedStrings.xml', [System.IO.Compression.CompressionLevel]::Optimal)
            $sw = [IO.StreamWriter]::new($ssEntry.Open(), $utf8NoBom, 65536)
            try {
                if ($useCs) {
                    [XRayTool.XlsxSheetWriter]::WriteSharedStrings($sw, $reg)
                } else {
                    $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                    $sw.Write('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="')
                    $sw.Write($reg.SharedStringCount)
                    $sw.Write('" uniqueCount="')
                    $sw.Write($reg.SharedStrings.Count)
                    $sw.Write('">')
                    foreach ($s in $reg.SharedStrings) {
                        $sw.Write('<si><t xml:space="preserve">')
                        $sw.Write((ConvertTo-XlsxXmlText $s -SharedString))
                        $sw.Write('</t></si>')
                    }
                    $sw.Write('</sst>')
                }
            } finally { $sw.Dispose() }

            # 3. xl/styles.xml
            $stSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
            if ($reg.CustomNumFmts.Count -gt 0) {
                [void]$stSb.Append('<numFmts count="').Append($reg.CustomNumFmts.Count).Append('">')
                foreach ($nf in $reg.CustomNumFmts) {
                    [void]$stSb.Append('<numFmt numFmtId="').Append($nf.Key).Append('" formatCode="').Append((ConvertTo-XlsxXmlText $nf.Value -Attribute)).Append('"/>')
                }
                [void]$stSb.Append('</numFmts>')
            }
            [void]$stSb.Append('<fonts count="').Append($reg.FontXmls.Count).Append('">')
            foreach ($x in $reg.FontXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</fonts>')
            [void]$stSb.Append('<fills count="').Append($reg.FillXmls.Count).Append('">')
            foreach ($x in $reg.FillXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</fills>')
            [void]$stSb.Append('<borders count="').Append($reg.BorderXmls.Count).Append('">')
            foreach ($x in $reg.BorderXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</borders>')
            [void]$stSb.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
            [void]$stSb.Append('<cellXfs count="').Append($reg.XfXmls.Count).Append('">')
            foreach ($x in $reg.XfXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</cellXfs>')
            [void]$stSb.Append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
            [void]$stSb.Append('<dxfs count="').Append($reg.DxfXmls.Count).Append('">')
            foreach ($x in $reg.DxfXmls) { [void]$stSb.Append($x) }
            [void]$stSb.Append('</dxfs>')
            [void]$stSb.Append('<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
            [void]$stSb.Append('</styleSheet>')
            Write-XlsxZipEntry $zip 'xl/styles.xml' $stSb.ToString()

            # 4. xl/workbook.xml & xl/_rels/workbook.xml.rels
            $wbSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
            [void]$wbSb.Append('<bookViews><workbookView activeTab="').Append($Workbook.ActiveSheetIndex).Append('"/></bookViews><sheets>')
            $wbRelsSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            $ctSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')

            for ($si = 0; $si -lt $Workbook.Sheets.Count; $si++) {
                $sheetNo = $si + 1
                $rid = "rId$sheetNo"
                $sName = ConvertTo-XlsxXmlText $Workbook.Sheets[$si].Name -Attribute
                [void]$wbSb.Append('<sheet name="').Append($sName).Append('" sheetId="').Append($sheetNo).Append('" r:id="').Append($rid).Append('"/>')
                [void]$wbRelsSb.Append('<Relationship Id="').Append($rid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet').Append($sheetNo).Append('.xml"/>')
                [void]$ctSb.Append('<Override PartName="/xl/worksheets/sheet').Append($sheetNo).Append('.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            }
            $sRid = $Workbook.Sheets.Count + 1
            [void]$wbRelsSb.Append('<Relationship Id="rId').Append($sRid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
            [void]$wbRelsSb.Append('<Relationship Id="rId').Append($sRid + 1).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
            [void]$wbRelsSb.Append('</Relationships>')
            [void]$wbSb.Append('</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
            foreach ($ov in $tableOverrides) { [void]$ctSb.Append($ov) }
            [void]$ctSb.Append('</Types>')

            Write-XlsxZipEntry $zip 'xl/workbook.xml' $wbSb.ToString()
            Write-XlsxZipEntry $zip 'xl/_rels/workbook.xml.rels' $wbRelsSb.ToString()
            Write-XlsxZipEntry $zip '[Content_Types].xml' $ctSb.ToString()
            Write-XlsxZipEntry $zip '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
