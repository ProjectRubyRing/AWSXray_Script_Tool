<#
.SYNOPSIS
  X-Ray ツールの自動テスト (Excel 不要)。Windows PowerShell 5.1 / PowerShell 7 のどちらでも動く。
.DESCRIPTION
  解析ロジック (分類・自己時間・バケット計算・JSON 読み込み) と、
  生成された本物の OpenXML (.xlsx) ファイルの内容 (セル値・数式・書式・テーブル・条件付き書式・枠固定・列幅) を検証する。
  実行: powershell -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
  分けて並列に実行: -Shards 3 -Shard 1 / 2 / 3 をそれぞれ別のプロセスで実行する (テストを順番に振り分ける。3 つの合計が全件)
#>
[CmdletBinding()]
param([ValidateRange(1, 64)][int]$Shards = 1, [ValidateRange(1, 64)][int]$Shard = 1)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\XRayCore.ps1'.Replace('\', [IO.Path]::DirectorySeparatorChar))

$script:pass = 0; $script:fail = 0; $script:itIndex = 0
function It {
    param([string]$Name, [scriptblock]$Body)
    $script:itIndex++
    if (($script:itIndex - 1) % $Shards -ne ($Shard - 1) % $Shards) { return }
    try { & $Body; $script:pass++; Write-Host ("  [PASS] {0}" -f $Name) -ForegroundColor Green }
    catch { $script:fail++; Write-Host ("  [FAIL] {0}`n         {1}" -f $Name, $_.Exception.Message) -ForegroundColor Red }
}
function Assert-Equal { param($Expected, $Actual, [string]$What = '')
    if (($null -eq $Expected) -ne ($null -eq $Actual)) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
    if ($Expected -is [double] -or $Actual -is [double]) {
        if ([math]::Abs([double]$Expected - [double]$Actual) -gt 1e-6) { throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual) }
    } elseif ($Expected -ne $Actual) {
        if ($Expected -is [string] -and $Actual -is [string] -and ($Expected.Length + $Actual.Length) -gt 600) {
            # 長い文字列 (シートの XML など) は、最初に違う位置の前後だけを示す
            $at = 0; $min = [math]::Min($Expected.Length, $Actual.Length)
            while ($at -lt $min -and $Expected[$at] -ceq $Actual[$at]) { $at++ }
            $from = [math]::Max(0, $at - 60)
            $cut = { param([string]$s) $s.Substring([math]::Min($from, $s.Length), [math]::Max(0, [math]::Min(160, $s.Length - $from))) }
            throw ("{0}: first difference at {1}`n         expected ...{2}...`n         but was  ...{3}..." -f $What, $at, (& $cut $Expected), (& $cut $Actual))
        }
        throw ("{0}: expected <{1}> but was <{2}>" -f $What, $Expected, $Actual)
    }
}
function Assert-True { param($Cond, [string]$What) if (-not $Cond) { throw "$What : expected true" } }
function Join-Root { param([string]$Rel) return (Join-Path $root ($Rel.Replace('\', [IO.Path]::DirectorySeparatorChar))) }

# 生成された本物の .xlsx (ZIP + XML) を読み取って検証用オブジェクトにする
function ConvertFrom-RgbHexToBgr {
    param([string]$Hex)
    if ([string]::IsNullOrEmpty($Hex)) { return -1 }
    $h = $Hex.Trim()
    if ($h.Length -eq 8) { $h = $h.Substring(2) }
    if ($h.Length -ne 6) { return -1 }
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16)
    return ($r + ($g * 256) + ($b * 65536))
}

# 性能: シートのセルは数万〜数十万個ある。[xml] の要素を PowerShell で 1 つずつたどると、Windows PowerShell 5.1 では
# 2,000 ノードのブックの読み取りだけで 1 分以上かかっていた。セル (sheetData) だけを C# の XmlReader で読む。
$script:SheetReaderSource = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;
namespace XRayTest {
    public sealed class Xf {
        public string nf; public int fc = -1; public int fill = -1; public bool b, i, u;
        public string ha, va; public bool wrap; public int ind; public object[] bd;
    }
    public sealed class Cell {
        public int r, c; public object v; public string display; public bool isFormula;
        public string nf; public int fc; public int fill; public bool b, i, u;
        public string ha, va; public bool wrap; public int ind; public object[] bd;
    }
    public sealed class SheetCells {
        public readonly List<Cell> Cells = new List<Cell>();
        public readonly Dictionary<long, Cell> Map = new Dictionary<long, Cell>();
        public readonly Dictionary<int, double> Heights = new Dictionary<int, double>();
    }
    public static class SheetReader {
        public static long Key(int r, int c) { return ((long)r << 20) | (long)(uint)c; }
        // xml: <sheetData> 〜 </sheetData>。値の無いセル (塗り・罫線だけ) も含める
        public static SheetCells Read(string xml, string[] shared, Xf[] xfs) {
            var inv = CultureInfo.InvariantCulture;
            var res = new SheetCells();
            using (var rd = XmlReader.Create(new StringReader(xml))) {
                Cell cell = null; string type = null; string value = null; string formula = null; string tag = null;
                while (rd.Read()) {
                    if (rd.NodeType == XmlNodeType.Element) {
                        string name = rd.LocalName;
                        if (name == "row") {
                            string ht = rd.GetAttribute("ht");
                            if (!string.IsNullOrEmpty(ht)) res.Heights[int.Parse(rd.GetAttribute("r"), inv)] = double.Parse(ht, inv);
                        } else if (name == "c") {
                            cell = new Cell();
                            string a = rd.GetAttribute("r"); int p = 0; int col = 0;
                            while (p < a.Length && a[p] >= 'A' && a[p] <= 'Z') { col = col * 26 + (a[p] - 'A' + 1); p++; }
                            cell.c = col; cell.r = int.Parse(a.Substring(p), inv);
                            string s = rd.GetAttribute("s");
                            Xf x = xfs[string.IsNullOrEmpty(s) ? 0 : int.Parse(s, inv)];
                            cell.nf = x.nf; cell.fc = x.fc; cell.fill = x.fill; cell.b = x.b; cell.i = x.i; cell.u = x.u;
                            cell.ha = x.ha; cell.va = x.va; cell.wrap = x.wrap; cell.ind = x.ind; cell.bd = x.bd;
                            type = rd.GetAttribute("t"); value = null; formula = null; tag = null;
                            if (rd.IsEmptyElement) { Add(res, cell); cell = null; }
                        } else if (cell != null && (name == "v" || name == "f")) {
                            tag = name;
                            if (name == "v") value = ""; else formula = "";
                            if (rd.IsEmptyElement) tag = null;
                        }
                    } else if (rd.NodeType == XmlNodeType.EndElement) {
                        if (rd.LocalName == "v" || rd.LocalName == "f") { tag = null; }
                        else if (rd.LocalName == "c" && cell != null) {
                            if (formula != null) { cell.isFormula = true; cell.v = "=" + formula; cell.display = value; }
                            else if (type == "s") cell.v = shared[int.Parse(value, inv)];
                            else if (value != null) cell.v = double.Parse(value, inv);
                            Add(res, cell); cell = null;
                        }
                    } else if (tag != null && (rd.NodeType == XmlNodeType.Text || rd.NodeType == XmlNodeType.SignificantWhitespace || rd.NodeType == XmlNodeType.Whitespace)) {
                        if (tag == "v") value += rd.Value; else formula += rd.Value;
                    }
                }
            }
            return res;
        }
        static void Add(SheetCells res, Cell cell) {
            long k = Key(cell.r, cell.c);
            if (res.Map.ContainsKey(k)) throw new InvalidDataException("duplicate cell r" + cell.r + "c" + cell.c);
            res.Map[k] = cell; res.Cells.Add(cell);
        }
    }
}
'@
$sheetReaderRef = @{}
if ($PSVersionTable.PSEdition -eq 'Desktop') { $sheetReaderRef['ReferencedAssemblies'] = 'System.Xml' }
if (-not ('XRayTest.SheetReader' -as [type])) { Add-Type -TypeDefinition $script:SheetReaderSource @sheetReaderRef -ErrorAction Stop }

function Read-XlsxWorkbook {
    param([Parameter(Mandatory)][string]$Path)
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $fs = [IO.File]::OpenRead($Path)
    try {
        $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Read)
        try {
            $readText = {
                param([string]$EntryName)
                $en = $zip.GetEntry($EntryName)
                if ($null -eq $en) { return $null }
                $sr = [IO.StreamReader]::new($en.Open(), [Text.Encoding]::UTF8)
                try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
            }
            $readXml = {
                param([string]$EntryName)
                $xmlText = & $readText $EntryName
                if ($null -eq $xmlText) { return $null }
                return [xml]$xmlText
            }
            foreach ($req in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/styles.xml', 'xl/sharedStrings.xml')) {
                if ($null -eq $zip.GetEntry($req)) { throw "必須パーツがありません: $req" }
            }
            # sharedStrings
            $ssDoc = & $readXml 'xl/sharedStrings.xml'
            $shared = [System.Collections.Generic.List[string]]::new()
            if ($null -ne $ssDoc.sst -and $null -ne $ssDoc.sst.si) {
                foreach ($si in $ssDoc.sst.si) {
                    if ($null -eq $si) { continue }
                    $t = $si.t
                    if ($t -is [System.Xml.XmlElement]) { $txt = $t.InnerText } else { $txt = [string]$t }
                    $shared.Add($txt)
                }
            }
            # styles
            $stDoc = & $readXml 'xl/styles.xml'
            $numFmts = @{ 0 = 'General'; 1 = '0'; 49 = '@' }
            if ($null -ne $stDoc.styleSheet.numFmts -and $null -ne $stDoc.styleSheet.numFmts.numFmt) {
                foreach ($nf in $stDoc.styleSheet.numFmts.numFmt) {
                    if ($null -eq $nf) { continue }
                    $numFmts[[int]$nf.numFmtId] = [string]$nf.formatCode
                }
            }
            $fonts = [System.Collections.Generic.List[object]]::new()
            foreach ($fn in $stDoc.styleSheet.fonts.font) {
                if ($null -eq $fn) { continue }
                $fc = -1
                if ($null -ne $fn.color -and $fn.color.rgb) { $fc = ConvertFrom-RgbHexToBgr $fn.color.rgb }
                $fonts.Add([pscustomobject]@{
                    b = ($null -ne $fn.b); i = ($null -ne $fn.i); u = ($null -ne $fn.u)
                    fc = $fc; sz = $(if ($fn.sz) { [double]::Parse($fn.sz.val, $inv) } else { 0.0 })
                })
            }
            $fills = [System.Collections.Generic.List[int]]::new()
            foreach ($fl in $stDoc.styleSheet.fills.fill) {
                if ($null -eq $fl) { continue }
                $rgb = -1
                if ($null -ne $fl.patternFill.fgColor -and $fl.patternFill.fgColor.rgb) { $rgb = ConvertFrom-RgbHexToBgr $fl.patternFill.fgColor.rgb }
                $fills.Add($rgb)
            }
            $borders = [System.Collections.Generic.List[object]]::new()
            foreach ($bd in $stDoc.styleSheet.borders.border) {
                if ($null -eq $bd) { continue }
                $sides = [object[]]::new(4)
                $map = @(@(0, $bd.left), @(1, $bd.top), @(2, $bd.right), @(3, $bd.bottom))
                foreach ($sm in $map) {
                    $el = $sm[1]
                    if ($null -ne $el -and $el.style) {
                        $c = if ($el.color -and $el.color.rgb) { ConvertFrom-RgbHexToBgr $el.color.rgb } else { 0 }
                        $sides[$sm[0]] = @([string]$el.style, $c)
                    }
                }
                $borders.Add($sides)
            }
            $xfs = [System.Collections.Generic.List[XRayTest.Xf]]::new()
            foreach ($xf in $stDoc.styleSheet.cellXfs.xf) {
                if ($null -eq $xf) { continue }
                $nfId = [int]$xf.numFmtId
                $fId = [int]$xf.fontId
                $flId = [int]$xf.fillId
                $bId = [int]$xf.borderId
                $ha = $null; $va = $null; $wrap = $false; $ind = 0
                if ($null -ne $xf.alignment) {
                    $ha = $xf.alignment.horizontal; $va = $xf.alignment.vertical
                    $wrap = ($xf.alignment.wrapText -eq '1')
                    if ($xf.alignment.indent) { $ind = [int]$xf.alignment.indent }
                }
                $x = [XRayTest.Xf]::new()
                $x.nf = $(if ($numFmts.ContainsKey($nfId)) { $numFmts[$nfId] } else { 'General' })
                $x.fc = $fonts[$fId].fc; $x.b = $fonts[$fId].b; $x.i = $fonts[$fId].i; $x.u = $fonts[$fId].u
                $x.fill = $fills[$flId]
                if ($null -ne $ha) { $x.ha = $ha }
                if ($null -ne $va) { $x.va = $va }
                $x.wrap = $wrap; $x.ind = $ind
                $bd = $borders[$bId]
                if ($null -ne $bd[0] -or $null -ne $bd[1] -or $null -ne $bd[2] -or $null -ne $bd[3]) { $x.bd = $bd }
                $xfs.Add($x)
            }
            $sharedArr = $shared.ToArray(); $xfArr = $xfs.ToArray()
            # workbook & rels
            $wbDoc = & $readXml 'xl/workbook.xml'
            $wbRelsDoc = & $readXml 'xl/_rels/workbook.xml.rels'
            $relMap = @{}
            foreach ($rel in $wbRelsDoc.Relationships.Relationship) {
                if ($null -eq $rel) { continue }
                $relMap[[string]$rel.Id] = [string]$rel.Target
            }
            $activeTab = 0
            if ($null -ne $wbDoc.workbook.bookViews -and $null -ne $wbDoc.workbook.bookViews.workbookView -and $wbDoc.workbook.bookViews.workbookView.activeTab) {
                $activeTab = [int]$wbDoc.workbook.bookViews.workbookView.activeTab
            }

            $sheets = [System.Collections.Generic.List[object]]::new()
            foreach ($shNode in $wbDoc.workbook.sheets.sheet) {
                if ($null -eq $shNode) { continue }
                $rid = $shNode.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                $target = 'xl/' + $relMap[$rid].TrimStart('/')
                $wsText = & $readText $target
                $sd1 = $wsText.IndexOf('<sheetData>', [StringComparison]::Ordinal)
                $sd2 = $wsText.IndexOf('</sheetData>', [StringComparison]::Ordinal)
                if ($sd1 -lt 0 -or $sd2 -lt $sd1) { throw "sheetData がありません: $target" }
                $sdLen = $sd2 - $sd1 + '</sheetData>'.Length
                $parsedCells = [XRayTest.SheetReader]::Read($wsText.Substring($sd1, $sdLen), $sharedArr, $xfArr)
                # セル以外 (列幅・枠固定・条件付き書式・結合など) は [xml] で読む
                $wsEl = ([xml]($wsText.Remove($sd1, $sdLen).Insert($sd1, '<sheetData/>'))).worksheet
                $tab = -1
                if ($null -ne $wsEl.sheetPr -and $null -ne $wsEl.sheetPr.tabColor -and $wsEl.sheetPr.tabColor.rgb) {
                    $tab = ConvertFrom-RgbHexToBgr $wsEl.sheetPr.tabColor.rgb
                }
                $sv = $wsEl.sheetViews.sheetView
                $gridlines = ($sv.showGridLines -ne '0')
                $splitRow = 0; $splitCol = 0; $freeze = $false
                if ($null -ne $sv.pane) {
                    if ($sv.pane.ySplit) { $splitRow = [int]$sv.pane.ySplit }
                    if ($sv.pane.xSplit) { $splitCol = [int]$sv.pane.xSplit }
                    $freeze = ($sv.pane.state -eq 'frozen' -or $sv.pane.state -eq 'frozenSplit')
                }
                $colWidths = @{}
                if ($null -ne $wsEl.cols -and $null -ne $wsEl.cols.col) {
                    foreach ($col in $wsEl.cols.col) {
                        if ($null -eq $col) { continue }
                        $w = [double]::Parse($col.width, $inv) - 0.71
                        for ($cc = [int]$col.min; $cc -le [int]$col.max; $cc++) {
                            $colWidths[$cc] = $w
                            $colWidths[[string]$cc] = $w
                        }
                    }
                }
                $tables = [System.Collections.Generic.List[object]]::new()
                $shRelPath = 'xl/worksheets/_rels/' + [IO.Path]::GetFileName($target) + '.rels'
                $shRelDoc = & $readXml $shRelPath
                if ($null -ne $shRelDoc -and $null -ne $shRelDoc.Relationships.Relationship) {
                    foreach ($rel in $shRelDoc.Relationships.Relationship) {
                        if ($null -eq $rel) { continue }
                        if ($rel.Type -like '*/table') {
                            $tPath = 'xl/' + ([string]$rel.Target).TrimStart('.').TrimStart('/')
                            $tDoc = & $readXml $tPath
                            if ($null -ne $tDoc) {
                                $tb = $tDoc.table
                                $cols = @($tb.tableColumns.tableColumn | ForEach-Object { [string]$_.name })
                                $tables.Add([pscustomobject]@{
                                    name = [string]$tb.name; displayName = [string]$tb.displayName
                                    ref = [string]$tb.ref; style = [string]$tb.tableStyleInfo.name
                                    stripes = ($tb.tableStyleInfo.showRowStripes -eq '1'); columns = $cols
                                })
                            }
                        }
                    }
                }
                $cfs = [System.Collections.Generic.List[object]]::new()
                if ($null -ne $wsEl.conditionalFormatting) {
                    foreach ($cf in $wsEl.conditionalFormatting) {
                        if ($null -eq $cf) { continue }
                        $rules = @($cf.cfRule | ForEach-Object {
                            [pscustomobject]@{ op = [string]$_.operator; formula = [string]$_.formula; dxfId = [int]$_.dxfId }
                        })
                        $cfs.Add([pscustomobject]@{ sqref = [string]$cf.sqref; rules = $rules })
                    }
                }
                $merges = [System.Collections.Generic.List[string]]::new()
                if ($null -ne $wsEl.mergeCells) {
                    foreach ($mc in $wsEl.mergeCells.mergeCell) { if ($null -ne $mc) { $merges.Add([string]$mc.ref) } }
                }
                $sheets.Add([pscustomobject]@{
                    name = [string]$shNode.name; tab = $tab; gridlines = $gridlines
                    freeze = $freeze; splitRow = $splitRow; splitCol = $splitCol
                    colWidths = $colWidths; cells = $parsedCells.Cells; cellMap = $parsedCells.Map; tables = $tables; cfs = $cfs
                    autofilter = $(if ($null -ne $wsEl.autoFilter) { [string]$wsEl.autoFilter.ref } else { $null })
                    merges = $merges.ToArray(); rowHeights = $parsedCells.Heights
                })
            }
            return [pscustomobject]@{ activeTab = $activeTab; sheets = $sheets.ToArray() }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

function Get-XlsxCell {
    param($Sheet, [int]$Row, [int]$Col)
    if ($Row -lt 1 -or $Col -lt 1) { throw ("不正なセル座標です: ({0}, {1})" -f $Row, $Col) }
    $found = $null
    [void]$Sheet.cellMap.TryGetValue([XRayTest.SheetReader]::Key($Row, $Col), [ref]$found)
    return $found
}

function Read-XlsxEntries {
    param([Parameter(Mandatory)][string]$Path)
    $map = @{}
    $fs = [IO.File]::OpenRead($Path)
    try {
        $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($en in $zip.Entries) {
                $sr = [IO.StreamReader]::new($en.Open(), [Text.Encoding]::UTF8)
                try { $map[$en.FullName] = $sr.ReadToEnd() } finally { $sr.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
    return $map
}

function Get-ComparableXml {
    # 2 つのブックの XML を比べるときに、Index の「作成 yyyy-MM-dd HH:mm」を除く。
    # 2 回の書き出しの間に分が変わると、同じ内容でも一致しない (テストが時刻によって失敗する)
    param([string]$Xml)
    return [regex]::Replace($Xml, '作成 \d{4}-\d{2}-\d{2} \d{2}:\d{2}', '作成 (時刻)')
}

# リンクは HYPERLINK 関数として書き込む
$script:LinkFormulaRegex = '^=HYPERLINK\("((?:[^"]|"")*)","((?:[^"]|"")*)"\)$'
function Get-CellText {
    # セルに表示される文字列 (HYPERLINK 関数なら表示名)
    param($Value)
    $m = [regex]::Match([string]$Value, $script:LinkFormulaRegex)
    if ($m.Success) { return $m.Groups[2].Value.Replace('""', '"') }
    return [string]$Value
}
function Get-SheetLinks {
    # シートのリンク一覧: r, c, address (URL), sub (ブック内のリンク先。'#' の後ろ), text (表示名)
    param($Sheet)
    foreach ($cell in $Sheet.cells) {
        if (-not $cell.isFormula) { continue }
        $m = [regex]::Match([string]$cell.v, $script:LinkFormulaRegex)
        if (-not $m.Success) { continue }
        $loc = $m.Groups[1].Value.Replace('""', '"')
        $address = $loc; $sub = ''
        if ($loc.StartsWith('#')) { $address = ''; $sub = $loc.Substring(1) }
        [pscustomobject]@{ r = $cell.r; c = $cell.c; address = $address; sub = $sub; text = $m.Groups[2].Value.Replace('""', '"'); display = $cell.display }
    }
}

function Get-Model {
    param([string]$Json, [string]$Name = 'test.json')
    $traces = Get-TraceObjects (ConvertFrom-JsonText $Json)
    $m = New-XRayTraceModel -TraceInfo $traces[0] -SourceName $Name
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 50)
    return $m
}
function Get-WorstStatus { param($Nodes) $w = 'OK'; foreach ($n in $Nodes) { $w = Get-XRayMapWorseStatus $w $n.Status }; return $w }
function Get-Node { param($Model, [string]$Id) return @($Model.Nodes | Where-Object { $_.Id -eq $Id })[0] }
function New-Doc {
    # サブセグメントの配列から 1 セグメントの Raw data JSON を作る
    param($Subsegments, [double]$End = 1.0)
    $doc = @{ id = 'seg0'; name = 'svc'; trace_id = '1-00000000-000000000000000000000000'; start_time = 1000.0; end_time = 1000.0 + $End; subsegments = $Subsegments }
    return (@{ Id = '1-00000000-000000000000000000000000'; Segments = @(@{ Id = 'seg0'; Document = $doc }) } | ConvertTo-Json -Depth 30)
}

[void](ConvertFrom-JsonText '{}')
Write-Host ("PowerShell {0} / JSON parser: {1}" -f $PSVersionTable.PSVersion, $script:JsonParserKind)

Write-Host 'JSON / モデル'
It 'JSON の日時らしい文字列・キーの大文字小文字・小数の表記をそのまま保つ (PowerShell 7 でも)' {
    $o = ConvertFrom-JsonText '{"ts":"2026-12-10T04:45:00.123Z","Id":"upper","id":"lower","n":1765281100.42,"i":7,"a":[1,"x",{"k":null}],"b":true}'
    Assert-Equal '2026-12-10T04:45:00.123Z' $o['ts'] 'date-like string'
    Assert-True ($o['ts'] -is [string]) 'string type'
    Assert-Equal 'upper' $o['Id'] 'Id'
    Assert-Equal 'lower' $o['id'] 'id'
    Assert-Equal '1765281100.42' (ConvertTo-ScalarText $o['n']) 'decimal text'
    Assert-Equal 7 (ConvertTo-Double $o['i']) 'int'
    Assert-Equal 3 @($o['a']).Count 'array'
    Assert-True ($o['a'][2] -is [System.Collections.IDictionary]) 'nested object'
    Assert-True ($o['b'] -is [bool]) 'bool'
    $arr = ConvertFrom-JsonText '[{"id":"x"}]'
    Assert-True ($arr -is [array]) 'top-level array stays array'
    Assert-Equal 1 $arr.Count 'one element'
}
It 'Raw data (Document が文字列) を読み込める' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 9 $m.Nodes.Count 'nodes'
    Assert-Equal 912.0 ([math]::Round($m.TotalMs, 3)) 'total'
}
It '壊れた Segment.Document の位置と理由をエラーに残す' {
    $j = '{"Id":"1-a","Segments":[{"Id":"s1","Document":"{\"id\":\"s1\",\"start_time\":1,\"end_time\":2}"},{"Id":"s2","Document":"{\"id\":\"s2\",\"start_ti"}]}'
    $t = Get-TraceObjects (ConvertFrom-JsonText $j)
    Assert-True ($t[0].Error -like 'Segments`[1`] の解析に失敗しました: *') ("error: " + $t[0].Error)
    Assert-True ($t[0].Error.Length -gt 'Segments[1] の解析に失敗しました: '.Length) 'has inner reason'
    $t2 = Get-TraceObjects (ConvertFrom-JsonText '{"Segments":[{"Document":{"name":"noid"}}]}')
    Assert-True ($t2[0].Error -like '*id がありません*') ("error: " + $t2[0].Error)
}
It 'Segment の外側と Document の ID が違う場合はそのトレースだけを拒否する' {
    $ts = Get-TraceObjects (ConvertFrom-JsonText '{"Traces":[{"Id":"bad","Segments":[{"Id":"a","Document":{"id":"b"}}]},{"Id":"good","Segments":[{"Id":"c","Document":{"id":"c"}}]}]}')
    Assert-True ($ts[0].Error -like '*Segment.Id と Document.id が一致しません*') 'mismatched segment'
    Assert-Equal 0 $ts[0].Docs.Count
    Assert-Equal 1 $ts[1].Docs.Count
}
It '埋め込みサブセグメントの親IDを補う' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_ok_object_doc.json')))
    Assert-Equal '1111222233334444' (Get-Node $m '1111222233335551').ParentId 'parent id'
}
It '開始時刻の無いルートは末尾に並ぶ' {
    $j = '{"Segments":[{"Document":{"id":"x","name":"nostart"}},{"Document":{"id":"y","name":"ok","start_time":10,"end_time":11}}]}'
    $m = Get-Model $j
    Assert-Equal 'y' $m.Nodes[0].Id 'first node'
}

It '独立セグメントは trace_id ごとに分離し、ID 不明分とも混ぜない' {
    $j = '[{"trace_id":"1-a","id":"a","start_time":10,"end_time":11},{"trace_id":"1-b","id":"b","start_time":100,"end_time":101},{"trace_id":"1-a","id":"a2","start_time":10,"end_time":10.5},{"id":"unknown","start_time":1,"end_time":2}]'
    $t = Get-TraceObjects (ConvertFrom-JsonText $j)
    Assert-Equal 3 $t.Count
    Assert-Equal '1-a' $t[0].TraceId
    Assert-Equal 2 $t[0].Docs.Count
    Assert-Equal 1000.0 (New-XRayTraceModel $t[0]).TotalMs
    Assert-Equal '1-b' $t[1].TraceId
    Assert-Equal '' $t[2].TraceId
}
It '子セグメントの HTTP 503 と処理中のノードを OK としない' {
    $m = Get-Model (New-Doc @(
        @{ id = 'remote'; name = 'downstream'; start_time = 1000.1; end_time = 1000.2; http = @{ response = @{ status = 503 } } },
        @{ id = 'pending'; name = 'pending'; start_time = 1000.3; in_progress = $true }
    ))
    Assert-Equal 'Fault' (Get-Node $m 'remote').Status
    Assert-Equal 'Pending' (Get-Node $m 'pending').Status
    Assert-Equal 'Fault' (Get-WorstStatus $m.Nodes)
    Assert-Equal 0 @(Get-NodeErrorRows (Get-Node $m 'pending')).Count
}
It 'JSON の小数 (decimal) を最も近い double に変換する (Windows PowerShell 5.1 でも PowerShell 7 と同じ値)' {
    # .NET Framework の decimal → double 変換はエポック秒の約 4% で 1 ulp ずれる。期待値は正しく丸めた double のビット列
    $cases = @(
        @('1799059647.5900419', 4745332611069887295), @('1756914450.4423789', 4745155841300910064),
        @('1831200597.6625827', 4745467419985340353), @('1789236944.3233815', 4745291411666285128),
        @('1765281035.3999999', 4745190933301664153), @('1765281035.24', 4745190933300993065)
    )
    foreach ($c in $cases) {
        $v = ConvertTo-Double ([decimal]::Parse($c[0], [Globalization.CultureInfo]::InvariantCulture))
        Assert-Equal ([long]$c[1]) ([BitConverter]::DoubleToInt64Bits($v)) $c[0]
    }
    Assert-Equal 1765281035.0 (ConvertTo-Double ([decimal]1765281035)) 'integral decimal'
    Assert-Equal -1.5 (ConvertTo-Double ([decimal]-1.5)) 'negative'
    Assert-Equal 1e20 (ConvertTo-Double ([decimal]::Parse('100000000000000000000.5', [Globalization.CultureInfo]::InvariantCulture))) 'beyond 2^53'
    # サンプルの Initialization (0.24 → 0.3999999) の所要はエディションによらず同じ double
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    $expected = ([BitConverter]::Int64BitsToDouble(4745190933301664153) - [BitConverter]::Int64BitsToDouble(4745190933300993065)) * 1000.0
    Assert-Equal ([BitConverter]::DoubleToInt64Bits($expected)) ([BitConverter]::DoubleToInt64Bits((Get-Node $m 'b000000000000011').DurationMs)) 'Initialization duration bits'
}
It '逆転した時刻と非有限値を時間集計に含めない' {
    $m = Get-Model '{"id":"a","start_time":10,"end_time":11,"subsegments":[{"id":"bad","start_time":999,"end_time":9}]}'
    Assert-Equal 1000.0 $m.TotalMs
    Assert-Equal $null (Get-Node $m 'bad').DurationMs
    Assert-Equal $null (ConvertTo-Double 'NaN')
    Assert-Equal $null (ConvertTo-Double 'Infinity')
}
It 'parent_id が循環参照していてもクラッシュせず全ノードを出力する' {
    $j = '{"Segments":[{"Document":{"id":"a","parent_id":"b","name":"svc-a","start_time":10,"end_time":11}},{"Document":{"id":"b","parent_id":"a","name":"svc-b","start_time":10.1,"end_time":10.9}}]}'
    $m = Get-Model $j
    Assert-Equal 2 $m.Nodes.Count 'cyclic nodes'
    Assert-Equal 1 $m.Roots.Count 'broken cycle root'
}

It '復元した階層と表示上の親IDが一致し、孤立・循環を注記する' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"r","subsegments":[{"id":"embedded","parent_id":"wrong"}]}},{"Document":{"id":"orphan","parent_id":"missing"}},{"Document":{"id":"cycle","parent_id":"cycle"}}]}'
    Assert-Equal 'r' (Get-Node $m 'embedded').ParentId
    Assert-True ((Get-Node $m 'embedded').Note -like '*不一致*') 'mismatch'
    Assert-True ((Get-Node $m 'orphan').Note -like '*存在しない*') 'orphan'
    Assert-True ((Get-Node $m 'cycle').Note -like '*循環*') 'cycle'
}
It '独立ドキュメントの長い親子関係は途中の埋め込みノードを含めて循環を切る' {
    $docs = foreach ($i in 0..799) {
        $parent = if ($i -eq 0) { 'n799' } elseif ($i -eq 1) { 'embedded' } else { 'n' + ($i - 1) }
        @{ id = "n$i"; parent_id = $parent }
    }
    $docs[0].subsegments = @(@{ id = 'embedded' })
    $m = New-XRayTraceModel ([pscustomobject]@{ Docs = $docs; TraceId = 'chain' })
    Assert-Equal 801 $m.Nodes.Count
    Assert-Equal 1 $m.Roots.Count
    Assert-Equal 'n799' $m.Roots[0].Id 'same edge is cut as in input order'
    Assert-True ($m.Roots[0].HierarchyNote -like '*循環*') 'cycle'
    Assert-Equal 800 $m.Nodes[800].Depth
    Assert-Equal 'n798' $m.Nodes[800].Id
}
It '未完了の子が重なる場合は親の自己時間を欠測にする' {
    $m = Get-Model '{"id":"a","start_time":1000,"end_time":1001,"subsegments":[{"id":"pending","start_time":1000.2,"in_progress":true},{"id":"measured","start_time":1000.5,"end_time":1000.7}]}'
    Assert-Equal 1000.0 (Get-Node $m 'a').DurationMs
    Assert-True ($null -eq (Get-Node $m 'a').SelfMs) 'parent self unknown'
    Assert-Equal 200.0 (Get-Node $m 'measured').SelfMs
    Assert-Equal 2 $m.Analysis.SelfMissing
    Assert-True ((Get-Node $m 'a').Note -like '*子ノードの時刻*自己時間を計算できません*') 'visible note'
    $other = Get-Model '{"id":"a","start_time":1,"end_time":2,"subsegments":[{"id":"pending","start_time":3,"in_progress":true}]}'
    Assert-Equal 1000.0 (Get-Node $other 'a').SelfMs
}
It 'タイムラインのバーは表示用の丸めに引きずられない' {
    $m = Get-Model '{"id":"a","start_time":1,"end_time":1.000002,"subsegments":[{"id":"later","start_time":1.0000014,"end_time":1.0000016}]}'
    $n = Get-Node $m 'later'
    $r = Get-XRayTimelineRow $n $m 10
    $bars = @($r[8..17])
    Assert-True ($null -ne $bars[7]) 'bucket at true start'
    Assert-True ($null -eq $bars[5]) 'not at rounded start'
    Assert-Equal 0.001 $r[5] 'display rounded as before'
}

It '重複 ID と異なる trace_id を含むトレースを拒否する' {
    foreach ($json in @(
        '{"Segments":[{"Document":{"id":"a","start_time":1,"end_time":2}},{"Document":{"id":"a","start_time":1,"end_time":2}}]}',
        '{"Segments":[{"Document":{"id":"a","trace_id":"first"}},{"Document":{"id":"b","trace_id":"second"}}]}',
        '{"Id":"outer","Segments":[{"Document":{"id":"a","subsegments":[{"id":"b","trace_id":"other"}]}}]}',
        '{"Id":"trace-a","Segments":[{"Document":{"id":"a","trace_id":"trace-b","start_time":1,"end_time":2}}]}'
    )) {
        $threw = $false
        try { [void](Get-Model $json) } catch { $threw = $true }
        Assert-True $threw 'ambiguous model rejected'
    }
}
It '混在 JSON の不正要素および未取得トレースを黙って捨てない' {
    $t = Get-TraceObjects (ConvertFrom-JsonText '[{"trace_id":"a","id":"a","start_time":1,"end_time":2},42,{"Traces":[],"UnprocessedTraceIds":["b"]}]')
    Assert-Equal 3 $t.Count
    Assert-Equal 2 @($t | Where-Object { $_.Error }).Count
}
It 'Segments の無いトレースは「セグメントなし」として扱い、不正な Segment と報告しない' {
    $t = Get-TraceObjects (ConvertFrom-JsonText '{"Traces":[{"Id":"1-a"},{"Id":"1-b","Segments":null}]}')
    Assert-Equal 2 $t.Count
    foreach ($x in $t) {
        Assert-True ($null -eq $x.Error) ('no parse error: ' + $x.Error)
        Assert-Equal 0 $x.Docs.Count 'no documents'
    }
}
It '多数のノード (4,000) でも構築と解析の時間がノード数の 2 乗で増えない' {
    # [pscustomobject] はハッシュ値がすべて同じため、ノードをハッシュテーブルのキーにすると検索が線形になる
    # (Windows PowerShell 5.1 では 4,000 ノードの解析に 40 秒以上かかっていた)
    $subs = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt 1333; $i++) {
        $s = 1000.0 + $i * 0.0005
        $subs.Add(@{ id = "b$i"; name = 'HikariDataSource.getConnection'; start_time = $s; end_time = $s + 0.0004; subsegments = @(
            @{ id = "c$i"; name = 'Driver.connect'; start_time = $s + 0.0001; end_time = $s + 0.0002 },
            @{ id = "q$i"; name = 'db'; namespace = 'remote'; start_time = $s + 0.0002; end_time = $s + 0.0003; sql = @{ sanitized_query = 'SELECT 1' } }) })
    }
    $traces = Get-TraceObjects (ConvertFrom-JsonText (New-Doc $subs 1.0))
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $m = New-XRayTraceModel -TraceInfo $traces[0] -SourceName 'big'
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 50)
    $sec = $sw.Elapsed.TotalSeconds
    Write-Host ("         モデル作成と解析 {0:0.0} 秒 ({1} ノード)" -f $sec, $m.Nodes.Count)
    Assert-Equal 4000 $m.Nodes.Count 'nodes'
    Assert-Equal 1333 $m.Analysis.Stats.DbBorrow.Events 'borrows'
    Assert-Equal 1333 $m.Analysis.Stats.DbConnect.Events 'connects'
    Assert-Equal 1333 $m.Analysis.Stats.DbQuery.Events 'queries'
    Assert-Equal 'b0' $m.Nodes[1].Id 'children in start order'
    Assert-Equal 'c0' $m.Nodes[2].Id 'pre-order (child before next sibling)'
    Assert-True ((Get-Node $m 'b700').Note -like '*借り受け中に初期接続*') 'connect below borrow'
    Assert-True ($sec -lt 30) ("model + analysis took {0:0.0} s" -f $sec)
}
It 'namespace=aws でも sql / db.* / JDBC の借り受けは DB に分類し、DynamoDB クライアント名と S3 は分けて扱う' {
    $m = Get-Model (New-Doc @(
            @{ id = 'q'; name = 'RDS'; namespace = 'aws'; start_time = 1000.1; end_time = 1000.2; sql = @{ sanitized_query = 'SELECT 1' } },
            @{ id = 'd'; name = 'ExecuteStatement'; namespace = 'aws'; start_time = 1000.3; end_time = 1000.4; metadata = @{ default = @{ 'db.statement' = 'SELECT 1'; 'db.system' = 'postgresql' } } },
            @{ id = 'b'; name = 'HikariDataSource.getConnection'; namespace = 'aws'; start_time = 1000.5; end_time = 1000.55; metadata = @{ default = @{ 'db.system' = 'postgresql' } } },
            @{ id = 'dyn'; name = 'AmazonDynamoDBv2'; namespace = 'aws'; start_time = 1000.6; end_time = 1000.7 },
            @{ id = 's3'; name = 'S3'; namespace = 'aws'; start_time = 1000.8; end_time = 1000.9; aws = @{ operation = 'GetObject' } }
        ))
    Assert-Equal 'DbQuery' (Get-Node $m 'q').Category 'aws sql'
    Assert-Equal 'DbQuery' (Get-Node $m 'd').Category 'aws db.statement'
    Assert-Equal 'DbBorrow' (Get-Node $m 'b').Category 'aws borrow with db.system'
    Assert-Equal 'DbQuery' (Get-Node $m 'dyn').Category 'dynamo client name'
    Assert-Equal 'Remote' (Get-Node $m 's3').Category 's3 stays remote'
}
It 'cause の作業ディレクトリと残りのスタックは詳細属性に残り、例外 ID の参照は解決する' {
    $frames = (1..34 | ForEach-Object { '{"label":"f' + $_ + '","path":"App.java","line":' + $_ + '}' }) -join ','
    $json = '{"id":"p","name":"parent","start_time":1,"end_time":2,"fault":true,"cause":"ex01","subsegments":[{"id":"c","name":"child","start_time":1.1,"end_time":1.2,"fault":true,"cause":{"working_directory":"/var/task","exceptions":[{"id":"ex01","type":"Ex","message":"boom\nline","remote":true,"stack":[' + $frames + ']}]}}]}'
    $m = Get-Model $json
    $idx = Get-XRayExceptionIndex $m.Nodes
    $parentRows = @(Get-NodeErrorRows (Get-Node $m 'p') $idx)
    Assert-Equal 1 $parentRows.Count 'resolved reference'
    Assert-Equal 'Ex' $parentRows[0].Type
    Assert-True ($parentRows[0].Message -like 'boom line*cause 参照: ex01*') $parentRows[0].Message
    Assert-True ($parentRows[0].Stack -like 'f1 (App.java:1)*f32 (App.java:32)*他 2 フレーム*') 'first 32 frames and remainder'
    $shortRows = @(Get-NodeErrorRows (Get-Node $m 'p') $idx -NoDetails)
    Assert-True ($shortRows[0].Stack -like '*他 2 フレーム*Raw data*' -and $shortRows[0].Stack -notlike '*詳細属性*') 'no reference to omitted attributes'
    $childRows = @(Get-NodeDetailRows (Get-Node $m 'c'))
    Assert-True (@($childRows | Where-Object { $_[0] -eq 'cause.working_directory' -and $_[1] -eq '/var/task' }).Count -eq 1) 'working_directory kept'
    Assert-True (@($childRows | Where-Object { $_[0] -eq 'cause.exceptions[0].stack[33].label' -and $_[1] -eq 'f34' }).Count -eq 1) 'frame 34 kept in details'
    Assert-Equal 'true' (@($childRows | Where-Object { $_[0] -eq 'cause.exceptions[0].remote' })[0][1]) 'remote flag kept'
    $fast = Get-XRayTraceIdFast -TraceInfo (Get-TraceObjects (ConvertFrom-JsonText '{"Id":"1-00000000-000000000000000000000000","Segments":[{"Document":{"id":"a","trace_id":"1-00000000-000000000000000000000000"}}]}'))[0]
    Assert-Equal '1-00000000-000000000000000000000000' $fast 'fast id'
    $dup = $false
    try { Get-XRayTraceIdFast -TraceInfo (Get-TraceObjects (ConvertFrom-JsonText '{"id":"a","start_time":1,"subsegments":[{"id":"a"}]}'))[0] | Out-Null } catch { $dup = $_.Exception.Message -like '*同じセグメント ID が 2 つ以上*: a' }
    Assert-True $dup 'fast path rejects duplicate ids'
}
It '詳細ブックのコンソールリンクは完全なトレース ID のときだけ付く' {
    $m = Get-Model '{"Id":"1-675714fb-3a1b2c3d4e5f60718293a4b5","Segments":[{"Document":{"id":"a","name":"svc","trace_id":"1-675714fb-3a1b2c3d4e5f60718293a4b5","start_time":1,"end_time":2}}]}'
    $models = New-Object System.Collections.Generic.List[object]
    $models.Add([pscustomobject]@{ SheetBase = 'svc'; Model = $m })
    $linkDir = Join-Path ([IO.Path]::GetTempPath()) ('xray_link_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $linkDir | Out-Null
    try {
        $linkPath = Join-Path $linkDir 'console-link.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $linkPath -Buckets 40 -Region 'ap-northeast-1')
        $detail = (Read-XlsxWorkbook $linkPath).sheets[1]
        $console = @(Get-SheetLinks $detail | Where-Object { $_.text -eq 'コンソール' })
        Assert-Equal 1 $console.Count 'detail console link'
        Assert-Equal 'https://ap-northeast-1.console.aws.amazon.com/cloudwatch/home?region=ap-northeast-1#xray:traces/1-675714fb-3a1b2c3d4e5f60718293a4b5' $console[0].address 'console url'
        Assert-Equal $null (Get-XRayConsoleTraceUrl 'ap-northeast-1' '1-pending') 'invalid id has no url'
        Assert-Equal $null (Get-XRayConsoleTraceUrl 'bad/path' $m.TraceId) 'invalid region has no url'
    } finally { Remove-Item -LiteralPath $linkDir -Recurse -Force -ErrorAction SilentlyContinue }
}
It 'DB の子でも明示的 HTTP 呼び出しは Remote として扱う' {
    $m = Get-Model (New-Doc @(@{ id = 'db'; name = 'query'; sql = @{ sanitized_query = 'SELECT 1' }; start_time = 1000.1; end_time = 1000.3; subsegments = @(@{ id = 'http'; name = 'connect'; start_time = 1000.1; end_time = 1000.2; http = @{ request = @{ method = 'GET'; url = 'https://example.com' } } }) }))
    Assert-Equal 'Remote' (Get-Node $m 'http').Category
}
It '推論された DynamoDB セグメントを Java 時間や追加のクエリとして数えない' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"call","name":"DynamoDB","namespace":"aws","start_time":0.1,"end_time":0.9}]}},{"Document":{"id":"inferred","parent_id":"call","inferred":true,"origin":"AWS::DynamoDB::Table","start_time":0.1,"end_time":0.9,"trace_id":"tx"}}]}'
    Assert-Equal 'tx' $m.TraceId
    Assert-Equal 'DbQuery' (Get-Node $m 'inferred').Category
    Assert-Equal 1 $m.Analysis.Stats.DbQuery.Events
    Assert-Equal 800.0 $m.Analysis.Stats.DbQuery.SelfMs
    Assert-Equal 200.0 $m.Analysis.Stats.App.SelfMs
}
It '入れ子でも SQL が異なる場合は別の操作として数える' {
    $m = Get-Model '{"id":"r","start_time":0,"end_time":1,"subsegments":[{"id":"outer","start_time":0.1,"end_time":0.9,"sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"same","start_time":0.2,"end_time":0.3,"sql":{"sanitized_query":"SELECT 1"}},{"id":"other","start_time":0.4,"end_time":0.5,"sql":{"sanitized_query":"UPDATE t SET v = 1"}}]}]}'
    Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events
    Assert-Equal 900.0 $m.Analysis.Stats.DbQuery.DurationMs
    Assert-True ((Get-Node $m 'same').Note -like '*外側*') 'same SQL wrapper'
    Assert-True ((Get-Node $m 'other').Note -notlike '*外側*') 'different SQL not suppressed'
}
It '入れ子の内側にある呼び出し元の推論セグメントは、注記に一番外側のノードを示す' {
    # A (SELECT 1) > B (同じ SQL。A の内側) > C (B を呼び出し元とする推論セグメント)。C は B ではなく A の内側と書く
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"A","name":"db","namespace":"remote","start_time":0.1,"end_time":0.9,"sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"B","name":"db","namespace":"remote","start_time":0.2,"end_time":0.8,"sql":{"sanitized_query":"SELECT 1"}}]}]}},{"Document":{"id":"C","parent_id":"B","inferred":true,"name":"db","start_time":0.2,"end_time":0.8}}]}'
    Assert-Equal 1 $m.Analysis.Stats.DbQuery.Events 'one operation'
    $a = (Get-Node $m 'A').Row
    Assert-True ((Get-Node $m 'B').Note -like ('*(No.{0})*' -f $a)) ('nested note: ' + (Get-Node $m 'B').Note)
    Assert-True ((Get-Node $m 'C').Note -like ('*(No.{0})*' -f $a)) ('inferred note: ' + (Get-Node $m 'C').Note)
}
It 'Apache Commons DBCP の借り受けと Lambda サービスの初期化を識別する' {
    $m = Get-Model '{"id":"s","origin":"AWS::Lambda","start_time":1,"subsegments":[{"id":"init","name":"Initialization"},{"id":"pool","name":"org.apache.commons.dbcp2.BasicDataSource.getConnection"}]}'
    Assert-Equal 'Init' (Get-Node $m 'init').Category
    Assert-Equal 'DbBorrow' (Get-Node $m 'pool').Category
}
It 'Java の init / restore と ObjectPool・JCache を DB 借り受けや Lambda 初期化にしない' {
    $m = Get-Model (New-Doc @(
            @{ id = 'ji'; name = 'init'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 'jr'; name = 'restore'; start_time = 1000.21; end_time = 1000.3 },
            @{ id = 'lam'; name = 'Initialization'; start_time = 1000.31; end_time = 1000.4 },
            @{ id = 'p'; name = 'org.apache.commons.pool2.impl.GenericObjectPool.borrowObject'; start_time = 1000.41; end_time = 1000.5 },
            @{ id = 'j'; name = 'com.example.JCache.getConnection'; start_time = 1000.51; end_time = 1000.6 },
            @{ id = 'c'; name = 'com.example.ConnectionPool.getConnection'; start_time = 1000.61; end_time = 1000.7 },
            @{ id = 'o'; name = 'HikariDataSource.getConnection'; start_time = 1000.71; end_time = 1000.8; metadata = @{ default = @{ 'db.system' = 'postgresql'; 'db.operation' = 'getConnection' } } }
        ))
    Assert-Equal 'App' (Get-Node $m 'ji').Category 'java init'
    Assert-Equal 'App' (Get-Node $m 'jr').Category 'java restore'
    Assert-Equal 'Init' (Get-Node $m 'lam').Category 'lambda Initialization'
    Assert-Equal 'App' (Get-Node $m 'p').Category 'generic object pool'
    Assert-Equal 'App' (Get-Node $m 'j').Category 'jcache'
    Assert-Equal 'DbBorrow' (Get-Node $m 'c').Category 'connection pool'
    Assert-Equal 'DbBorrow' (Get-Node $m 'o').Category 'borrow with db.operation'
    Assert-Equal 2 $m.Analysis.Stats['DbBorrow'].Events 'only the two real borrows'
}
It '推論セグメントでも SQL が違う場合は別操作として数える' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"app","start_time":0,"end_time":1,"subsegments":[{"id":"call","name":"db","namespace":"remote","start_time":0.1,"end_time":0.4,"sql":{"sanitized_query":"SELECT 1"}}]}},{"Document":{"id":"inf","parent_id":"call","inferred":true,"name":"db","start_time":0.1,"end_time":0.4,"sql":{"sanitized_query":"UPDATE t SET a = 1"}}}]}'
    Assert-Equal 'DbQuery' (Get-Node $m 'inf').Category
    Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events
    Assert-True ((Get-Node $m 'inf').Note -notlike '*外側*') 'different SQL is not nested'
    $graph = New-XRayTraceMapGraph $m
    $databases = @($graph.Nodes | Where-Object { $_.IsDb })
    Assert-Equal 1 $databases.Count 'same DB destination'
    Assert-Equal 2 $databases[0].Count 'two different statements in the map'
    Assert-Equal 300.0 ($graph.Parts | Where-Object { $_.Kind -eq 'Db' }).Ms 'self time excludes overlap'
}
It 'エポック秒で記録された借り受けをしきい値ちょうどと直前で区別する' {
    $m = Get-Model '{"id":"r","start_time":1765281100,"end_time":1765281101,"subsegments":[{"id":"at","name":"HikariDataSource.getConnection","start_time":1765281100,"end_time":1765281100.05},{"id":"before","name":"HikariDataSource.getConnection","start_time":1765281100,"end_time":1765281100.0499999}]}'
    Assert-True (Get-Node $m 'at').SlowBorrow '50ms'
    Assert-True (-not (Get-Node $m 'before').SlowBorrow) 'below 50ms'
    Assert-Equal 1 $m.Analysis.SlowBorrows
}
It '同一モデルを再解析した際に SlowBorrow が残らない' {
    $m = Get-Model (New-Doc @(@{ id = 'borrow'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.2 }))
    Assert-True (Get-Node $m 'borrow').SlowBorrow 'initial slow'
    [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 1000)
    Assert-Equal 0 $m.Analysis.SlowBorrows
}
It '別サービスで観測された初期接続を呼び出し元の借り受け理由にしない' {
    $m = Get-Model '{"Segments":[{"Document":{"id":"a","subsegments":[{"id":"pool","name":"DataSource.getConnection","start_time":1,"end_time":2}]}},{"Document":{"id":"b","parent_id":"pool","subsegments":[{"id":"c","name":"Driver.connect","start_time":1.2,"end_time":1.5}]}}]}'
    Assert-True (Get-Node $m 'pool').SlowBorrow 'upstream borrow cause unknown'
    Assert-Equal 1 $m.Analysis.Stats.DbConnect.Events
}

Write-Host '分類 (アプリ / DB クエリ / DB 借り受け / DB 初期接続)'
$syn = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_java_db_synthetic.json')))
It '分類の表示名は アプリ処理 (Java に限らない)。Lambda の関数セグメントは アプリ処理、Lambda サービスは 外部/AWS、Initialization は 初期化 のまま' {
    $app = Get-XRayCategoryDef 'App'
    Assert-Equal 'アプリ処理' $app.Label 'label'
    Assert-Equal 1 $app.Code 'code unchanged'
    Assert-Equal '107,107,107' ($app.Rgb -join ',') 'color unchanged'
    Assert-True ($app.Description -notlike '*Java*') 'description is not Java specific'
    Assert-Equal 'アプリ[ms]|DBクエリ[ms]|DB借り受け[ms]|DB初期接続[ms]|外部/AWS[ms]|初期化[ms]' ((@(Get-XRayCategoryDefs) | ForEach-Object { $_.IndexTitle }) -join '|') 'Index titles in definition order'
    # 障害サンプル (Node.js の関数): 関数セグメントはアプリ自身の処理、子の Initialization は初期化
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    $fn = @($m.Nodes | Where-Object { $_.Kind -eq 'Segment' -and $_.Origin -eq 'AWS::Lambda::Function' })[0]
    Assert-Equal 'App' $fn.Category 'function segment key'
    Assert-Equal 'Remote' @($m.Nodes | Where-Object { $_.Kind -eq 'Segment' -and $_.Origin -eq 'AWS::Lambda' })[0].Category 'Lambda service hop'
    Assert-Equal 'Remote' @($m.Nodes | Where-Object { $_.Kind -eq 'Segment' -and $_.Origin -like 'AWS::ApiGateway*' })[0].Category 'API Gateway'
    Assert-Equal 'Init' (@($m.Nodes | Where-Object { $_.Name -eq 'Initialization' })[0]).Category 'Initialization stays Init'
    Assert-Equal 160.0 ([math]::Round($m.Analysis.Stats['Init'].SelfMs, 3)) 'cold start self time'
    Assert-Equal 28.0 ([math]::Round($m.Analysis.Stats['App'].SelfMs, 3)) 'function self time'
}
It 'getConnection は DB借り受け、その中の Driver.connect は DB初期接続' {
    Assert-Equal 'DbBorrow' (Get-Node $syn 'a000000000000011').Category 'borrow'
    Assert-Equal 'DbConnect' (Get-Node $syn 'a000000000000012').Category 'connect'
    Assert-True ((Get-Node $syn 'a000000000000011').Note -like '*初期接続*') 'borrow note'
}
It 'sql 属性のあるサブセグメントは DBクエリ、ローカル処理は アプリ処理' {
    Assert-Equal 'DbQuery' (Get-Node $syn 'a000000000000013').Category 'query'
    Assert-Equal 'App' (Get-Node $syn 'a000000000000010').Category 'local'
    Assert-Equal 'App' (Get-Node $syn 'b000000000000001').Category 'downstream segment'
    Assert-Equal 'Remote' (Get-Node $syn 'a000000000000018').Category 'SQS'
}
It '遅い借り受けは「推定」と注記し、初期接続とは数えない' {
    $n = Get-Node $syn 'b000000000000010'
    Assert-True $n.SlowBorrow 'slow flag'
    Assert-True ($n.Note -like '*推定*') 'note'
    Assert-Equal 1 $syn.Analysis.Stats['DbConnect'].Events 'connect count'
    Assert-Equal 1 $syn.Analysis.SlowBorrows 'slow borrows'
    Assert-Equal 4 $syn.Analysis.DbEvents.Count 'events'
}
It '入れ子の getConnection / connect (ラッパー DataSource → Hikari、createPoolEntry → Driver.connect) は 1 回と数える' {
    $m = Get-Model (New-Doc @(
        @{ id = 'w'; name = 'LazyConnectionDataSourceProxy.getConnection'; start_time = 1000.1; end_time = 1000.3; subsegments = @(
            @{ id = 'h'; name = 'HikariDataSource.getConnection'; start_time = 1000.11; end_time = 1000.29; subsegments = @(
                @{ id = 'pe'; name = 'HikariPool.createPoolEntry'; start_time = 1000.12; end_time = 1000.28; subsegments = @(
                    @{ id = 'dc'; name = 'PgDriver.connect'; start_time = 1000.13; end_time = 1000.27 }) }) }) },
        @{ id = 'q'; name = 'db@host'; namespace = 'remote'; start_time = 1000.4; end_time = 1000.5; sql = @{ sanitized_query = 'SELECT 1' }; subsegments = @(
            @{ id = 'ql'; name = 'ResultSet.next'; start_time = 1000.41; end_time = 1000.49 }) }
    ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'h').Category 'inner borrow category'
    Assert-Equal 'DbConnect' (Get-Node $m 'dc').Category 'inner connect category'
    $st = $m.Analysis.Stats
    Assert-Equal 1 $st['DbBorrow'].Events 'borrow events'
    Assert-Equal 2 $st['DbBorrow'].Count 'borrow nodes'
    Assert-Equal 200.0 ([math]::Round($st['DbBorrow'].DurationMs, 3)) 'borrow total = outer only'
    Assert-Equal 1 $st['DbConnect'].Events 'connect events'
    Assert-Equal 160.0 ([math]::Round($st['DbConnect'].DurationMs, 3)) 'connect total = outer only'
    Assert-Equal 1 $st['DbQuery'].Events 'query events'
    Assert-Equal 100.0 ([math]::Round($st['DbQuery'].DurationMs, 3)) 'query total'
    Assert-Equal 0 $m.Analysis.SlowBorrows 'connect recorded -> not a slow-borrow estimate'
    $m2 = Get-Model (New-Doc @(
        @{ id = 'w'; name = 'LazyConnectionDataSourceProxy.getConnection'; start_time = 1000.1; end_time = 1000.3; subsegments = @(
            @{ id = 'h'; name = 'HikariDataSource.getConnection'; start_time = 1000.11; end_time = 1000.29 }) }))
    Assert-Equal 1 $m2.Analysis.SlowBorrows 'nested slow borrow counted once'
    Assert-Equal 1 $m2.Analysis.Stats['DbBorrow'].Events 'nested borrow events'
    Assert-True ((Get-Node $m 'h').Note -like '*No.2*') ("inner note: " + (Get-Node $m 'h').Note)
    Assert-True (-not ((Get-Node $m 'w').Note -like '*内側*')) 'outer has no nested note'
}
It 'HTTP 呼び出し内の connect は DB初期接続にしない' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    Assert-Equal 'Remote' (Get-Node $m 'b000000000000014').Category 'http connect'
    Assert-Equal 0 $m.Analysis.Stats['DbConnect'].Events 'connect count'
    Assert-Equal 'DbQuery' (Get-Node $m 'b000000000000012').Category 'DynamoDB'
    Assert-Equal 'Init' (Get-Node $m 'b000000000000011').Category 'Lambda init'
    Assert-Equal 'Remote' (Get-Node $m '70de5b6f19ff9a0a').Category 'API Gateway'
}
It 'クエリ名に connect を含んでも SQL 文があれば DBクエリ' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'mydb.connect'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; sql = @{ sanitized_query = 'SELECT connect FROM t' } }))
    Assert-Equal 'DbQuery' (Get-Node $m 's1').Category 'query'
}
It 'OpenTelemetry 形式 (annotation の db_system / metadata の code.function) を認識する' {
    $m = Get-Model (New-Doc @(
            @{ id = 's1'; name = 'SELECT orders'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; annotations = @{ db_system = 'postgresql' } },
            @{ id = 's2'; name = 'HikariDataSource'; start_time = 1000.3; end_time = 1000.31; metadata = @{ default = @{ 'code.namespace' = 'com.zaxxer.hikari.HikariDataSource'; 'code.function' = 'getConnection' } } }
        ))
    Assert-Equal 'DbQuery' (Get-Node $m 's1').Category 'otel query'
    Assert-Equal 'DbBorrow' (Get-Node $m 's2').Category 'otel borrow'
}
It 'db.system 付きの getConnection (新しい OpenTelemetry エージェント) も DB借り受け' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.101; metadata = @{ default = @{ 'db.system' = 'postgresql'; 'code.function' = 'getConnection' } } }))
    Assert-Equal 'DbBorrow' (Get-Node $m 's1').Category 'borrow with db.system'
}
It 'DB の文脈が無い connect は初期接続にしない (例: 名前だけの connect)' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'connect'; start_time = 1000.1; end_time = 1000.2 }))
    Assert-Equal 'App' (Get-Node $m 's1').Category 'plain connect'
}

It 'HTTP クライアントや HTTP コネクションプールの getConnection を DB 借り受けと誤認しない' {
    $m = Get-Model (New-Doc @(
            @{ id = 's1'; name = 'ApacheHttpClient.getConnection'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 's2'; name = 'HttpConnectionPool.getConnection'; start_time = 1000.2; end_time = 1000.3 },
            @{ id = 's3'; name = 'PoolingHttpClientConnectionManager.getConnection'; namespace = 'remote'; start_time = 1000.3; end_time = 1000.4 }
        ))
    Assert-Equal 'Remote' (Get-Node $m 's1').Category
    Assert-Equal 'App' (Get-Node $m 's2').Category
    Assert-Equal 'Remote' (Get-Node $m 's3').Category
    Assert-Equal 0 $m.Analysis.DbEvents.Count
}
It 'DB借り受けの孫ノードに初期接続がある場合も「借り受け中に初期接続が発生」と判定する' {
    $m = Get-Model (New-Doc @(
            @{
                id = 'b1'; name = 'HikariDataSource.getConnection'; start_time = 1000.1; end_time = 1000.2
                subsegments = @(
                    @{
                        id = 'mid'; name = 'PoolHelper.prepare'; start_time = 1000.11; end_time = 1000.19
                        subsegments = @(
                            @{ id = 'c1'; name = 'Driver.connect'; start_time = 1000.12; end_time = 1000.18 }
                        )
                    }
                )
            }
        ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'b1').Category 'borrow'
    Assert-Equal 'DbConnect' (Get-Node $m 'c1').Category 'grandchild connect'
    Assert-True ((Get-Node $m 'b1').Note -like '*初期接続*') 'grandchild connect note'
    Assert-Equal $false (Get-Node $m 'b1').SlowBorrow 'not slow borrow estimate'
}
It 'JBoss IronJacamar の各クラス名や引数付きメソッド名でも DB借り受け・初期接続を分類できる' {
    $m = Get-Model (New-Doc @(
            @{
                id = 'jb1'; name = 'WrapperDataSource.getConnection(String, String)'; start_time = 1000.1; end_time = 1000.2
                subsegments = @(
                    @{ id = 'jb2'; name = 'TxConnectionManager.getManagedConnection'; start_time = 1000.11; end_time = 1000.19
                       subsegments = @(
                           @{ id = 'jb3'; name = 'LocalManagedConnectionFactory.createManagedConnection'; start_time = 1000.12; end_time = 1000.18 }
                       )
                    }
                )
            }
        ))
    Assert-Equal 'DbBorrow' (Get-Node $m 'jb1').Category 'WrapperDataSource.getConnection(String, String)'
    Assert-Equal 'DbBorrow' (Get-Node $m 'jb2').Category 'TxConnectionManager.getManagedConnection'
    Assert-Equal 'DbConnect' (Get-Node $m 'jb3').Category 'LocalManagedConnectionFactory.createManagedConnection'
    Assert-Equal 1 $m.Analysis.Stats['DbBorrow'].Events 'nested DbBorrow counted once'
    Assert-Equal 1 $m.Analysis.Stats['DbConnect'].Events 'DbConnect counted once'
}

Write-Host 'トレースマップ (X-Ray コンソールのサービス間の呼び出し図)'
function Get-MapNode { param($Graph, [string]$Name) return @($Graph.Nodes | Where-Object { $_.Name -eq $Name }) }
function Get-MapEdge { param($Graph, [string]$From, [string]$To)
    return @($Graph.Edges | Where-Object { $Graph.Nodes[$_.From].Name -eq $From -and $Graph.Nodes[$_.To].Name -eq $To })
}
function Get-BezierPoint {
    param($Seg, [double]$T)
    $u = 1.0 - $T
    $a = $u * $u * $u; $b = 3 * $u * $u * $T; $c = 3 * $u * $T * $T; $d = $T * $T * $T
    return @(($a * $Seg.P0[0] + $b * $Seg.C1[0] + $c * $Seg.C2[0] + $d * $Seg.P3[0]), ($a * $Seg.P0[1] + $b * $Seg.C1[1] + $c * $Seg.C2[1] + $d * $Seg.P3[1]))
}

function Get-MapPathPoints {
    # 図の線 (M / L / C) を点の列にする (直線は 8 分割、曲線は 24 分割)
    param($Path)
    $pts = [System.Collections.Generic.List[object]]::new()
    $cur = $null
    foreach ($c in $Path.Commands) {
        if ($c[0] -eq 'M') { $cur = @([double]$c[1], [double]$c[2]); $pts.Add($cur); continue }
        if ($c[0] -eq 'L') {
            $nx = [double]$c[1]; $ny = [double]$c[2]
            for ($i = 1; $i -le 8; $i++) { $t = $i / 8.0; $pts.Add(@(($cur[0] + ($nx - $cur[0]) * $t), ($cur[1] + ($ny - $cur[1]) * $t))) }
            $cur = @($nx, $ny); continue
        }
        $seg = [pscustomobject]@{ P0 = $cur; C1 = @([double]$c[1], [double]$c[2]); C2 = @([double]$c[3], [double]$c[4]); P3 = @([double]$c[5], [double]$c[6]) }
        for ($i = 1; $i -le 24; $i++) { $pts.Add((Get-BezierPoint $seg ($i / 24.0))) }
        $cur = $seg.P3
    }
    return , $pts
}
function Assert-MapLayoutClean {
    # 図の線がどの円・円柱・名前・札・他の線の数字も横切らない (両端の円の縁で止まる)。数字・円・名前・札どうしが重ならない。
    # 図形はすべて図の大きさの内側にある。DB への矢印には必ず「呼び出し元 → DB」の数字が付く
    param($Layout, [string]$What)
    $vis = $Layout.Nodes
    $dbCalls = @($Layout.Paths | Where-Object { $_.To.IsDb }).Count
    Assert-Equal $dbCalls @($Layout.EdgeLabels | Where-Object { $_.Title }).Count ("{0}: every DB call has its caller and time" -f $What)
    foreach ($pth in $Layout.Paths) { Assert-Equal ([bool]$pth.To.IsDb) ($pth.Edge.Access -ne '') ("{0}: caller role of {1} -> {2}" -f $What, $pth.From.Name, $pth.To.Name) }
    foreach ($pth in ($Layout.Paths.ToArray() + $Layout.Branches.ToArray())) {
        $pts = Get-MapPathPoints $pth
        foreach ($p in $pts) {
            Assert-True ($p[0] -ge 0 -and $p[1] -ge 0 -and $p[0] -le $Layout.Width -and $p[1] -le $Layout.Height) ("{0}: line {1} -> {2} stays inside the map" -f $What, $pth.From.Name, $pth.To.Name)
            foreach ($vs in $vis) {
                # 大きな図でも全経路を検査する。点が円と名前の上下の範囲外なら交差しない。
                if ($p[1] -lt $vs.Y - $vs.Up -or $p[1] -gt $vs.Y + $vs.Down) { continue }
                $dx = $p[0] - $vs.X; $dy = $p[1] - $vs.Y
                $outside = ($dx * $dx + $dy * $dy) -gt ($vs.R * $vs.R)
                if ($vs.Shape -eq 'Cylinder') { $outside = [math]::Abs($dx) -gt $vs.R -or [math]::Abs($dy) -gt $vs.HalfH }
                Assert-True $outside ("{0}: line {1} -> {2} crosses the shape of {3}" -f $What, $pth.From.Name, $pth.To.Name, $vs.Node.Name)
                if ($null -ne $vs.Tag) {
                    $inTag = $p[0] -gt $vs.Tag.X -and $p[0] -lt $vs.Tag.X + $vs.Tag.Width -and $p[1] -gt $vs.Tag.Y -and $p[1] -lt $vs.Tag.Y + $vs.Tag.Height
                    Assert-True (-not $inTag) ("{0}: line {1} -> {2} crosses the role tag of {3}" -f $What, $pth.From.Name, $pth.To.Name, $vs.Node.Name)
                }
                if ($vs.Lines.Count -gt 0) {
                    $inLabel = $p[0] -gt $vs.LabelX + 1 -and $p[0] -lt $vs.LabelX + $vs.LabelW - 1 -and $p[1] -gt $vs.LabelY + 1 -and $p[1] -lt $vs.LabelY + $vs.LabelH - 1
                    Assert-True (-not $inLabel) ("{0}: line {1} -> {2} crosses the name of {3}" -f $What, $pth.From.Name, $pth.To.Name, $vs.Node.Name)
                }
            }
            foreach ($lb in $Layout.EdgeLabels) {
                if ($p[0] -le $lb.X + 1 -or $p[0] -ge $lb.X + $lb.Width - 1 -or $p[1] -le $lb.Y + 1 -or $p[1] -ge $lb.Y + $lb.Height - 1) { continue }
                # 数字の中を通るのは、その数字の線だけ (枠の中央を水平に通る)
                Assert-True ([math]::Abs($p[1] - ($lb.Y + $lb.Height / 2)) -lt 0.5) ("{0}: a line crosses the numbers '{1}'" -f $What, $lb.Text)
            }
        }
    }
    $boxes = [System.Collections.Generic.List[object]]::new()
    foreach ($vs in $vis) {
        $boxes.Add(@(('circle ' + $vs.Node.Name), ($vs.X - $vs.R), ($vs.Y - $vs.HalfH), ($vs.X + $vs.R), ($vs.Y + $vs.HalfH)))
        if ($null -ne $vs.Tag) { $boxes.Add(@(('tag ' + $vs.Node.Name), $vs.Tag.X, $vs.Tag.Y, ($vs.Tag.X + $vs.Tag.Width), ($vs.Tag.Y + $vs.Tag.Height))) }
        if ($vs.Lines.Count -gt 0) { $boxes.Add(@(('name ' + $vs.Node.Name), $vs.LabelX, $vs.LabelY, ($vs.LabelX + $vs.LabelW), ($vs.LabelY + $vs.LabelH))) }
    }
    foreach ($lb in $Layout.EdgeLabels) { $boxes.Add(@(('label ' + $lb.Text), $lb.X, $lb.Y, ($lb.X + $lb.Width), ($lb.Y + $lb.Height))) }
    for ($i = 0; $i -lt $boxes.Count; $i++) {
        $a = $boxes[$i]
        Assert-True ($a[1] -ge 0 -and $a[2] -ge 0 -and $a[3] -le $Layout.Width + 0.01 -and $a[4] -le $Layout.Height + 0.01) ("{0}: {1} inside the map" -f $What, $a[0])
        for ($j = $i + 1; $j -lt $boxes.Count; $j++) {
            $b = $boxes[$j]
            # 同じノードの円と名前 (名前は円の下 / 右に接する) は除く
            if ($a[0] -like 'circle *' -and $b[0] -eq ('name ' + $a[0].Substring(7))) { continue }
            $ov = $a[1] -lt $b[3] - 0.5 -and $b[1] -lt $a[3] - 0.5 -and $a[2] -lt $b[4] - 0.5 -and $b[2] -lt $a[4] - 0.5
            if ($ov) { throw ("{0}: {1} overlaps {2}" -f $What, $a[0], $b[0]) }
        }
    }
}
It 'Java + DB の合成サンプル: サービス・DB・SQS をノードにし、借り受け・初期接続・ローカル処理は図に含めない' {
    $g = New-XRayTraceMapGraph $syn
    $names = @($g.Nodes | ForEach-Object { $_.Name })
    Assert-Equal 'Client' $g.Nodes[0].Name 'client first'
    Assert-Equal 6 $g.Nodes.Count ('nodes: ' + ($names -join ', '))
    foreach ($bad in @('WrapperDataSource.getConnection', 'Driver.connect', 'HikariDataSource.getConnection', 'OrderResource.create', 'OrderMapper.toResponse')) {
        Assert-Equal 0 (Get-MapNode $g $bad).Count ("not on the map: $bad")
    }
    $svc = (Get-MapNode $g 'order-service')[0]
    Assert-Equal 'AWS::EC2::Instance' $svc.Type 'service type = origin'
    Assert-Equal 'Service' $svc.Kind 'service kind'
    $db = @($g.Nodes | Where-Object { $_.Name -like 'orderdb@*' })[0]
    Assert-Equal 'Database::SQL' $db.Type 'SQL inferred type'
    Assert-Equal 'Inferred' $db.Kind 'inferred kind'
    Assert-Equal 4 $db.Count 'four queries merged into one node'
    Assert-Equal 'AWS::SQS::Queue' (Get-MapNode $g 'SQS')[0].Type 'SQS type'
    $inv = @(Get-MapNode $g 'inventory-service')
    Assert-Equal 1 $inv.Count 'downstream segment is a node, not an inferred remote node'
    Assert-Equal 'AWS::ECS::Container' $inv[0].Type 'downstream type'
    $e = Get-MapEdge $g 'order-service' 'inventory-service'
    Assert-Equal 1 $e.Count 'edge to the downstream service'
    Assert-Equal 194.0 ([math]::Round($e[0].TotalMs, 3)) 'edge time = calling subsegment'
    $q = Get-MapEdge $g 'order-service' $db.Name
    Assert-Equal 4 $q[0].Count 'query edge count'
    Assert-Equal 44.0 ([math]::Round($q[0].TotalMs, 3)) 'query edge total'
    Assert-Equal 1 (Get-MapEdge $g 'Client' 'order-service').Count 'client edge'
    Assert-Equal 1 @($g.Edges | Where-Object { $g.Nodes[$_.From].Name -eq 'inventory-service' }).Count 'inventory-service calls only its DB'
    Assert-Equal 5 $g.Edges.Count 'edge count'
    $layout = Get-XRayTraceMapLayout $g
    Assert-Equal 'Large' $layout.Style 'few nodes per layer: large circles'
    Assert-MapLayoutClean $layout 'synthetic'
    # DB への矢印には必ず、それ以外の矢印には呼び出し先の円と違う値のときだけ数字を書く (order-service → inventory-service: 呼び出し側 194 ms / 呼び出し先のセグメント 186 ms)
    Assert-Equal '4 回 · 計 44 ms (平均 11 ms) | 呼び出し側 194 ms | 1 回 · 77 ms' (@($layout.EdgeLabels | ForEach-Object { $_.Text }) -join ' | ') 'edge labels'
    Assert-Equal 'フロント → DB |  | バック → DB' (@($layout.EdgeLabels | ForEach-Object { $_.Title }) -join ' | ') 'callers of the two databases'
}
It '障害サンプル: API Gateway → Lambda → 関数 → DynamoDB / payment-api の連鎖と Fault を再現する' {
    $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))
    $g = New-XRayTraceMapGraph $m
    $chain = @(@('Client', 'orders-api/prod'), @('orders-api/prod', 'orders-fn'))
    foreach ($c in $chain) { Assert-Equal 1 (Get-MapEdge $g $c[0] $c[1]).Count ('edge ' + ($c -join ' -> ')) }
    $fns = Get-MapNode $g 'orders-fn'
    Assert-Equal 2 $fns.Count 'Lambda service and function are separate nodes (name + type)'
    Assert-Equal 'AWS::Lambda,AWS::Lambda::Function' (@($fns | ForEach-Object { $_.Type }) -join ',') 'lambda types'
    $dyn = (Get-MapNode $g 'DynamoDB')[0]
    Assert-Equal 'AWS::DynamoDB::Table' $dyn.Type 'dynamodb type'
    Assert-Equal 'OK' $dyn.Status 'dynamodb ok'
    $pay = (Get-MapNode $g 'payment-api')[0]
    Assert-Equal 'remote' $pay.Type 'remote type'
    Assert-Equal 'Fault' $pay.Status 'payment fault'
    Assert-Equal 0 (Get-MapNode $g 'Initialization').Count 'init is local'
    Assert-Equal 0 (Get-MapNode $g 'connect').Count 'nested local work of a call is not a node'
    Assert-Equal 'Fault' (Get-MapEdge $g 'orders-fn' 'payment-api')[0].Status 'fault edge'
    $layout = Get-XRayTraceMapLayout $g
    Assert-Equal 'Large' $layout.Style 'few nodes per layer: large circles'
    $lg = $layout.Graph
    Assert-Equal '0,1,2,3,4,4' (@($lg.Nodes | Sort-Object Layer, Position | ForEach-Object { $_.Layer }) -join ',') 'left to right layers'
    $dynY = (Get-MapNode $lg 'DynamoDB')[0].Y; $payY = (Get-MapNode $lg 'payment-api')[0].Y
    Assert-True ($dynY -ne $payY) 'siblings stacked vertically'
    Assert-MapLayoutClean $layout 'fault sample'
    Assert-Equal '呼び出し側 880 ms | 1 回 · 42 ms' (@($layout.EdgeLabels | ForEach-Object { $_.Text }) -join ' | ') 'calling-side time of the Lambda invocation and the DB call'
}
It '循環する呼び出しは戻りエッジとして扱い、層の計算が止まらない。往復の 2 本は間を空けて描き、ラベルも重ねない' {
    $json = '{"Id":"1-00000000-00000000000000000000c1c1","Segments":[' +
        '{"Document":{"id":"a1","name":"svc-a","origin":"AWS::ECS::Container","start_time":1000.0,"end_time":1000.5,"subsegments":[{"id":"ca","name":"svc-b","namespace":"remote","start_time":1000.1,"end_time":1000.4}]}},' +
        '{"Document":{"id":"b1","name":"svc-b","origin":"AWS::ECS::Container","parent_id":"ca","start_time":1000.11,"end_time":1000.39,"subsegments":[{"id":"cb","name":"svc-a","namespace":"remote","start_time":1000.2,"end_time":1000.3}]}},' +
        '{"Document":{"id":"a2","name":"svc-a","origin":"AWS::ECS::Container","parent_id":"cb","start_time":1000.21,"end_time":1000.29,"error":true}}]}'
    $m = Get-Model $json
    $g = New-XRayTraceMapGraph $m
    Assert-Equal 3 $g.Nodes.Count 'client + 2 services (same name and type merged)'
    $a = (Get-MapNode $g 'svc-a')[0]
    Assert-Equal 2 $a.Count 'svc-a twice'
    Assert-Equal 'Error' $a.Status 'worst status of merged node'
    Assert-Equal 1 (Get-MapEdge $g 'svc-a' 'svc-b').Count 'forward edge'
    Assert-Equal 1 (Get-MapEdge $g 'svc-b' 'svc-a').Count 'return edge'
    $layout = Get-XRayTraceMapLayout $g
    $lg = $layout.Graph
    Assert-Equal 1 @($lg.Edges | Where-Object { $_.Back }).Count 'one back edge'
    Assert-True ((Get-MapNode $lg 'svc-b')[0].Layer -gt (Get-MapNode $lg 'svc-a')[0].Layer) 'callee to the right'
    $fwd = @($layout.Paths | Where-Object { $_.From.Name -eq 'svc-a' -and $_.To.Name -eq 'svc-b' })[0]
    $back = @($layout.Paths | Where-Object { $_.From.Name -eq 'svc-b' -and $_.To.Name -eq 'svc-a' })[0]
    Assert-True $back.Reversed 'return edge is drawn from svc-b back to svc-a'
    $gapY = [math]::Abs([double]$fwd.Commands[0][2] - [double]$back.Commands[$back.Commands.Count - 1][$back.Commands[$back.Commands.Count - 1].Count - 1])
    Assert-True ($gapY -ge 16) ('the two lines of a round trip are {0:N1} px apart' -f $gapY)
    Assert-True ([double]$back.Commands[$back.Commands.Count - 1][$back.Commands[$back.Commands.Count - 1].Count - 2] -lt [double]$back.Commands[0][1]) 'return arrow points left'
    Assert-MapLayoutClean $layout 'cycle'
    Assert-Equal 0 @($g.Edges | Where-Object { $_.Back }).Count 'layout does not change the input graph'
}
It '1 層に 12 件の呼び出し先があっても小さな円を縦 1 列に並べ、長い名前も折り返してすべて表示する' {
    $subs = @()
    for ($k = 0; $k -lt 12; $k++) {
        $st = @{ request = @{ url = ('https://host{0}.internal/' -f $k) } }
        if ($k -eq 9) { $st.response = @{ status = 503 } }
        $subs += @{ id = ('h{0:x2}' -f $k); name = ('host{0}.internal' -f $k); namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; http = $st }
    }
    $longName = ('長いサービス名' * 5) + [char]::ConvertFromUtf32(0x1F600) + '-example.net'
    $subs[11].name = $longName
    $g = New-XRayTraceMapGraph (Get-Model (New-Doc $subs))
    Assert-Equal 14 $g.Nodes.Count 'client + service + every callee in the graph'
    $layout = Get-XRayTraceMapLayout $g
    Assert-Equal 'Compact' $layout.Style 'compact style'
    $callees = @($layout.Nodes | Where-Object { $_.Node.Layer -eq 2 })
    Assert-Equal 12 $callees.Count 'every callee has a circle'
    Assert-Equal 13 $layout.Paths.Count 'all calls including Client'
    Assert-Equal 'Fault' (Get-MapNode $layout.Graph 'host9.internal')[0].Status 'faulted callee'
    $long = @($callees | Where-Object { $_.Node.Name -eq $longName })[0]
    Assert-True ($long.Lines.Count -gt 2) 'name wraps above the stats'
    $parts = @($long.Lines | ForEach-Object { if ($_[0].Role -eq 'Ink' -and $_[0].Size -eq $layout.Params.NameSize) { $_[0].Text } })
    Assert-Equal $longName ($parts -join '') 'no truncated name'
    # Excel 16.0 で計測した Meiryo UI の高さ (名前 7.5 pt、補足 6.5 pt) を下回らない
    Assert-True ($long.LabelH * 0.75 -ge $parts.Count * 12.4 + 10.74) 'box fits all lines in Excel'
    $calleeX = @($layout.Nodes | Where-Object { $_.Node.Layer -eq 2 } | ForEach-Object { [math]::Round($_.X, 3) } | Sort-Object -Unique)
    Assert-Equal 1 $calleeX.Count 'all callees in one column (no sub-columns that lines would have to cross)'
    Assert-MapLayoutClean $layout 'fan-out'
}

It '300 件の呼び出し先と矢印をすべて描き、元のグラフを変更しない' {
    $subs = @()
    for ($k = 0; $k -lt 300; $k++) {
        $st = 1000.1 + $k * 0.001
        $subs += @{ id = ('m{0:x4}' -f $k); name = ('api{0}.internal' -f $k); namespace = 'remote'; start_time = $st; end_time = ($st + 0.0005); fault = ($k -eq 299) }
    }
    $m = Get-Model (New-Doc $subs)
    $g = New-XRayTraceMapGraph $m
    Assert-Equal 302 $g.Nodes.Count 'all callees in the graph'
    $layout = Get-XRayTraceMapLayout $g
    $shown = $layout.Graph.Nodes
    Assert-Equal 302 $shown.Count 'client + service + all callees'
    Assert-Equal 302 $layout.Nodes.Count 'all nodes placed'
    Assert-Equal 301 $layout.Paths.Count 'all calls drawn'
    Assert-Equal 'Fault' (Get-MapNode $layout.Graph 'api299.internal')[0].Status 'last callee status'
    $targets = @($layout.Paths | Where-Object { $_.From.Name -eq 'svc' } | ForEach-Object { $_.To.Name })
    Assert-Equal 300 $targets.Count 'one arrow per callee'
    foreach ($sub in $subs) { Assert-True ($targets -contains $sub.name) ('arrow to ' + $sub.name) }
    for ($i = 0; $i -lt $shown.Count; $i++) { Assert-Equal $i $shown[$i].Index 'node index' }
    for ($i = 0; $i -lt $g.Nodes.Count; $i++) { Assert-Equal $i $g.Nodes[$i].Index 'input graph untouched' }
    Assert-Equal 1 $layout.Branches.Count 'common branch for the 300 arrows'
    $branch = $layout.Branches[0].Commands
    foreach ($pth in $layout.Paths) {
        if ($pth.From.Name -ne 'svc') { continue }
        $start = $pth.Commands[0]
        Assert-Equal $branch[1][1] $start[1] 'arrow starts on the vertical line'
        Assert-True ($start[2] -ge $branch[2][2] -and $start[2] -le $branch[3][2]) 'branch spans the arrow'
        Assert-Equal $pth.To.Y $start[2] 'horizontal arrow'
    }
    Assert-MapLayoutClean $layout 'many callees'
    $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'many'
    $sw = [Diagnostics.Stopwatch]::StartNew()
    [void](Write-TraceSheet $wb $ws $m 20 (Get-XRayTheme))
    $map = @($ws.Shapes | Where-Object { $_.Name -eq 'Trace map' })[0]
    Assert-Equal 302 @($map.Shapes | Where-Object { $_.Geometry -eq 'ellipse' }).Count 'all node shapes'
    Assert-Equal 301 @($map.Shapes | Where-Object { $_.Arrow }).Count 'all arrows'
    Assert-True ($sw.Elapsed.TotalSeconds -lt 20) ('trace sheet {0:N1} s' -f $sw.Elapsed.TotalSeconds)
}
It '2 層以上をまたぐ呼び出しは間の層に通過点を置いて、途中のノードの円や名前を貫かずに描く' {
    # 連鎖 A → B → … → G。A・C・E・G はそれぞれ S3 を呼ぶ (S3 は G の右の層。A → S3 などは 6 層をまたぐ)
    $id = '1-00000000-0000000000000000000000d7'
    $segs = @()
    for ($k = 0; $k -lt 7; $k++) {
        $d = @{ id = ('d{0:x15}' -f $k); name = ('service-{0}' -f [char](65 + $k)); origin = 'AWS::ECS::Container'; trace_id = $id; start_time = 1000.0 + $k * 0.01; end_time = 1000.9 - $k * 0.01 }
        if ($k -gt 0) { $d.parent_id = ('e{0:x15}' -f ($k - 1)) }
        $s = @()
        if ($k -lt 6) { $s += @{ id = ('e{0:x15}' -f $k); name = ('service-{0}' -f [char](66 + $k)); namespace = 'remote'; start_time = 1000.005 + $k * 0.01; end_time = 1000.895 - $k * 0.01 } }
        if ($k % 2 -eq 0) { $s += @{ id = ('f{0:x15}' -f $k); name = 'S3'; namespace = 'aws'; start_time = 1000.5; end_time = 1000.52; aws = @{ operation = 'GetObject'; bucket_name = 'b' } } }
        if ($s.Count) { $d.subsegments = $s }
        $segs += @{ Id = $d.id; Document = $d }
    }
    $m = Get-Model (@{ Id = $id; Segments = $segs } | ConvertTo-Json -Depth 30)
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph $m)
    Assert-Equal 'Large' $layout.Style 'one node per layer'
    $s3 = @($layout.Graph.Nodes | Where-Object { $_.Name -eq 'S3' })[0]
    Assert-Equal 8 $s3.Layer 'S3 right of service-G'
    Assert-Equal 4 @($layout.Paths | Where-Object { $_.To.Name -eq 'S3' }).Count 'four callers of S3'
    $ys = @($layout.Graph.Nodes | Where-Object { $_.Name -like 'service-*' } | ForEach-Object { [math]::Round($_.Y, 1) } | Sort-Object -Unique)
    Assert-Equal 1 $ys.Count ('the call chain stays on one straight line: ' + ($ys -join ', '))
    Assert-MapLayoutClean $layout 'deep chain'
    # 呼び出し先に線が集まるときの数字は、呼び出し先の手前に線ごとの車線を積んで置く (4 本の数字が S3 の手前で重ならない)
    Assert-Equal 4 @($layout.EdgeLabels | Where-Object { $_.Text -eq '1 回 · 20 ms' }).Count 'labels of the converging calls'
}
It '推論セグメントのある呼び出しとない呼び出しの同じ呼び出し先は 1 つの円にまとめる' {
    $id = '1-00000000-0000000000000000000000f1'
    $doc = @{ id = 'f000000000000001'; name = 'svc'; origin = 'AWS::ECS::Container'; trace_id = $id; start_time = 1000.0; end_time = 1000.5; subsegments = @(
        @{ id = 'f000000000000011'; name = 'DynamoDB'; namespace = 'aws'; start_time = 1000.1; end_time = 1000.15; aws = @{ operation = 'GetItem'; table_name = 'T' } },
        @{ id = 'f000000000000012'; name = 'DynamoDB'; namespace = 'aws'; start_time = 1000.2; end_time = 1000.26; aws = @{ operation = 'PutItem'; table_name = 'T' } }
    ) }
    $inferred = @{ id = 'f000000000000021'; name = 'DynamoDB'; origin = 'AWS::DynamoDB::Table'; inferred = $true; parent_id = 'f000000000000011'; trace_id = $id; start_time = 1000.1; end_time = 1000.15 }
    $m = Get-Model (@{ Id = $id; Segments = @(@{ Id = $doc.id; Document = $doc }, @{ Id = $inferred.id; Document = $inferred }) } | ConvertTo-Json -Depth 30)
    $g = New-XRayTraceMapGraph $m
    $dyn = @(Get-MapNode $g 'DynamoDB')
    Assert-Equal 1 $dyn.Count 'one DynamoDB node'
    Assert-Equal 2 $dyn[0].Count 'both calls counted'
    Assert-Equal 'Inferred' $dyn[0].Kind 'inferred node'
    Assert-Equal 2 (Get-MapEdge $g 'svc' 'DynamoDB')[0].Count 'one edge with both calls'
}
It '図の文字幅の見積もりと折り返し: Meiryo UI の字幅表は ASCII 95 文字分あり、省略してもサロゲート ペアを分けない' {
    Assert-Equal 95 $script:XRayMapGlyphW.Count 'regular width table'
    Assert-Equal 95 $script:XRayMapGlyphWBold.Count 'bold width table'
    Assert-True ((Measure-XRayMapText 'あ' 10) -lt (Measure-XRayMapText '漢' 10)) 'kana narrower than kanji (Meiryo UI)'
    Assert-True ((Measure-XRayMapText 'abc' 10 -Bold) -gt (Measure-XRayMapText 'abc' 10)) 'bold is wider'
    $wrapped = Split-XRayMapText 'inventory-api-002.example.com' 7.5 150 -Bold
    Assert-Equal 'inventory-api-002.|example.com' ($wrapped -join '|') 'break at a domain separator'
    $long = ('x' * 40) + [char]::ConvertFromUtf32(0x1F600) + ('y' * 40)
    for ($w = 20; $w -le 200; $w += 7) {
        $wrapped = Split-XRayMapText $long 8 $w
        Assert-Equal $long ($wrapped -join '') 'all characters retained'
        foreach ($part in $wrapped) {
            Assert-True (-not [char]::IsHighSurrogate($part[$part.Length - 1])) 'no surrogate split at a line break'
        }
        $s = Get-XRayMapFitText $long 8 $w
        Assert-True ((Measure-XRayMapText $s 8) -le $w + 0.01) ("fits {0} px" -f $w)
        $body = $s.TrimEnd([char]0x2026)
        if ($body.Length -gt 0) { Assert-True (-not [char]::IsHighSurrogate($body[$body.Length - 1])) 'no lone high surrogate' }
    }
}
function New-RoundTripJson {
    # order-service が Services 個のサービスを呼び、それぞれが同じ名前・種類の order-service を呼び返す (往復の呼び出し)。
    # WideSibling: order-service と同じ層に、名前の長い別の入口サービスを置く (接続点から出る線が隣の名前を横切らないかを見る)
    param([int]$Services, [switch]$WideSibling)
    $id = '1-00000000-0000000000000000000000b4'
    $segs = [System.Collections.Generic.List[object]]::new()
    $subs = @()
    for ($k = 0; $k -lt $Services; $k++) { $subs += @{ id = ('c{0:x15}' -f $k); name = ('svc-{0}' -f $k); namespace = 'remote'; start_time = 1000.1 + $k * 0.1; end_time = 1000.18 + $k * 0.1 } }
    $rootDoc = @{ id = 'a000000000000000'; name = 'order-service'; origin = 'AWS::EC2::Instance'; trace_id = $id; start_time = 1000.0; end_time = 1001.0; subsegments = $subs }
    $segs.Add(@{ Id = $rootDoc.id; Document = $rootDoc })
    if ($WideSibling) {
        $sib = @{ id = 'a000000000000001'; name = 'checkout-entry-service-with-a-long-name'; origin = 'AWS::EC2::Instance'; trace_id = $id; start_time = 1000.0; end_time = 1000.5 }
        $segs.Add(@{ Id = $sib.id; Document = $sib })
    }
    for ($k = 0; $k -lt $Services; $k++) {
        $sid = ('b{0:x15}' -f $k); $back = ('d{0:x15}' -f $k)
        $d = @{ id = $sid; name = ('svc-{0}' -f $k); origin = 'AWS::ECS::Container'; trace_id = $id; parent_id = ('c{0:x15}' -f $k); start_time = 1000.11 + $k * 0.1; end_time = 1000.17 + $k * 0.1; subsegments = @(@{ id = $back; name = 'order-service'; namespace = 'remote'; start_time = 1000.12 + $k * 0.1; end_time = 1000.16 + $k * 0.1 }) }
        $segs.Add(@{ Id = $sid; Document = $d })
        $cb = @{ id = ('e{0:x15}' -f $k); name = 'order-service'; origin = 'AWS::EC2::Instance'; trace_id = $id; parent_id = $back; start_time = 1000.125 + $k * 0.1; end_time = 1000.155 + $k * 0.1 }
        $segs.Add(@{ Id = $cb.id; Document = $cb })
    }
    return (@{ Id = $id; Segments = $segs.ToArray() } | ConvertTo-Json -Depth 30)
}
It '小さな円の名前の右から出る線の出口はノードの帯の中に並べ、同じ列の名前や円を横切らない (4・6 サービスとの往復)。置けないラベルは描かない' {
    foreach ($case in @(@(4, $false), @(4, $true), @(6, $true))) {
        $what = 'round trips x{0} (wide sibling: {1})' -f $case[0], $case[1]
        $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph (Get-Model (New-RoundTripJson -Services $case[0] -WideSibling:$case[1])))
        Assert-Equal 'Compact' $layout.Style "$what : compact style"
        $byName = @{}
        foreach ($vs in $layout.Nodes) { $byName[$vs.Node.Name] = $vs }
        $svc = $byName['order-service']
        Assert-True ($svc.Up -gt $svc.R + 10) "$what : band of order-service widened for its ports"
        foreach ($pth in $layout.Paths) {
            $c0 = $pth.Commands[0]; $cl = $pth.Commands[$pth.Commands.Count - 1]
            foreach ($en in @(@($pth.From.Name, [double]$c0[2]), @($pth.To.Name, [double]$cl[$cl.Count - 1]))) {
                $vs = $byName[$en[0]]
                Assert-True ($en[1] -ge $vs.Y - $vs.Up - 0.01 -and $en[1] -le $vs.Y + $vs.Down + 0.01) ('{0} : port of {1} at {2:N1} inside its band {3:N1}..{4:N1}' -f $what, $en[0], $en[1], ($vs.Y - $vs.Up), ($vs.Y + $vs.Down))
            }
        }
        # 線が円・名前を横切らない。ラベルは円・名前・他のラベルと重ならない (置けないラベルは描かない)
        Assert-MapLayoutClean $layout $what
        Assert-True ($layout.EdgeLabels.Count -ge 4) "$what : labels with room are still drawn"
    }
}
It '円の中の長い所要は円の内側に収め (文字を小さくし、それでも入らなければ省略)、全文を代替テキストに残す' {
    # 呼び出し先の所要 100000 秒 (100000s は通常の大きさ 8.5 pt の太字で約 52 px。円の枠の内側の直径は 52 px)
    $m = Get-Model (New-Doc @(@{ id = 'long1'; name = 'slow-api'; namespace = 'remote'; start_time = 1000.0; end_time = 101000.0 }) 100001.0)
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph $m)
    Assert-Equal 'Large' $layout.Style 'large circles'
    $slow = @($layout.Nodes | Where-Object { $_.Node.Name -eq 'slow-api' })[0]
    $limit = 0.9 * 2 * ($slow.R - $slow.Ring); $normal = $layout.Params.InnerSize
    Assert-True ((Measure-XRayMapText '100000s' $normal -Bold) -gt $limit) 'wider than the circle at the normal size'
    foreach ($vs in $layout.Nodes) {
        if ($vs.Node.Kind -eq 'Client') { continue }
        foreach ($run in $vs.Inner) {
            Assert-True ((Measure-XRayMapText $run.Text $run.Size -Bold:$run.Bold) -le $limit + 0.01) ('{0}: "{1}" inside the circle' -f $vs.Node.Name, $run.Text)
        }
    }
    Assert-Equal '100000s' $slow.Inner[0].Text 'shown in full with a smaller font (the unit is kept)'
    Assert-True ($slow.Inner[0].Size -lt $normal -and $slow.Inner[0].Size -ge 6.0) ('font size {0}' -f $slow.Inner[0].Size)
    Assert-True ((Get-XRayMapNodeDescription $slow.Node) -like '*100000 s*') 'full value in the alt text'
    # 6 pt でも入らない値は末尾を省略する (表記の規則 Format-XRayMapMs は変えない)
    $run = New-XRayMapInnerRun '123456789.12s' 7.5 $true 'Ink' $limit
    Assert-True ($run.Text.EndsWith([string][char]0x2026)) 'ellipsis'
    Assert-True ((Measure-XRayMapText $run.Text $run.Size -Bold) -le $limit + 0.01) 'truncated text fits'
    Assert-Equal '100000 s' (Format-XRayMapMs 100000000) 'notation unchanged (seconds, not minutes)'
}
It '凡例: 状態 (処理中は破線)・灰色の円を書き、文字枠は文字の幅 + 余白。A〜B 列に入らなければ 1 列にして折り返す' {
    $T = Get-XRayTheme
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph $syn)
    $spec = Get-XRayTraceMapLegendLayout -Layout $layout -Theme $T -Services 5 -Calls 8 -MaxWidth 620
    $texts = @($spec.Items | Where-Object { $_.Kind -eq 'Text' })
    foreach ($tb in $texts) {
        Assert-True ($tb.Height * 0.75 -ge $tb.Size * 1.65 * $tb.Lines.Count) 'legend fits the line height in Excel'
        foreach ($ln in $tb.Lines) {
            $tw = Measure-XRayMapText $ln $tb.Size -Bold:$tb.Bold
            Assert-True ($tb.Width -ge $tw + [math]::Max(12.0, $tw * 0.08) - 0.01) ('text box of "{0}" ({1} px) has room for {2:N1} px' -f $ln, $tb.Width, $tw)
        }
    }
    $all = (@($texts | ForEach-Object { $_.Lines -join '' })) -join '|'
    foreach ($sd in (Get-XRayStatusDefs)) { Assert-True ($all.Contains($sd.Legend)) ('status in the legend: ' + $sd.Legend) }
    Assert-True ($all -like '*処理中 (破線)*') 'pending'
    Assert-True ($all -like '*下流の記録がない呼び出し先*') 'inferred node'
    Assert-True ($all -like '*円柱: DB*矢印の色 = 呼び出し元*') 'cylinder and caller colors'
    Assert-True ($all -like '*右端 420 ms*') 'scale of the time strips'
    foreach ($word in 'Error', 'Throttle', 'Fault') { Assert-True ($all.Contains($word)) ('the legend explains the status word on the map: ' + $word) }
    Assert-True ($all -notlike '*他 N ノード*') 'no collapsed nodes in legend'
    $ring = @{}
    foreach ($it in @($spec.Items | Where-Object { $_.Kind -eq 'Ring' })) { $ring[$it.Name] = $it }
    Assert-True $ring['Legend Pending'].Dash 'pending ring is dashed'
    Assert-True (-not $ring['Legend OK'].Dash) 'OK ring is solid'
    Assert-True (-not $ring.ContainsKey('Legend more')) 'no extra ring for collapsed nodes'
    Assert-True ((-not $ring['Legend inferred'].Dash) -and $ring['Legend inferred'].Fill -eq $T.MapInferred) 'inferred: gray fill, solid ring'
    Assert-Equal 0 @($texts | Where-Object { $_.Lines.Count -gt 1 }).Count 'no wrapping when columns A-B are wide enough'
    # 狭い A〜B 列: 状態は 1 列、長い文は折り返して高くする。どの図形も幅の中
    $narrow = Get-XRayTraceMapLegendLayout -Layout $layout -Theme $T -Services 5 -Calls 8 -MaxWidth 170
    foreach ($it in $narrow.Items) {
        $right = $it.X + $it.Width
        Assert-True ($right -le 170.01) ('{0} ({1:N1} px) inside the narrow legend' -f $it.Name, $right)
    }
    Assert-True (@($narrow.Items | Where-Object { $_.Kind -eq 'Text' -and $_.Lines.Count -gt 1 }).Count -ge 1) 'long notes wrapped'
    Assert-True ($narrow.Height -gt $spec.Height) 'taller instead of wider'
    Assert-True ($narrow.Width -le 170) 'width within the limit'
    # シートに描いた凡例のグループは中身と同じ大きさ (固定の初期値のまま中身がはみ出さない)
    $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'legend'
    [void](Write-TraceSheet $wb $ws $syn 40 $T)
    $grp = @($ws.Shapes | Where-Object { $_.Name -eq 'Trace map legend' })[0]
    $maxR = 0.0; $maxB = 0.0
    foreach ($ch in $grp.Shapes) { $bd = Get-XlsxShapeBounds $ch; if ($bd[2] -gt $maxR) { $maxR = $bd[2] }; if ($bd[3] -gt $maxB) { $maxB = $bd[3] } }
    Assert-True ($maxR -le $grp.Width + 0.01 -and $maxB -le $grp.Height + 0.01) ('legend shapes ({0:N0} x {1:N0}) inside the group ({2} x {3})' -f $maxR, $maxB, $grp.Width, $grp.Height)
    Assert-True ($grp.OffsetX + $grp.Width -le (Get-XlsxColumnLeft $ws 3)) 'legend inside columns A-B'
}
# ---- DB への呼び出し元の色分け (フロント / バック / クライアントから直接)
$fbJson = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_front_back_db_synthetic.json'))
It '役割の名前による判定: front・backend などの語は区切りで見分け、feedback・backup・バックアップなどの別の語は含めない。設定の指定を優先する' {
    foreach ($c in @(
            @('front-container', 'Front'), @('OrderFrontService', 'Front'), @('frontend2', 'Front'), @('mobile-bff', 'Front'), @('受注フロント', 'Front'),
            @('back-container', 'Back'), @('order-backend', 'Back'), @('BackApi', 'Back'), @('在庫バック', 'Back'), @('client', 'Client'), @('クライアント', 'Client'),
            @('frontcontainer', 'Front'), @('BackContainer', 'Back'), @('APIFront', 'Front'), @('ECSBackService', 'Back'), @('orderbackend', 'Back'), @('shopfrontend2', 'Front'), @('storefront', 'Front'),
            @('feedback-api', ''), @('callback', ''), @('cashback-api', ''), @('background-worker', ''), @('frontier', ''), @('back_office', ''), @('BackOffice', ''), @('コールバック受付', ''), @('backup-service', ''), @('back-office', ''), @('データバックアップ', ''), @('フィードバック受付', ''), @('order-service', ''), @('front-to-back', ''), @('client-service', '')
        )) { Assert-Equal $c[1] (Get-XRayServiceRoleByName $c[0]) $c[0] }
    $names = @{ Front = @('web-*'); Back = @('*-container'); Client = @('batch') }
    Assert-Equal 'Front' (Get-XRayServiceRoleByName 'web-app' $names) 'wildcard'
    Assert-Equal 'Back' (Get-XRayServiceRoleByName 'front-container' $names) 'the setting wins over the words in the name'
    Assert-Equal 'Client' (Get-XRayServiceRoleByName 'BATCH' $names) 'case-insensitive'
    Assert-Equal '' (Get-XRayServiceRoleByName 'order-service' $names) 'not listed: decided by the call order'
}
It 'フロント・バック・クライアント直接の合成サンプル: 同じ DB を 1 つの円柱にまとめ、3 通りの呼び出し元を別々の矢印にする' {
    $m = Get-Model $fbJson
    $direct = Get-Node $m 'e000000000000001'
    Assert-Equal 'Segment' $direct.Kind 'the direct call is recorded as a segment'
    Assert-Equal 'DbQuery' $direct.Category 'classified as a DB query'
    Assert-Equal 'どのサービスの処理にも属さない呼び出し (親の記録がなく、呼び出し単独でセグメントとして記録)。記録したサービス: order-batch' $direct.Note 'where the direct call came from'
    foreach ($id in 'c000000000000001', 'd000000000000001', 'c000000000000012') { Assert-True ((Get-Node $m $id).Note -notlike '*属さない*') "no such note on $id" }
    $g = New-XRayTraceMapGraph $m
    Assert-Equal 'Client,front-container,back-container,SQS' (@($g.Nodes | Where-Object { -not $_.IsDb } | ForEach-Object { $_.Name }) -join ',') 'the DB call is not drawn as a service'
    $db = @($g.Nodes | Where-Object { $_.IsDb })
    Assert-Equal 1 $db.Count 'one database'
    Assert-Equal 'Database::SQL' $db[0].Type 'type of the database, not of the container that recorded the call (AWS::ECS::Fargate)'
    Assert-Equal 7 $db[0].Count 'all calls: 3 + 3 + 1'
    Assert-Equal 506.0 ([math]::Round($db[0].TotalMs, 3)) 'total time'
    Assert-Equal 310.0 ([math]::Round($db[0].MaxMs, 3)) 'slowest call'
    $byAccess = @{}
    foreach ($e in $g.Edges) { if ($g.Nodes[$e.To].IsDb) { $byAccess[$e.Access] = '{0}:{1}x{2:0}' -f $g.Nodes[$e.From].Name, $e.Count, $e.TotalMs } }
    Assert-Equal 'front-container:3x60' $byAccess['Front'] 'front container'
    Assert-Equal 'back-container:3x420' $byAccess['Back'] 'back container'
    Assert-Equal 'Client:1x26' $byAccess['Client'] 'directly from the client'
    Assert-Equal 'Front' (Get-MapNode $g 'front-container')[0].Role 'role of the entry service'
    Assert-Equal 'Back' (Get-MapNode $g 'back-container')[0].Role 'role of the called service'
    Assert-Equal 160.0 ([math]::Round((Get-MapNode $g 'front-container')[0].OwnMs, 3)) 'time of the front container itself'
    Assert-Equal 62.0 ([math]::Round((Get-MapNode $g 'front-container')[0].ConnectMs, 3)) 'of which DB connection'
    $layout = Get-XRayTraceMapLayout $g
    Assert-MapLayoutClean $layout 'front / back / direct'
    $calls = @($layout.EdgeLabels | Where-Object { $_.Title })
    Assert-Equal 3 $calls.Count 'three calls'
    foreach ($title in 'フロント → DB', 'バック → DB', 'クライアント → DB (直接)') { Assert-Equal 1 @($calls | Where-Object { $_.Title -eq $title }).Count ('caller named: ' + $title) }
    # 3 本とも円柱に水平に届き、数字の枠は幅をそろえて縦に並ぶ
    $ends = @($layout.Paths | Where-Object { $_.To.IsDb } | ForEach-Object { $c = $_.Commands[$_.Commands.Count - 1]; Assert-Equal 'L' $c[0] 'last part is straight'; [double]$c[2] } | Sort-Object)
    Assert-True ($ends[1] - $ends[0] -ge 30 -and $ends[2] - $ends[1] -ge 30) ('arrows reach the database {0:N0} / {1:N0} px apart' -f ($ends[1] - $ends[0]), ($ends[2] - $ends[1]))
    Assert-Equal 1 @($calls | ForEach-Object { '{0:N2}-{1:N2}' -f $_.X, $_.Width } | Sort-Object -Unique).Count 'call boxes aligned'
}
It '役割は、名前で分からなければ呼び出しの順で決める: 入口から最初に届くサービスがフロント、その先がバック。AWS のサービスは飛ばす' {
    # web → api → DB (名前に手がかりがない)。api は web からも Client からも呼ばれない
    $chain = {
        param([string]$Front, [string]$Back, [string]$Parent, [string]$FrontOrigin = 'AWS::ECS::Container')
        '{"Id":"T","Segments":[{"Document":{"id":"a","name":"' + $Front + '","origin":"' + $FrontOrigin + '",' + $Parent + '"start_time":1000,"end_time":1001,"subsegments":[' +
            '{"id":"q1","name":"db","namespace":"remote","start_time":1000.1,"end_time":1000.2,"sql":{"sanitized_query":"a"}},{"id":"c","name":"' + $Back + '","namespace":"remote","start_time":1000.3,"end_time":1000.9}]}},' +
            '{"Document":{"id":"b","name":"' + $Back + '","origin":"AWS::EKS::Container","parent_id":"c","start_time":1000.35,"end_time":1000.85,"subsegments":[{"id":"q2","name":"db","namespace":"remote","start_time":1000.4,"end_time":1000.5,"sql":{"sanitized_query":"b"}}]}}]}'
    }
    $access = { param($Graph) (@($Graph.Edges | Where-Object { $_.Access } | ForEach-Object { $Graph.Nodes[$_.From].Name + '=' + $_.Access } | Sort-Object) -join ',') }
    $m = Get-Model (& $chain 'web' 'api' '')
    Assert-Equal 'api=Back,web=Front' (& $access (New-XRayTraceMapGraph $m)) 'by the call order'
    # 入口のセグメントの親が記録されていない (上流が計装されていない) ときも、最も早く始まったサービスをフロントにする。Client は描かず、呼び出し元の記録が無いことを示す
    $g = New-XRayTraceMapGraph (Get-Model (& $chain 'web' 'api' '"parent_id":"gone",'))
    Assert-Equal 'api=Back,web=Front' (& $access $g) 'entry whose parent is not recorded'
    Assert-Equal 0 @($g.Nodes | Where-Object { $_.Kind -eq 'Client' }).Count 'no client'
    Assert-Equal 1 @($g.Edges | Where-Object { $g.Nodes[$_.From].Kind -eq 'Unknown' }).Count 'unrecorded caller of the entry'
    # トレースがバックから始まっているときは、名前の手がかりが順番より優先される
    Assert-Equal 'order-back=Back,stock=Back' (& $access (New-XRayTraceMapGraph (Get-Model (& $chain 'order-back' 'stock' '')))) 'names win over the order'
    # 設定で指定したサービス
    Assert-Equal 'api=Front,web=Back' (& $access (New-XRayTraceMapGraph $m @{ Front = @('api'); Back = @('web'); Client = @() })) 'setting'
    Assert-Equal 'api=Front,web=Client' (& $access (New-XRayTraceMapGraph $m @{ Front = @(); Back = @(); Client = @('web') })) 'a client program that sends its own segments: the next service is the front'
    # API Gateway → Lambda サービス → 関数: 役割は関数に付ける。API Gateway からの DynamoDB は「その他」
    $g = New-XRayTraceMapGraph (Get-Model ('{"Id":"T","Segments":[{"Document":{"id":"g","name":"api/prod","origin":"AWS::ApiGateway::Stage","start_time":1000,"end_time":1001,"subsegments":[' +
                '{"id":"d0","name":"DynamoDB","namespace":"aws","start_time":1000.01,"end_time":1000.02},{"id":"s","name":"fn","namespace":"remote","start_time":1000.1,"end_time":1000.9}]}},' +
                '{"Document":{"id":"l","name":"fn","origin":"AWS::Lambda","parent_id":"s","start_time":1000.12,"end_time":1000.88}},' +
                '{"Document":{"id":"f","name":"fn","origin":"AWS::Lambda::Function","parent_id":"l","start_time":1000.2,"end_time":1000.8,"subsegments":[{"id":"d1","name":"DynamoDB","namespace":"aws","start_time":1000.3,"end_time":1000.4}]}}]}'))
    Assert-Equal 'api/prod=Other,fn=Front' (& $access $g) 'managed services have no role'
    Assert-Equal ',Front' (@(Get-MapNode $g 'fn' | ForEach-Object { $_.Role }) -join ',') 'the function, not the Lambda service'
    Assert-Equal 'フロント関数' (Get-XRayMapRoleUnitName $g 'Front') 'Lambda functions are not called containers'
    Assert-Equal 'フロントコンテナ' (Get-XRayMapRoleUnitName (New-XRayTraceMapGraph $m) 'Front') 'containers'
}
It '呼び出し元が分からない DB 呼び出しを、クライアントからの直接の呼び出しと混ぜない' {
    # 親のセグメントが Raw data に無い DB 呼び出し (独立したサブセグメント) と、親の無い DB 呼び出し
    $g = New-XRayTraceMapGraph (Get-Model ('{"Id":"T","Segments":[{"Document":{"id":"o","type":"subsegment","parent_id":"gone","name":"db","namespace":"remote","start_time":1000.1,"end_time":1000.2,"sql":{"sanitized_query":"a"}}},' +
                '{"Document":{"id":"c","name":"db","namespace":"remote","origin":"AWS::ECS::Container","start_time":1000.3,"end_time":1000.4,"sql":{"sanitized_query":"b"}}}]}'))
    Assert-Equal 1 @($g.Nodes | Where-Object { $_.IsDb }).Count 'one database'
    Assert-Equal 'Client:Client,Unknown:Other' (@($g.Edges | ForEach-Object { $g.Nodes[$_.From].Kind + ':' + $_.Access } | Sort-Object) -join ',') 'two different callers'
    $layout = Get-XRayTraceMapLayout $g
    foreach ($title in 'クライアント → DB (直接)', '呼び出し元不明 → DB') { Assert-Equal 1 @($layout.EdgeLabels | Where-Object { $_.Title -eq $title }).Count ('title ' + $title) }
    Assert-MapLayoutClean $layout 'unknown caller'
}
It '呼び出し側だけが失敗した呼び出しは、矢印の数字に異常を書く。処理中だけの呼び出しは「処理中」とだけ書く' {
    $doc = { param([string]$q1, [string]$q2) '{"Id":"T","Segments":[{"Document":{"id":"a","name":"front-container","origin":"AWS::ECS::Container","start_time":1000,"end_time":1003,"subsegments":[' +
        '{"id":"c","name":"back-container","namespace":"remote","start_time":1000,"end_time":1001' + $q1 + '},{"id":"q","name":"db","namespace":"remote","start_time":1002' + $q2 + ',"sql":{"sanitized_query":"a"}}]}},' +
        '{"Document":{"id":"b","name":"back-container","origin":"AWS::ECS::Container","parent_id":"c","start_time":1000,"end_time":1001}}]}' }
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph (Get-Model (& $doc ',"fault":true' ',"in_progress":true')))
    $call = @($layout.EdgeLabels | Where-Object { -not $_.Title })
    Assert-Equal 1 $call.Count 'the call that failed only on the calling side'
    Assert-Equal '呼び出し側 1 s|Fault 1' ($call[0].Text + '|' + $call[0].Status) 'text of the failed call'
    $db = @($layout.EdgeLabels | Where-Object { $_.Title })[0]
    Assert-Equal '1 回 · 処理中|' ($db.Text + '|' + $db.Status) 'pending query'
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph (Get-Model (& $doc '' ',"end_time":1002.5')))
    Assert-Equal 0 @($layout.EdgeLabels | Where-Object { -not $_.Title }).Count 'same time and state on both sides: nothing to add'
}
It '同じ役割の複数のサービスが同じ DB を呼ぶときは、数字の枠にサービス名も書く。処理中のサービスは「処理中」と書き、時間の帯を終わりまで塗る' {
    $segs = '{"Document":{"id":"a","name":"web","origin":"AWS::ECS::Container","start_time":1000,"in_progress":true,"subsegments":[{"id":"q0","name":"db","namespace":"remote","start_time":1000.01,"end_time":1000.02,"sql":{"sanitized_query":"a"}}'
    $docs = ''
    foreach ($k in 1, 2) {
        $segs += ',{"id":"c' + $k + '","name":"x","namespace":"remote","start_time":1000.' + $k + ',"end_time":1000.' + $k + '9}'
        $docs += ',{"Document":{"id":"s' + $k + '","name":"stock-api-' + $k + '","origin":"AWS::ECS::Container","parent_id":"c' + $k + '","start_time":1000.' + $k + '1,"end_time":1000.' + $k + '8,"subsegments":[{"id":"q' + $k + '","name":"db","namespace":"remote","start_time":1000.' + $k + '2,"end_time":1000.' + $k + '5,"sql":{"sanitized_query":"b"}}]}}'
    }
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph (Get-Model ('{"Id":"T","Segments":[' + $segs + ']}}' + $docs + ']}')))
    $titles = @($layout.EdgeLabels | Where-Object { $_.Title } | ForEach-Object { $_.Title })
    foreach ($title in 'フロント → DB', 'バック (stock-api-1) → DB', 'バック (stock-api-2) → DB') { Assert-True ($titles -ccontains $title) ($title + ' in ' + ($titles -join ' / ')) }
    Assert-MapLayoutClean $layout 'two back services'
    $web = @($layout.Nodes | Where-Object { $_.Node.Name -eq 'web' })[0]
    Assert-Equal '処理中' $web.Inner[0].Text 'pending service'
    Assert-Equal 'Wait:0-130' (@($web.StripParts | ForEach-Object { '{0}:{1:0}-{2:0}' -f $_.Tone, $_.Runs[0], $_.Runs[1] }) -join ',') 'strip until the end of the trace'
}
It '入れ子の呼び出し (AWS SDK の中の HTTP 呼び出し) の内側に下流のセグメントがあるとき、1 回の呼び出しを 2 つの宛先に描かない' {
    $g = New-XRayTraceMapGraph (Get-Model ('{"Id":"T","Segments":[{"Document":{"id":"a","name":"web","origin":"AWS::ECS::Container","start_time":1000,"end_time":1001,"subsegments":[' +
                '{"id":"o","name":"Lambda","namespace":"aws","start_time":1000.1,"end_time":1000.9,"subsegments":[{"id":"i","name":"lambda.ap-northeast-1.amazonaws.com","namespace":"remote","start_time":1000.15,"end_time":1000.85}]}]}},' +
                '{"Document":{"id":"b","name":"fn","origin":"AWS::Lambda","parent_id":"i","start_time":1000.2,"end_time":1000.8}}]}'))
    Assert-Equal 'Client,web,fn' (@($g.Nodes | ForEach-Object { $_.Name }) -join ',') 'only the recorded service'
    Assert-Equal 2 $g.Edges.Count 'client → web → fn'
}
It '「どこで時間がかかったか」の内訳は自己時間の合計と一致し、同じ時間を 2 か所に数えない' {
    foreach ($f in 'sample_trace_front_back_db_synthetic.json', 'sample_trace_java_db_synthetic.json', 'sample_trace_fault.json') {
        $m = Get-Model ([IO.File]::ReadAllText((Join-Root ('samples\' + $f))))
        $g = New-XRayTraceMapGraph $m
        $sum = 0.0; foreach ($part in $g.Parts) { $sum += $part.Ms }
        Assert-Equal ([math]::Round($m.Analysis.SelfTotalMs, 3)) ([math]::Round($sum, 3)) "$f : sum of the places"
    }
    $g = New-XRayTraceMapGraph (Get-Model $fbJson)
    Assert-Equal 'OwnFront=160/0,OwnBack=164/0,DbFront=60/3,DbBack=420/3,DbClient=26/1,External=40/1,Net=16/0' (@($g.Parts | ForEach-Object { '{0}={1:0}/{2}' -f $_.Key, $_.Ms, $_.Count }) -join ',') 'place = ms / calls'
    $spec = Get-XRayTraceMapTimeLayout -Graph $g -Theme (Get-XRayTheme) -MaxWidth 400
    $texts = @($spec.Items | Where-Object { $_.Kind -eq 'Text' } | ForEach-Object { $_.Lines })
    foreach ($word in 'どこで時間がかかったか (全体 860 ms)', 'フロントコンテナ自身の処理', 'バックコンテナ自身の処理', 'フロント → DB', 'バック → DB', 'クライアント → DB (直接)', '420 ms', '49%', '並行して動く処理があるため、合計は全体の時間を超えます。') { Assert-True ($texts -contains $word) ('time table: ' + $word) }
    foreach ($w in 346, 400, 520) {
        $spec = Get-XRayTraceMapTimeLayout -Graph $g -Theme (Get-XRayTheme) -MaxWidth $w
        Assert-True ($spec.Width -le $w) ('time table {0} px inside {1} px' -f $spec.Width, $w)
        $bars = @($spec.Items | Where-Object { $_.Kind -eq 'Bar' })
        Assert-Equal 7 $bars.Count 'one bar per place'
        $longest = @($bars | Sort-Object Width -Descending)[0]
        Assert-Equal 'Time bar DbBack' $longest.Name 'the longest bar is the slowest place'
    }
    Assert-True ($null -eq (Get-XRayTraceMapTimeLayout -Graph (New-XRayTraceMapGraph (Get-Model '{"id":"p","name":"s","start_time":1000,"in_progress":true}')) -Theme (Get-XRayTheme))) 'no table without a duration'
}
It '時間の帯: 区間を帯の幅に写し、短い区間も見える幅で塗り、何百回の呼び出しでも範囲の数は帯の幅までに収まる' {
    $runs = Get-XRayMapStripRuns @(, @(1000.25, 1000.5)) 1000.0 1000.0 100.0
    Assert-Equal '25|50' (@($runs | ForEach-Object { [math]::Round($_, 3) }) -join '|') 'a quarter of the trace'
    $runs = Get-XRayMapStripRuns @(@(1000.9999, 1001.0), @(1000.0, 1000.0001), @(1000.5, $null), @(1000.4, 1000.3)) 1000.0 1000.0 100.0
    Assert-Equal '0|1.5|50|100' (@($runs | ForEach-Object { [math]::Round($_, 3) }) -join '|') 'minimum width, pending until the end, reversed time ignored, sorted and merged'
    $many = @(for ($i = 0; $i -lt 3000; $i++) { , @((1000.0 + $i / 3000.0), (1000.0 + $i / 3000.0 + 0.00005)) })
    Assert-True ((Get-XRayMapStripRuns $many 1000.0 1000.0 130.0).Count -le 260) 'bounded number of ranges'
    $layout = Get-XRayTraceMapLayout (New-XRayTraceMapGraph (Get-Model $fbJson))
    $db = @($layout.Nodes | Where-Object { $_.Node.IsDb })[0]
    Assert-Equal 'Front,Back,Client' (@($db.StripParts | ForEach-Object { $_.Role }) -join ',') 'the strip of the database is colored by the caller'
}
It '接続点は、水平に進める線を一直線にし、間隔と範囲を守って相手の方向へ寄せる' {
    $o = Get-XRayMapPortOffsets @(5, 6, 7) ([double[]]@(-200, 0, 300)) 8 20 20
    Assert-Equal '-20|0|20' ($o -join '|') 'the middle line stays level, the others lean towards their targets'
    $o = Get-XRayMapPortOffsets @(5, 5) ([double[]]@(0, 0)) 8 20 100
    Assert-Equal '-10|10' ($o -join '|') 'round trip kept apart'
    $o = Get-XRayMapPortOffsets @(1, 2, 3, 4, 5) ([double[]]@(1, 2, 3, 4, 5)) 8 20 10
    Assert-Equal '-10|-5|0|5|10' ($o -join '|') 'squeezed evenly when there is no room'
}
It '乱数で作った構成でも、線・数字・名前・円が重ならず、すべての DB 呼び出しに呼び出し元と時間が付く' {
    foreach ($seed in 1..10) {
        $rnd = [Random]::new($seed * 7919)
        $docs = [System.Collections.Generic.List[object]]::new(); $nid = 0
        $queue = [System.Collections.Generic.Queue[object]]::new(); $queue.Enqueue(@($null, 1000.0, 1001.0))
        $kinds = $rnd.Next(2, 9)
        while ($queue.Count -gt 0 -and $docs.Count -lt 12) {
            $q = $queue.Dequeue(); $nid++
            $doc = @{ id = "s$nid"; name = 'service-' + $rnd.Next($kinds); origin = 'AWS::ECS::Container'; start_time = $q[1]; end_time = $q[2]; subsegments = @() }
            if ($q[0]) { $doc.parent_id = $q[0] }
            foreach ($k in 1..$rnd.Next(2, 7)) {
                $nid++
                $a = $q[1] + ($q[2] - $q[1]) * 0.7 * $rnd.NextDouble(); $b = $a + ($q[2] - $a) * (0.1 + 0.8 * $rnd.NextDouble())
                $call = @{ id = "c$nid"; namespace = 'remote'; start_time = $a; end_time = $b; fault = ($rnd.Next(6) -eq 0) }
                switch ($rnd.Next(5)) {
                    { $_ -le 1 } { $call.name = @('db', 'orderdb@orders-proxy.proxy-cxxxxxxxxxxx.ap-northeast-1.rds.amazonaws.com', 'reporting-database')[$rnd.Next(3)]; $call.sql = @{ sanitized_query = 'q' } }
                    { $_ -in 2, 3 } { $call.name = 'next'; $queue.Enqueue(@($call.id, ($a + ($b - $a) * 0.05), ($b - ($b - $a) * 0.05))) }
                    4 { $call.name = @('S3', 'a-very-long-external-host-name.partner.example.co.jp')[$rnd.Next(2)] }
                }
                $doc.subsegments += $call
            }
            $docs.Add($doc)
        }
        if ($seed % 2) { $docs.Add(@{ id = 'direct'; name = 'db'; namespace = 'remote'; start_time = 1000.0; end_time = 1000.1; sql = @{ sanitized_query = 'q' } }) }
        $m = New-XRayTraceModel -TraceInfo ([pscustomobject]@{ TraceId = ''; Duration = $null; LimitExceeded = $null; Docs = $docs; Error = $null }) -SourceName 'random'
        [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs 50)
        $g = New-XRayTraceMapGraph $m
        $layout = Get-XRayTraceMapLayout $g
        Assert-Equal $g.Edges.Count $layout.Paths.Count "seed $seed : every call drawn"
        Assert-MapLayoutClean $layout "random seed $seed"
    }
}
It '親の無い HTTP 呼び出しのセグメントは外部呼び出し、App Runner で動くアプリのセグメントはアプリ処理として扱う' {
    $m = Get-Model '{"Id":"T","Segments":[{"Document":{"id":"a","name":"api.example.com","namespace":"remote","origin":"AWS::ECS::Container","start_time":1000,"end_time":1000.4,"http":{"request":{"method":"GET","url":"https://api.example.com/"}}}},{"Document":{"id":"r","name":"runner-app","origin":"AWS::AppRunner::Service","start_time":1000,"end_time":1000.5}},{"Document":{"id":"d","name":"DynamoDb","namespace":"aws","start_time":1000,"end_time":1000.1}}]}'
    Assert-Equal 'Remote' (Get-Node $m 'a').Category 'client-side HTTP call recorded as a segment'
    Assert-Equal 'App' (Get-Node $m 'r').Category 'the application on App Runner'
    Assert-Equal 'DbQuery' (Get-Node $m 'd').Category 'DynamoDB call recorded as a segment'
    $g = New-XRayTraceMapGraph $m
    Assert-Equal 'Inferred,remote' ((Get-MapNode $g 'api.example.com')[0] | ForEach-Object { $_.Kind + ',' + $_.Type }) 'callee, not a service'
    Assert-Equal 'Front' (Get-MapNode $g 'runner-app')[0].Role 'the service gets the role'
}
It '列幅のピクセル換算は標準フォント (Meiryo UI 10 pt) の数字の幅 8 px で行い、図の地は図の右端まで塗る (12 段の連鎖)' {
    Assert-Equal 8.0 (Get-XlsxMaxDigitWidth 'Meiryo UI' 10) 'Meiryo UI 10 pt'
    Assert-Equal 7.0 (Get-XlsxMaxDigitWidth 'Calibri' 11) 'Calibri 11 pt (the Excel default workbook)'
    Assert-Equal 8.0 (Get-XlsxMaxDigitWidth 'No Such Font' 10) 'unknown font: 8, not 7'
    $wb = New-XlsxWorkbook -DefaultFontName 'Meiryo UI' -DefaultFontSize 10
    Assert-Equal 8.0 $wb.MaxDigitWidth 'decided once for the workbook'
    $ws = Add-XlsxWorksheet -Workbook $wb -Name 'px'
    Set-XlsxColumnWidth -Sheet $ws -Col 1 -Width 5
    Assert-Equal 46.0 (Get-XlsxColumnPixels $ws 1) 'width 5 (+0.71) with an 8 px digit'
    # 12 段の連鎖 (短い名前。図の幅は約 2000 px で、詳細の列より広い)
    $id = '1-00000000-000000000000000000000c12'
    $segs = @()
    for ($k = 0; $k -lt 12; $k++) {
        $d = @{ id = ('c{0:x15}' -f $k); name = ('s{0:d2}' -f ($k + 1)); origin = 'AWS::ECS::Container'; trace_id = $id; start_time = 1000.0 + $k * 0.01; end_time = 1000.9 - $k * 0.01 }
        if ($k -gt 0) { $d.parent_id = ('f{0:x15}' -f ($k - 1)) }
        if ($k -lt 11) { $d.subsegments = @(@{ id = ('f{0:x15}' -f $k); name = ('s{0:d2}' -f ($k + 2)); namespace = 'remote'; start_time = 1000.005 + $k * 0.01; end_time = 1000.895 - $k * 0.01 }) }
        $segs += @{ Id = $d.id; Document = $d }
    }
    $m = Get-Model (@{ Id = $id; Segments = $segs } | ConvertTo-Json -Depth 30)
    $T = Get-XRayTheme
    $wb2 = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    $ws2 = Add-XlsxWorksheet -Workbook $wb2 -Name 'chain'
    [void](Write-TraceSheet $wb2 $ws2 $m 10 $T)
    $grp = @($ws2.Shapes | Where-Object { $_.Name -eq 'Trace map' })[0]
    Assert-True ($grp.Width -ge 1800) ('chain map width {0} px' -f $grp.Width)
    $mapRight = (Get-XlsxColumnLeft $ws2 $grp.Col) + $grp.OffsetX + $grp.Width
    $canvasHex = ConvertTo-XlsxRgbHex $T.MapCanvas
    $canvasLast = (@($ws2.StyleOps | Where-Object { $_.FillRgb -eq $canvasHex -and $_.R1 -le $grp.Row -and $_.R2 -ge $grp.Row }) | Measure-Object -Property C2 -Maximum).Maximum
    Assert-True ($canvasLast -gt $script:ColTimeline + 10 + 5) ('canvas extends past the detail columns (last column {0})' -f $canvasLast)
    Assert-True ((Get-XlsxColumnLeft $ws2 ($canvasLast + 1)) -ge $mapRight) ('canvas right edge {0} px covers the map right edge {1} px' -f (Get-XlsxColumnLeft $ws2 ($canvasLast + 1)), $mapRight)
}
It 'PowerShell の変数名は大文字小文字を区別しないため、同じ関数の中で大文字小文字だけ違う変数名を使わない (取り違えの防止)' {
    $found = [System.Collections.Generic.List[string]]::new()
    foreach ($f in @(Get-ChildItem -LiteralPath (Join-Root 'scripts') -Filter '*.ps1')) {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
        Assert-Equal 0 $errors.Count ('parse ' + $f.Name)
        $scopes = @($ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) + @($ast)
        foreach ($scope in $scopes) {
            $seen = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.HashSet[string]]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($va in $scope.FindAll({ param($a) $a -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                # 関数の外 (スクリプト本体) を調べるときは、関数の中の変数を含めない
                if ($scope -is [System.Management.Automation.Language.ScriptBlockAst]) {
                    $p = $va.Parent; $inFn = $false
                    while ($null -ne $p) { if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $inFn = $true; break }; $p = $p.Parent }
                    if ($inFn) { continue }
                }
                $nm = $va.VariablePath.UserPath
                if (-not $seen.ContainsKey($nm)) { $seen[$nm] = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
                [void]$seen[$nm].Add($nm)
            }
            foreach ($kv in $seen.GetEnumerator()) {
                if ($kv.Value.Count -gt 1) {
                    $where = 'script'; if ($scope -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $where = $scope.Name }
                    $found.Add(('{0} / {1}: {2}' -f $f.Name, $where, (@($kv.Value) -join ' ')))
                }
            }
        }
    }
    Assert-Equal '' ($found -join '; ') 'variables differing only in case'
}

Write-Host '自己時間 / バケット'
It '自己時間 = 所要 - 子の区間の和集合' {
    Assert-Equal 7.0 ([math]::Round((Get-Node $syn 'a000000000000001').SelfMs, 3)) 'order-service'
    Assert-Equal 30.6 ([math]::Round((Get-Node $syn 'a000000000000010').SelfMs, 3)) 'OrderResource.create'
    Assert-Equal 7.0 ([math]::Round((Get-Node $syn 'a000000000000011').SelfMs, 3)) 'borrow minus connect'
}
It '重なる子区間は二重に引かない' {
    $m = Get-Model (New-Doc @(
            @{ id = 'a'; name = 'a'; start_time = 1000.1; end_time = 1000.5 },
            @{ id = 'b'; name = 'b'; start_time = 1000.3; end_time = 1000.6 }
        ))
    Assert-Equal 500.0 ([math]::Round((Get-Node $m 'seg0').SelfMs, 3)) 'self'
}
It 'バケット境界ちょうどで 1 列はみ出さない' {
    $r = Get-XRayBucketRange 0 500 1000 40
    Assert-Equal 0 $r[0] 'b0'; Assert-Equal 19 $r[1] 'b1'
    $r = Get-XRayBucketRange 100 (100 + 0.3 * 1000 / 3 * 3) 1000 10
    Assert-Equal 1 $r[0] 'b0'; Assert-Equal 3 $r[1] 'b1'
    $r = Get-XRayBucketRange 999.99 1000 1000 40
    Assert-Equal 39 $r[0] 'last'; Assert-Equal 39 $r[1] 'last'
}
It '全体行は各列で最も長い分類を選ぶ' {
    $codes = Get-XRayCompositeCodes $syn 40
    Assert-Equal (Get-XRayCategoryDef 'DbConnect').Code $codes[2] 'col 2 (8-91ms)'
    Assert-Equal (Get-XRayCategoryDef 'DbQuery').Code $codes[24] 'col 24 (inventory UPDATE)'
}

Write-Host 'エラー / 共通'
It 'OK で例外なしのノードはエラー一覧に出さない / OK でも例外があれば出す' {
    $m = Get-Model (New-Doc @(
            @{ id = 'ok'; name = 'ok'; start_time = 1000.1; end_time = 1000.2 },
            @{ id = 'ex'; name = 'ex'; start_time = 1000.3; end_time = 1000.4; cause = @{ exceptions = @(@{ type = 'SQLException'; message = 'retry'; stack = @(@{ label = 'run' }) }) } }
        ))
    Assert-Equal 0 @(Get-NodeErrorRows (Get-Node $m 'ok')).Count 'ok rows'
    $rows = @(Get-NodeErrorRows (Get-Node $m 'ex'))
    Assert-Equal 1 $rows.Count 'ex rows'
    Assert-Equal 'run' $rows[0].Stack 'stack without path'
}
It 'シート名: 予約名 History と 31 文字超と制御文字を回避' {
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    Assert-Equal 'History_' (ConvertTo-SafeSheetName -Name 'history' -Used $used) 'history'
    Assert-Equal 31 (ConvertTo-SafeSheetName -Name ('x' * 40) -Used $used).Length 'len'
    Assert-Equal 'a_b' (ConvertTo-SafeSheetName -Name ("a`nb") -Used $used) 'ctrl char'
}
It 'セルと重複したシート名を短縮してもサロゲートペアを分断しない' {
    $emoji = [char]::ConvertFromUtf32(0x1f600)
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $base = 'a' * 30
    Assert-Equal $base (ConvertTo-SafeSheetName ($base + $emoji) $used)
    $short = 'b' * 28
    [void](ConvertTo-SafeSheetName ($short + $emoji) $used)
    Assert-Equal ($short + '_2') (ConvertTo-SafeSheetName ($short + $emoji) $used)
    $text = 'x' * 31999
    Assert-True ((ConvertTo-CellText ($text + $emoji)) -ceq ($text + '...(truncated)')) 'valid text'
}
It '詳細属性はキー昇順に展開され、SingleLine 指定で改行がスペースになる' {
    $m = Get-Model (New-Doc @(@{ id = 's1'; name = "q`n1"; start_time = 1000.1; end_time = 1000.2; annotations = @{ z = 1; a = 2 } }))
    $rows = @(Get-NodeDetailRows (Get-Node $m 's1'))
    Assert-Equal 'annotations.a' $rows[0][0] 'sorted first key'
    Assert-Equal 'annotations.z' $rows[1][0] 'sorted second key'
    Assert-Equal 'SELECT 1 FROM t' (ConvertTo-CellText "SELECT 1`r`nFROM`tt" -SingleLine) 'single line'
}
It 'ミリ秒の 3 つの表記 (セルの値・文章・図の概数) を 151.25 ms で確かめる' {
    # セル: 3 桁に丸めた値を書き込み、表示形式 #,##0.0 で 151.3 と見せる
    Assert-Equal 151.25 ([math]::Round(151.25, 3)) 'cell value'
    # 文章 (サマリ): セルと同じ表示
    Assert-True ((Format-XRayMsText 151.25) -like '*151*3') ('text: {0}' -f (Format-XRayMsText 151.25))
    Assert-True ((Format-XRayMsText 151.25) -notlike '*151*2') 'not 151.2'
    # 図の概数: 10 ms 以上は整数ミリ秒、999.5 ms 以上は秒、10 ms 未満は小数 2 桁まで
    Assert-Equal '151 ms' (Format-XRayMapMs 151.25) 'map'
    Assert-Equal '9.99 ms' (Format-XRayMapMs 9.99) 'below 10 ms'
    Assert-Equal '1.25 s' (Format-XRayMapMs 1250) 'seconds'
}
It 'ミリ秒表記はロケールに依存しない' {
    $old = [Threading.Thread]::CurrentThread.CurrentCulture
    try {
        [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]'de-DE'
        Assert-Equal '1.25s' (Format-XRayMs 1250) 'sec'
        Assert-Equal '12.5ms' (Format-XRayMs 12.5) 'ms'
        # '0.#' の丸めで 1000 になる値は "1000ms" ではなく秒で書く
        Assert-Equal '999.9ms' (Format-XRayMs 999.94) 'just below 1 s'
        Assert-Equal '1s' (Format-XRayMs 999.96) 'rounds up to 1 s'
    } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $old }
}
It 'テキスト読み込み: UTF-8 (BOM 有無)・UTF-16 はそのまま、Shift_JIS は文字化けさせずに読む' {
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('xray_enc_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        $text = "トレース ID`t状態`r`n1-00000000-000000000000000000000000`t障害"
        $sjis = [Text.Encoding]::GetEncoding(932)
        $cases = @(
            @{ Name = 'utf8.txt'; Bytes = (New-Object Text.UTF8Encoding($false)).GetBytes($text) },
            @{ Name = 'utf8bom.txt'; Bytes = ([byte[]](0xEF, 0xBB, 0xBF) + (New-Object Text.UTF8Encoding($false)).GetBytes($text)) },
            @{ Name = 'utf16.txt'; Bytes = ([byte[]](0xFF, 0xFE) + [Text.Encoding]::Unicode.GetBytes($text)) },
            @{ Name = 'sjis.txt'; Bytes = $sjis.GetBytes($text) }
        )
        foreach ($c in $cases) {
            $p = Join-Path $dir $c.Name
            [IO.File]::WriteAllBytes($p, [byte[]]$c.Bytes)
            $read = Read-ToolTextFile -Path $p -Fallback $sjis -WarningAction SilentlyContinue
            Assert-Equal $text $read $c.Name
        }
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
It '相対パスを絶対パスにする (Excel の SaveAs 用)' {
    Assert-True ([IO.Path]::IsPathRooted((Resolve-ToolPath 'out.xlsx'))) 'rooted'
}

It '辞書の存在しないキーは $null (直接参照の前提: Dictionary / Hashtable / JSON パーサーの戻り値)' {
    $d = [System.Collections.Generic.Dictionary[string, object]]::new()
    $d['a'] = 1
    Assert-True ($null -eq $d['missing']) 'generic dictionary'
    Assert-True ($null -eq @{}['missing']) 'hashtable'
    $o = ConvertFrom-JsonText '{"a":{"b":1}}'
    Assert-True ($null -eq $o['x']) 'parser root'
    Assert-True ($null -eq $o['a']['y']) 'parser nested'
}
It '詳細属性のキー順は Sort-Object と同じ (カルチャ依存・大文字小文字を区別しない)' {
    $d = @{}
    foreach ($k in @('b', 'A', 'a_b', 'aB', 'Zeta', '_x', 'http', 'HTTP2', '10', '9', 'é', 'e')) { $d[$k] = 1 }
    $expected = @($d.Keys | Sort-Object { [string]$_ }) -join '|'
    Assert-Equal $expected ((Get-XRaySortedKeys $d) -join '|')
}
It 'メタデータの Keys / Count 属性で分類や詳細属性の展開が壊れない' {
    $m = Get-Model '{"id":"root","start_time":1000,"end_time":1001,"subsegments":[{"id":"child","start_time":1000,"end_time":1001,"metadata":{"Keys":"namespace","default":{"Keys":"value","Count":0,"db_system":"postgresql"}}}]}'
    $node = Get-Node $m 'child'
    Assert-Equal 'DbQuery' $node.Category
    $details = @{}
    foreach ($row in (Get-NodeDetailRows $node)) { $details[$row[0]] = $row[1] }
    Assert-Equal 'value' $details['metadata.default.Keys']
    Assert-Equal '0' $details['metadata.default.Count']
    Assert-Equal 'postgresql' $details['metadata.default.db_system']
    Assert-Equal 'namespace' $details['metadata.Keys']
}
It '設定ファイルを Import-PowerShellDataFile に頼らずに読み、BOM なし UTF-8 の日本語コメントでも崩れない・式は実行しない' {
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('xray_cfg_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        $cfg = Read-ToolDataFile -Path (Join-Root 'config.psd1')
        Assert-Equal 'ap-northeast-1' $cfg['Region'] 'shipped config'
        Assert-Equal $true $cfg['ClipboardSound'] 'shipped sound setting'
        # Windows PowerShell 5.1 は BOM なしのスクリプトを ANSI で読むため、UTF-8 の日本語コメントが次の行を巻き込んで設定が消えることがある
        $p = Join-Path $dir 'utf8.psd1'
        [IO.File]::WriteAllText($p, "@{`r`n    # リージョンを東京にする`r`n    Region = 'us-west-2'`r`n    # 一覧の並び順`r`n    TraceListSortBy = 'ResponseTime'`r`n}`r`n", (New-Object Text.UTF8Encoding($false)))
        $u = Read-ToolDataFile -Path $p
        Assert-Equal 'us-west-2' $u['Region'] 'value after a Japanese comment'
        Assert-Equal 'ResponseTime' $u['TraceListSortBy'] 'second value'
        $bad = Join-Path $dir 'expr.psd1'
        [IO.File]::WriteAllText($bad, "@{ Region = (Get-Date).ToString() }")
        $threw = $false
        try { [void](Read-ToolDataFile -Path $bad) } catch { $threw = $true }
        Assert-True $threw 'expressions are not evaluated'
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
It '設定のサービス名は、1 つでも配列でも書け、文字列以外はエラーで項目名を示す' {
    Assert-Equal 'web-app' ((ConvertTo-ToolNameList 'web-app' 'FrontServices') -join '|') 'single name'
    Assert-Equal 'a|*b*' ((ConvertTo-ToolNameList @(' a ', '', $null, '*b*') 'FrontServices') -join '|') 'trimmed, blanks removed'
    Assert-Equal 0 (ConvertTo-ToolNameList $null 'FrontServices').Count 'not specified'
    $msg = $(try { ConvertTo-ToolNameList @('a', 5) 'BackServices'; '' } catch { $_.Exception.Message })
    Assert-True ($msg -like '*BackServices*5*') ('names the setting: ' + $msg)
    $cfg = Get-ToolConfig
    foreach ($k in 'FrontServices', 'BackServices', 'ClientServices') { Assert-True ($cfg[$k] -is [string[]]) "$k is a list of names" }
}
It '設定の真偽値は文字列 (''false'' など) で書いても意図どおりに読む' {
    Assert-Equal $false (ConvertTo-ToolBool -Value 'false' -Name 'OpenOutput') "'false'"
    Assert-Equal $false (ConvertTo-ToolBool -Value '$false' -Name 'OpenOutput') "'`$false'"
    Assert-Equal $false (ConvertTo-ToolBool -Value 0 -Name 'OpenOutput') '0'
    Assert-Equal $true (ConvertTo-ToolBool -Value 'True' -Name 'OpenOutput') "'True'"
    Assert-Equal $true (ConvertTo-ToolBool -Value $true -Name 'OpenOutput') '$true'
    $threw = $false
    try { [void](ConvertTo-ToolBool -Value 'maybe' -Name 'OpenOutput') } catch { $threw = $_.Exception.Message -like '*OpenOutput*' }
    Assert-True $threw 'invalid value rejected with the setting name'
}
It 'トレース ID 名のファイルはシート名を ID の末尾 24 桁にする (コンソールの省略表示と同じ末尾)' {
    Assert-Equal '3a1b2c3d4e5f60718293a4b5' (Get-XRaySheetBaseName '1-675714fb-3a1b2c3d4e5f60718293a4b5') 'saved by 1_'
    Assert-Equal '3a1b2c3d4e5f60718293a4b5' (Get-XRaySheetBaseName '1-675714fb-3a1b2c3d4e5f60718293a4b5_0a1b2c3d') 'second version of the same trace'
    Assert-Equal 'slow_case_A' (Get-XRaySheetBaseName 'slow_case_A') 'user file name kept'
    Assert-Equal 'traces_20261212_101010' (Get-XRaySheetBaseName 'traces_20261212_101010') 'multi-trace file name kept'
}
It 'クリップボード自動取り込み: 更新番号があれば同じ内容のコピーし直しも取り込み、直後の重複通知は無視する' {
    $t0 = [datetime]'2026-12-12T10:00:00'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText $null -LastAt ([datetime]::MinValue) -Now $t0) 'first copy'
    Assert-True (Test-XRayClipboardImport -Text 'b' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(0.5)) 'changed content'
    Assert-True (-not (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(10))) 'same content without sequence numbers'
    Assert-True (-not (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(1) -UseSequence)) 'second update of one copy'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0.AddSeconds(3) -UseSequence) 'copied again'
    Assert-True (Test-XRayClipboardImport -Text 'a' -LastText 'a' -LastAt $t0 -Now $t0 -Force) 'Enter'
}
It 'クリップボード監視の Windows API (更新番号) を使える' {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { return }
    Assert-True (Initialize-XRayClipboardWatch) 'C# helper compiled'
    Assert-True ([XRayTool.ClipboardWatch]::SequenceNumber() -is [uint32]) 'sequence number'
}
It 'クリップボード監視: Win32 で読んだテキストを最初の NUL まで、確保サイズを超えずに文字列にする' {
    if (-not ('XRayTool.ClipboardWatch' -as [type])) { Add-Type -TypeDefinition $script:XRayClipboardWatchSource -ErrorAction Stop }
    $t = [XRayTool.ClipboardWatch]
    Assert-True ($null -ne $t.GetMethod('TryReadText')) 'TryReadText exists'
    $enc = [Text.Encoding]::Unicode
    $nul = [string][char]0
    foreach ($case in @(
            @{ Bytes = $enc.GetBytes('{"a":1}' + $nul + 'garbage'); Expected = '{"a":1}'; What = 'stops at NUL' },
            @{ Bytes = $enc.GetBytes('日本語 JSON'); Expected = '日本語 JSON'; What = 'no NUL: bounded by size' },
            @{ Bytes = [byte[]]@(0x41, 0x00, 0x42); Expected = 'A'; What = 'odd size ignores last byte' },
            @{ Bytes = [byte[]]@(0x41); Expected = ''; What = 'smaller than one char' },
            @{ Bytes = $enc.GetBytes($nul + 'abc'); Expected = ''; What = 'leading NUL' })) {
        $mem = [Runtime.InteropServices.Marshal]::AllocHGlobal([Math]::Max(1, $case.Bytes.Length))
        try {
            if ($case.Bytes.Length -gt 0) { [Runtime.InteropServices.Marshal]::Copy($case.Bytes, 0, $mem, $case.Bytes.Length) }
            Assert-Equal $case.Expected ($t::CopyText($mem, $case.Bytes.Length)) $case.What
        } finally { [Runtime.InteropServices.Marshal]::FreeHGlobal($mem) }
    }
    Assert-Equal '' ($t::CopyText([IntPtr]::Zero, 100)) 'null pointer'
    # 数 MB の Raw data も 1 回のコピーで読む
    $big = $enc.GetBytes(('x' * (3 * 1024 * 1024)) + $nul)
    $mem = [Runtime.InteropServices.Marshal]::AllocHGlobal($big.Length)
    try {
        [Runtime.InteropServices.Marshal]::Copy($big, 0, $mem, $big.Length)
        Assert-Equal (3 * 1024 * 1024) ($t::CopyText($mem, $big.Length)).Length 'large text'
    } finally { [Runtime.InteropServices.Marshal]::FreeHGlobal($mem) }
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
        $r = $t::TryReadText(1, 0)
        Assert-True ($null -eq $r -or $r -is [string]) 'real clipboard read returns text or null'
    }
}
It 'クリップボードの内容を Raw data / トレース一覧 / その他 に判定する' {
    Assert-Equal 'json' (Get-ClipboardContentKind '  {"Id":"1-a","Segments":[]}')
    Assert-Equal 'json' (Get-ClipboardContentKind 'Raw data [JSON] [{"id":"a"}] Copied!')
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ([IO.File]::ReadAllText((Join-Root 'samples\sample_tracelist_tab.txt'))))
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ("ID`tStatus`n...cf1fcaa6065bc2f6c06c6684`tOK"))
    Assert-Equal 'tracelist' (Get-ClipboardContentKind ('"Trace ID","Status"' + "`n" + '"1-67571503-00112233445566778899aabe","OK"'))
    Assert-Equal $null (Get-ClipboardContentKind 'see https://example.com/1-67571503-00112233445566778899aabe for details')
    Assert-Equal $null (Get-ClipboardContentKind 'hello')
    Assert-Equal $null (Get-ClipboardContentKind '   ')
}
Write-Host 'Excel 出力 (OpenXML .xlsx 直接生成)'
$outDir = Join-Path ([IO.Path]::GetTempPath()) ('xray_test_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $outDir | Out-Null
try {
    It 'OpenXML (.xlsx) の C# 高速パスと Pure PowerShell パスが同一の XML を生成する' {
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'syn'; Model = $syn })
        $pCs = Join-Path $outDir 'parity-cs.xlsx'
        $pPs = Join-Path $outDir 'parity-ps.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pCs -Buckets 20 -Region 'ap-northeast-1')
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pPs -Buckets 20 -Region 'ap-northeast-1' -ForcePowerShell)
        $eCs = Read-XlsxEntries $pCs
        $ePs = Read-XlsxEntries $pPs
        Assert-Equal $eCs.Count $ePs.Count 'same entry count'
        foreach ($k in $eCs.Keys) {
            Assert-True $ePs.ContainsKey($k) ("missing entry in PS: $k")
            Assert-Equal (Get-ComparableXml $eCs[$k]) (Get-ComparableXml $ePs[$k]) ("XML parity: $k")
        }
        $wb = Read-XlsxWorkbook $pCs
        Assert-Equal 2 $wb.sheets.Count 'sheet count'
        Assert-Equal 0 $wb.activeTab 'active tab is Index'
    }
    It 'C# と PowerShell の書き出しは、複数シート・結合セル・行の高さ・行ごとの書式でも同じ XML になる (行ごとの操作の一覧と書式の使い回し)' {
        $models = [System.Collections.Generic.List[object]]::new()
        foreach ($f in @('sample_trace_fault.json', 'sample_trace_java_db_synthetic.json', 'sample_trace_ok_object_doc.json')) {
            $models.Add([pscustomobject]@{ SheetBase = $f; Model = (Get-Model ([IO.File]::ReadAllText((Join-Root ('samples\' + $f)))) $f) })
        }
        $models.Add([pscustomobject]@{ SheetBase = 'pending'; Model = (Get-Model '{"Id":"1-pending","Segments":[{"Document":{"id":"p1","name":"pending-svc","start_time":1000.0,"in_progress":true}}]}') })
        $models.Add([pscustomobject]@{ SheetBase = 'longkey'; Model = (Get-Model (New-Doc @(@{ id = 's1'; name = 'svc'; start_time = 1000.1; end_time = 1000.2; metadata = @{ default = @{ ('k' * 90) = 'v' } } }))) })
        $pCs = Join-Path $outDir 'parity-multi-cs.xlsx'
        $pPs = Join-Path $outDir 'parity-multi-ps.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pCs -Buckets 30 -Region 'ap-northeast-1')
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pPs -Buckets 30 -Region 'ap-northeast-1' -ForcePowerShell)
        $eCs = Read-XlsxEntries $pCs
        $ePs = Read-XlsxEntries $pPs
        Assert-Equal $eCs.Count $ePs.Count 'same entry count'
        foreach ($k in $eCs.Keys) { Assert-Equal (Get-ComparableXml $eCs[$k]) (Get-ComparableXml $ePs[$k]) ("XML parity: $k") }
        $wb = Read-XlsxWorkbook $pCs
        Assert-Equal 6 $wb.sheets.Count 'Index + 5 traces'
        Assert-True (@($wb.sheets[5].merges).Count -ge 1) 'merged key cell written'
        Assert-True ($eCs['xl/worksheets/sheet6.xml'].IndexOf('<mergeCells') -gt $eCs['xl/worksheets/sheet6.xml'].IndexOf('</sheetData>')) 'mergeCells after sheetData'
        Assert-True ($eCs['xl/worksheets/sheet6.xml'].IndexOf('<mergeCells') -lt $eCs['xl/worksheets/sheet6.xml'].IndexOf('<conditionalFormatting')) 'mergeCells before conditionalFormatting (schema order)'
    }
    It 'Index: 所要[ms] は経過時間、分類の自己時間は分類の定義の順の列、DB 初期接続は自己時間 [ms] と件数 [件] を別の列にする' {
        $models = [System.Collections.Generic.List[object]]::new()
        foreach ($f in @('sample_trace_fault.json', 'sample_trace_java_db_synthetic.json', 'sample_trace_ok_object_doc.json')) {
            $models.Add([pscustomobject]@{ SheetBase = $f; Model = (Get-Model ([IO.File]::ReadAllText((Join-Root ('samples\' + $f)))) $f) })
        }
        $models.Add([pscustomobject]@{ SheetBase = 'pending'; Model = (Get-Model '{"Id":"1-pending","Segments":[{"Document":{"id":"p1","name":"pending-svc","start_time":1000.0,"in_progress":true}}]}') })
        $path = Join-Path $outDir 'index-columns.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20 -Region 'ap-northeast-1')
        $idx = (Read-XlsxWorkbook $path).sheets[0]
        $heads = @($idx.cells | Where-Object { $_.r -eq 5 -and $null -ne $_.v } | Sort-Object c | ForEach-Object { [string]$_.v })
        $expected = @('No', 'シート', 'トレースID', '開始時刻 (ローカル)', '所要[ms]', '状態') + @(@(Get-XRayCategoryDefs) | ForEach-Object { $_.IndexTitle }) +
            @('DB初期接続[件]', 'セグメント', 'サブセグメント', 'Fault', 'Error', 'Throttle', '処理中', '入口の URL', 'ソースファイル')
        Assert-Equal ($expected -join '|') ($heads -join '|') 'Index columns'
        $col = @{}
        for ($c = 0; $c -lt $heads.Count; $c++) { $col[$heads[$c]] = $c + 1 }
        # 障害サンプル (6 行目): 所要 912 ms は経過時間。初期化 160 ms (コールドスタート) が Index に出る
        Assert-Equal 912.0 (Get-XlsxCell $idx 6 $col['所要[ms]']).v 'elapsed time'
        Assert-Equal 160.0 (Get-XlsxCell $idx 6 $col['初期化[ms]']).v 'cold start'
        Assert-Equal 28.0 (Get-XlsxCell $idx 6 $col['アプリ[ms]']).v 'function self time'
        Assert-Equal 682.0 (Get-XlsxCell $idx 6 $col['外部/AWS[ms]']).v 'remote self time'
        # 合成サンプル (7 行目): 初期接続の自己時間 83 ms と件数 1 は別の列
        Assert-Equal 83.0 (Get-XlsxCell $idx 7 $col['DB初期接続[ms]']).v 'connect self time'
        Assert-Equal 1.0 (Get-XlsxCell $idx 7 $col['DB初期接続[件]']).v 'connect count'
        Assert-Equal 73.4 (Get-XlsxCell $idx 7 $col['DB借り受け[ms]']).v 'borrow self time'
        # ノードが無い分類は 0、ノードはあるが自己時間を算出できない分類は空欄 (OK サンプルのアプリ処理)
        Assert-Equal 0.0 (Get-XlsxCell $idx 8 $col['DB借り受け[ms]']).v 'no node: zero'
        $blank = Get-XlsxCell $idx 8 $col['アプリ[ms]']
        Assert-True ($null -eq $blank -or $null -eq $blank.v) 'self time unknown: blank'
        Assert-Equal 1.0 (Get-XlsxCell $idx 8 $col['処理中']).v 'pending node of the OK sample'
        Assert-Equal 1.0 (Get-XlsxCell $idx 8 $col['Throttle']).v 'throttled node'
        Assert-Equal 1.0 (Get-XlsxCell $idx 9 $col['処理中']).v 'pending-only trace'
        $note = [string](Get-XlsxCell $idx 3 1).v
        Assert-True ($note.Contains('所要[ms] は経過時間、分類ごとの [ms] は自己時間の合計です。空欄は、その分類の処理はあるものの自己時間を算出できなかったことを示します。DB初期接続[件] は物理接続の新規作成と判定された件数です。')) ('note: ' + $note)
        # 書式: 自己時間は #,##0.0、紫の強調は件数の列、見出しは切れない幅
        Assert-Equal '#,##0.0_)' (Get-XlsxCell $idx 7 $col['DB初期接続[ms]']).nf 'self time format'
        $connectRef = Get-XRayAddress 6 $col['DB初期接続[件]'] 9 $col['DB初期接続[件]']
        $cfConnect = @($idx.cfs | Where-Object { $_.sqref -eq $connectRef })
        Assert-Equal 1 $cfConnect.Count ('purple highlight on the count column ' + $connectRef)
        Assert-Equal 'greaterThan' $cfConnect[0].rules[0].op 'count > 0'
        for ($c = 1; $c -le $heads.Count; $c++) { Assert-True ($idx.colWidths[$c] -ge (Get-XRayHeaderWidth $heads[$c - 1]) - 0.01) ('header fits: ' + $heads[$c - 1]) }
        Assert-Equal ('A5:' + (Get-XRayAddress 9 $heads.Count)) $idx.autofilter 'filter covers every column'
        # 詳細シートでも関数セグメントの分類は アプリ処理 (Java処理 と書かない)。条件付き書式も新しい表示名
        $fault = (Read-XlsxWorkbook $path).sheets[1]
        Assert-True (@($fault.cells | Where-Object { $_.c -eq 3 -and $_.v -eq 'アプリ処理' }).Count -ge 1) 'app label in the sheet'
        Assert-Equal 0 @($fault.cells | Where-Object { [string]$_.v -like '*Java処理*' }).Count 'no Java label'
        Assert-True (@($fault.cfs | Where-Object { @($_.rules | Where-Object { $_.formula -eq '"アプリ処理"' }).Count -gt 0 }).Count -ge 1) 'category rule follows the label'
        Assert-True ($fault.colWidths[3] -ge (Get-XRayTextWidth 'アプリ処理' -Bold) + 1) 'category column (13) fits the label'
        $maxHead = @($fault.cells | Where-Object { $_.v -eq '最大所要[ms]' })
        Assert-Equal 1 $maxHead.Count 'breakdown header 最大所要[ms]'
        Assert-True ($fault.colWidths[8] -ge (Get-XRayTextWidth '最大所要[ms]' -Bold) + 2) 'H column fits the header'
    }
    It '状態の色は状態の定義 1 か所から作る: 詳細シートの規則・テーマの塗り・一覧の別名 (スロットリング・障害) の塗りと列幅' {
        $T = Get-XRayTheme
        $defs = @(Get-XRayStatusDefs)
        Assert-Equal 'OK,Error,Throttle,Fault,Pending' (($defs | ForEach-Object { $_.Key }) -join ',') 'legend order'
        # 塗りの値は変えていない
        Assert-Equal (ConvertTo-ExcelColor 158 42 43) $T.StatusFill['Fault'] 'Fault fill'
        Assert-Equal (ConvertTo-ExcelColor 180 105 31) $T.StatusFill['Error'] 'Error fill'
        Assert-Equal (ConvertTo-ExcelColor 141 122 30) $T.StatusFill['Throttle'] 'Throttle fill'
        Assert-Equal (ConvertTo-ExcelColor 118 118 118) $T.StatusFill['Pending'] 'Pending fill'
        Assert-Equal 4 $T.StatusFill.Count 'OK has no fill'
        $rules = Get-XRayStatusRules $T
        Assert-Equal 5 $rules.Count 'rule count'
        Assert-Equal 'Error,Throttle,Fault,Pending,OK' (($rules | ForEach-Object { $_.Value }) -join ',') 'detail sheet rules'
        Assert-Equal $T.Faint $rules[4].FontColor 'OK is faint'
        Assert-Equal $T.MapOk (Get-XRayMapStatusColor 'OK' $T) 'map OK ring'
        Assert-Equal $T.Faint (Get-XRayMapStatusColor 'Pending' $T) 'map pending ring'
        Assert-Equal $T.StatusFill['Fault'] (Get-XRayMapStatusColor 'Fault' $T) 'map fault ring'
        Assert-Equal 'Fault' (Get-XRayMapWorseStatus 'Throttle' 'Fault') 'rank from the table'
        Assert-Equal 'Error' (Get-XRayMapWorseStatus 'Pending' 'Error') 'rank from the table (pending is lighter than error)'
        # 一覧シート: 英語・日本語の表記に同じ塗り。ステータス列は太字の状態の表記と見出しが切れない幅
        $in = Join-Path $outDir 'status_words.txt'
        $out = Join-Path $outDir 'status_words.xlsx'
        [IO.File]::WriteAllText($in, (@(
            "Trace ID`tTrace status`tResponse time",
            "1-67571503-00112233445566778899aa01`tスロットリング`t12 ms",
            "1-67571503-00112233445566778899aa02`t障害`t13 ms",
            "1-67571503-00112233445566778899aa03`tThrottled`t14 ms",
            "1-67571503-00112233445566778899aa04`t部分的`t15 ms"
        ) -join "`r`n"), (New-Object Text.UTF8Encoding($false)))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $in -OutputPath $out -NoOpen *>&1 | Out-Null
        $e = Read-XlsxEntries $out
        $st = [xml]$e['xl/styles.xml']
        $dxfFill = @{}
        $di = 0
        foreach ($dx in @($st.styleSheet.dxfs.dxf)) {
            $rgb = $null
            if ($null -ne $dx.fill) { $rgb = [string]$dx.fill.patternFill.bgColor.rgb }
            $dxfFill[$di] = $rgb; $di++
        }
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        $cf = @($sh.cfs | Where-Object { $_.sqref -like 'C2:C*' })[0]
        $byWord = @{}
        foreach ($ru in $cf.rules) { $byWord[$ru.formula.Trim('"')] = $dxfFill[$ru.dxfId] }
        Assert-Equal ('FF' + (ConvertTo-XlsxRgbHex $T.StatusFill['Throttle'])) $byWord['スロットリング'] 'スロットリング fill'
        Assert-Equal ('FF' + (ConvertTo-XlsxRgbHex $T.StatusFill['Throttle'])) $byWord['Throttled'] 'Throttled fill'
        Assert-Equal ('FF' + (ConvertTo-XlsxRgbHex $T.StatusFill['Fault'])) $byWord['障害'] '障害 fill'
        Assert-Equal ('FF' + (ConvertTo-XlsxRgbHex $T.StatusFill['Pending'])) $byWord['部分的'] '部分的 fill'
        Assert-Equal 12 $cf.rules.Count 'every status word with a fill (4 states x their spellings)'
        foreach ($word in @('スロットリング', 'Throttled', '部分的', 'ステータス')) {
            Assert-True ($sh.colWidths[3] -ge (Get-XRayTextWidth $word -Bold) + 3 - 0.01) ('status column fits ' + $word)
        }
        Assert-True ($sh.colWidths[3] -ge (Get-XRayHeaderWidth 'ステータス')) 'header with the filter button'
    }
    It 'Write-XlsxRows: 数値だけの列は数値のまま、混在列は文字列にする' {
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'Sheet1'
        $rows = [System.Collections.Generic.List[object]]::new()
        $rows.Add(@('No', '値')); $rows.Add(@(1, 'a')); $rows.Add(@(2, 3.5))
        [void](Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1)
        $path = Join-Path $outDir 'write-rows.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        $c21 = Get-XlsxCell $sh 2 1; $c32 = Get-XlsxCell $sh 3 2; $c11 = Get-XlsxCell $sh 1 1
        Assert-True ($c21.v -is [double]) 'numeric column stays numeric'
        Assert-Equal 'General' $c21.nf 'numeric format'
        Assert-Equal '3.5' $c32.v 'mixed column as text'
        Assert-Equal '@' $c11.nf 'header text'
    }
    It 'Write-XlsxRows: 先頭 ''・数式風文字列・_x000D_・制御文字を保ち、数式列ではリンク数式と文字列を書き分ける' {
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'Sheet1'
        $rows = [System.Collections.Generic.List[object]]::new()
        $rows.Add(@('値', 'リンク'))
        $rows.Add(@("'quoted", (New-XRayLinkFormula 'https://example.com/?q="a"' 'id "1"')))
        $rows.Add(@('=1+1', '2025-12-09'))
        $rows.Add(@("''two", "'apos"))
        $rows.Add(@("lit_x000D_end`0`b", 'plain'))
        [void](Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1))
        $path = Join-Path $outDir 'write-rows-formula.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        Assert-Equal "'quoted" (Get-XlsxCell $sh 2 1).v 'leading apostrophe kept'
        Assert-Equal '=1+1' (Get-XlsxCell $sh 3 1).v 'formula-like text stays text'
        Assert-True (-not (Get-XlsxCell $sh 3 1).isFormula) 'not a formula'
        Assert-Equal '@' (Get-XlsxCell $sh 3 1).nf 'text column'
        Assert-Equal "''two" (Get-XlsxCell $sh 4 1).v 'two apostrophes kept'
        $c22 = Get-XlsxCell $sh 2 2
        Assert-Equal '=HYPERLINK("https://example.com/?q=""a""","id ""1""")' $c22.v 'link formula with escaped quotes'
        Assert-True $c22.isFormula 'link is formula'
        Assert-Equal 'id "1"' $c22.display 'cached display text'
        Assert-Equal 'General' $c22.nf 'formula column is General'
        Assert-Equal '2025-12-09' (Get-XlsxCell $sh 3 2).v 'plain text in a formula column stays text'
        Assert-True (-not (Get-XlsxCell $sh 3 2).isFormula) 'plain text in formula column is not formula'
        Assert-Equal "'apos" (Get-XlsxCell $sh 4 2).v 'apostrophe kept in a formula column'
        Assert-Equal '@' (Get-XlsxCell $sh 1 2).nf 'header stays text'
        # sharedStrings の _xHHHH_ エスケープと XML 1.0 不正制御文字の除去
        $ssXml = (Read-XlsxEntries $path)['xl/sharedStrings.xml']
        Assert-True ($ssXml.Contains('lit_x005F_x000D_end')) 'escaped _xHHHH_ in sharedStrings'
        Assert-Equal $null (New-XRayLinkFormula ('https://example.com/' + ('x' * 300)) 'long') 'link longer than 255 characters'
    }
    It '離れた行集合への罫線設定と A1 番地変換が正しく動作する' {
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'Sheet1'
        $rowList = [System.Collections.Generic.List[int]]::new()
        for ($i = 0; $i -lt 20; $i++) { $rowList.Add(10 + $i * 2) }
        Set-XlsxBorder -Sheet $ws -Rows $rowList.ToArray() -C1 1 -C2 5 -EdgeMask 4 -Style 'thin' -Color 0
        $path = Join-Path $outDir 'disjoint-border.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        $cFirst = Get-XlsxCell $sh 10 1
        $cLast = Get-XlsxCell $sh 48 5
        $cBetween = Get-XlsxCell $sh 11 1
        Assert-True ($null -ne $cFirst -and $null -ne $cFirst.bd -and $null -ne $cFirst.bd[1]) 'first row top border'
        Assert-True ($null -ne $cLast -and $null -ne $cLast.bd -and $null -ne $cLast.bd[1]) 'last row top border'
        Assert-True ($null -eq $cBetween) 'rows between untouched'
        Assert-Equal 'HG100000' (Get-XRayAddress 100000 215) 'A1 address'
        Assert-Equal 'XFD1048576' (Get-XRayAddress 1048576 16384) 'last cell'
    }
    It 'Index の外部入力は = や HYPERLINK で始まっても文字列として書く' {
        $models = [System.Collections.Generic.List[object]]::new()
        foreach ($id in @('=1+1', '=HYPERLINK("https://example.com","text")')) {
            $m = Get-Model '{"id":"root","start_time":1,"end_time":1}'
            $m.TraceId = $id
            $models.Add([pscustomobject]@{ SheetBase = 'literal'; Model = $m })
        }
        $path = Join-Path $outDir 'literal.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Region 'ap-northeast-1' -Buckets 10)
        $idx = (Read-XlsxWorkbook $path).sheets[0]
        foreach ($row in 6, 7) {
            $idCell = Get-XlsxCell $idx $row 3
            Assert-Equal $models[$row-6].Model.TraceId $idCell.v 'literal preserved'
            Assert-True (-not $idCell.isFormula) 'untrusted input'
            Assert-True (Get-XlsxCell $idx $row 2).isFormula 'generated sheet link'
            Assert-Equal 0 (Get-XlsxCell $idx $row 5).v 'measured zero'
        }
    }
    It 'トレース詳細シートの上部にトレースマップを描き、行は固定せず左 2 列だけを固定する' {
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'map'; Model = $syn })
        $path = Join-Path $outDir 'tracemap.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40 -Region 'ap-northeast-1')
        $data = Read-XlsxWorkbook $path
        $sh = $data.sheets[1]
        $titleRow = @($sh.cells | Where-Object { $_.c -eq 1 -and $_.v -eq 'トレースマップ' })[0].r
        Assert-Equal 5 $titleRow 'trace map title right under the navigation'
        $summaryRow = @($sh.cells | Where-Object { $_.c -eq 1 -and $_.v -eq 'サマリ' })[0].r
        Assert-Equal 0 $sh.splitRow 'all rows scroll'
        Assert-Equal 5 $data.sheets[0].splitRow 'Index header still frozen'
        Assert-Equal 2 $sh.splitCol 'name columns stay frozen'
        Assert-True $sh.freeze 'frozen panes'
        $canvas = (Get-XRayTheme).MapCanvas
        foreach ($cc in 1, 2, 3, 20) { Assert-Equal $canvas (Get-XlsxCell $sh ($titleRow + 1) $cc).fill ('map canvas fill in column {0}' -f $cc) }
        $mapNote = [string](Get-XlsxCell $sh $titleRow $script:ColTimeline).v
        Assert-True ($mapNote -notlike '*固定*') ('obsolete freeze note: ' + $mapNote)
        Assert-True ($mapNote -like '*図の数字は概数 (10 ms 以上は整数ミリ秒、1 秒以上は秒)*正確な値はタイムライン*') 'approximate numbers'
        $fs = [IO.File]::OpenRead($path)
        try {
            $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Read)
            $read = { param($n) $en = $zip.GetEntry($n); if ($null -eq $en) { return $null }; $sr = [IO.StreamReader]::new($en.Open()); try { $sr.ReadToEnd() } finally { $sr.Dispose() } }
            Assert-True ($null -eq $zip.GetEntry('xl/worksheets/_rels/sheet1.xml.rels')) 'Index has no drawing'
            $rels = [xml](& $read 'xl/worksheets/_rels/sheet2.xml.rels')
            Assert-Equal '../drawings/drawing1.xml' $rels.Relationships.Relationship.Target 'drawing relationship'
            $ws = & $read 'xl/worksheets/sheet2.xml'
            Assert-True ($ws.IndexOf('<drawing r:id="rId1"/>') -gt $ws.IndexOf('<pageMargins')) 'drawing after pageMargins (schema order)'
            $ct = & $read '[Content_Types].xml'
            Assert-True ($ct.Contains('/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"')) 'drawing content type'
            $dr = [xml](& $read 'xl/drawings/drawing1.xml')
            $ns = [System.Xml.XmlNamespaceManager]::new($dr.NameTable)
            $ns.AddNamespace('xdr', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing')
            $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
            # 時間の表・図の見方・図はそれぞれ 1 つのグループ。左上の 1 セルにだけ固定し (列幅に引きずられて伸び縮みしない)、前の 2 つは固定列の中、図は C 列から右
            $anchors = @($dr.wsDr.ChildNodes)
            Assert-Equal 'Trace map time,Trace map legend,Trace map' (@($anchors | ForEach-Object { $_.grpSp.nvGrpSpPr.cNvPr.name }) -join ',') 'three groups'
            Assert-Equal 0 @($dr.SelectNodes('//xdr:twoCellAnchor', $ns)).Count 'no shape stretched between two cells'
            $mapAnc = $anchors[2]
            $wsModel = [pscustomobject]@{ Workbook = $null; ColWidths = [System.Collections.Generic.Dictionary[int, double]]::new() }
            foreach ($cc in 1, 2) { $wsModel.ColWidths[$cc] = $sh.colWidths[$cc] }
            $boxes = @(foreach ($anc in $anchors) {
                    Assert-Equal 'oneCellAnchor' $anc.LocalName 'anchored at one cell'
                    Assert-Equal 1 @($anc.SelectNodes('xdr:grpSp', $ns)).Count 'one group per anchor'
                    # 位置 (シートの左端・図の先頭行の上端からのピクセル)。行の高さは 15 pt = 20 px
                    $left = (Get-XlsxColumnLeft $wsModel ([int]$anc.from.col + 1)) + [long]$anc.from.colOff / 9525.0
                    $top = ([int]$anc.from.row - $titleRow) * 20.0 + [long]$anc.from.rowOff / 9525.0
                    , @($left, $top, ($left + [long]$anc.ext.cx / 9525.0), ($top + [long]$anc.ext.cy / 9525.0))
                })
            Assert-Equal $titleRow ([int]$mapAnc.from.row) 'map starts on the first map row (0-based row = title row)'
            Assert-Equal 2 ([int]$mapAnc.from.col) 'map right of the frozen name columns (column C)'
            foreach ($bx in $boxes[0], $boxes[1]) { Assert-True ($bx[2] -le (Get-XlsxColumnLeft $wsModel 3)) ('time table and legend ({0:N0} px) fit in columns A-B' -f $bx[2]) }
            Assert-True ($boxes[0][3] -le $boxes[1][1] -or $boxes[0][2] -le $boxes[1][0]) 'time table and legend do not overlap'
            # 図も表もサマリの前の空白行より上に収まる
            foreach ($bx in $boxes) { Assert-True ($bx[3] -le ($summaryRow - 2 - $titleRow) * 20.0) 'group fits above the summary' }
            $grp = $mapAnc.SelectSingleNode('xdr:grpSp', $ns)
            Assert-Equal 'Trace map' $grp.nvGrpSpPr.cNvPr.name 'map group name'
            $xfrm = $grp.grpSpPr.xfrm
            Assert-Equal $xfrm.off.x $xfrm.chOff.x 'child coordinates are not shifted'
            Assert-Equal $xfrm.ext.cx $xfrm.chExt.cx 'child coordinates are not scaled'
            $circles = @($grp.SelectNodes('xdr:sp[xdr:spPr/a:prstGeom/@prst="ellipse"]', $ns))
            Assert-Equal 4 $circles.Count 'one circle per node that is not a database (client + 2 services + SQS): all OK, so each ring is one ellipse'
            Assert-Equal 2 @($grp.SelectNodes('xdr:sp[starts-with(xdr:nvSpPr/xdr:cNvPr/@name, "Node ") and xdr:spPr/a:custGeom and xdr:spPr/a:solidFill]', $ns)).Count 'one cylinder per database'
            $arrows = @($grp.SelectNodes('xdr:sp[starts-with(xdr:nvSpPr/xdr:cNvPr/@name, "Edge ") and xdr:spPr/a:custGeom]', $ns))
            Assert-Equal 5 $arrows.Count 'one line per edge'
            foreach ($ar in $arrows) {
                Assert-Equal 'triangle' $ar.spPr.ln.tailEnd.type 'arrow head'
                Assert-Equal 'none' $ar.spPr.custGeom.pathLst.path.fill 'open path'
                Assert-Equal $ar.spPr.xfrm.ext.cx $ar.spPr.custGeom.pathLst.path.w 'path coordinates = shape size'
            }
            $descr = @($dr.SelectNodes('//xdr:cNvPr', $ns) | ForEach-Object { $_.descr })
            Assert-True (@($descr | Where-Object { $_ -like 'inventory-service (AWS::ECS::Container)*' }).Count -ge 1) 'full name kept as alt text'
            Assert-True (@($descr | Where-Object { $_ -like 'orderdb@orders-proxy.proxy-cxxxxxxxxxxx.ap-northeast-1.rds.amazonaws.com (Database::SQL)*4 回*' }).Count -ge 1) 'long DB name kept in full as alt text'
            $texts = @($dr.SelectNodes('//a:t', $ns) | ForEach-Object { $_.InnerText })
            Assert-True ($texts -contains '呼び出し側 194 ms') ('edge label: ' + ($texts -join ' | '))
            Assert-True ($texts -notcontains '1 回 · 16 ms') 'no label repeating the value of the callee circle (SQS)'
            Assert-True ($texts -contains 'フロント → DB' -and $texts -contains '4 回 · 計 44 ms (平均 11 ms)') 'DB call with its caller'
            Assert-True ($texts -contains '420ms') 'node latency'
            Assert-True ($texts -contains 'ノード 5 / 呼び出し 8 回') 'legend counts'
            $okColor = ConvertTo-XlsxRgbHex (Get-XRayTheme).MapOk
            $svcRing = @($circles | Where-Object { $_.nvSpPr.cNvPr.descr -like 'order-service*' })[0]
            Assert-Equal $okColor $svcRing.spPr.ln.solidFill.srgbClr.val 'OK ring is green'
        } finally { $fs.Dispose() }
    }
    It 'トレースマップの円の枠は状態の内訳 (OK・Throttle など) の割合で塗り分ける' {
        # SQS を 3 回、DynamoDB を 4 回呼び、それぞれ 1 回がスロットリング
        $subs = @(
            @{ id = 's1'; name = 'SQS'; namespace = 'aws'; start_time = 1000.1; end_time = 1000.15; aws = @{ operation = 'SendMessage' } },
            @{ id = 's2'; name = 'SQS'; namespace = 'aws'; start_time = 1000.2; end_time = 1000.25; throttle = $true; error = $true; aws = @{ operation = 'SendMessage' } },
            @{ id = 's3'; name = 'SQS'; namespace = 'aws'; start_time = 1000.3; end_time = 1000.35; aws = @{ operation = 'SendMessage' } }
        )
        foreach ($k in 1..4) { $subs += @{ id = "d$k"; name = 'DynamoDB'; namespace = 'aws'; start_time = 1000.4 + $k * 0.05; end_time = 1000.42 + $k * 0.05; throttle = ($k -eq 4); error = ($k -eq 4); aws = @{ operation = 'GetItem'; table_name = 'T' } } }
        $m = Get-Model (New-Doc $subs)
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'donut'; Model = $m })
        $path = Join-Path $outDir 'tracemap-donut.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20 -Region 'ap-northeast-1')
        $dr = [xml]((Read-XlsxEntries $path)['xl/drawings/drawing1.xml'])
        $ns = [System.Xml.XmlNamespaceManager]::new($dr.NameTable)
        $ns.AddNamespace('xdr', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing')
        $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $arcs = @($dr.SelectNodes('//xdr:sp[xdr:spPr/a:prstGeom/@prst="blockArc"]', $ns))
        Assert-Equal 2 $arcs.Count 'OK segment + Throttle segment'
        $theme = Get-XRayTheme
        $adj = { param($sp, $n) [long](@($sp.spPr.prstGeom.avLst.gd | Where-Object { $_.name -eq $n })[0].fmla -replace '^val ', '') }
        # 12 時 (270 度) から時計回り: OK 2/3 (270 → 150 度)、Throttle 1/3 (150 → 270 度)
        Assert-Equal (ConvertTo-XlsxRgbHex $theme.MapOk) $arcs[0].spPr.solidFill.srgbClr.val 'first segment OK'
        Assert-Equal 16200000 (& $adj $arcs[0] 'adj1') 'OK starts at 12 o''clock'
        Assert-Equal 9000000 (& $adj $arcs[0] 'adj2') 'OK covers two thirds'
        Assert-Equal (ConvertTo-XlsxRgbHex $theme.StatusFill['Throttle']) $arcs[1].spPr.solidFill.srgbClr.val 'second segment Throttle'
        Assert-Equal 9000000 (& $adj $arcs[1] 'adj1') 'Throttle starts where OK ends'
        Assert-Equal 16200000 (& $adj $arcs[1] 'adj2') 'Throttle ends at 12 o''clock'
        Assert-True ((& $adj $arcs[0] 'adj3') -gt 0) 'ring thickness'
        $texts = @($dr.SelectNodes('//a:t', $ns) | ForEach-Object { $_.InnerText })
        Assert-True ($texts -contains 'Throttle 1 / 3') ('status breakdown under the name: ' + ($texts -join ' | '))
        # DB の円柱も同じ割合で輪郭を塗り分ける: OK 3/4 と Throttle 1/4 (長さの比)。数字の枠にも内訳を書く
        $outline = @($dr.SelectNodes('//xdr:sp[contains(xdr:nvSpPr/xdr:cNvPr/@descr, " / 4") and xdr:spPr/a:custGeom]', $ns) | Where-Object { $_.nvSpPr.cNvPr.name -match '^Node \d+ (OK|Throttle)$' })
        Assert-Equal 2 $outline.Count 'cylinder outline in two pieces'
        Assert-Equal (ConvertTo-XlsxRgbHex $theme.StatusFill['Throttle']) $outline[1].spPr.ln.solidFill.srgbClr.val 'throttled piece'
        $length = {
            param($sp)
            $at = $null; $sum = 0.0
            foreach ($pt in $sp.SelectNodes('.//a:pt', $ns)) { $q = @([double]$pt.x, [double]$pt.y); if ($null -ne $at) { $sum += [math]::Sqrt([math]::Pow($q[0] - $at[0], 2) + [math]::Pow($q[1] - $at[1], 2)) }; $at = $q }
            return $sum
        }
        $okLen = & $length $outline[0]; $badLen = & $length $outline[1]
        Assert-True ([math]::Abs($okLen / ($okLen + $badLen) - 0.75) -lt 0.01) ('share of the OK piece {0:N3}' -f ($okLen / ($okLen + $badLen)))
        Assert-True (@($texts | Where-Object { $_ -like '*Throttle 1' }).Count -ge 1) 'breakdown on the DB call'
    }
    It '高さが 400 px を超える図でもすべての呼び出し先を出力し、サマリとタイムラインを図の下に置く' {
        $subs = @(1..24 | ForEach-Object {
            @{ id = "s$_"; name = "api-$_"; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2 }
        })
        $models = @([pscustomobject]@{ SheetBase = 'tall'; Model = Get-Model (New-Doc $subs) })
        $path = Join-Path $outDir 'tracemap-tall.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20 -NoIndex)
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        Assert-Equal 0 $sh.splitRow 'no frozen rows'
        Assert-Equal 2 $sh.splitCol 'name columns stay frozen'
        $dr = [xml]((Read-XlsxEntries $path)['xl/drawings/drawing1.xml'])
        $anc = @($dr.wsDr.oneCellAnchor | Where-Object { $_.grpSp.nvGrpSpPr.cNvPr.name -eq 'Trace map' })[0]
        $height = [long]$anc.ext.cy / 9525.0
        Assert-True ($height -gt 400) 'map grows with the number of callees'
        $names = @($anc.grpSp.sp | Where-Object { $_.nvSpPr.cNvPr.name -like 'Label *' } | ForEach-Object { @($_.txBody.p)[0].InnerText })
        Assert-Equal 26 $names.Count 'label per node including client and service'
        foreach ($sub in $subs) { Assert-True ($names -contains $sub.name) ('visible label ' + $sub.name) }
        Assert-Equal 25 @($anc.grpSp.sp | Where-Object { $_.spPr.ln.tailEnd.type -eq 'triangle' }).Count 'arrow per call'
        Assert-Equal 1 @($anc.grpSp.sp | Where-Object { $_.nvSpPr.cNvPr.name -like 'Branch *' }).Count 'branch drawn once'
        $summary = @($sh.cells | Where-Object { $_.c -eq 1 -and $_.v -eq 'サマリ' })[0].r
        Assert-True (($summary - 2 - [int]$anc.from.row) * 20.0 -ge $height) 'summary below the drawing'
        $timeline = @($sh.cells | Where-Object { $_.v -eq 'セグメント タイムライン' })[0].r
        Assert-True ($timeline -gt $summary) 'timeline below the summary'
        $link = @(Get-SheetLinks $sh | Where-Object { $_.text -eq 'タイムライン' })[0]
        Assert-Equal ("'tall'!A{0}" -f $timeline) $link.sub 'navigation jumps past the tall map'
    }
    It 'OpenXML の図形: グループ・自由曲線 (矢じり付き)・円弧の帯の調整値・塗りの透明度・1 行に複数の色の文字を書き出す' {
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'shapes'
        $g = Add-XlsxShapeGroup -Sheet $ws -Col 3 -Row 2 -OffsetX 4 -OffsetY 1 -Width 300 -Height 120 -Name 'G' -Description 'group'
        $cmds = [System.Collections.Generic.List[object]]::new()
        $cmds.Add(@('M', 10, 20)); $cmds.Add(@('L', 40, 20)); $cmds.Add(@('C', 80, 20, 80, 90, 120, 90))
        Add-XlsxPath -Sheet $g -Commands $cmds -LineColor (ConvertTo-ExcelColor 140 140 140) -LineWidth 1.25 -Name 'P'
        Add-XlsxShape -Sheet $g -X 150 -Y 10 -Width 40 -Height 40 -Geometry 'blockArc' -FillColor 0x0000FF -Adjust @{ adj3 = 10000; adj2 = 0; adj1 = 16200000 } -Name 'Arc'
        Add-XlsxShape -Sheet $g -X 200 -Y 10 -Width 60 -Height 14 -FillColor 0xFFFFFF -FillAlpha 0.8 -Paragraphs @(@{ Runs = @(@{ Text = 'a'; Size = 7; Color = 0x000000 }, @{ Text = 'b'; Size = 7; Bold = $true; Color = 0x0000FF }) }) -Name 'Label'
        Assert-True ($(try { Add-XlsxPath -Sheet $g -Commands @(,@('L', 1, 2)); $false } catch { $true })) 'a line must start with M'
        Assert-True ($(try { Add-XlsxShapeGroup -Sheet $g -Width 1 -Height 1; $false } catch { $true })) 'no nested groups'
        $path = Join-Path $outDir 'shapes.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $dr = [xml]((Read-XlsxEntries $path)['xl/drawings/drawing1.xml'])
        $ns = [System.Xml.XmlNamespaceManager]::new($dr.NameTable)
        $ns.AddNamespace('xdr', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing')
        $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $anc = $dr.wsDr.oneCellAnchor
        Assert-Equal '2' $anc.from.col 'anchored at column C'
        Assert-Equal '1' $anc.from.row 'anchored at row 2'
        Assert-Equal ([string](4 * 9525)) $anc.from.colOff 'column offset'
        Assert-Equal ([string](300 * 9525)) $anc.ext.cx 'group width'
        $path0 = $dr.SelectSingleNode('//a:path', $ns)
        Assert-Equal 'moveTo,lnTo,cubicBezTo' (@($path0.ChildNodes | ForEach-Object { $_.LocalName }) -join ',') 'path commands'
        $sp = $dr.SelectSingleNode('//xdr:sp[xdr:nvSpPr/xdr:cNvPr/@name="P"]', $ns)
        Assert-Equal $sp.spPr.xfrm.ext.cx $path0.w 'path width = shape width'
        Assert-Equal 'triangle' $sp.spPr.ln.tailEnd.type 'arrow head at the end'
        # 開始点 (10, 20) は線の外接矩形の左上 (線の太さの分の余白) からの位置
        $pad = [math]::Max(2.0, 1.25 * 96.0 / 72.0)
        Assert-Equal ([string][long][math]::Round($pad * 9525)) $path0.moveTo.pt.x 'start x relative to the bounds'
        $arc = $dr.SelectSingleNode('//xdr:sp[xdr:nvSpPr/xdr:cNvPr/@name="Arc"]', $ns)
        Assert-Equal 'adj1,adj2,adj3' (@($arc.spPr.prstGeom.avLst.gd | ForEach-Object { $_.name }) -join ',') 'adjust values in a fixed order'
        Assert-Equal 'val 16200000' @($arc.spPr.prstGeom.avLst.gd)[0].fmla 'start angle'
        $lbl = $dr.SelectSingleNode('//xdr:sp[xdr:nvSpPr/xdr:cNvPr/@name="Label"]', $ns)
        Assert-Equal '80000' $lbl.spPr.solidFill.srgbClr.alpha.val 'fill opacity'
        $runs = @($lbl.txBody.p.r)
        Assert-Equal 2 $runs.Count 'two runs in one paragraph'
        Assert-Equal '1' $runs[1].rPr.b 'second run bold'
        Assert-Equal 'FF0000' $runs[1].rPr.solidFill.srgbClr.val 'second run color'
    }
    It '図・サマリの色: フロントは青、バックは赤紫、クライアントから直接は青緑の破線。入口は DB 呼び出しではなくサービスにする' {
        # 直接の DB 呼び出しがフロントより先に始まる形にしても、入口セグメントは front-container
        $early = $fbJson.Replace('1765281200.02,', '1765281199.99,')
        Assert-True ($early -ne $fbJson) 'the sample contains the direct call start time'
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'fb'; Model = (Get-Model $early) })
        $path = Join-Path $outDir 'front-back.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20 -Region 'ap-northeast-1')
        $T = Get-XRayTheme
        $dr = [xml]((Read-XlsxEntries $path)['xl/drawings/drawing1.xml'])
        $ns = [System.Xml.XmlNamespaceManager]::new($dr.NameTable)
        $ns.AddNamespace('xdr', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing')
        $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $edges = @($dr.SelectNodes('//xdr:sp[starts-with(xdr:nvSpPr/xdr:cNvPr/@name, "Edge ")]', $ns))
        foreach ($c in @(@('front-container → orderdb@*', 'Front', $false), @('back-container → orderdb@*', 'Back', $false), @('Client → orderdb@*', 'Client', $true))) {
            $sp = @($edges | Where-Object { $_.nvSpPr.cNvPr.descr -like $c[0] })
            Assert-Equal 1 $sp.Count ('arrow ' + $c[0])
            Assert-Equal (ConvertTo-XlsxRgbHex $T.RoleFill[$c[1]]) $sp[0].spPr.ln.solidFill.srgbClr.val ('color of ' + $c[0])
            Assert-Equal $c[2] ($null -ne $sp[0].spPr.ln.prstDash) ('dashed only for the client: ' + $c[0])
        }
        $gray = @($edges | Where-Object { $_.nvSpPr.cNvPr.descr -like 'front-container → back-container*' })[0]
        Assert-Equal (ConvertTo-XlsxRgbHex $T.MapEdge) $gray.spPr.ln.solidFill.srgbClr.val 'other calls stay gray'
        $boxes = @($dr.SelectNodes('//xdr:sp[xdr:nvSpPr/xdr:cNvPr/@name="DB call"]', $ns) | ForEach-Object { '{0}|{1}|{2}' -f $_.spPr.ln.solidFill.srgbClr.val, @($_.txBody.p)[0].InnerText, @($_.txBody.p)[1].InnerText })
        foreach ($c in @(@('Front', 'フロント → DB', '3 回 · 計 60 ms (平均 20 ms)'), @('Back', 'バック → DB', '3 回 · 計 420 ms (平均 140 ms)'), @('Client', 'クライアント → DB (直接)', '1 回 · 56 ms'))) {
            $want = '{0}|{1}|{2}' -f (ConvertTo-XlsxRgbHex $T.RoleFill[$c[0]]), $c[1], $c[2]
            Assert-True ($boxes -ccontains $want) ('call box ' + $want + ' in ' + ($boxes -join ' // '))
        }
        $tags = @($dr.SelectNodes('//xdr:sp[starts-with(xdr:nvSpPr/xdr:cNvPr/@name, "Role ")]', $ns) | ForEach-Object { $_.spPr.solidFill.srgbClr.val + '=' + $_.txBody.InnerText } | Sort-Object)
        Assert-Equal (@(@('Front', 'Back', 'Client') | ForEach-Object { (ConvertTo-XlsxRgbHex $T.RoleFill[$_]) + '=' + $script:XRayRoleByKey[$_].Label } | Sort-Object) -join ',') ($tags -join ',') 'role tags'
        # 3 色は互いに、状態の色 (枠) とも、灰色の線とも違う
        $all = @(foreach ($rk in 'Front', 'Back', 'Client', 'Other') { $T.RoleFill[$rk] }) + @($T.StatusFill.Values) + @($T.MapOk, $T.MapEdge)
        Assert-Equal $all.Count @($all | Sort-Object -Unique).Count 'all colors differ'
        # サマリ: DB クエリを呼び出し元ごとに分け、図と同じ色で書く
        $sh = (Read-XlsxWorkbook $path).sheets[1]
        $row = { param([string]$Label) @($sh.cells | Where-Object { $_.c -eq 2 -and $_.v -eq $Label })[0] }
        Assert-True ((Get-XlsxCell $sh (& $row 'DB クエリ').r 3).v -like '7 件 *') 'all queries'
        foreach ($c in @(@('　うち フロントコンテナから', 'Front', '3 件   所要合計 60.0 ms   最大所要 28.0 ms'), @('　うち バックコンテナから', 'Back', '3 件   所要合計 420.0 ms   最大所要 310.0 ms'), @('　うち クライアントから直接', 'Client', '1 件   *'))) {
            $cell = & $row $c[0]
            Assert-True ($null -ne $cell) ('summary row ' + $c[0])
            Assert-Equal $T.RoleFill[$c[1]] $cell.fc ('color of ' + $c[0])
            Assert-True ((Get-XlsxCell $sh $cell.r 3).v -like $c[2]) ('value of ' + $c[0] + ': ' + (Get-XlsxCell $sh $cell.r 3).v)
        }
        Assert-Equal 'front-container, back-container' (Get-XlsxCell $sh (& $row '経由したサービス (セグメント名)').r 3).v 'the database is not listed as a service'
        Assert-True ((Get-XlsxCell $sh (& $row '入口セグメント').r 3).v -like 'front-container*POST https://www.example.com/orders*') 'the entry is the service, not the earlier DB call'
        # タイムライン: サービスと DB 関連の行の名前も、図と同じ呼び出し元の色
        $tlTitle = @($sh.cells | Where-Object { $_.c -eq 1 -and $_.v -eq 'セグメント タイムライン' })[0].r
        $nameColor = @{}
        foreach ($cell in @($sh.cells | Where-Object { $_.c -eq 2 -and $_.r -gt $tlTitle + 2 })) {
            $rowNo = (Get-XlsxCell $sh $cell.r 1); if ($null -eq $rowNo -or $rowNo.v -isnot [double]) { break }
            $node = $models[0].Model.Nodes[[int]$rowNo.v - 1]
            $nameColor[$node.Id] = $cell.fc
        }
        foreach ($c in @(@('c000000000000001', 'Front'), @('c000000000000011', 'Front'), @('c000000000000012', 'Front'), @('d000000000000001', 'Back'), @('d000000000000011', 'Back'), @('d000000000000013', 'Back'), @('e000000000000001', 'Client'))) {
            Assert-Equal $T.RoleFill[$c[1]] $nameColor[$c[0]] ('timeline name color of ' + $c[0])
        }
        foreach ($id in 'c000000000000010', 'c000000000000014', 'd000000000000015') { Assert-Equal -1 $nameColor[$id] ('other rows keep the normal color: ' + $id) }
        # 図を描かないときもサマリの内訳は同じ
        $path2 = Join-Path $outDir 'front-back-nomap.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path2 -Buckets 20 -NoTraceMap -RoleNames @{ Front = @('back-*'); Back = @('front-*'); Client = @() })
        $vals = @((Read-XlsxWorkbook $path2).sheets[1].cells | Where-Object { $_.c -eq 2 -or $_.c -eq 3 } | ForEach-Object { [string]$_.v })
        $at = [array]::IndexOf($vals, '　うち フロントコンテナから')
        Assert-True ($at -ge 0 -and $vals[$at + 1] -like '3 件   所要合計 420.0 ms*') 'the setting swaps the roles'
    }
    It 'OpenXML の図形: 塗りつぶした閉じた形 (円柱・時間の帯) は輪郭線の有無にかかわらず書け、1 つの図形に閉じた形を並べられる' {
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'fill'
        $g = Add-XlsxShapeGroup -Sheet $ws -Width 100 -Height 40 -Name 'G'
        $cmds = [System.Collections.Generic.List[object]]::new()
        foreach ($x in 0, 30) { $cmds.Add(@('M', $x, 5)); $cmds.Add(@('L', ($x + 20), 5)); $cmds.Add(@('L', ($x + 20), 10)); $cmds.Add(@('L', $x, 10)); $cmds.Add(@('Z')) }
        Add-XlsxPath -Sheet $g -Commands $cmds -FillColor 0x0000FF -LineColor $null -NoArrow -Name 'Bars'
        $path = Join-Path $outDir 'fill-path.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $dr = [xml]((Read-XlsxEntries $path)['xl/drawings/drawing1.xml'])
        $sp = $dr.wsDr.oneCellAnchor.grpSp.sp
        Assert-Equal 'FF0000' $sp.spPr.solidFill.srgbClr.val 'filled'
        Assert-True ($null -ne $sp.spPr.ln.SelectSingleNode('*[local-name()="noFill"]')) 'no outline'
        Assert-Equal 2 @($sp.spPr.custGeom.pathLst.path.ChildNodes | Where-Object { $_.LocalName -eq 'close' }).Count 'two closed shapes'
        Assert-Equal '' ([string]$sp.spPr.custGeom.pathLst.path.fill) 'the path is filled'
        Assert-Equal ([string](50 * 9525)) $sp.spPr.xfrm.ext.cx 'exact size: no margin for a line'
    }
    It 'NoTraceMap ではトレースマップを描かず、左 2 列だけを固定する。C# と PowerShell の出力は図を含めて同じ' {
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'nomap'; Model = $syn })
        $path = Join-Path $outDir 'nomap.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20 -Region 'ap-northeast-1' -NoTraceMap)
        $sh = (Read-XlsxWorkbook $path).sheets[1]
        Assert-Equal 0 $sh.splitRow 'no frozen rows without a map'
        Assert-Equal 2 $sh.splitCol 'name columns stay frozen'
        Assert-Equal 'サマリ' (Get-XlsxCell $sh 5 1).v 'summary at row 5'
        Assert-Equal 0 @($sh.cells | Where-Object { $_.v -eq 'トレースマップ' }).Count 'no map title'
        $e = Read-XlsxEntries $path
        Assert-True (-not ($e.Keys | Where-Object { $_ -like 'xl/drawings/*' })) 'no drawing part'
        $pCs = Join-Path $outDir 'map-cs.xlsx'; $pPs = Join-Path $outDir 'map-ps.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pCs -Buckets 20 -Region 'ap-northeast-1')
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $pPs -Buckets 20 -Region 'ap-northeast-1' -ForcePowerShell)
        $a = Read-XlsxEntries $pCs; $b = Read-XlsxEntries $pPs
        Assert-Equal $a['xl/drawings/drawing1.xml'] $b['xl/drawings/drawing1.xml'] 'same drawing'
    }
    It 'Pending のみのトレースをエラーなく出力でき、ステータス色・タブ色・枠固定・ナビゲーションリンクが正しく設定される' {
        $m = Get-Model '{"Id":"1-pending","Segments":[{"Document":{"id":"p1","name":"pending-svc","start_time":1000.0,"in_progress":true}}]}'
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'pending'; Model = $m })
        $path = Join-Path $outDir 'pending.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40)
        $data = Read-XlsxWorkbook $path
        $idx = $data.sheets[0]
        $detail = $data.sheets[1]
        $theme = Get-XRayTheme
        Assert-Equal $theme.StatusFill['Pending'] $detail.tab 'pending tab color'
        $statusRow = @($detail.cells | Where-Object { $_.c -eq 2 -and $_.v -eq 'ステータス' })[0].r
        $statusCell = Get-XlsxCell $detail $statusRow 3
        Assert-Equal $theme.StatusFill['Pending'] $statusCell.fill 'summary status badge fill'
        Assert-Equal $theme.White $statusCell.fc 'summary status badge font color'
        Assert-True $statusCell.b 'summary status badge bold'
        $e6 = Get-XlsxCell $idx 6 5
        Assert-True ($null -eq $e6 -or $null -eq $e6.v) 'unknown total'
        $durRow = @($detail.cells | Where-Object { $_.c -eq 2 -and $_.v -eq '所要時間 (セグメントから算出)' })[0].r
        Assert-Equal '算出不可' (Get-XlsxCell $detail $durRow 3).v 'duration not zero'
        # 処理中だけのトレース: 状態は Pending。ノード数の行に処理中を数え、0 / 0 / 0 に見せない
        Assert-Equal 'Pending' $statusCell.v 'status'
        $cntRow = @($detail.cells | Where-Object { $_.c -eq 2 -and $_.v -eq 'Fault / Error / Throttle / 処理中 (ノード数)' })[0].r
        Assert-Equal '0 / 0 / 0 / 1' (Get-XlsxCell $detail $cntRow 3).v 'pending node counted'
        $idxCol = @{}
        foreach ($hc in @($idx.cells | Where-Object { $_.r -eq 5 })) { $idxCol[[string]$hc.v] = $hc.c }
        Assert-Equal 1.0 (Get-XlsxCell $idx 6 $idxCol['処理中']).v 'Index pending count'
        Assert-Equal 0.0 (Get-XlsxCell $idx 6 $idxCol['Fault']).v 'Index fault count'
        Assert-Equal 0 @($detail.cells | Where-Object { $_.v -eq '入口セグメントのステータス' }).Count 'same status is not repeated'
        $g6 = Get-XlsxCell $idx 6 7
        Assert-True ($null -eq $g6 -or $null -eq $g6.v) 'missing App self time in Index'
        $timeline = $detail.cells | Where-Object { $_.v -eq 'セグメント タイムライン' } | Select-Object -First 1
        $links = @(Get-SheetLinks $detail)
        $link = $links | Where-Object { $_.sub -eq ("'pending'!A{0}" -f $timeline.r) }
        Assert-Equal 4 $link.r 'timeline navigation at the top'
        Assert-Equal 'タイムライン' $link.text 'link label'
        Assert-Equal 0 $detail.splitRow 'navigation and map scroll with details'
        Assert-Equal 2 $detail.splitCol 'name and number stay visible'
        Assert-True $detail.freeze 'freeze panes enabled'
        Assert-True (-not $detail.gridlines) 'gridlines hidden'
        Assert-Equal 1 @($links | Where-Object { $_.sub -eq "'Index'!A1" }).Count 'back to Index'
        $indexLinks = @(Get-SheetLinks $idx)
        Assert-Equal 1 $indexLinks.Count 'index link to the trace sheet'
        Assert-Equal "'pending'!A1" $indexLinks[0].sub 'index link target'
        Assert-Equal 'pending' $indexLinks[0].text 'index link label'
    }
    It '配下だけが Fault のとき、入口セグメントのステータスを別に示す' {
        $m = Get-Model (New-Doc @(@{ id = 'down'; name = 'pay'; namespace = 'remote'; start_time = 1000.2; end_time = 1000.4; fault = $true; http = @{ response = @{ status = 500 } } }))
        Assert-Equal 'OK' (Get-Node $m 'seg0').Status 'root stays OK'
        Assert-Equal 'Fault' (Get-WorstStatus $m.Nodes) 'worst node'
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'fault-child'
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $path = Join-Path $outDir 'fault-child.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        $label = @($sh.cells | Where-Object { $_.v -eq '入口セグメントのステータス' })
        Assert-Equal 1 $label.Count 'root status row'
        $valCell = Get-XlsxCell $sh $label[0].r 3
        Assert-Equal 'OK' $valCell.v 'root value'
        Assert-Equal (Get-XRayTheme).Faint $valCell.fc 'OK is not painted as a fault'
    }
    It '長い詳細属性キーがあっても自己[ms]列(H列)が極端に広がらず、キーは D〜H を結合して折り返し、値の手前で切れない' {
        $m = Get-Model (New-Doc @(@{ id = 's1'; name = 'svc'; start_time = 1000.1; end_time = 1000.2; metadata = @{ default = @{ ('very_long_metadata_key_' + ('x' * 60)) = 'val'; short_key = 'v2' } } }))
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'longkey'; Model = $m })
        $path = Join-Path $outDir 'longkey.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40)
        $ws = (Read-XlsxWorkbook $path).sheets[1]
        Assert-True ($ws.colWidths[8] -le 18.0) ("H col width {0} > 18" -f $ws.colWidths[8])
        $fullKey = 'metadata.default.very_long_metadata_key_' + ('x' * 60)
        $kc = @($ws.cells | Where-Object { $_.c -eq 4 -and $_.v -eq $fullKey })
        Assert-Equal 1 $kc.Count 'the cell holds the whole key'
        $kr = $kc[0].r
        Assert-True ($ws.merges -contains ('D{0}:H{0}' -f $kr)) ('key merged over D-H: ' + ($ws.merges -join ' '))
        Assert-True $kc[0].wrap 'key wraps inside the merged cell'
        Assert-Equal 'top' $kc[0].va 'top aligned'
        $span = 0.0
        foreach ($cc in 4..8) { $span += $ws.colWidths[$cc] }
        $lines = [math]::Ceiling((Get-XRayTextWidth $fullKey) / ($span - 1.0))
        Assert-True ($lines -ge 2) ('the key needs {0} lines' -f $lines)
        Assert-True ($ws.rowHeights[$kr] -ge $lines * 14.4 - 0.01) ('row height {0} pt for {1} lines' -f $ws.rowHeights[$kr], $lines)
        Assert-Equal 'val' (Get-XlsxCell $ws $kr 9).v 'value starts right after the key columns'
        Assert-Equal 'top' (Get-XlsxCell $ws $kr 9).va 'value aligned with the first line of the key'
        # 1 行に入るキーは結合しない
        $sr = @($ws.cells | Where-Object { $_.c -eq 4 -and $_.v -eq 'metadata.default.short_key' })[0].r
        Assert-True ($ws.merges -notcontains ('D{0}:H{0}' -f $sr)) 'short key not merged'
        Assert-Equal 1 @($ws.merges).Count 'only the long key is merged'
    }
    It '未完了の DB 接続の時間をゼロと表示せず、完了分の所要合計・最大所要を示す' {
        $m = Get-Model (New-Doc @(
            @{ id = 'p'; name = 'Driver.connect'; start_time = 1000.1; in_progress = $true },
            @{ id = 'b'; name = 'DataSource.getConnection'; start_time = 1000.4; in_progress = $true },
            @{ id = 'c'; name = 'Driver.connect'; start_time = 1000.2; end_time = 1000.3 }
        ))
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'partial-db'
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $path = Join-Path $outDir 'partial-db.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $values = @((Read-XlsxWorkbook $path).sheets[0].cells | ForEach-Object { $_.v })
        Assert-True ($values -contains '1 件   所要時間の記録なし') 'missing borrow duration'
        Assert-True ($values -contains '2 件   所要合計 100.0 ms   最大所要 100.0 ms   (時間を集計できたのは 1 件)') 'partial connection durations'
    }
    It 'サマリの ms の文字列と内訳の最大は、タイムライン・Index のセル (3 桁に丸めた値) と同じ表示になる' {
        # エポック秒の差で 151.25 ms が 151.2498... になる。'{0:#,##0.0}' -f では 151.2 だが、セル (151.25) を Excel は 151.3 と表示する
        $m = Get-Model '{"Id":"1-00000000-000000000000000000000000","Duration":0.15125,"Segments":[{"Document":{"id":"a","name":"svc","start_time":1765281035.24,"end_time":1765281035.39125,"subsegments":[{"id":"b","name":"HikariDataSource.getConnection","start_time":1765281035.24,"end_time":1765281035.39125}]}}]}'
        Assert-True ($m.TotalMs -lt 151.25) ('raw total carries epoch noise: {0:R}' -f $m.TotalMs)
        Assert-Equal '151.3' (Format-XRayMsText $m.TotalMs) 'text rounded like the cell'
        Assert-Equal '' (Format-XRayMsText $null) 'missing value'
        Assert-Equal 151.25 (Get-XRayTimelineRow (Get-Node $m 'b') $m 10)[6] 'timeline cell'
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'rounding'
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $path = Join-Path $outDir 'rounding.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        $values = @($sh.cells | ForEach-Object { $_.v })
        Assert-True ($values -contains '151.3 ms') 'summary total'
        Assert-Equal 0 @($values | Where-Object { $_ -is [string] -and $_ -like '*151.2 ms*' }).Count 'no text shown as 151.2'
        Assert-True ($values -contains '1 件   所要合計 151.3 ms   最大所要 151.3 ms   (うち 50 ms 以上かかり、初期接続の記録がないもの: 1 件)') 'borrow summary'
        # 内訳の「最大所要」もタイムラインの所要と同じ値 (丸め前の 151.2498... ではない)
        $borrowRow = @($sh.cells | Where-Object { $_.v -eq (Get-XRayCategoryDef 'DbBorrow').Description })[0].r
        Assert-Equal 151.25 (Get-XlsxCell $sh $borrowRow 8).v 'breakdown max'
    }
    It '集計の平均応答は丸めずに書き込む (偶数丸めで 10.25 を 10.2 にしない・エディションで結果を変えない)' {
        $p = Join-Path $outDir 'avg-midpoint.csv'
        [IO.File]::WriteAllLines($p, @(
            'Trace ID,HTTP method,URL,Response time',
            '1-67571503-00112233445566778899aac1,GET,/avg,10 ms',
            '1-67571503-00112233445566778899aac2,GET,/avg,10.5 ms'
        ))
        $out = Join-Path $outDir 'avg-midpoint.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $p -OutputPath $out -NoOpen | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $avgCell = Get-XlsxCell (Read-XlsxWorkbook $out).sheets[1] 2 6
        Assert-Equal 10.25 ([double]$avgCell.v) 'average kept (Excel shows 10.3, as AVERAGE of the list does)'
        Assert-Equal '#,##0.0_)' $avgCell.nf 'one decimal by the number format'
        # 平均は総和 / 件数 = Excel の AVERAGE (逐次平均では 10,6,34,8 が 14.499999999999998)。総和があふれる値でも平均を出し、キーは崩れない
        $big = '1' + ('0' * 308)
        [IO.File]::WriteAllLines($p, @(
            'Trace ID,HTTP method,URL,Response time [ms]',
            '1-67571503-00112233445566778899aac1,GET,/exact,10', '1-67571503-00112233445566778899aac2,GET,/exact,6',
            '1-67571503-00112233445566778899aac3,GET,/exact,34', '1-67571503-00112233445566778899aac4,GET,/exact,8',
            "1-67571503-00112233445566778899aac7,GET,/huge,$big", "1-67571503-00112233445566778899aac8,GET,/huge,$big"
        ))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $p -OutputPath $out -Force -NoOpen | Out-Null
        $s2 = (Read-XlsxWorkbook $out).sheets[1]
        Assert-Equal 'GET /exact' (Get-XlsxCell $s2 2 1).v 'first key'
        Assert-Equal '14.5' ([string](Get-XlsxCell $s2 2 6).v) 'exact average'
        Assert-Equal 'GET /huge' (Get-XlsxCell $s2 3 1).v 'key of the overflow fallback row'
        $huge = [double](Get-XlsxCell $s2 3 6).v
        Assert-True ($huge -gt 9.9e307 -and $huge -lt 1.1e308) ('overflow fallback average: {0}' -f $huge)
    }
    It 'XRayTool.ps1 Convert をサンプルで最後まで実行できる' {
        $inDir = Join-Root 'samples'
        $out = Join-Path $outDir 'trace.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -InputDir $inDir -OutputPath $out -NoOpen | Out-Null
        Assert-Equal 3 $LASTEXITCODE 'samples contains traces + 2 tracelist txt files'
        $jo = Read-XlsxWorkbook $out
        Assert-Equal 'Index' $jo.sheets[0].name 'index sheet'
        $allVals = @($jo.sheets | ForEach-Object { $_.cells } | ForEach-Object { [string]$_.v })
        Assert-True (($allVals -contains 'DB初期接続')) 'connect label'
        Assert-True (@($allVals | Where-Object { $_ -like '*借り受け中に初期接続が発生*' }).Count -ge 1) 'borrow note'
        # タイムライン表の「名前」見出しが空にならない (NameTitle 未指定で空文字が渡る不具合の回帰)
        $titleCells = @($jo.sheets[1].cells | Where-Object { $_.c -eq 2 -and $_.v -like '名前 (親子関係を*' })
        Assert-True ($titleCells.Count -ge 1) 'timeline name header'
    }
    It '.bat は CRLF 改行 (LF だけだと cmd.exe が行を誤認することがある)' {
        foreach ($bat in @(Get-ChildItem -LiteralPath $root -Filter '*.bat' -File)) {
            $b = [IO.File]::ReadAllBytes($bat.FullName)
            for ($i = 0; $i -lt $b.Length; $i++) {
                if ($b[$i] -eq 10 -and ($i -eq 0 -or $b[$i - 1] -ne 13)) { throw ('{0}: LF without CR at byte {1}' -f $bat.Name, $i) }
            }
            Assert-True ($b.Length -gt 0 -and $b[$b.Length - 1] -eq 10) ('{0} ends with a newline' -f $bat.Name)
            # PowerShell 7 のウィンドウから実行しても Windows PowerShell 5.1 のコマンドを読めるよう、PSModulePath を空にしてから起動する
            $text = [IO.File]::ReadAllText($bat.FullName)
            Assert-True ($text.Contains("`r`nsetlocal`r`n")) ('{0}: setlocal' -f $bat.Name)
            Assert-True ($text.IndexOf('set "PSModulePath="') -ge 0 -and $text.IndexOf('set "PSModulePath="') -lt $text.IndexOf('powershell.exe')) ('{0}: PSModulePath cleared before powershell.exe' -f $bat.Name)
        }
    }
    It '取得直後 (input\json が無い) でも既定の入力フォルダを作って案内し、例外にしない' {
        $tool = Join-Path $outDir 'freshclone'
        New-Item -ItemType Directory -Path $tool | Out-Null
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $log = & (Join-Path (Join-Path $tool 'scripts') 'XRayTool.ps1') Convert -NoOpen *>&1 | Out-String
        Assert-Equal 1 $LASTEXITCODE 'exit code (no JSON yet)'
        Assert-True (Test-Path -LiteralPath (Join-Path (Join-Path $tool 'input') 'json') -PathType Container) 'input\json created'
        Assert-True ($log.Contains('JSON ファイルが見つかりません')) 'guidance shown'
    }
    It 'トレース ID が省略表記 (...cfifcaa6065bc2f6c06c6684) でもトレース一覧を整形できる (見出しあり/なし・日本語見出し)' {
        $ell = [string][char]0x2026
        $cases = @(
            @{ Name = 'abbr_header_en.txt'; Text = "Trace ID`tTrace status`tTimestamp (Age)`tResponse code`tResponse time`tDuration`tHTTP method`tURL address`tClient IP`r`n...cfifcaa6065bc2f6c06c6684`tOK`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_noheader.txt'; Text = "...cfifcaa6065bc2f6c06c6684`tOK`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_header_ja.txt'; Text = "トレース ID`tステータス`tタイムスタンプ (経過時間)`tレスポンスコード`tレスポンスタイム`t所要時間`tHTTP メソッド`tURL`tクライアント IP`r`n${ell}cfifcaa6065bc2f6c06c6684`t正常`t1.5 min (2025-12-09 20:50:35)`t200`t912 ms`t912 ms`tPOST`thttps://example.com/a`t203.0.113.10`r`n" },
            @{ Name = 'abbr_id.csv'; Text = "ID,Status,Response time`r`n...cfifcaa6065bc2f6c06c6684,OK,912 ms`r`n" }
        )
        foreach ($cs in $cases) {
            $in = Join-Path $outDir $cs.Name
            $out = Join-Path $outDir ($cs.Name + '.xlsx')
            [IO.File]::WriteAllText($in, $cs.Text, (New-Object Text.UTF8Encoding($false)))
            & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $in -OutputPath $out -NoOpen *>&1 | Out-Null
            Assert-True (Test-Path -LiteralPath $out) ($cs.Name + ' output created')
            $sh = (Read-XlsxWorkbook $out).sheets[0]
            $id = (Get-XlsxCell $sh 2 2).v
            Assert-True ($id -like '*cfifcaa6065bc2f6c06c6684') ($cs.Name + ' displayed id kept: ' + $id)
            Assert-True ($id.StartsWith('...') -or $id.StartsWith($ell)) ($cs.Name + ' ellipsis kept')
            Assert-Equal 'OK' ((Get-XlsxCell $sh 2 3).v -replace '正常', 'OK') ($cs.Name + ' status')
            Assert-Equal 'ID表記' (Get-XlsxCell $sh 1 14).v ($cs.Name + ' note column')
            Assert-True ((Get-XlsxCell $sh 2 14).v -like '省略表記 (完全な ID は不明*') ($cs.Name + ' note')
            Assert-Equal 0 @(Get-SheetLinks $sh).Count ($cs.Name + ' no console link for abbreviated id')
        }
    }
    It '省略表記と完全な ID が混在しても両方出力し、リンクは完全な ID と一意に一致した省略表記にだけ付ける' {
        $in = Join-Path $outDir 'abbr_mixed.txt'
        $out = Join-Path $outDir 'abbr_mixed.xlsx'
        [IO.File]::WriteAllText($in, (@(
            "Trace ID`tTrace status`tResponse time`tHTTP method`tURL address",
            "1-675714fb-3a1b2c3d4e5f60718293a4b5`tFault`t912 ms`tPOST`thttps://example.com/a",
            "...4e5f60718293a4b5`tFault`t912 ms`tPOST`thttps://example.com/a",
            "...cfifcaa6065bc2f6c06c6684`tOK`t356 ms`tGET`thttps://example.com/b",
            "1-675714ff-aabbcc...`tError`t12 ms`tGET`thttps://example.com/c"
        ) -join "`r`n"))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $in -OutputPath $out -NoOpen *>&1 | Out-Null
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        $ids = @($sh.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 } | Sort-Object r | ForEach-Object { Get-CellText $_.v })
        Assert-Equal 4 $ids.Count 'rows'
        Assert-Equal '...4e5f60718293a4b5' $ids[1] 'abbreviated kept'
        Assert-Equal '1-675714ff-aabbcc...' $ids[3] 'trailing ellipsis kept'
        $notes = @(2..5 | ForEach-Object { $c = Get-XlsxCell $sh $_ 14; if ($null -ne $c) { [string]$c.v } else { '' } })
        Assert-Equal '' $notes[0] 'full id: no note'
        Assert-True ($notes[1] -like '*完全な ID: 1-675714fb-3a1b2c3d4e5f60718293a4b5*同じ一覧*') ('resolved from list: ' + $notes[1])
        Assert-True ($notes[2] -like '省略表記 (完全な ID は不明*') ('unknown: ' + $notes[2])
        $links = @(Get-SheetLinks $sh | Sort-Object r)
        Assert-Equal 2 $links.Count 'links: full + uniquely resolved'
        Assert-Equal 2 $links[0].r 'link row full'
        Assert-Equal 3 $links[1].r 'link row resolved abbreviated'
        Assert-True ($links[1].address.EndsWith('/1-675714fb-3a1b2c3d4e5f60718293a4b5')) ('resolved link: ' + $links[1].address)
    }
    It '省略記号・大文字小文字・省略の位置が異なっても一意の候補だけをリンクする' {
        $tool = (New-Item -ItemType Directory -Path (Join-Path $outDir 'id-positions')).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $csv = Join-Path $tool 'short.csv'
        $out = Join-Path $tool 'short.xlsx'
        $id1 = '1-12345678-0000000000000000abcdefab'
        $id2 = '1-abcdefab-1111111111111111abcdefab'
        [IO.File]::WriteAllLines($csv, @('Trace ID,Status', "$id1,OK", "$id2,OK",
            '1-12345678...,OK', '1-ABCDEFAB⋯EFAB,OK', '…abcdefab,OK', '...0ABCDEFAB,OK', '…0abcdefab,OK'))
        & (Join-Path $tool 'scripts\XRayTool.ps1') FormatList -InputPath $csv -OutputPath $out -NoOpen *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $sheet = (Read-XlsxWorkbook $out).sheets[0]
        $links = @(Get-SheetLinks $sheet | Sort-Object r)
        Assert-Equal '2,3,4,5,7,8' ($links.r -join ',')
        Assert-True ($links[2].address.EndsWith($id1)) 'prefix'
        Assert-True ($links[3].address.EndsWith($id2)) 'middle ellipsis'
        Assert-True ($links[4].address.EndsWith($id1) -and $links[5].address.EndsWith($id1)) 'suffix'
        Assert-True ((Get-XlsxCell $sheet 6 14).v -like '*候補が 2 件*') 'ambiguous'
    }
    It '一覧の一部のファイルに有効なデータがない場合は警告し、正常分を返す' {
        $bad = Join-Path $outDir 'no-records.txt'
        foreach ($body in @('unrecognized', 'Trace ID,Status')) {
            [IO.File]::WriteAllText($bad, $body)
            $out = Join-Path $outDir (($body -replace '[^A-Za-z]', '_') + '.xlsx')
            $files = @($bad, (Join-Root 'samples\sample_tracelist_tab.txt'))
            $log = & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $files -OutputPath $out -NoOpen *>&1 | Out-String
            Assert-Equal 3 $LASTEXITCODE 'partial result'
            Assert-True ($log.Contains('no-records.txt') -and $log.Contains('有効な行がありません')) 'missing records warning'
            $sheet = (Read-XlsxWorkbook $out).sheets[0]
            Assert-Equal 4 @(Get-SheetLinks $sheet).Count 'valid file'
        }
    }
    It 'XRayTool.ps1 FormatList をサンプルで最後まで実行できる' {
        $out = Join-Path $outDir 'list.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath (Join-Root 'samples') -OutputPath $out -NoOpen | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $j = Read-XlsxWorkbook $out
        Assert-Equal 'TableStyleMedium1' $j.sheets[0].tables[0].style 'monotone table'
        Assert-Equal 'TraceList' $j.sheets[0].tables[0].name 'list table name'
        Assert-Equal 'TraceSummary' $j.sheets[1].tables[0].name 'summary table name'
        # 長い URL に合わせて URL 列(Col 7)が 60 より広く自動調整されること
        Assert-True ($j.sheets[0].colWidths[7] -ge 68) ("url col width {0}" -f $j.sheets[0].colWidths[7])
    }
    It 'XRayTool.ps1 FormatList で時刻(20:50:35)をIPv6と誤認せず、カンマ付き時間や分を解析できる' {
        $txt = Join-Path $outDir 'edge_list.txt'
        $out = Join-Path $outDir 'edge_list.xlsx'
        [IO.File]::WriteAllLines($txt, @(
            "1-67571503-00112233445566778899aab1`tOK`t3 min ago`t20:50:35`t200`t1,250 ms`t1.5 min`tGET`thttps://example.com/a`t2001:db8::1",
            "1-67571503-00112233445566778899aab2`tOK`t20:50:36`t200`t< 1 ms`t2.5 s`tGET`thttps://example.com/b"
        ))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $txt -OutputPath $out -NoOpen | Out-Null
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal 1250 (Get-XlsxCell $sh 2 9).v 'comma ms'
        Assert-Equal 90000 (Get-XlsxCell $sh 2 10).v 'min to ms'
        Assert-Equal '2001:db8::1' (Get-XlsxCell $sh 2 11).v 'real ipv6'
        Assert-Equal 1 (Get-XlsxCell $sh 3 9).v '< 1 ms'
        Assert-Equal '' (Get-XlsxCell $sh 3 11).v 'time not misclassified as ipv6'
    }
    It 'CSV は先頭/途中の空行・引用符付き URL・列順の変更・欠落値を正しく扱う' {
        $csv = Join-Path $outDir 'input.csv'
        $lines = @(
            '',
            'Duration,Trace ID,URL address,Response time,HTTP method,Response code,Trace status',
            '2 s,1-67571503-00112233445566778899aabe,"https://example.com/Orders?q=a,b",14 ms,GET,503,Fault',
            '',
            '3 s,1-67571503-00112233445566778899aabf,https://example.com/orders,,GET,200,OK',
            ''
        )
        [IO.File]::WriteAllLines($csv, $lines)
        $out = Join-Path $outDir 'csv.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $csv -OutputPath $out -NoOpen
        $j = Read-XlsxWorkbook $out
        $sh = $j.sheets[0]
        Assert-Equal 'https://example.com/Orders?q=a,b' (Get-XlsxCell $sh 2 7).v 'quoted URL'
        Assert-Equal 14 (Get-XlsxCell $sh 2 9).v 'response ms'
        Assert-Equal 2000 (Get-XlsxCell $sh 2 10).v 'duration ms'
        Assert-True ($null -eq (Get-XlsxCell $sh 3 9)) 'missing response ms'
        Assert-Equal 2 @($j.sheets[1].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 1 -and $_.v }).Count 'case-sensitive URL groups'
    }
    It '未知列と不正時間を保持し、有効応答件数を集計する' {
        $csv = Join-Path $outDir 'invalid-time.csv'
        $out = Join-Path $outDir 'invalid-time.xlsx'
        [IO.File]::WriteAllLines($csv, @(
            'Trace ID,Custom,Response time [ms],Duration [ms],HTTP method,URL',
            '1-67571503-00112233445566778899aabe,keep,-10,20,GET,https://example.com/',
            '1-67571503-00112233445566778899aabf,keep,10,20,GET,https://example.com/'
        ))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $csv -OutputPath $out -NoOpen
        Assert-Equal 3 $LASTEXITCODE
        $j = Read-XlsxWorkbook $out
        Assert-True ($null -eq (Get-XlsxCell $j.sheets[0] 2 9)) 'invalid time becomes null'
        Assert-Equal 20 (Get-XlsxCell $j.sheets[0] 2 10).v
        Assert-Equal 1 (Get-XlsxCell $j.sheets[1] 2 10).v
        Assert-Equal '#,##0_)' (Get-XlsxCell $j.sheets[1] 2 10).nf 'valid count column formatted'
        Assert-Equal 'right' (Get-XlsxCell $j.sheets[1] 1 10).ha 'valid count header right-aligned'
        Assert-True ((Get-XlsxCell $j.sheets[0] 2 12).v -match 'keep') 'unknown column retained'
    }
    It 'Base64 エンコードで入力ファイル自身を破壊しない' {
        $src = Join-Path $outDir 'same-path.xlsx'
        [IO.File]::WriteAllText($src, 'original')
        $threw = $false
        try { & (Join-Root 'scripts\XRayTool.ps1') EncodeBase64 -InputPath $src -OutputPath $src -Force }
        catch { $threw = $true }
        Assert-True $threw 'same path rejected'
        Assert-Equal 'original' ([IO.File]::ReadAllText($src))
    }
    It 'ヘッダーなしの複数行形式では URL 内のトレースIDで行を分割しない' {
        $input = Join-Path $outDir 'multiline.txt'
        $out = Join-Path $outDir 'multiline.xlsx'
        [IO.File]::WriteAllLines($input, @('1-67571503-00112233445566778899aabe', 'OK', '14 ms', 'https://example.com/1-67571503-00112233445566778899aabf', '200'))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $input -OutputPath $out -NoOpen
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal 1 @($sh.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 -and $_.v }).Count 'trace rows'
        Assert-Equal 200 (Get-XlsxCell $sh 2 8).v 'HTTP code'
    }
    It '壊れたトレースの後にある正常トレースも出力し、部分失敗を終了コード 3 で返す' {
        $inDir = Join-Path $outDir 'mixed'
        [void][IO.Directory]::CreateDirectory($inDir)
        [IO.File]::WriteAllText((Join-Path $inDir 'mixed.json'), '{"Traces":[{"Id":"bad","Segments":[{"Document":"{"}]},{"Id":"good","Segments":[{"Document":{"id":"good","start_time":1,"end_time":2}}]}]}')
        $out = Join-Path $outDir 'partial.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -InputDir $inDir -OutputPath $out -NoOpen
        Assert-Equal 3 $LASTEXITCODE 'partial exit status'
        $j = Read-XlsxWorkbook $out
        Assert-Equal 2 $j.sheets.Count 'index + one trace'
        Assert-Equal 'mixed_2' $j.sheets[1].name
    }
    It 'NoDetails は属性だけを省略し、Index とタイムラインを残す' {
        $inDir = Join-Path $outDir 'nodetails-in'
        [void][IO.Directory]::CreateDirectory($inDir)
        [IO.File]::WriteAllText((Join-Path $inDir 'trace.json'), '{"id":"a","name":"app","start_time":1,"end_time":2,"metadata":{"default":{"unused_attribute":"value_only_in_details"}}}')
        $out = Join-Path $outDir 'nodetails.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -InputDir $inDir -OutputPath $out -NoDetails -NoOpen
        $wb = Read-XlsxWorkbook $out
        Assert-Equal 'Index' $wb.sheets[0].name 'index kept'
        $vals = @($wb.sheets[1].cells | ForEach-Object { [string]$_.v })
        Assert-True ($vals -contains 'セグメント タイムライン') 'timeline kept'
        Assert-True (@($vals | Where-Object { $_ -like '詳細属性 (省略)*' }).Count -ge 1) 'omission labeled'
        Assert-True (@($vals | Where-Object { $_ -like '*value_only_in_details*' }).Count -eq 0) 'attribute omitted'
    }
    It 'タイムランキングは欠測を末尾に置き、同値は入力順、集計は全行を使用する' {
        $p = Join-Path $outDir 'ranking.csv'
        [IO.File]::WriteAllLines($p, @(
           'Trace ID,Trace status,HTTP method,URL,Response time,Duration',
           '1-67571503-00112233445566778899aaa1,OK,GET,/path,10 ms,100 ms',
           '1-67571503-00112233445566778899aaa2,Fault,GET,/path,90 ms,20 ms',
           '1-67571503-00112233445566778899aaa3,Error,GET,/path,,800 ms',
           '1-67571503-00112233445566778899aaa4,Throttle,GET,/path,90 ms,90 ms'
        ))
        $outil = Join-Root 'scripts\XRayTool.ps1'
        foreach ($sort in @('ResponseTime','Duration')) {
            $out = Join-Path $outDir ($sort + '.xlsx')
            & $outil FormatList -InputPath $p -OutputPath $out -SortBy $sort -NoOpen
            $j = Read-XlsxWorkbook $out
            $ids = @($j.sheets[0].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 2 } | Sort-Object r | ForEach-Object { $t = Get-CellText $_.v; $t.Substring($t.Length - 1) })
            if ($sort -eq 'ResponseTime') { Assert-Equal '2413' ($ids -join '') }
            else { Assert-Equal '3142' ($ids -join '') }
            $stats = @(2..10 | ForEach-Object { (Get-XlsxCell $j.sheets[1] 2 $_).v })
            Assert-Equal '4,1,1,1' ($stats[0..3] -join ',') 'count/status'
            # 平均は丸めずに書き込む (表示は表示形式で 63.3)
            Assert-Equal (190.0 / 3) ([double]$stats[4]) 'average'
            Assert-Equal '10,90,90,3' ($stats[5..8] -join ',') 'min/p95/max/valid'
        }
    }
    It 'Force でも書き込みが失敗すれば既存レポートを保持する' {
        $out = Join-Path $outDir 'force-safe.xlsx'
        [IO.File]::WriteAllText($out, 'original')
        $threw = $false
        try {
            Write-XRayReportFile -OutputPath $out -Force -WriteWorkbook {
                param($savePath)
                [IO.File]::WriteAllText($savePath, 'partial')
                throw 'simulated save failure'
            }
        } catch { $threw = $true }
        Assert-True $threw 'simulated failure reported'
        Assert-Equal 'original' ([IO.File]::ReadAllText($out))
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $outDir -Force -Filter '.xray-*').Count
        Write-XRayReportFile -OutputPath $out -Force -WriteWorkbook {
            param($savePath)
            [IO.File]::WriteAllText($savePath, 'success')
        }
        Assert-Equal 'success' ([IO.File]::ReadAllText($out))
    }
    It '既存レポートを無指定で上書きしない' {
        $out = Join-Path $outDir 'existing.xlsx'
        [IO.File]::WriteAllText($out, 'keep')
        $threw = $false
        try { & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath (Join-Root 'samples') -OutputPath $out -NoOpen }
        catch { $threw = $true }
        Assert-True $threw 'existing path rejected'
        Assert-Equal 'keep' ([IO.File]::ReadAllText($out))
    }
    It '書き込みロック中の既存レポートは Force でも保持し、別名で保存する' {
        $out = Join-Path $outDir 'locked.xlsx'
        [IO.File]::WriteAllText($out, 'keep')
        $handle = [IO.File]::OpenRead($out)
        try {
            $alt = Write-XRayReportFile -OutputPath $out -Force -WriteWorkbook {
                param($savePath)
                [IO.File]::WriteAllText($savePath, 'new')
            }
            Assert-True ($out -ne $alt) 'alternate'
            Assert-Equal 'new' ([IO.File]::ReadAllText($alt))
        } finally { $handle.Dispose() }
        Assert-Equal 'keep' ([IO.File]::ReadAllText($out))
    }
    It '解析開始後に同名レポートができても上書きせず、作成した結果は別名で残す' {
        $out = Join-Path $outDir 'competing.xlsx'
        $streams = @(Write-XRayReportFile -OutputPath $out -WriteWorkbook {
            param($savePath)
            [IO.File]::WriteAllText($out, 'first-writer')
            [IO.File]::WriteAllText($savePath, 'second-writer')
        } 3>&1)
        $warns = @($streams | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        $actual = [string](@($streams | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })[-1])
        Assert-Equal 'first-writer' ([IO.File]::ReadAllText($out))
        Assert-True ($actual -ne $out) 'alternate output'
        Assert-Equal 'second-writer' ([IO.File]::ReadAllText($actual)) 'alternate holds the report'
        Assert-True (@($warns | Where-Object { "$_" -like '*別名で保存*' }).Count -eq 1) 'warned about alternate name'
        Assert-Equal 0 @(Get-ChildItem $outDir -Force -Filter '.xray-*.xlsx').Count
    }
    It '省略 ID の照合には Raw data が表す ID を使い、ファイル名とメタデータ中の別 ID を混ぜない' {
        $tool = Join-Path $outDir 'id-search'
        $raw = (New-Item -ItemType Directory -Path (Join-Path $tool 'input\json') -Force).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $id = '1-00000000-1111111111111111abcdefab'
        $otherId = '1-00000000-2222222222222222abcdefab'
        $doc = @{ id = 's'; metadata = @{ default = @{ trace_id = $otherId } } }
        $json = @{ Id = $id; Segments = @(@{ Document = ($doc | ConvertTo-Json -Depth 8) }) } | ConvertTo-Json -Depth 8
        [IO.File]::WriteAllText((Join-Path $raw "$otherId.json"), $json)
        $csv = Join-Path $tool 'list.csv'
        [IO.File]::WriteAllLines($csv, @('Trace ID,Status','...abcdefab,OK'))
        $out = Join-Path $tool 'report.xlsx'
        & (Join-Path $tool 'scripts\XRayTool.ps1') FormatList -InputPath $csv -OutputPath $out -NoOpen
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        $shLinks = @(Get-SheetLinks $sh)
        Assert-Equal 1 $shLinks.Count
        Assert-True ($shLinks[0].address.EndsWith($id)) 'validated trace envelope'

        $second = @{ Id = $otherId; Segments = @(@{ Document = @{ id = 't' } }) } | ConvertTo-Json -Depth 8
        [IO.File]::WriteAllText((Join-Path $raw 'notepad.txt'), $second)
        $ambiguousOut = Join-Path $tool 'ambiguous.xlsx'
        & (Join-Path $tool 'scripts\XRayTool.ps1') FormatList -InputPath $csv -OutputPath $ambiguousOut -NoOpen
        $ambiguous = (Read-XlsxWorkbook $ambiguousOut).sheets[0]
        Assert-Equal 0 @(Get-SheetLinks $ambiguous).Count 'the raw .txt adds a second matching ID'
        Assert-True ((Get-XlsxCell $ambiguous 2 14).v -like '*一致する候補が 2 件*') 'ambiguity reported'
    }
    It 'クリップボードから同じトレースを再保存しても前回の JSON を残し、先頭の角括弧ラベルも除去できる' {
        $stash = Join-Path $outDir 'clipboard'
        [void][IO.Directory]::CreateDirectory($stash)
        $id = '1-67571503-00112233445566778899aabe'
        $dest = Join-Path $stash ($id + '.json')
        [IO.File]::WriteAllText($dest, 'original')
        function Get-Clipboard { param([switch]$Raw) 'Raw data [JSON] {"trace_id":"1-67571503-00112233445566778899aabe","id":"a","start_time":1,"end_time":2} Copied!' }
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -OutputDir $stash -Once
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 'original' ([IO.File]::ReadAllText($dest))
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count
    }
    It '壊れた配列を部分保存せず、画面ラベル付き配列は全体を保存する' {
        $stash = Join-Path $outDir 'clip-array'
        $segment = '{"trace_id":"t","id":"a","start_time":1}'
        function Get-Clipboard { param([switch]$Raw) $clip }
        foreach ($clip in @("[$segment,42]", "[$segment", ('{"Traces":[{"Segments":[' + $segment + ']}]'))) {
            & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $stash
            Assert-Equal 1 $LASTEXITCODE 'invalid clipboard rejected'
        }
        Assert-Equal 0 @(Get-ChildItem $stash -File).Count
        $clip = "Raw data [JSON] [$segment] Copied!"
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $stash
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal "[$segment]" ([IO.File]::ReadAllText((Join-Path $stash 't.json')))
    }
    It '同じ省略 ID の別リクエストと日本語の HTTP 列を保持し、壊れた CSV が混在しても正常分を出力する' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'pages')).FullName
        [IO.File]::WriteAllText((Join-Path $dir 'a.csv'), "bad,header`r`n1,2")
        $header = "トレース ID`tHTTP メソッド`tURL アドレス`t応答時間"
        $lines = @($header, "...abcdefab`tGET`t/items`t2 ms", $header, "...abcdefab`tGET`t/items`t4 ms")
        [IO.File]::WriteAllLines((Join-Path $dir 'b.tsv'), $lines)
        $out = Join-Path $outDir 'pages.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $dir -OutputPath $out -NoOpen
        Assert-Equal 3 $LASTEXITCODE
        $s2 = (Read-XlsxWorkbook $out).sheets[1]
        Assert-Equal 'GET /items' (Get-XlsxCell $s2 2 1).v
        Assert-Equal 2 (Get-XlsxCell $s2 2 2).v
        Assert-Equal 3 (Get-XlsxCell $s2 2 6).v
        $out = Join-Path $outDir 'pages-valid.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath (Join-Path $dir 'b.tsv') -OutputPath $out -NoOpen
        Assert-Equal 0 $LASTEXITCODE 'repeated page header is valid'
    }
    It '異なる内容の既存ファイルはバックアップしてから復元する' {
        $restore = Join-Root 'scripts\XRayTool.ps1'
        $orig = Join-Root 'XRay_Guide.xlsx'
        $out = Join-Path $outDir 'restored.xlsx'
        $base64 = Join-Root 'XRay_Guide.xlsx.base64.txt'
        [IO.File]::WriteAllText($out, 'backup content')
        & $restore RestoreBase64 -InputPath $base64 -OutputPath $out
        $hash = (Get-FileHash -LiteralPath $orig).Hash
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        $bak = @(Get-ChildItem -LiteralPath $outDir -Filter 'restored.xlsx.*.bak')
        Assert-Equal 1 $bak.Count
        Assert-Equal 'backup content' ([IO.File]::ReadAllText($bak[0].FullName))
    }
    It 'Base64 と復元の Force は置換後も同じアクセス権を保ち、バックアップを残さない' {
        $base64 = Join-Path $outDir 'force.b64.txt'
        $out = Join-Path $outDir 'force-guide.xlsx'
        [IO.File]::WriteAllText($base64, 'old')
        [IO.File]::WriteAllText($out, 'old')
        if ($env:OS -eq 'Windows_NT') {
            $before = (Get-Acl -LiteralPath $out).Sddl
            $beforeBase64 = (Get-Acl -LiteralPath $base64).Sddl
        }
        & (Join-Root 'scripts\XRayTool.ps1') EncodeBase64 -OutputPath $base64 -Force *>&1 | Out-Null
        & (Join-Root 'scripts\XRayTool.ps1') RestoreBase64 -InputPath $base64 -OutputPath $out -Force *>&1 | Out-Null
        Assert-Equal (Get-FileHash -LiteralPath (Join-Root 'XRay_Guide.xlsx')).Hash (Get-FileHash -LiteralPath $out).Hash
        if ($env:OS -eq 'Windows_NT') {
            Assert-Equal $before (Get-Acl -LiteralPath $out).Sddl 'restored XLSX descriptor'
            Assert-Equal $beforeBase64 (Get-Acl -LiteralPath $base64).Sddl 'encoded Base64 descriptor'
        }
        Assert-Equal 0 @(Get-ChildItem $outDir -Filter 'force-guide.xlsx.*.bak').Count
    }
    It 'Windows の同一保護 ACL は置換後も継承なしのまま保持する' {
        if ($env:OS -ne 'Windows_NT') { return }
        $target = Join-Path $outDir 'protected-target.txt'
        $stage = Join-Path $outDir 'protected-stage.txt'
        # 新規ファイルが継承するアクセス規則をそのまま明示し、作成時から継承を保護する。
        # 作成後に ACL を変更する権限がない環境でも、置換前後の保護状態と全記述子を比較できる。
        $sample = Join-Path $outDir 'acl-template.txt'
        [IO.File]::WriteAllText($sample, '')
        $access = [Security.AccessControl.AccessControlSections]::Access
        $acl = [Security.AccessControl.FileSecurity]::new()
        $acl.SetSecurityDescriptorSddlForm((Get-Acl -LiteralPath $sample).GetSecurityDescriptorSddlForm($access), $access)
        $acl.SetAccessRuleProtection($true, $true)
        foreach ($path in @($target, $stage)) {
            $rights = [Security.AccessControl.FileSystemRights]::Write
            if ($PSVersionTable.PSEdition -eq 'Desktop') {
                $stream = [IO.FileStream]::new($path, 'CreateNew', $rights, 'None', 4096, 'None', $acl)
            } else {
                $stream = [IO.FileSystemAclExtensions]::Create([IO.FileInfo]::new($path), 'CreateNew', $rights, 'None', 4096, 'None', $acl)
            }
            try {
                $body = if ($path -eq $target) { 'old' } else { 'new' }
                $bytes = [Text.Encoding]::UTF8.GetBytes($body)
                $stream.Write($bytes, 0, $bytes.Length)
            } finally { $stream.Dispose() }
        }
        $before = Get-Acl -LiteralPath $target
        Assert-True $before.AreAccessRulesProtected 'fixture has protected ACL'
        Assert-Equal $before.Sddl (Get-Acl -LiteralPath $stage).Sddl 'both files have the same protected descriptor'
        & (Join-Root 'scripts\XRayTool.ps1') ReplaceFile -TempPath $stage -OutputPath $target
        Assert-Equal 'new' ([IO.File]::ReadAllText($target))
        Assert-Equal $before.Sddl (Get-Acl -LiteralPath $target).Sddl 'protected descriptor'
        Assert-True (-not [IO.File]::Exists($stage)) 'temporary file consumed'
    }
    It 'Windows のロック中の置換失敗で既存ファイルを保持する' {
        if ($env:OS -ne 'Windows_NT') { return }
        $target = Join-Path $outDir 'locked-target.txt'
        $stage = Join-Path $outDir 'locked-stage.txt'
        [IO.File]::WriteAllText($target, 'old')
        [IO.File]::WriteAllText($stage, 'new')
        $before = (Get-Acl -LiteralPath $target).Sddl
        $lock = [IO.File]::Open($target, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $failed = $false
        try {
            try { & (Join-Root 'scripts\XRayTool.ps1') ReplaceFile -TempPath $stage -OutputPath $target }
            catch { $failed = $true }
        } finally { $lock.Dispose() }
        Assert-True $failed 'locked replacement rejected'
        Assert-Equal 'old' ([IO.File]::ReadAllText($target))
        Assert-Equal 'new' ([IO.File]::ReadAllText($stage))
        Assert-Equal $before (Get-Acl -LiteralPath $target).Sddl 'locked descriptor'
    }
    It '新規復元・同一内容の再実行・破損データ拒否・相対パスでの往復を検証する' {
        $toolCli = Join-Root 'scripts\XRayTool.ps1'
        $base64 = Join-Root 'XRay_Guide.xlsx.base64.txt'
        $out = Join-Path $outDir 'new-guide.xlsx'
        $hash = (Get-FileHash -LiteralPath (Join-Root 'XRay_Guide.xlsx')).Hash
        & $toolCli RestoreBase64 -InputPath $base64 -OutputPath $out
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        $mtime = [IO.File]::GetLastWriteTimeUtc($out)
        & $toolCli RestoreBase64 -InputPath $base64 -OutputPath $out
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal $mtime ([IO.File]::GetLastWriteTimeUtc($out))
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $outDir -Filter 'new-guide.xlsx.*.bak').Count
        $bad = Join-Path $outDir 'broken.base64.txt'
        [IO.File]::WriteAllText($bad, 'UEsAAA==')
        & $toolCli RestoreBase64 -InputPath $bad -OutputPath $out -Force
        Assert-Equal 3 $LASTEXITCODE 'invalid ZIP exit status'
        Assert-Equal $hash (Get-FileHash -LiteralPath $out).Hash
        Push-Location $outDir
        try {
            & $toolCli EncodeBase64 -InputPath 'new-guide.xlsx' -OutputPath 'sub\reencoded.b64.txt' | Out-Null
            & $toolCli RestoreBase64 -InputPath 'sub\reencoded.b64.txt' -OutputPath 'sub\restored2.xlsx' -Force | Out-Null
            Assert-Equal $hash (Get-FileHash -LiteralPath (Join-Path $outDir 'sub\restored2.xlsx')).Hash 'relative encode/restore'
        } finally { Pop-Location }
    }
    It '名前・注記・URL/SQL の列幅が内容 (長い DB エンドポイント・注記) を収める' {
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'syn'; Model = $syn })
        $path = Join-Path $outDir 'w.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40)
        $ws = (Read-XlsxWorkbook $path).sheets[1]
        $longName = '  └ ' + (Get-Node $syn 'a000000000000013').Name
        Assert-True ($ws.colWidths[2] -ge (Get-XRayTextWidth $longName)) ("name col {0} < {1}" -f $ws.colWidths[2], (Get-XRayTextWidth $longName))
        $note = (Get-Node $syn 'b000000000000010').Note
        $noteCol = $script:ColTimeline + 40
        Assert-True ($ws.colWidths[$noteCol] -ge (Get-XRayTextWidth $note)) ("note col {0} < {1}" -f $ws.colWidths[$noteCol], (Get-XRayTextWidth $note))
        Assert-True ($ws.colWidths[$noteCol + 3] -ge (Get-XRayTextWidth (Get-Node $syn 'a000000000000014').Resource)) 'sql col'
    }
    It '大きなトレース (2,050 サブセグメント) を直接 OpenXML で高速に出力し、2,000 件超の詳細区切り線を保つ' {
        $subs = [System.Collections.Generic.List[object]]::new()
        for ($i = 0; $i -lt 2050; $i++) {
            $s = 1000.0 + $i * 0.0005
            if ($i % 2 -eq 0) { $subs.Add(@{ id = "q$i"; name = 'db@host'; namespace = 'remote'; start_time = $s; end_time = $s + 0.0004; sql = @{ sanitized_query = 'SELECT 1' } }) }
            else { $subs.Add(@{ id = "j$i"; name = "work$i"; start_time = $s; end_time = $s + 0.0004; annotations = @{ step = $i } }) }
        }
        $m = Get-Model (New-Doc $subs 1.2)
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'big'; Model = $m })
        $path = Join-Path $outDir 'big.xlsx'
        $sw = [Diagnostics.Stopwatch]::StartNew()
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40)
        $sw.Stop()
        Write-Host ("         OpenXML 出力 {0:0.00} 秒 (2,051 ノード)" -f $sw.Elapsed.TotalSeconds)
        Assert-True (Test-Path -LiteralPath $path) 'xlsx written'
        Assert-True ($sw.Elapsed.TotalSeconds -lt 30.0) ("too slow: {0:0.0}s" -f $sw.Elapsed.TotalSeconds)
        $wb = Read-XlsxWorkbook $path
        Assert-Equal 2 $wb.sheets.Count 'Index + big'
        $sh = $wb.sheets[1]
        $keyHeader = @($sh.cells | Where-Object { $_.c -eq 4 -and $_.v -eq 'キー' })[0].r
        $withTop = @($sh.cells | Where-Object { $_.c -eq 1 -and $_.r -gt ($keyHeader + 1) -and $null -ne $_.bd -and $null -ne $_.bd[1] })
        Assert-Equal 2049 $withTop.Count 'all 2,049 detail node separators emitted without 2,000 truncation'
    }
    It 'クリップボード自動取り込み: Raw data と一覧を判定して保存し、同じ内容は二重に保存しない' {
        $stash = Join-Path $outDir 'watch-json'
        $listDir = Join-Path $outDir 'watch-list'
        $raw = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json'))
        $list = [IO.File]::ReadAllText((Join-Root 'samples\sample_tracelist_tab.txt'))
        # 呼び出し先のスクリプトから動的スコープで見える参照型に、コピー内容の並びと読み出し位置を持たせる
        $clip = @{ Seq = @('unrelated text', $raw, $raw, $list, ("  $raw`r`n"), $list, ''); Pos = 0 }
        $log = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -OutputDir $stash -TraceListDir $listDir -PollMs 100 -MaxPolls 7 -ClipboardProvider {
            $v = $clip.Seq[[math]::Min($clip.Pos, $clip.Seq.Count - 1)]; $clip.Pos++; $v
        } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 1 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'one json despite repeated copies'
        $saved = @(Get-ChildItem -LiteralPath $listDir -Filter 'tracelist_*.txt')
        Assert-Equal 1 $saved.Count 'one trace list'
        Assert-Equal 2 @($log | Where-Object { $_ -like '*保存済みです*' }).Count 'duplicates reported'
        # 保存した一覧はそのまま 3_FormatTraceList で読める
        $out = Join-Path $outDir 'watch-list.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $listDir -OutputPath $out -NoOpen | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $orig = Join-Path $outDir 'watch-orig.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath (Join-Root 'samples\sample_tracelist_tab.txt') -OutputPath $orig -NoOpen | Out-Null
        $a = (Read-XlsxWorkbook $out).sheets[0].cells | Where-Object { $_.c -ne 13 } | ForEach-Object { '{0},{1}={2}' -f $_.r, $_.c, $_.v }
        $b = (Read-XlsxWorkbook $orig).sheets[0].cells | Where-Object { $_.c -ne 13 } | ForEach-Object { '{0},{1}={2}' -f $_.r, $_.c, $_.v }
        Assert-Equal ($b -join ';') ($a -join ';') 'same rows as the original text (except source column)'
    }
    It 'クリップボード自動取り込み: ブラウザの書き込み中で読めなかったコピーを、更新番号を進めずに読み直して保存する' {
        $stash = Join-Path $outDir 'watch-locked'
        $raw = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json'))
        # 1 回のコピーで更新番号は 7 のまま。最初の読み取りはクリップボードを開けない ($null)、次で読める。
        $clip = @{ Reads = @($null, $raw); Pos = 0; SeqCalls = 0 }
        $log = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -OutputDir $stash -TraceListDir (Join-Path $outDir 'watch-locked-list') -PollMs 100 -MaxPolls 4 -ClipboardProvider {
            $v = $clip.Reads[[math]::Min($clip.Pos, $clip.Reads.Count - 1)]; $clip.Pos++; $v
        } -SequenceProvider { $clip.SeqCalls++; 7 } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 1 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'copy saved after the lock was released'
        Assert-Equal 2 $clip.Pos 'read twice (locked, then text), not again while the number is unchanged'
        Assert-Equal 4 $clip.SeqCalls 'sequence checked on every poll'
        Assert-Equal 0 @($log | Where-Object { $_ -like '*保存済みです*' }).Count 'no duplicate report'
    }
    It 'クリップボード自動取り込み: 更新番号が変わらなければ読まず、変わったときだけ読む' {
        $stash = Join-Path $outDir 'watch-seq'
        $raw = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json'))
        $clip = @{ Seqs = @(1, 1, 1, 2, 2); SeqPos = 0; Reads = 0 }
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -OutputDir $stash -TraceListDir (Join-Path $outDir 'watch-seq-list') -PollMs 100 -MaxPolls 5 -ClipboardProvider {
            $clip.Reads++; $raw
        } -SequenceProvider { $v = $clip.Seqs[[math]::Min($clip.SeqPos, $clip.Seqs.Count - 1)]; $clip.SeqPos++; $v } 6>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 2 $clip.Reads 'read only when the number changed'
        Assert-Equal 1 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'same content saved once'
    }
    It 'クリップボード取り込み: 同じサイズで内容が違う既存ファイルを保存済みと誤判定しない' {
        $stash = Join-Path $outDir 'same-size'
        [void][IO.Directory]::CreateDirectory($stash)
        $raw = [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json'))
        $json = Get-XRayClipboardJsonText $raw
        $bytes = [Text.Encoding]::UTF8.GetBytes($json)
        $other = [byte[]]$bytes.Clone()
        $other[$other.Length - 2] = [byte](($other[$other.Length - 2] + 1) % 128)
        [IO.File]::WriteAllBytes((Join-Path $stash 'other.json'), $other)
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $stash -TraceListDir (Join-Path $outDir 'same-size-list') -ClipboardProvider { $raw } | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'saved as a new file'
        $log = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $stash -TraceListDir (Join-Path $outDir 'same-size-list') -ClipboardProvider { $raw } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 1 @($log | Where-Object { $_ -like '*保存済みです*' }).Count 'identical bytes reported as saved'
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $stash -Filter '*.json').Count 'no third file'
    }
    It 'ドラッグ＆ドロップ: 位置引数のファイル・フォルダを変換し、.txt の Raw data も読み、同じ内容は 1 回だけ変換する' {
        $dd = (New-Item -ItemType Directory -Path (Join-Path $outDir 'drop dir 日本語') -Force).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dd 'a.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dd 'copy of a.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination (Join-Path $dd 'notepad.txt')
        $single = Join-Path $outDir 'single.json'
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_java_db_synthetic.json') -Destination $single
        $out = Join-Path $outDir 'dropped.xlsx'
        $log = & (Join-Root 'scripts\XRayTool.ps1') Convert $dd $single -OutputPath $out -NoOpen 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 0 $LASTEXITCODE
        $j = Read-XlsxWorkbook $out
        Assert-Equal 4 $j.sheets.Count 'index + a + notepad + single'
        Assert-True (@($log | Where-Object { $_ -like '*スキップ*copy of a.json*' }).Count -eq 1) 'identical file skipped'
    }
    It 'ドラッグ＆ドロップ: 一覧の複数ファイルを位置引数で受け取る / Raw data を一覧として渡すと案内する' {
        $out = Join-Path $outDir 'list-dd.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList (Join-Root 'samples\sample_tracelist_tab.txt') (Join-Root 'samples\sample_tracelist_multiline.txt') -OutputPath $out -NoOpen | Out-Null
        $j = Read-XlsxWorkbook $out
        $sources = @($j.sheets[0].cells | Where-Object { $_.r -gt 1 -and $_.c -eq 13 } | ForEach-Object { $_.v } | Select-Object -Unique)
        Assert-Equal 2 $sources.Count 'rows from both files'
        $rawList = Join-Path $outDir 'raw-as-list.txt'
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination $rawList
        $log = & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $rawList -OutputPath (Join-Path $outDir 'raw-as-list.xlsx') -NoOpen -WarningAction SilentlyContinue 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 $LASTEXITCODE
        Assert-True (@($log | Where-Object { $_ -like '*2_ConvertJsonToExcel.bat*' }).Count -ge 1) 'guidance for Raw data'
    }
    It '見出しなし一覧の「エラー率」はステータスにしない' {
        $txt = Join-Path $outDir 'error-rate.txt'
        $out = Join-Path $outDir 'error-rate.xlsx'
        [IO.File]::WriteAllLines($txt, @("1-67571503-00112233445566778899aab9`tエラー率`tError`t200`t10 ms`tGET`thttps://example.com/a"))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $txt -OutputPath $out -NoOpen | Out-Null
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal 'Error' (Get-XlsxCell $sh 2 3).v 'real status kept'
        Assert-True ((Get-XlsxCell $sh 2 12).v -match 'エラー率') 'metric text kept in other'
    }
    It 'トレース一覧のテキストを Raw data として渡すと、JSON の解析エラーではなく 3_FormatTraceList.bat を案内する' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'list-as-raw')).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_tracelist_tab.txt') -Destination $dir
        $log = & (Join-Root 'scripts\XRayTool.ps1') Convert -InputDir $dir -OutputPath (Join-Path $outDir 'list-as-raw.xlsx') -NoOpen 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 $LASTEXITCODE 'nothing to convert'
        Assert-True (@($log | Where-Object { $_ -like '*トレース一覧のようです*3_FormatTraceList.bat*' }).Count -eq 1) 'guidance for a trace list'
    }
    It 'Raw data を入力フォルダに保存せずクリップボードだけから Excel に変換する' {
        $tool = (New-Item -ItemType Directory -Path (Join-Path $outDir 'clipboard-only')).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        $convert = Join-Path $tool 'scripts\XRayTool.ps1'
        $out = Join-Path $tool 'report.xlsx'
        $clip = 'Raw data [JSON] ' + [IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')) + ' Copied!'
        function Get-Clipboard { param([switch]$Raw) $clip }
        & $convert Convert -Clipboard -OutputPath $out -NoOpen *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $report = Read-XlsxWorkbook $out
        Assert-Equal 2 $report.sheets.Count
        Assert-Equal '3a1b2c3d4e5f60718293a4b5' $report.sheets[1].name
        Assert-True (-not (Test-Path -LiteralPath (Join-Path $tool 'input'))) 'no saved clipboard'
        $bad = Join-Path $tool 'bad.xlsx'
        $message = ''
        try { & $convert Convert -Clipboard -Path $tool -OutputPath $bad -NoOpen }
        catch { $message = $_.Exception.Message }
        Assert-True ($message -like '*同時に指定できません*') 'ambiguous input rejected'
        foreach ($clip in @('Raw data [JSON] [{"id":"broken","start_time":1}', 'unrelated text', '')) {
            & $convert Convert -Clipboard -OutputPath $bad -NoOpen *>&1 | Out-Null
            Assert-Equal 2 $LASTEXITCODE
            Assert-True (-not (Test-Path -LiteralPath $bad)) 'no partial workbook'
        }
        $clip = '{"Traces":[{"Id":"a","Segments":[{"Document":{"id":"s"}}]},{"Id":"b","Segments":[]}]}'
        & $convert Convert -Clipboard -OutputPath $bad -NoOpen *>&1 | Out-Null
        Assert-Equal 3 $LASTEXITCODE
        Assert-Equal 2 (Read-XlsxWorkbook $bad).sheets.Count
    }
    It 'CSV をクリップボードから直接または保存経由で取り込み、引用符付き URL と数値列を保持する' {
        $id = '1-67571503-00112233445566778899aabe'
        $clip = "Response time [ms],Trace ID,URL,Duration [ms]" + [Environment]::NewLine + ('12,{0},"https://example.test/a,b",50' -f $id)
        $listDir = Join-Path $outDir 'csv-clip'
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir (Join-Path $outDir 'csv-raw') -TraceListDir $listDir -ClipboardProvider { $clip }
        Assert-Equal 0 $LASTEXITCODE 'clipboard save'
        foreach ($mode in @('file', 'clipboard')) {
            $out = Join-Path $outDir "$mode-from-clipboard.xlsx"
            if ($mode -eq 'file') {
                & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $listDir -OutputPath $out -NoOpen
            } else {
                function Get-Clipboard { param([switch]$Raw) $clip }
                & (Join-Root 'scripts\XRayTool.ps1') FormatList -Clipboard -OutputPath $out -NoOpen
            }
            Assert-Equal 0 $LASTEXITCODE "${mode}: CSV converted"
            $sh = (Read-XlsxWorkbook $out).sheets[0]
            Assert-Equal 'https://example.test/a,b' (Get-XlsxCell $sh 2 7).v 'quoted URL'
            Assert-Equal 12 (Get-XlsxCell $sh 2 9).v 'response time'
            Assert-Equal 50 (Get-XlsxCell $sh 2 10).v 'duration'
        }
    }
    It 'TSV のクリップボード保存で最終行の末尾の空欄を保持する' {
        $id = '1-67571503-00112233445566778899aabe'
        $clip = "Trace ID`tResponse time`tDuration`r`n$id`t15 ms`t`r`n"
        $listDir = Join-Path $outDir 'tsv-clip'
        & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir (Join-Path $outDir 'tsv-raw') -TraceListDir $listDir -ClipboardProvider { $clip }
        Assert-Equal 0 $LASTEXITCODE
        $saved = Get-ChildItem -LiteralPath $listDir -File
        Assert-Equal $clip ([IO.File]::ReadAllText($saved.FullName)) 'trailing empty TSV field'
        $out = Join-Path $outDir 'tsv-clip.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $listDir -OutputPath $out -NoOpen
        Assert-Equal 0 $LASTEXITCODE
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal 15 (Get-XlsxCell $sh 2 9).v
        Assert-True ($null -eq (Get-XlsxCell $sh 2 10)) 'duration missing'
    }
    It '明示指定した入力の一部がない場合も正常分を出力し、部分失敗を返す' {
        $missing = Join-Path $outDir 'missing.txt'
        $raw = Join-Root 'samples\sample_trace_fault.json'
        $list = Join-Root 'samples\sample_tracelist_tab.txt'
        $detailsOut = Join-Path $outDir 'missing-detail.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -Path @($missing, $raw) -OutputPath $detailsOut -NoOpen
        Assert-Equal 3 $LASTEXITCODE 'raw partial exit'
        Assert-True (Test-Path -LiteralPath $detailsOut) 'raw partial workbook'
        foreach ($bad in @($missing, $raw)) {
            $listOut = Join-Path $outDir ('mixed-' + [IO.Path]::GetFileName($bad) + '.xlsx')
            & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath @($list, $bad) -OutputPath $listOut -NoOpen
            Assert-Equal 3 $LASTEXITCODE 'list partial exit'
            Assert-True (Test-Path -LiteralPath $listOut) 'list partial workbook'
        }
    }
    It 'トレース ID 名で保存した Raw data は ID の末尾 24 桁のシートになり、同じ ID の別版は _2 になる' {
        $dir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'idnames')).FullName
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination (Join-Path $dir '1-675714fb-3a1b2c3d4e5f60718293a4b5.json')
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_ok_object_doc.json') -Destination (Join-Path $dir '1-675714fb-3a1b2c3d4e5f60718293a4b5_0a1b2c3d.json')
        $out = Join-Path $outDir 'idnames.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -InputDir $dir -OutputPath $out -NoOpen *>&1 | Out-Null
        $j = Read-XlsxWorkbook $out
        Assert-Equal 'Index,3a1b2c3d4e5f60718293a4b5,3a1b2c3d4e5f60718293a4b5_2' (@($j.sheets | ForEach-Object { $_.name }) -join ',')
        $links = @(Get-SheetLinks $j.sheets[0] | Sort-Object r, c)
        $sheetLinks = @($links | Where-Object { $_.sub -like "'3a1b2c3d4e5f60718293a4b5*!A1" })
        Assert-Equal "'3a1b2c3d4e5f60718293a4b5_2'!A1" $sheetLinks[1].sub 'index links to the renamed sheets'
        $consoleLinks = @($links | Where-Object { $_.address -like 'https://*.console.aws.amazon.com/*#xray:traces/1-675714fb-3a1b2c3d4e5f60718293a4b5' })
        Assert-Equal 1 $consoleLinks.Count 'index trace id opens the console'
    }
    It '一覧の上やページの間にコピーされたタイトル行があっても、見出しの列名で読む' {
        $txt = Join-Path $outDir 'titled.txt'
        $out = Join-Path $outDir 'titled.xlsx'
        # 見出しが無いと推測処理になり、先に出てくる時間 (この例では Duration) を応答時間と取り違える
        [IO.File]::WriteAllText($txt, ("トレース (1,000+)`r`nフィルタ: http.method = ""POST""`r`n" +
            "Trace ID`tDuration`tResponse time`tHTTP method`tURL address`r`n" +
            "1-67571503-00112233445566778899aab1`t2.5 s`t12 ms`tPOST`thttps://example.com/a`r`n" +
            "トレース (1,000+)`r`n" +
            "1-67571503-00112233445566778899aab2`t3 s`t15 ms`tPOST`thttps://example.com/a`r`n"), (New-Object Text.UTF8Encoding($false)))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $txt -OutputPath $out -NoOpen *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'title lines are not invalid rows'
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal 12 (Get-XlsxCell $sh 2 9).v 'response time by header'
        Assert-Equal 2500 (Get-XlsxCell $sh 2 10).v 'duration by header'
        Assert-Equal 15 (Get-XlsxCell $sh 3 9).v 'second page'
    }
    It '詳細属性のノードの区切り線は 400 ノードを超えても引く' {
        $subs = [System.Collections.Generic.List[object]]::new()
        for ($i = 0; $i -lt 450; $i++) { $s = 1000.0 + $i * 0.001; $subs.Add(@{ id = "n$i"; name = "work$i"; start_time = $s; end_time = $s + 0.0005; annotations = @{ k = $i; tenant = 'acme' } }) }
        $m = Get-Model (New-Doc $subs 1.0)
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'groups'; Model = $m })
        $path = Join-Path $outDir 'groups.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 40)
        $sheet = (Read-XlsxWorkbook $path).sheets[1]
        $keyHeader = @($sheet.cells | Where-Object { $_.c -eq 4 -and $_.v -eq 'キー' })[0].r
        $groupRows = @($sheet.cells | Where-Object { $_.c -eq 1 -and $_.r -gt $keyHeader -and $null -ne $_.v } | ForEach-Object { $_.r } | Sort-Object)
        Assert-Equal 450 $groupRows.Count 'one group per node with attributes'
        $withTop = @($sheet.cells | Where-Object { $_.c -eq 1 -and $_.r -gt ($keyHeader + 1) -and $null -ne $_.bd -and $null -ne $_.bd[1] })
        Assert-Equal 449 $withTop.Count 'separator above every group except the first'
    }
    It 'Excel が保存できない長さの出力パスはブック生成を始める前に分かりやすく拒否する' {
        $long = Join-Path $outDir (('d' * 120) + '\' + ('e' * 100) + '.xlsx')
        $state = @{ Started = $false }
        $threw = $null
        try {
            Write-XRayReportFile -OutputPath $long -WriteWorkbook { param($savePath) $state.Started = $true }
        } catch { $threw = $_.Exception.Message }
        Assert-True ($threw -like '*パスが長すぎます*218*') ("message: $threw")
        Assert-True (-not $state.Started) 'writer not started'
    }
    It '元の出力パスが Excel の上限に達していても別名は上限内になる' {
        $path = Join-Path $outDir (('x' * (218 - (Join-Path $outDir '.xlsx').Length)) + '.xlsx')
        $alternate = Get-AlternateOutputPath $path
        Assert-Equal 218 $path.Length
        Assert-True ($alternate.Length -le 218) 'alternate within Excel path limit'
        Assert-Equal $outDir (Split-Path -Parent $alternate)
        Assert-True ($alternate -match '_\d{6}_\d{3}\.xlsx$') 'retains timestamp and extension'
    }

    Write-Host '追加回帰テスト (詳細監査で修正した不具合)'
    It 'JSON の \/Date(1234567890)\/ が PS 5.1 で DateTime に化けず文字列のまま保持される' {
        $o = ConvertFrom-JsonText '{"a":"\/Date(1234567890)\/","b":"\\\/Date(1234567890)\/","c":"\\/Date(1234567890)/"}'
        Assert-True ($o['a'] -is [string]) 'a is string'
        Assert-Equal '/Date(1234567890)/' $o['a'] 'a value'
        Assert-True ($o['b'] -is [string]) 'b is string'
        Assert-Equal '\/Date(1234567890)/' $o['b'] 'b value'
        Assert-True ($o['c'] -is [string]) 'c is string'
        Assert-Equal '\/Date(1234567890)/' $o['c'] 'c value'
    }
    It 'UTF-32 LE / BE BOM 付きテキストを正しく復号する (UTF-16 LE BOM と誤認しない)' {
        $s = '{"id":"日本語"}'
        $b32le = [Text.UTF32Encoding]::new($false, $true).GetPreamble() + [Text.UTF32Encoding]::new($false, $true).GetBytes($s)
        $b32be = [Text.UTF32Encoding]::new($true, $true).GetPreamble() + [Text.UTF32Encoding]::new($true, $true).GetBytes($s)
        Assert-Equal $s (ConvertFrom-ToolTextBytes $b32le) 'UTF-32 LE'
        Assert-Equal $s (ConvertFrom-ToolTextBytes $b32be) 'UTF-32 BE'
    }
    It '末尾改行を含む文字列が厳密な ID / リージョン / 真偽値 / シート名の判定をすり抜けない (\z)' {
        $id = '1-675714fb-3a1b2c3d4e5f60718293a4b5'
        Assert-True (-not $script:IdFullRx.IsMatch($id + "`n")) 'IdFullRx rejects trailing LF'
        Assert-True (-not $script:RegionRx.IsMatch("ap-northeast-1`n")) 'RegionRx rejects trailing LF'
        Assert-True (-not $script:AbbrevIdRx.IsMatch("...abcdef12`n")) 'AbbrevIdRx rejects trailing LF'
        Assert-Equal ($id + "`n") (Get-XRaySheetBaseName ($id + "`n")) 'sheet base name rejects trailing LF'
        Assert-Equal $null (Get-XRayConsoleTraceUrl 'ap-northeast-1' ($id + "`nx")) 'embedded newline in id rejected'
        $threw = $false
        try { [void](ConvertTo-ToolBool -Value ("true`nx") -Name 'Test') } catch { $threw = $true }
        Assert-True $threw 'bool rejects embedded newline'
    }
    It 'BOM 付き・画面ラベル付き整形済み JSON・UnprocessedTraceIds を tracelist ではなく json と判定する' {
        $bom = [string][char]0xFEFF
        $prettyLabeled = $bom + "Raw data`r`n{`r`n  `"trace_id`":  `"1-67571503-00112233445566778899aabe`",`r`n  `"id`": `"a`"`r`n}"
        Assert-Equal 'json' (Get-ClipboardContentKind $prettyLabeled) 'labeled pretty JSON'
        $unproc = '{"UnprocessedTraceIds": ["1-67571503-00112233445566778899aabe"]}'
        Assert-Equal 'json' (Get-ClipboardContentKind $unproc) 'UnprocessedTraceIds JSON'
        $bracketUi = '[Copied] {"trace_id":"1-67571503-00112233445566778899aabe","id":"a"} [Copy]'
        Assert-Equal 'json' (Get-ClipboardContentKind $bracketUi) 'UI bracket labels'
        Assert-Equal '{"trace_id":"1-67571503-00112233445566778899aabe","id":"a"}' (Get-XRayClipboardJsonText $bracketUi) 'extracted cleanly'
    }
    It 'Traces が null の JSON と Segment.Id = 0 の不一致を正しく処理する' {
        $onlyNullThrew = $false
        try { [void](Get-TraceObjects (ConvertFrom-JsonText '{"Traces": null}')) } catch { $onlyNullThrew = $true }
        Assert-True $onlyNullThrew 'only null Traces rejected cleanly instead of bogus null trace'
        $nullTraces = Get-TraceObjects (ConvertFrom-JsonText '{"Traces": null, "UnprocessedTraceIds": ["1-a"]}')
        Assert-Equal 1 $nullTraces.Count 'only UnprocessedTraceIds entry (no bogus null trace)'
        Assert-Equal '1-a' $nullTraces[0].TraceId 'unprocessed trace id preserved'
        $zeroId = Get-TraceObjects (ConvertFrom-JsonText '{"Id":"1-a","Segments":[{"Id":0,"Document":{"id":"other","start_time":1,"end_time":2}}]}')
        Assert-True ($zeroId[0].Error -like '*Segment.Id と Document.id が一致しません*') ("Segment.Id=0 mismatch detected: " + $zeroId[0].Error)
    }
    It '空の http.response.status を 0 にせず欠測とし、OpenTelemetry SQL と AWS リソース情報を抽出する' {
        $m = Get-Model (New-Doc @(
            @{ id = 'h1'; name = 'api'; namespace = 'remote'; start_time = 1000.1; end_time = 1000.2; http = @{ response = @{ status = '' } } },
            @{ id = 'h2'; name = 'api2'; namespace = 'remote'; start_time = 1000.2; end_time = 1000.3; http = @{ response = @{ status = '201' } } },
            @{ id = 'otel'; name = 'pg'; namespace = 'remote'; start_time = 1000.3; end_time = 1000.4; metadata = @{ default = @{ 'db.statement' = 'SELECT * FROM orders' } } },
            @{ id = 's3'; name = 'S3'; namespace = 'aws'; start_time = 1000.4; end_time = 1000.5; aws = @{ operation = 'GetObject'; bucket_name = 'my-bucket'; key = 'a/b.json' } },
            @{ id = 'sns'; name = 'SNS'; namespace = 'aws'; start_time = 1000.5; end_time = 1000.6; aws = @{ operation = 'Publish'; topic_arn = 'arn:aws:sns:ap-northeast-1:111122223333:alerts' } },
            @{ id = 'wc'; name = 'err'; start_time = 1000.6; end_time = 1000.7; fault = $true; cause = '   ' }
        ))
        Assert-Equal $null (Get-Node $m 'h1').HttpStatus 'empty status is null, not 0'
        Assert-Equal 201 (Get-Node $m 'h2').HttpStatus 'string 201 parsed as int'
        Assert-Equal 'SELECT * FROM orders' (Get-Node $m 'otel').Resource 'OTel db.statement'
        Assert-Equal 'GetObject (my-bucket/a/b.json)' (Get-Node $m 's3').Resource 'S3 bucket+key'
        Assert-Equal 'Publish (arn:aws:sns:ap-northeast-1:111122223333:alerts)' (Get-Node $m 'sns').Resource 'SNS topic_arn'
        $errRows = @(Get-NodeErrorRows (Get-Node $m 'wc') (Get-XRayExceptionIndex $m.Nodes))
        Assert-Equal '' $errRows[0].Message 'whitespace cause does not produce cause='
    }
    It '親の区間外にある時刻逆転した子サブセグメントでも親の自己時間を算出不可としてマークする' {
        $m = Get-Model '{"id":"p","name":"app","start_time":10.0,"end_time":20.0,"subsegments":[{"id":"c","name":"bad","start_time":25.0,"end_time":15.0}]}'
        $p = Get-Node $m 'p'
        Assert-True $p.SelfIncomplete 'inverted out-of-range child marks parent SelfIncomplete'
        Assert-Equal $null $p.SelfMs 'parent self time is null'
        # 極端な大きな所要時間でも decimal オーバーフローを起こさない
        $hugeNode = [pscustomobject]@{ Doc = @{ start_time = '0'; end_time = '79228162514264337593543950335' }; DurationMs = 7.9228162514264338e+31 }
        Assert-True (Test-XRaySlowBorrow $hugeNode 7.9228162514264338e+31) 'huge ms safely evaluated as slow without overflow'
    }
    It '時刻のないトレースで全体行の開始[ms]を空欄にし、所要 0ms の目盛りヘッダは 0ms を重複させない' {
        $hdr = Get-XRayTimelineHeader 0 40
        $labels = @($hdr[8..47] | Where-Object { $null -ne $_ })
        Assert-Equal 1 $labels.Count 'only bucket 0 labeled when TotalMs=0'
        Assert-Equal '0ms' $labels[0] 'first bucket label'
        $m = Get-Model '{"Id":"1-notime","Segments":[{"Document":{"id":"a","name":"svc"}}]}'
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'notime'
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $path = Join-Path $outDir 'notime.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $path
        $sh = (Read-XlsxWorkbook $path).sheets[0]
        $overallRow = @($sh.cells | Where-Object { $_.c -eq 2 -and $_.v -like '全体*' })[0].r
        Assert-True ($overallRow -ge 1) 'overall timeline row found'
        $overallStart = Get-XlsxCell $sh $overallRow 6
        Assert-True ($null -eq $overallStart -or $null -eq $overallStart.v) 'overall start is empty when TraceStart is null'
    }
    It '一覧の AWS コンソール空欄ダッシュ (-, --, –, —)・TSV 生引用符・新見出し・日本語ステータス・タイムスタンプ先頭表記を正しく解析する' {
        $tsv = Join-Path $outDir 'console-real.tsv'
        $enDash = [string][char]0x2013
        $emDash = [string][char]0x2014
        [IO.File]::WriteAllLines($tsv, @(
            "Trace ID`tStatus`tStart time`tStatus code`tResponse time (ms)`tDuration (ms)`tMethod`tURLアドレス`tクライアント IP アドレス",
            "1-67571503-00112233445566778899aa01`tスロットリング`t2025-12-09 20:50:35 (1.5 min ago)`t-`t-`t--`t-`t$enDash`t$emDash",
            "1-67571503-00112233445566778899aa02`t保留中`t2025-12-09 20:50:36 (1.4 min ago)`t200`t12.5`t25`tGET`thttps://example.com/?q=`"foo`" bar`t198.51.100.1",
            "1-67571503-00112233445566778899aa03`t部分的`t2025-12-09 20:50:37 (1.3 min ago)`t200`t20`t30`t`tKeys`t-"
        ))
        $out = Join-Path $outDir 'console-real.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $tsv -OutputPath $out -NoOpen | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'dashes and unquoted TSV quotes are valid'
        $wb = Read-XlsxWorkbook $out
        $s1 = $wb.sheets[0]; $s2 = $wb.sheets[1]
        Assert-Equal 'スロットリング' (Get-XlsxCell $s1 2 3).v 'ja throttle status'
        Assert-Equal '2025-12-09 20:50:35' (Get-XlsxCell $s1 2 4).v 'timestamp-first extracted'
        Assert-Equal '1.5 min ago' (Get-XlsxCell $s1 2 5).v 'age extracted from timestamp-first'
        Assert-True ($null -eq (Get-XlsxCell $s1 2 8)) 'dash HTTP code is null'
        Assert-True ($null -eq (Get-XlsxCell $s1 2 9)) 'dash response time is null'
        Assert-True ($null -eq (Get-XlsxCell $s1 2 10)) 'double-dash duration is null'
        Assert-Equal '' (Get-XlsxCell $s1 2 6).v 'dash method is empty'
        Assert-Equal '' (Get-XlsxCell $s1 2 7).v 'en-dash URL is empty'
        Assert-Equal '' (Get-XlsxCell $s1 2 11).v 'em-dash IP is empty'
        Assert-Equal 'https://example.com/?q="foo" bar' (Get-XlsxCell $s1 3 7).v 'unquoted quotes in TSV preserved'
        Assert-Equal 12.5 (Get-XlsxCell $s1 3 9).v 'Response time (ms) header recognized'
        Assert-Equal 25 (Get-XlsxCell $s1 3 10).v 'Duration (ms) header recognized'
        # 集計シート: ダッシュだけの行は (URLなし) に集計され、"- -" にならず、Throttle がカウントされ、URL="Keys" も壊れない
        $summaryKeys = @($s2.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 1 } | ForEach-Object { $_.v })
        Assert-True ($summaryKeys -contains '(URLなし)') 'dash-only URL grouped as (URLなし)'
        Assert-True ($summaryKeys -contains 'Keys') 'literal URL named Keys handled safely'
        $noUrlRow = @($s2.cells | Where-Object { $_.c -eq 1 -and $_.v -eq '(URLなし)' })[0].r
        Assert-Equal 1 (Get-XlsxCell $s2 $noUrlRow 5).v 'ja throttle counted in Throttle column'
    }
    It 'URL に {id} を含むトレース一覧を Raw data として渡しても 3_FormatTraceList.bat を案内し、角括弧付きパスや重複指定も安全に処理する' {
        $brDir = (New-Item -ItemType Directory -Path (Join-Path $outDir 'dir[1]') -Force).FullName
        $listBrace = Join-Path $brDir 'list_brace.txt'
        [IO.File]::WriteAllLines($listBrace, @(
            "Trace ID`tStatus`tHTTP method`tURL",
            "1-67571503-00112233445566778899aab1`tOK`tGET`thttps://example.com/users/{id}"
        ))
        $log = & (Join-Root 'scripts\XRayTool.ps1') Convert -Path $listBrace -OutputPath (Join-Path $outDir 'brace.xlsx') -NoOpen 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 $LASTEXITCODE
        Assert-True (@($log | Where-Object { $_ -like '*トレース一覧のようです*3_FormatTraceList.bat*' }).Count -eq 1) 'trace list with {id} redirected properly'
        # 角括弧を含むファイル名 + 同一パスの重複指定
        $rawBr = Join-Path $brDir 'trace[01].json'
        Copy-Item -LiteralPath (Join-Root 'samples\sample_trace_fault.json') -Destination $rawBr
        $outBr = Join-Path $outDir 'bracket-dedup.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') Convert -Path @($rawBr, $rawBr) -OutputPath $outBr -NoOpen | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal 2 (Read-XlsxWorkbook $outBr).sheets.Count 'bracket path read and duplicate path deduplicated'
    }
    It '復元先の Excel がロック中でも分かりやすい日本語エラーを返す' {
        $locked = Join-Path $outDir 'locked-restore.xlsx'
        [IO.File]::WriteAllText($locked, 'different content')
        $h = [IO.File]::Open($locked, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $err = ''
            try { & (Join-Root 'scripts\XRayTool.ps1') RestoreBase64 -InputPath (Join-Root 'XRay_Guide.xlsx.base64.txt') -OutputPath $locked -Force }
            catch { $err = $_.Exception.Message }
            Assert-True ($err -like '*Excel で開いている場合は閉じてください*') ("friendly lock message: $err")
        } finally { $h.Dispose() }
    }

    Write-Host '追加回帰テスト (11 回目のレビュー)'
    It '片方だけのサロゲート (\ud83d) を含む JSON を PowerShell 7 でも読み、5.1 と同じ U+FFFD にする (トレース全体を失敗させない)' {
        $bad = [string][char]0xFFFD
        $o = ConvertFrom-JsonText ('{"a":"cut \ud83d","pair":"\ud83d\ude00","k\ud83d":"q\"\\\n\t\/","raw":"x' + [char]0xD83D + '"}')
        Assert-Equal ('cut ' + $bad) $o['a'] 'escaped lone surrogate'
        Assert-Equal ([char]::ConvertFromUtf32(0x1F600)) $o['pair'] 'valid pair kept'
        Assert-Equal ("q`"\`n`t/") $o[('k' + $bad)] 'other escapes, and a property name with a lone surrogate'
        Assert-Equal ('x' + $bad) $o['raw'] 'lone surrogate written as a character'
        # Raw data の Document (文字列) の中の属性にあっても、そのトレースを変換できる
        $doc = '{\"id\":\"a\",\"name\":\"svc\",\"start_time\":1,\"end_time\":2,\"metadata\":{\"default\":{\"msg\":\"cut \\ud83d\"}}}'
        $m = Get-Model ('{"Id":"1-a","Segments":[{"Id":"a","Document":"' + $doc + '"}]}')
        Assert-Equal ('cut ' + $bad) (@(Get-NodeDetailRows $m.Nodes[0] | Where-Object { $_[0] -eq 'metadata.default.msg' })[0][1]) 'attribute kept'
    }
    It '壊れた JSON の理由は日本語で示し、英語の例外や入力の本文をそのまま見せない' {
        foreach ($json in @('{"Id":"secret-value","Segments":[', '{"a":"cut')) {
            $msg = ''
            try { [void](ConvertFrom-JsonText $json) } catch { $msg = $_.Exception.Message }
            Assert-True ($msg -like 'JSON を解析できません*コピーが途中で切れていないか*') ("message: $msg")
            Assert-True ($msg -notlike '*secret-value*' -and $msg -notmatch 'Expected|Parse|end of data') ("no raw exception text: $msg")
        }
    }
    It 'クリップボード自動取り込み: X-Ray と無関係な JSON・プログラムの一部・角括弧で始まる文章は無視し、途中で切れた Raw data だけを知らせる' {
        $clip = @{ Pos = 0; Seq = @('public class A { string s = "x"; }', '{"name":"app","version":"1.0"}', '[注意] 明日の会議は 10 時からです', '{"Id":"1-a","Segments":[{"Id":"b","Document":"{\"id\":\"b\",\"start_time\":1') }
        $stash = Join-Path $outDir 'watch-unrelated'
        $log = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -OutputDir $stash -TraceListDir $stash -PollMs 100 -MaxPolls 4 -ClipboardProvider {
            $v = $clip.Seq[[math]::Min($clip.Pos, 3)]; $clip.Pos++; $v
        } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 3 @($log | Where-Object { $_ -like '*X-Ray のデータではないコピーを無視しました*' }).Count 'unrelated copies ignored'
        Assert-Equal 1 @($log | Where-Object { $_ -like '*Raw data (JSON) として読み取れません*' }).Count 'only the truncated Raw data is reported'
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $stash -File).Count 'nothing saved'
        # 自分で取り込みを指示したとき (Enter / -Once) は、無関係な JSON でも理由を示す
        $log = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $stash -TraceListDir $stash -ClipboardProvider { '{"name":"app"}' } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 1 $LASTEXITCODE 'explicit import fails'
        Assert-Equal 1 @($log | Where-Object { $_ -like '*Raw data (JSON) として読み取れません*' }).Count 'reason shown'
    }
    It 'C# を使えない環境 (ノードの作成・属性の展開・書き出しがすべて PowerShell) でも、同じ入力から同じブックになる' {
        $special = '{"Id":"1-sp","Segments":[{"Id":"a","Document":{"id":"a","name":" padded ","start_time":1765281100.1234567,"end_time":1765281100.75,"http":{"response":{"status":200.0}},' +
            '"annotations":{"b":true,"n":null,"e":"","tiny":1e-7,"huge":1e300,"dec":1.50,"big":12345678901234},' +
            '"metadata":{"default":{"Keys":1,"Count":{"Values":[1,2]},"":{"x":1},"mixed":[1,"two",null,false,2.5],"nested":[{"k":[]},[1,[2]],{}],"ctl":"a\u0001b\tc","lines":"1\n2"}},' +
            '"subsegments":[{"id":"b","name":"DynamoDB","namespace":"aws","start_time":1765281100.2,"end_time":1765281100.3,"fault":true,"cause":"nowhere"},{"id":"c","name":"x","start_time":1765281100.3,"in_progress":true},{"id":"d","name":"y","start_time":1765281100.25,"end_time":1765281100.2}]}}]}'
        $make = {
            param([string]$Path)
            $models = [System.Collections.Generic.List[object]]::new()
            foreach ($s in 'sample_trace_fault.json', 'sample_trace_ok_object_doc.json') { $models.Add([pscustomobject]@{ SheetBase = $s; Model = (Get-Model ([IO.File]::ReadAllText((Join-Root ('samples\' + $s)))) $s) }) }
            $models.Add([pscustomobject]@{ SheetBase = 'special'; Model = (Get-Model $special 'special') })
            [void](Export-XRayTraceWorkbook -Models $models -OutputPath $Path -Buckets 20 -Region 'ap-northeast-1')
            return $models[2].Model.Nodes[0].GetType().Name
        }
        $pNative = Join-Path $outDir 'native-all.xlsx'; $pPure = Join-Path $outDir 'pure-ps-all.xlsx'
        Assert-Equal 'TraceNode' (& $make $pNative) 'C# node type'
        $ready = $script:XlsxSerializerReady
        try { $script:XlsxSerializerReady = $false; Assert-Equal 'PSCustomObject' (& $make $pPure) 'PowerShell node type' } finally { $script:XlsxSerializerReady = $ready }
        $a = Read-XlsxEntries $pNative; $b = Read-XlsxEntries $pPure
        Assert-Equal $a.Count $b.Count 'same parts'
        foreach ($k in $a.Keys) { Assert-Equal (Get-ComparableXml $a[$k]) (Get-ComparableXml $b[$k]) ("same XML: $k") }
        $vals = @{}
        foreach ($r in (Get-NodeDetailRows (Get-Model $special).Nodes[0])) { $vals[$r[0]] = $r[1] }
        Assert-Equal '1.50' $vals['annotations.dec'] 'decimal text kept'
        Assert-Equal '1, two, , false, 2.5' $vals['metadata.default.mixed'] 'flat array joined'
        Assert-Equal '2' $vals['metadata.default.nested[1][1]'] 'nested array expanded'
        Assert-Equal '[]' $vals['metadata.default.nested[0].k'] 'empty array'
        Assert-Equal '{}' $vals['metadata.default.nested[2]'] 'empty object'
    }
    It '文字列として書いた数字に Excel の緑の三角 (数値が文字列として保存されています) を付けない指定を、全シートの使用範囲に書く' {
        $models = [System.Collections.Generic.List[object]]::new()
        $models.Add([pscustomobject]@{ SheetBase = 'syn'; Model = $syn })
        $path = Join-Path $outDir 'ignored-errors.xlsx'
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $path -Buckets 20)
        $e = Read-XlsxEntries $path
        foreach ($n in 1, 2) {
            $x = $e["xl/worksheets/sheet$n.xml"]
            $dim = [regex]::Match($x, '<dimension ref="([^"]+)"/>').Groups[1].Value
            $at = $x.IndexOf('<ignoredErrors><ignoredError sqref="' + $dim + '" numberStoredAsText="1"/></ignoredErrors>')
            Assert-True ($at -gt $x.IndexOf('<pageMargins')) "sheet$n : after pageMargins (schema order)"
            if ($x.Contains('<drawing ')) { Assert-True ($at -lt $x.IndexOf('<drawing ')) "sheet$n : before drawing (schema order)" }
        }
    }
    It 'サマリとエラー欄の文言: 遅い借り受けの件数の条件・サイズ上限の超過・例外の記録がないノードを誤解なく書く' {
        $cellsOf = {
            param($Model, [string]$Name)
            $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name $Name
            [void](Write-TraceSheet $wb $ws $Model 10 (Get-XRayTheme))
            $p = Join-Path $outDir ($Name + '-words.xlsx')
            Save-XlsxWorkbook -Workbook $wb -Path $p
            return (Read-XlsxWorkbook $p).sheets[0]
        }
        $valueOf = { param($Sheet, [string]$Label) (Get-XlsxCell $Sheet (@($Sheet.cells | Where-Object { $_.c -eq 2 -and $_.v -eq $Label })[0].r) 3).v }
        # 合成サンプル: 50 ms 以上の借り受けは 2 件 (90 ms と 65 ms)。数えるのは初期接続の記録がない 1 件だけなので、条件を書く
        $sh = & $cellsOf $syn 'syn'
        Assert-Equal 2 @($syn.Analysis.DbEvents | Where-Object { $_.Category -eq 'DbBorrow' -and $_.DurationMs -ge 50 }).Count 'two borrows of 50 ms or more'
        Assert-Equal '3 件   所要合計 156.4 ms   最大所要 90.0 ms   (うち 50 ms 以上かかり、初期接続の記録がないもの: 1 件)' (& $valueOf $sh 'DB プール借り受け') 'condition stated'
        Assert-Equal 'なし' (& $valueOf $sh 'サイズ上限の超過 (LimitExceeded)') 'LimitExceeded = false'
        $ok = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_ok_object_doc.json')))
        Assert-Equal '(JSON に記載なし)' (& $valueOf (& $cellsOf $ok 'ok') 'サイズ上限の超過 (LimitExceeded)') 'no LimitExceeded in the JSON'
        $ok.LimitExceeded = $true
        Assert-Equal 'あり (一部のセグメントが欠けている可能性があります)' (& $valueOf (& $cellsOf $ok 'cut') 'サイズ上限の超過 (LimitExceeded)') 'LimitExceeded = true'
        # 障害サンプル: 例外の記録がある行とない行
        $sh = & $cellsOf (Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_fault.json')))) 'fault'
        $msgs = @($sh.cells | Where-Object { $_.c -eq 5 -and $_.v -is [string] } | ForEach-Object { $_.v })
        Assert-True ($msgs -contains 'HTTP 502 (例外の記録なし)') 'status only'
        Assert-True ($msgs -contains '(例外の記録なし)') 'nothing recorded'
        Assert-True (@($msgs | Where-Object { $_ -like 'PaymentGatewayError : *' }).Count -eq 1) 'recorded exception'
        Assert-Equal 0 @($msgs | Where-Object { $_ -eq 'Fault' -or $_ -like 'Fault : *' }).Count 'the status is not shown as an exception name'
        # 参照先の例外 ID だけが記録され、その内容が同じトレースに無い
        $sh = & $cellsOf (Get-Model '{"id":"a","name":"svc","start_time":1,"end_time":2,"fault":true,"cause":"ex99","http":{"response":{"status":500}}}') 'causeid'
        Assert-Equal 1 @($sh.cells | Where-Object { $_.v -eq 'HTTP 500 例外 ID ex99 を参照 (このトレースに内容の記録なし)' }).Count 'unresolved exception id'
    }
    It 'トレースマップ: 大文字小文字だけが違うサービスを 1 つの円にまとめず、旧 SDK の名前と複数テーブルの対象も表示する' {
        $json = '{"Id":"T","Segments":[{"Id":"a","Document":{"id":"a","name":"Orders","origin":"AWS::ECS::Container","start_time":1,"end_time":2,"subsegments":[' +
            '{"id":"c","name":"orders","namespace":"remote","start_time":1.1,"end_time":1.2},' +
            '{"id":"d","name":"DynamoDB","namespace":"aws","start_time":1.3,"end_time":1.4,"aws":{"operation":"BatchGetItem","table_names":["Orders","Items"]}},' +
            '{"id":"q","name":"AmazonSQS","namespace":"aws","start_time":1.5,"end_time":1.6}]}},' +
            '{"Id":"b","Document":{"id":"b","parent_id":"c","name":"orders","origin":"AWS::ECS::Container","start_time":1.1,"end_time":1.2}}]}'
        $m = Get-Model $json
        $g = New-XRayTraceMapGraph $m
        Assert-Equal 'Client,Orders,orders,DynamoDB,AmazonSQS' (($g.Nodes | ForEach-Object { $_.Name }) -join ',') 'Orders and orders are separate services'
        Assert-Equal 'AWS::SQS::Queue' $g.Nodes[4].Type 'type of an old SDK name'
        Assert-Equal 'BatchGetItem (Orders, Items)' (Get-Node $m 'd').Resource 'table_names'
    }
    It '折り返しは、枠が 1 文字より狭くても必ず進み (無限ループにしない)、文字を失わない' {
        $lone = [string][char]0xDE00
        foreach ($s in @(('a' + $lone), ($lone + $lone + 'b'), ('x' + [char]0xD83D + 'y' + $lone), [char]::ConvertFromUtf32(0x1F600), 'abc')) {
            foreach ($w in 1.0, 13.0, 20.0) { Assert-True (((Split-XRayMapText $s 7.5 $w) -join '') -ceq $s) ('width {0}' -f $w) }
        }
        $none = Split-XRayMapText '' 7.5 100
        Assert-Equal 0 $none.Count 'empty text has no lines'
    }
    It '一覧の見出しは、空白の有無や表記の違い (トレースのステータス・期間・レスポンス時間など) があっても列名で読む' {
        $txt = Join-Path $outDir 'header-variants.txt'; $out = Join-Path $outDir 'header-variants.xlsx'
        [IO.File]::WriteAllText($txt, ("トレース  ID`tトレースのステータス`t期間`tレスポンス時間`tHTTPメソッド`tURLアドレス`r`n" +
            "1-67571503-00112233445566778899aab1`t障害`t2.5 s`t12 ms`tPOST`thttps://example.com/a`r`n"), (New-Object Text.UTF8Encoding($false)))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $txt -OutputPath $out -NoOpen *>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'read by the header'
        $sh = (Read-XlsxWorkbook $out).sheets[0]
        Assert-Equal '障害' (Get-XlsxCell $sh 2 3).v 'status'
        Assert-Equal 12.0 (Get-XlsxCell $sh 2 9).v 'response time'
        Assert-Equal 2500.0 (Get-XlsxCell $sh 2 10).v 'duration'
        Assert-Equal 'POST' (Get-XlsxCell $sh 2 6).v 'method'
    }
    It '設定の数値が数字でないときは項目名を示し、ドライブ名のない絶対パスは PowerShell のカレントのドライブを基準にする' {
        $tool = (New-Item -ItemType Directory -Path (Join-Path $outDir 'bad-config')).FullName
        Copy-Item -LiteralPath (Join-Root 'scripts') -Destination $tool -Recurse
        [IO.File]::WriteAllText((Join-Path $tool 'config.psd1'), "@{ TimelineBuckets = 'many' }")
        $msg = ''
        try { & (Join-Path $tool 'scripts\XRayTool.ps1') Convert -InputDir (Join-Root 'samples') -NoOpen } catch { $msg = $_.Exception.Message }
        Assert-True ($msg -like '*TimelineBuckets*数値を指定*many*') ("message: $msg")
        if ([IO.Path]::DirectorySeparatorChar -eq '\') {
            Push-Location $outDir
            try { Assert-Equal ([IO.Path]::GetPathRoot($outDir) + 'x\a.xlsx') (Resolve-ToolPath '\x\a.xlsx') 'root of the current drive' } finally { Pop-Location }
        }
    }
    It '裏で先に動かす処理 (XRayTool.ps1 WarmUp) は、どの部分もエラーなく終わり、何も出力しない' {
        foreach ($part in 'Map', 'Book', 'List') {
            $shell = [powershell]::Create([Management.Automation.Runspaces.InitialSessionState]::CreateDefault2())
            try {
                [void]$shell.AddCommand((Join-Root 'scripts\XRayTool.ps1')).AddParameter('Action', 'WarmUp').AddParameter('Part', $part)
                $written = @($shell.Invoke())
                Assert-Equal 0 $written.Count ($part + ': output')
                Assert-Equal '' (@($shell.Streams.Error | ForEach-Object { [string]$_ }) -join ' / ') ($part + ': errors')
                Assert-Equal 0 $shell.Streams.Warning.Count ($part + ': warnings')
            } finally { $shell.Dispose() }
        }
    }
    It '新しいプロセスでの変換 (C# のコンパイルと関数の初回を裏で並行して行う) は、裏の処理なしで作ったブックと同じ内容になる。ストリームにも同じものを書ける' {
        $exe = (Get-Process -Id $PID).Path
        $out = Join-Path $outDir 'fresh-process.xlsx'
        $files = @('sample_trace_fault.json', 'sample_trace_front_back_db_synthetic.json', 'sample_trace_java_db_synthetic.json')
        & $exe -NoProfile -ExecutionPolicy Bypass -File (Join-Root 'scripts\XRayTool.ps1') Convert (Join-Root ('samples\' + $files[0])) (Join-Root ('samples\' + $files[1])) (Join-Root ('samples\' + $files[2])) -OutputPath $out -NoOpen
        Assert-Equal 0 $LASTEXITCODE 'exit code'
        $models = [System.Collections.Generic.List[object]]::new()
        foreach ($f in $files) { $models.Add([pscustomobject]@{ SheetBase = [IO.Path]::GetFileNameWithoutExtension($f); Model = (Get-Model ([IO.File]::ReadAllText((Join-Root ('samples\' + $f)))) $f) }) }
        $cfg = Get-ToolConfig
        $stream = [IO.MemoryStream]::new()
        [void](Export-XRayTraceWorkbook -Models $models -Buckets ([int]$cfg.TimelineBuckets) -Region ([string]$cfg.Region) -Stream $stream)
        $same = Join-Path $outDir 'same-process.xlsx'
        [IO.File]::WriteAllBytes($same, $stream.ToArray())
        $fresh = Read-XlsxEntries $out; $here = Read-XlsxEntries $same
        Assert-Equal $here.Count $fresh.Count 'same entry count'
        foreach ($k in $here.Keys) { Assert-Equal (Get-ComparableXml $here[$k]) (Get-ComparableXml $fresh[$k]) ("same content: $k") }
    }
    It '裏のコンパイルが失敗したときは、使うときにコンパイルし直す' {
        $exe = (Get-Process -Id $PID).Path
        $probe = Join-Path $outDir 'native-retry.ps1'
        $dir = (Join-Root 'scripts').Replace("'", "''")
        [IO.File]::WriteAllText($probe, (@(
            ". '$dir\XRayTool.ps1'",
            '$good = $script:XlsxSerializerSource; $script:XlsxSerializerSource = ''this is not C#''',
            'Start-XRayNativeCompile; $started = $null -ne $script:XRayNativeJob',
            '$script:XlsxSerializerSource = $good',
            ". '$dir\XRayCore.ps1'",
            '$o = ConvertFrom-JsonText ''{"a":[7]}''',
            '$result = ''{0}|{1}|{2}|{3}'' -f $started, $o[''a''][0], (Initialize-XlsxSerializer), ($null -eq $script:XRayNativeJob)',
            'if ($result -ne ''True|7|True|True'') { throw "Native retry failed: $result" }'
        ) -join "`r`n"), (New-Object Text.UTF8Encoding($true)))
        # 標準出力のパイプを作れない実行環境でも、子プロセス自身で検証した結果を終了コードで受け取れる。
        & $exe -NoProfile -ExecutionPolicy Bypass -File $probe
        Assert-Equal 0 $LASTEXITCODE 'started in the background, then compiled again after the failure'
    }
    It 'XRayTool.ps1 BuildGuide が Excel 互換のテーブル名でガイドブックを生成でき、配布ファイルと一致する' {
        $guideOut = Join-Path $outDir 'guide-rebuilt.xlsx'
        & (Join-Root 'scripts\XRayTool.ps1') BuildGuide -OutputPath $guideOut | Out-Null
        Assert-Equal 0 $LASTEXITCODE
        $wb = Read-XlsxWorkbook $guideOut
        Assert-Equal '使い方,フィルタ式,調査の観点,出力シートの見方' (@($wb.sheets | ForEach-Object { $_.name }) -join ',') 'guide sheet names'
        Assert-Equal 'GuideUsage' $wb.sheets[0].tables[0].name 'valid table name (not A1 cell ref)'
        Assert-Equal 'GuideFilter' $wb.sheets[1].tables[0].name 'filter table name'
        Assert-Equal 'GuideView' $wb.sheets[2].tables[0].name 'view table name'
        Assert-Equal 'GuideOutput' $wb.sheets[3].tables[0].name 'output table name'
        $eShip = Read-XlsxEntries (Join-Root 'XRay_Guide.xlsx')
        $eRebuilt = Read-XlsxEntries $guideOut
        Assert-Equal $eShip.Count $eRebuilt.Count 'guide entry count matches shipped XRay_Guide.xlsx'
        foreach ($k in $eShip.Keys) {
            Assert-True $eRebuilt.ContainsKey($k) ("missing guide entry: $k")
            Assert-Equal $eShip[$k] $eRebuilt[$k] ("guide XML matches shipped: $k")
        }
    }

    Write-Host '追加回帰テスト (13 回目のレビュー)'
    It '親の無い呼び出しセグメント (DB / 外部 HTTP) が子サブセグメントを持っても自己ループや X=0 への矢印を作らない' {
        $json = '{"Id":"1-67571584-5e1f00c0ffee000000000099","Duration":0.1,"Segments":[{"Id":"s1","Document":{"id":"s1","name":"orderdb","trace_id":"1-67571584-5e1f00c0ffee000000000099","start_time":1000.0,"end_time":1000.1,"namespace":"remote","sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"s2","name":"orderdb","start_time":1000.01,"end_time":1000.09,"namespace":"remote","sql":{"sanitized_query":"SELECT 1"}}]}}]}'
        $m = Get-Model $json
        $g = New-XRayTraceMapGraph $m
        Assert-Equal 2 $g.Nodes.Count 'Client + orderdb only'
        Assert-Equal 1 $g.Edges.Count 'single edge Client -> orderdb (no self-loop)'
        Assert-Equal 0 $g.Edges[0].From 'from Client'
        Assert-Equal 1 $g.Edges[0].To 'to orderdb'
        Assert-Equal 1 $g.Nodes[1].Count 'not double-counted'
        Assert-Equal 100.0 ([math]::Round($g.Nodes[1].TotalMs, 3)) 'outer duration only'
        $dbClient = @($g.Parts | Where-Object { $_.Key -eq 'DbClient' })[0]
        Assert-Equal 100.0 ([math]::Round($dbClient.Ms, 3)) 'all self time attributed to DbClient'
        Assert-Equal 1 $g.Parts.Count 'no Net leak'
        $lay = Get-XRayTraceMapLayout $g
        Assert-Equal 1 $lay.Paths.Count 'single path'
        foreach ($cmd in $lay.Paths[0].Commands) {
            for ($k = 1; $k -lt $cmd.Count; $k += 2) { Assert-True ($cmd[$k] -gt 0) ('path X stays positive: ' + ($cmd -join ',')) }
        }
    }
    It '凡例キャッシュは PowerShell 経路と C# 経路を切り替えても図形の型不整合で落ちない' {
        $m = Get-Model ([IO.File]::ReadAllText((Join-Root 'samples\sample_trace_java_db_synthetic.json')))
        $g = New-XRayTraceMapGraph $m
        $T = Get-XRayTheme
        $saved = $script:XlsxSerializerReady
        try {
            $script:XlsxSerializerReady = $false
            $wb1 = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
            $script:XlsxSerializerReady = $false
            $ws1 = Add-XlsxWorksheet $wb1 'ps'
            [void](Write-XRayTraceMapSection $ws1 $g 5 54 $T)
            Save-XlsxWorkbook -Workbook $wb1 -Stream ([IO.MemoryStream]::new()) -ForcePowerShell
            $script:XlsxSerializerReady = $null
            [void](Initialize-XlsxSerializer)
            $wb2 = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
            $ws2 = Add-XlsxWorksheet $wb2 'cs'
            [void](Write-XRayTraceMapSection $ws2 $g 5 54 $T)
            Save-XlsxWorkbook -Workbook $wb2 -Stream ([IO.MemoryStream]::new())
        } finally {
            $script:XlsxSerializerReady = $saved
        }
        Assert-True $true 'switched cleanly from PS fallback cache to native C# serializer'
    }
    It '円柱の状態分割で極小割合があっても各状態のスライス色と配列長がずれない' {
        $pieces = Get-XRayMapCylinderOutline 100.0 100.0 30.0 35.0 7.0 ([double[]]@(0.9999999999999999, 1e-17, 1e-17))
        Assert-Equal 3 $pieces.Count '1-to-1 alignment with shares'
    }
    It 'DynamoDB の table_names・Amazon DynamoDB・空白の db.statement・OTel 新属性・孤立推論 DB セグメントを正しく分類する' {
        $m = Get-Model ('{"Segments":[{"Document":{"id":"s1","name":"app","origin":"AWS::ECS::Container","start_time":0,"end_time":1,"subsegments":[' +
            '{"id":"d1","name":"custom-ddb","namespace":"aws","start_time":0.1,"end_time":0.2,"aws":{"operation":"BatchGetItem","table_names":["Orders","Items"]},"subsegments":[' +
                '{"id":"d2","name":"custom-ddb","namespace":"aws","start_time":0.11,"end_time":0.15,"aws":{"operation":"BatchGetItem","table_names":["Users"]}}]},' +
            '{"id":"d3","name":"Amazon DynamoDB","namespace":"aws","start_time":0.2,"end_time":0.3,"aws":{"operation":"GetItem"}},' +
            '{"id":"b1","name":"pool-wait","start_time":0.3,"end_time":0.4,"metadata":{"default":{"db.system.name":"postgresql","db.operation.name":"getConnection","db.query.text":"   ","code.namespace":"com.zaxxer.hikari.HikariDataSource","code.function.name":"getConnection"}}}]}},' +
            '{"Document":{"id":"inf1","name":"orphan-rds","inferred":true,"origin":"Database::SQL","start_time":0.5,"end_time":0.6}}]}')
        Assert-Equal 'DbQuery' (Get-Node $m 'd1').Category 'table_names triggers DbQuery'
        Assert-Equal 'DbQuery' (Get-Node $m 'd2').Category 'nested different table_names'
        Assert-Equal 'DbQuery' (Get-Node $m 'd3').Category 'Amazon DynamoDB with space'
        Assert-Equal 'DbBorrow' (Get-Node $m 'b1').Category 'blank db.query.text does not override DbBorrow; OTel code.function.name & db.operation.name recognized'
        Assert-Equal 'DbQuery' (Get-Node $m 'inf1').Category 'orphan inferred Database::SQL segment'
        Assert-Equal 4 $m.Analysis.Stats['DbQuery'].Events 'd1, d2 (different table_names), d3, inf1 are 4 distinct DB queries'
    }
    It '整形済み配列 JSON の長いインデント・X-Ray キー誤検知防止・config.psd1 の動的式拒否を正しく扱う' {
        $spaced = "Raw data`r`n[`r`n                    {`"id`":`"a`",`"start_time`":1,`"end_time`":2},`r`n                    {`"id`":`"b`",`"start_time`":2,`"end_time`":3}`r`n] [Copy]"
        $extracted = Get-XRayClipboardJsonText $spaced
        Assert-True ($extracted.StartsWith('[') -and $extracted.EndsWith(']')) ('outer brackets preserved: ' + $extracted)
        $arr = ConvertFrom-JsonText $extracted
        Assert-Equal 2 $arr.Count 'both array elements parsed'
        Assert-True (-not (Test-XRayRawDataText '{"myDocument": 1, "custom_start_time": 2}')) 'non-X-Ray suffix keys ignored'
        Assert-True (Test-XRayRawDataText '{"Id": "1-675714fb-3a1b2c3d4e5f60718293a4b5", "Duration": 0.5') 'truncated Raw data with X-Ray Id detected'
        Assert-True (Test-XRayRawDataText '{"LimitExceeded": false') 'truncated Raw data with LimitExceeded detected'
        $badCfg = Join-Path $outDir 'dynamic-config.psd1'
        [IO.File]::WriteAllText($badCfg, '@{ Region = (Get-Date) }', [Text.UTF8Encoding]::new($false))
        $cfgErr = ''
        try { [void](Read-ToolDataFile -Path $badCfg) } catch { $cfgErr = $_.Exception.Message }
        Assert-True ($cfgErr -like '*定数*') ('dynamic expression rejected in Japanese: ' + $cfgErr)
    }
    It 'トレース一覧: 不正 ID 行では他列の空欄警告や二重計上を出さず、既存 Age を上書きしない' {
        $tsvPath = Join-Path $outDir 'bad-id-row.tsv'
        $outXlsx = Join-Path $outDir 'bad-id-row.xlsx'
        [IO.File]::WriteAllText($tsvPath, (@(
            "Trace ID`tResponse code`tResponse time",
            "1-675714fb-3a1b2c3d4e5f60718293a4b5`t200`t12 ms",
            '""' + "`t" + '""' + "`t" + '""',
            "TOTAL`tnot-a-code`tnot-a-time"
        ) -join "`r`n"), [Text.UTF8Encoding]::new($false))
        $warns = @()
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $tsvPath -OutputPath $outXlsx -NoOpen -Force -WarningVariable warns 3>&1 | Out-Null
        Assert-Equal 3 $LASTEXITCODE 'partial failure exit code 3'
        $warnText = ($warns | ForEach-Object { [string]$_ }) -join "`n"
        Assert-True ($warnText -notlike '*空欄として扱います*') ('no per-column warning for dropped bad-ID row: ' + $warnText)
        Assert-True ($warnText -like '*1 件ありました*') ('counted once, not triple-counted: ' + $warnText)
        # 見出しなし一覧: 既に Age がある行で "(2025-12-09 20:50:35)" のような括弧だけ時刻が出ても Age を消さない
        $headless = Join-Path $outDir 'headless-age.txt'
        $outHeadless = Join-Path $outDir 'headless-age.xlsx'
        [IO.File]::WriteAllText($headless, "1-675714fb-3a1b2c3d4e5f60718293a4b5`tOK`t3 min ago`t(2025-12-09 20:50:35)`t200`t12 ms`t15 ms`tGET`t/ok", [Text.UTF8Encoding]::new($false))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $headless -OutputPath $outHeadless -NoOpen -Force | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'headless ok'
        $sh = (Read-XlsxWorkbook $outHeadless).sheets[0]
        Assert-Equal '3 min ago' (Get-XlsxCell $sh 2 5).v 'existing Age preserved'
        Assert-Equal '2025-12-09 20:50:35' (Get-XlsxCell $sh 2 4).v 'timestamp extracted'
    }
    It 'XlsxRowBlockBuilder (C#) と Pure PowerShell パスが LinkFormula・混在型・長い文字列を含め同一の XML を生成する' {
        $makeBook = {
            param([switch]$ForcePs)
            $saved = $script:XlsxSerializerReady
            if ($ForcePs) { $script:XlsxSerializerReady = $false }
            try {
                $wb = New-XlsxWorkbook
                $ws = Add-XlsxWorksheet $wb 'S'
                $rows = [System.Collections.Generic.List[object]]::new()
                $rows.Add(@('ID', 'Num', 'Mix', 'Bool', 'Long'))
                $rows.Add(@((New-XRayLinkFormula 'https://example.com/?a=1&b=2' 'L1'), 12.5, 42, $true, ("a`x01b" + ('x' * 32010))))
                $rows.Add(@('plain', $null, 'text', $false, 'ok'))
                [void](Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(0))
                $ms = [IO.MemoryStream]::new()
                Save-XlsxWorkbook -Workbook $wb -Stream $ms -ForcePowerShell:$ForcePs
                $p = Join-Path $outDir ('rb-' + $(if ($ForcePs) { 'ps' } else { 'cs' }) + '.xlsx')
                [IO.File]::WriteAllBytes($p, $ms.ToArray())
                return (Read-XlsxEntries $p)
            } finally { $script:XlsxSerializerReady = $saved }
        }
        $csEntries = & $makeBook
        $psEntries = & $makeBook -ForcePs
        Assert-Equal $psEntries.Count $csEntries.Count 'entry count'
        foreach ($k in $psEntries.Keys) { Assert-Equal $psEntries[$k] $csEntries[$k] ("identical XML: $k") }
    }

    Write-Host '追加回帰テスト (14 回目のレビュー)'
    It '親の無い呼び出しセグメント配下の入れ子サブセグメント・推論セグメントを二重計上せず、StripParts も安全に描画する' {
        $tid = '1-67571584-5e1f00c0ffee000000000141'
        $json = '{"Id":"' + $tid + '","Duration":0.2,"Segments":[' +
            '{"Id":"s1","Document":{"id":"s1","name":"orderdb","trace_id":"' + $tid + '","start_time":1000.0,"end_time":1000.2,"namespace":"remote","sql":{"sanitized_query":"SELECT 1"},' +
                '"subsegments":[{"id":"s2","name":"orderdb","start_time":1000.02,"end_time":1000.18,"namespace":"remote","sql":{"sanitized_query":"SELECT 1"}}]}},' +
            '{"Id":"inf1","Document":{"id":"inf1","parent_id":"s2","inferred":true,"name":"orderdb","origin":"Database::SQL","trace_id":"' + $tid + '","start_time":1000.03,"end_time":1000.17,"sql":{"sanitized_query":"SELECT 1"}}}' +
        ']}'
        $m = Get-Model $json
        Assert-Equal 1 $m.Analysis.Stats['DbQuery'].Events 'outer call segment, nested subsegment, and inferred segment counted as 1 DB query'
        Assert-True ((Get-Node $m 's2').Note -like '*外側のDBクエリ (No.1) に含まれる処理*') ('nested subsegment note: ' + (Get-Node $m 's2').Note)
        Assert-True ((Get-Node $m 'inf1').Note -like '*外側のDBクエリ (No.1) に含まれる処理*') ('inferred segment note: ' + (Get-Node $m 'inf1').Note)
        $g = New-XRayTraceMapGraph $m
        Assert-Equal 2 $g.Nodes.Count 'Client + orderdb'
        Assert-Equal 1 $g.Nodes[1].Count 'orderdb count is 1 (not double-counted by inferred segment)'
        Assert-Equal 200.0 ([math]::Round($g.Nodes[1].TotalMs, 3)) 'orderdb duration is 200 ms'
        Assert-Equal 1 $g.Edges.Count 'single edge Client -> orderdb'
        Assert-Equal 1 $g.Parts.Count 'only DbClient part (no Net leak)'
        Assert-Equal 'DbClient' $g.Parts[0].Key 'DbClient part key'
        Assert-Equal 200.0 ([math]::Round($g.Parts[0].Ms, 3)) 'all 200 ms self time in DbClient'
        $lay = Get-XRayTraceMapLayout $g
        Assert-Equal 1 $lay.Nodes[1].StripParts.Count 'DB strip part rendered without null error'
    }
    It '例外の type 省略時にステータス名を例外型と誤表示せず、空白付き cause 参照 ID も解決する' {
        $json = '{"Id":"1-ex","Segments":[{"Document":{"id":"a","name":"svc","start_time":1,"end_time":2,"cause":{"exceptions":[{"id":"ex01","message":"timeout occurred"}]},' +
            '"subsegments":[{"id":"b","name":"sub-fault","start_time":1.1,"end_time":1.5,"fault":true,"cause":"  ex01  "},' +
            '{"id":"c","name":"sub-notype","start_time":1.5,"end_time":1.9,"fault":true,"cause":{"exceptions":[{"message":"raw failure"}]}}]}}]}'
        $m = Get-Model $json
        $wb = New-XlsxWorkbook; $ws = Add-XlsxWorksheet -Workbook $wb -Name 'ex'
        [void](Write-TraceSheet $wb $ws $m 10 (Get-XRayTheme))
        $p = Join-Path $outDir 'ex-typeless.xlsx'
        Save-XlsxWorkbook -Workbook $wb -Path $p
        $sh = (Read-XlsxWorkbook $p).sheets[0]
        $msgs = @($sh.cells | Where-Object { $_.c -eq 5 -and $_.v -is [string] } | ForEach-Object { $_.v })
        Assert-True ($msgs -contains '(例外の種類記載なし) : timeout occurred') 'OK node with type-less exception shows placeholder'
        Assert-True ($msgs -contains '(例外の種類記載なし) : timeout occurred (cause 参照: ex01)') 'trimmed cause reference ID resolved'
        Assert-True ($msgs -contains '(例外の種類記載なし) : raw failure') 'Fault node with type-less exception does not show Fault as exception type'
        Assert-Equal 0 @($msgs | Where-Object { $_ -like 'OK :*' -or $_ -like 'Fault :*' }).Count 'status never used as exception type'
    }
    It '空白のみの SQL 属性フォールバック・Agroal/db.namespace 分類・サロゲート境界の 32000 文字切り詰め冪等性と C#/PS 一致を守る' {
        $emoji = [char]::ConvertFromUtf32(0x1F600)
        $longSurrogate = ('x' * 31999) + $emoji + 'tail'
        $json = '{"Id":"1-edge","Segments":[{"Document":{"id":"root","name":"app","origin":"AWS::ECS::Container","start_time":0,"end_time":1,' +
            '"metadata":{"default":{"long_val":"' + $longSurrogate + '"}},' +
            '"subsegments":[' +
                '{"id":"q1","name":"rds","namespace":"remote","start_time":0.1,"end_time":0.2,"sql":{"sanitized_query":"   ","url":"jdbc:postgresql://db.example.com:5432/app"}},' +
                '{"id":"q2","name":"otel-q","namespace":"remote","start_time":0.2,"end_time":0.3,"metadata":{"default":{"db.query.text":" \t ","db.statement":"SELECT 42"}}},' +
                '{"id":"b1","name":"io.quarkus.agroal.runtime.DataSource.getConnection","start_time":0.3,"end_time":0.4},' +
                '{"id":"c1","name":"connect","start_time":0.31,"end_time":0.35,"metadata":{"default":{"db.namespace":"orders_db"}}}' +
            ']}}]}'
        $pCs = Join-Path $outDir 'edge-cs.xlsx'; $pPs = Join-Path $outDir 'edge-ps.xlsx'
        $mCs = Get-Model $json 'edge'
        Assert-Equal 'jdbc:postgresql://db.example.com:5432/app' (Get-Node $mCs 'q1').Resource 'blank sanitized_query falls back to sql.url'
        Assert-Equal 'SELECT 42' (Get-Node $mCs 'q2').Resource 'blank db.query.text falls back to db.statement'
        Assert-Equal 'DbBorrow' (Get-Node $mCs 'b1').Category 'Agroal pool recognized as DbBorrow'
        Assert-Equal 'DbConnect' (Get-Node $mCs 'c1').Category 'OTel db.namespace provides DB context for connect'
        [void](Export-XRayTraceWorkbook -Models @([pscustomobject]@{ SheetBase = 'edge'; Model = $mCs }) -OutputPath $pCs -Buckets 20)
        $saved = $script:XlsxSerializerReady
        try {
            $script:XlsxSerializerReady = $false
            $mPs = Get-Model $json 'edge'
            [void](Export-XRayTraceWorkbook -Models @([pscustomobject]@{ SheetBase = 'edge'; Model = $mPs }) -OutputPath $pPs -Buckets 20 -ForcePowerShell)
        } finally { $script:XlsxSerializerReady = $saved }
        $eCs = Read-XlsxEntries $pCs; $ePs = Read-XlsxEntries $pPs
        foreach ($k in $eCs.Keys) { Assert-Equal (Get-ComparableXml $ePs[$k]) (Get-ComparableXml $eCs[$k]) ("C#/PS parity on edge trace: $k") }
        $sh = (Read-XlsxWorkbook $pCs).sheets[1]
        $expectedTrunc = ('x' * 31999) + '...(truncated)'
        $longCells = @($sh.cells | Where-Object { $_.c -eq 9 -and $_.v -is [string] -and $_.v.Length -gt 32000 })
        Assert-Equal 1 $longCells.Count 'long detail value written'
        Assert-True ($longCells[0].v -ceq $expectedTrunc) 'no 4-dot double truncation on surrogate boundary'
    }
    It 'Set-XlsxStyle / Set-XlsxBorder に空の -Rows @() を渡しても無効な行 0 操作や MaxCol 変更を起こさない' {
        $wb = New-XlsxWorkbook
        $ws = Add-XlsxWorksheet $wb 'EmptyRows'
        Set-XlsxCell -Sheet $ws -Row 1 -Col 2 -Value 'ok' -AsText
        $opsBefore = $ws.StyleOps.Count
        Set-XlsxStyle -Sheet $ws -Rows @() -C1 1 -C2 50 -Bold $true
        Set-XlsxBorder -Sheet $ws -Rows @() -C1 1 -C2 50 -EdgeMask 8 -Style 'thin' -Color 0
        Assert-Equal $opsBefore $ws.StyleOps.Count 'empty -Rows adds no StyleOp'
        Assert-Equal 0 $ws.BorderOps.Count 'empty -Rows adds no BorderOp'
        Assert-Equal 2 $ws.MaxCol 'MaxCol not expanded to 50 by empty -Rows'
    }
    It 'トレース一覧: タイムゾーン括弧 (UTC/JST)・日本語時間単位・クエリのみ URL・新列見出しの再読込を正しく処理する' {
        $tsv = Join-Path $outDir 'tz-ja-units.tsv'
        $out1 = Join-Path $outDir 'tz-ja-units.xlsx'
        [IO.File]::WriteAllLines($tsv, @(
            "Trace ID`tStatus`tTimestamp`tResponse code`tResponse time`tDuration`tMethod`tURL",
            "1-67571503-00112233445566778899ab01`tOK`t2025-12-09 20:50:35 (UTC)`t200`t125 ミリ秒`t1.5 秒`tGET`t?page=1",
            "1-67571503-00112233445566778899ab02`tOK`t2025-12-09 20:50:36 (JST)`t200`t500 マイクロ秒`t0.5 分`t`t?only=query",
            "1-67571503-00112233445566778899ab03`tOK`t2025-12-09 20:50:37 (UTC+09:00)`t200`t2 seconds`t1 minute`tPOST`t/items?sort=asc"
        ), [Text.UTF8Encoding]::new($true))
        $warns = @()
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $tsv -OutputPath $out1 -NoOpen -Force -WarningVariable warns 3>&1 | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'no warnings or invalid rows'
        Assert-Equal 0 $warns.Count 'zero warnings for ja time units'
        $wb = Read-XlsxWorkbook $out1
        $s1 = $wb.sheets[0]; $s2 = $wb.sheets[1]
        Assert-Equal '経過時間(Age)' (Get-XlsxCell $s1 1 5).v 'updated Age header'
        Assert-Equal '所要時間(Duration)[ms]' (Get-XlsxCell $s1 1 10).v 'updated Duration header'
        Assert-Equal '2025-12-09 20:50:35 (UTC)' (Get-XlsxCell $s1 2 4).v 'UTC kept in Timestamp'
        Assert-Equal '' (Get-XlsxCell $s1 2 5).v 'UTC not misparsed as Age'
        Assert-Equal '2025-12-09 20:50:36 (JST)' (Get-XlsxCell $s1 3 4).v 'JST kept in Timestamp'
        Assert-Equal '' (Get-XlsxCell $s1 3 5).v 'JST not misparsed as Age'
        Assert-Equal '2025-12-09 20:50:37 (UTC+09:00)' (Get-XlsxCell $s1 4 4).v 'UTC+09:00 kept in Timestamp'
        Assert-Equal '' (Get-XlsxCell $s1 4 5).v 'UTC+09:00 not misparsed as Age'
        Assert-Equal 125.0 (Get-XlsxCell $s1 2 9).v '125 ミリ秒 -> 125 ms'
        Assert-Equal 1500.0 (Get-XlsxCell $s1 2 10).v '1.5 秒 -> 1500 ms'
        Assert-Equal 0.5 (Get-XlsxCell $s1 3 9).v '500 マイクロ秒 -> 0.5 ms'
        Assert-Equal 30000.0 (Get-XlsxCell $s1 3 10).v '0.5 分 -> 30000 ms'
        Assert-Equal 2000.0 (Get-XlsxCell $s1 4 9).v '2 seconds -> 2000 ms'
        Assert-Equal 60000.0 (Get-XlsxCell $s1 4 10).v '1 minute -> 60000 ms'
        $sumKeys = @($s2.cells | Where-Object { $_.r -gt 1 -and $_.c -eq 1 } | ForEach-Object { $_.v })
        Assert-True ($sumKeys -contains 'GET (URLなし)') 'GET + query-only URL grouped as GET (URLなし)'
        Assert-True ($sumKeys -contains '(URLなし)') 'no method + query-only URL grouped as (URLなし)'
        Assert-True ($sumKeys -contains 'POST /items') 'POST /items?sort=asc grouped as POST /items'
        # 出力見出し「経過時間(Age)」「所要時間(Duration)[ms]」のまま再読込できること、見出しなしでも (UTC) が Age にならないこと
        $reimport = Join-Path $outDir 'reimport.tsv'
        $out2 = Join-Path $outDir 'reimport.xlsx'
        [IO.File]::WriteAllLines($reimport, @(
            "トレースID`tステータス`tタイムスタンプ`t経過時間(Age)`tレスポンスタイム[ms]`t所要時間(Duration)[ms]",
            "1-67571503-00112233445566778899ab04`tOK`t2025-12-09 21:00:00`t3分前`t10.5`t22.5"
        ), [Text.UTF8Encoding]::new($true))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $reimport -OutputPath $out2 -NoOpen -Force | Out-Null
        Assert-Equal 0 $LASTEXITCODE 'reimport with output headers succeeded'
        $rs = (Read-XlsxWorkbook $out2).sheets[0]
        Assert-Equal '3分前' (Get-XlsxCell $rs 2 5).v 'Age preserved on reimport'
        Assert-Equal 22.5 (Get-XlsxCell $rs 2 10).v 'DurationMsNumber preserved on reimport'
        $hl = Join-Path $outDir 'hl-tz.txt'; $outHl = Join-Path $outDir 'hl-tz.xlsx'
        [IO.File]::WriteAllText($hl, "1-67571503-00112233445566778899ab05`tOK`t2025-12-09 20:50:35 (UTC)`t200`t10 ms`t20 ms`tGET`t/tz", [Text.UTF8Encoding]::new($true))
        & (Join-Root 'scripts\XRayTool.ps1') FormatList -InputPath $hl -OutputPath $outHl -NoOpen -Force | Out-Null
        $hls = (Read-XlsxWorkbook $outHl).sheets[0]
        Assert-Equal '2025-12-09 20:50:35 (UTC)' (Get-XlsxCell $hls 2 4).v 'headless UTC kept in Timestamp'
        Assert-Equal '' (Get-XlsxCell $hls 2 5).v 'headless Age remains empty'
    }
    It '100 文字超のカスタム trace_id 重複通知と、全スクリプト UTF-8 BOM・BAT CRLF/%*・配布ガイド Base64 整合を満たす' {
        $longId = 'custom-trace-' + ('a' * 110)
        $clipDir = Join-Path $outDir 'long-id-clip'
        $j1 = '{"id":"s1","trace_id":"' + $longId + '","name":"svc","start_time":1,"end_time":2}'
        $j2 = '{"id":"s1","trace_id":"' + $longId + '","name":"svc","start_time":1,"end_time":3}'
        [void](& (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $clipDir -TraceListDir $clipDir -ClipboardProvider { $j1 } 6>&1)
        $log2 = & (Join-Root 'scripts\XRayTool.ps1') SaveClipboard -Once -OutputDir $clipDir -TraceListDir $clipDir -ClipboardProvider { $j2 } 6>&1 | ForEach-Object { "$_" }
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $clipDir -Filter '*.json' -File).Count 'two distinct files saved'
        Assert-Equal 1 @($log2 | Where-Object { $_ -like '*同じトレース ID で内容の異なるファイルがあります*' }).Count 'same truncated stem warning shown'
        foreach ($ps1 in @(Get-ChildItem -LiteralPath (Join-Root 'scripts') -Filter '*.ps1' -File) + @(Get-Item -LiteralPath (Join-Root 'tests\Run-Tests.ps1'))) {
            $b = [IO.File]::ReadAllBytes($ps1.FullName)
            Assert-True ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) ('UTF-8 BOM required: ' + $ps1.Name)
        }
        foreach ($bat in @(Get-ChildItem -LiteralPath (Get-ToolRoot) -Filter '*.bat' -File)) {
            $raw = [IO.File]::ReadAllText($bat.FullName)
            Assert-True ($raw -notmatch '(?<!\r)\n') ('CRLF required in bat: ' + $bat.Name)
        }
        foreach ($clipBat in '2_ConvertJsonToExcel_Clipboard.bat', '3_FormatTraceList_Clipboard.bat') {
            $raw = [IO.File]::ReadAllText((Join-Root $clipBat))
            Assert-True ($raw -match '-Clipboard\s+%\*') ($clipBat + ' forwards %* arguments')
        }
        $b64Path = Join-Root 'XRay_Guide.xlsx.base64.txt'
        $b64Raw = [IO.File]::ReadAllText($b64Path)
        Assert-True ($b64Raw -notmatch '(?<!\r)\n') 'XRay_Guide.xlsx.base64.txt uses CRLF'
        $guideBytes = [IO.File]::ReadAllBytes((Join-Root 'XRay_Guide.xlsx'))
        $decodedBytes = [Convert]::FromBase64String($b64Raw)
        $sha = [Security.Cryptography.SHA256]::Create()
        try {
            $h1 = [BitConverter]::ToString($sha.ComputeHash($guideBytes))
            $h2 = [BitConverter]::ToString($sha.ComputeHash($decodedBytes))
            Assert-Equal $h1 $h2 'XRay_Guide.xlsx matches XRay_Guide.xlsx.base64.txt SHA-256'
        } finally { $sha.Dispose() }
    }
    Write-Host '入力・分類・出力の整合性'
    It 'DB 接続の計測に sql や namespace があってもクエリには数えず、HTTP リクエストは外部呼び出しとして表示する' {
        $m = Get-Model (New-Doc @(
            @{ id = 'b'; name = 'HikariDataSource.getConnection'; namespace = 'remote'; sql = @{ url = 'jdbc:test' }
               start_time = 1000; end_time = 1000.25; subsegments = @(
                   @{ id = 'c'; name = 'Driver.connect'; sql = @{ database_type = 'sql' }; start_time = 1000.01; end_time = 1000.1 }
               ) }
            @{ id = 'h'; name = 'api'; http = @{ request = @{ url = 'https://example.com/' } }; start_time = 1000.5; end_time = 1000.75 }
        ))
        $g = New-XRayTraceMapGraph $m
        Assert-Equal 0 $m.Analysis.Stats.DbQuery.Events
        Assert-Equal 0 @($g.Nodes | Where-Object { $_.IsDb }).Count 'no query in the map'
        Assert-Equal 250.0 (Get-MapNode $g 'svc')[0].ConnectMs 'pool + physical connection'
        Assert-Equal 750.0 (Get-MapNode $g 'svc')[0].OwnMs 'own time includes DB connection'
        Assert-Equal 250.0 (Get-MapEdge $g 'svc' 'api')[0].TotalMs 'HTTP without namespace'
    }
    It '空白の SQL 属性を飛ばし、異なる SQL の入れ子と同一 SQL のラッパーを図と集計で同じ件数にする' {
        $json = New-Doc @(
            @{ id = 'q'; name = 'db'; start_time = 1000; end_time = 1000.25; sql = @{ sanitized_query = 'SELECT 1' }
               subsegments = @(
                   @{ id = 'inner'; name = 'db'; start_time = 1000.01; end_time = 1000.1; sql = @{ sanitized_query = ' ' }
                      annotations = @{ db_statement = ' ' }; metadata = @{ m = @{ 'db.query.text' = ' '; 'db.statement' = 'SELECT 2' } }
                      subsegments = @(
                          @{ id = 'wrap'; name = 'db'; start_time = 1000.02; end_time = 1000.09; sql = @{ sanitized_query = 'SELECT 2' } }
                      ) }
               ) }
        )
        $saved = $script:XlsxSerializerReady
        try {
            foreach ($native in $true, $false) {
                $script:XlsxSerializerReady = $native
                $m = Get-Model $json
                $g = New-XRayTraceMapGraph $m
                Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events 'separate statements'
                Assert-Equal 'q,inner' ($m.Analysis.DbQueries.Id -join ',') 'blank attributes do not hide the inner SQL'
                Assert-Equal 2 (Get-MapNode $g 'db')[0].Count 'DB calls'
                Assert-Equal 2 (Get-MapEdge $g 'svc' 'db')[0].Count 'caller count'
                Assert-Equal 340.0 (Get-MapEdge $g 'svc' 'db')[0].TotalMs 'duration sum'
                Assert-Equal 250.0 ($g.Parts | Where-Object { $_.Kind -eq 'Db' }).Ms 'self time excludes overlaps'
            }
        } finally { $script:XlsxSerializerReady = $saved }
    }
    It 'クライアントが直接呼び出す DB で異なる SQL が入れ子になった場合、呼び出し元と自己時間を保つ' {
        $m = Get-Model '{"id":"q","name":"db","namespace":"remote","start_time":0,"end_time":1,"sql":{"sanitized_query":"SELECT 1"},"subsegments":[{"id":"q2","name":"db","start_time":0.25,"end_time":0.75,"sql":{"sanitized_query":"SELECT 2"}}]}'
        $g = New-XRayTraceMapGraph $m
        Assert-Equal 2 $m.Analysis.Stats.DbQuery.Events
        Assert-Equal 1 $g.Edges.Count 'no DB self-loop'
        Assert-Equal 2 (Get-MapEdge $g 'Client' 'db')[0].Count
        Assert-Equal 1500.0 $g.Edges[0].TotalMs 'sum of the two calls'
        Assert-Equal 1000.0 ($g.Parts | Where-Object { $_.Key -eq 'DbClient' }).Ms 'overlap counted once'
    }
    It '未完了と時刻の欠落を区別し、自己時間を計算できない理由をサマリに表示する' {
        $m = Get-Model (New-Doc @(
            @{ id = 'p'; start_time = 1000.1; in_progress = $true }
            @{ id = 'e'; start_time = 1000.2 }
            @{ id = 's'; end_time = 1000.3 }
        ))
        Assert-True ((Get-Node $m 'p').Note -like '*処理中*') 'in_progress'
        Assert-True ((Get-Node $m 'e').Note -notlike '*処理中*') 'no in_progress flag'
        Assert-True ((Get-Node $m 's').Note -like '*開始時刻*') 'missing start time'
        $pending = Get-Model '{"id":"a","name":"app","start_time":1000,"in_progress":true,"subsegments":[{"id":"b","start_time":1001,"in_progress":true}]}'
        $g = Copy-XRayTraceMapGraph (New-XRayTraceMapGraph $pending)
        Assert-True ($null -eq (Get-XRayTraceMapTimeLayout $g (Get-XRayTheme))) 'different starting points alone cannot establish total duration'
        $out = Join-Path $outDir 'missing-scope.xlsx'
        [void](Export-XRayTraceWorkbook -Models @(@{ SheetBase = 'test'; Model = $m }) -OutputPath $out -Buckets 20 -NoTraceMap)
        $sheet = (Read-XlsxWorkbook $out).sheets[1]
        Assert-True (@($sheet.cells | Where-Object { $_.v -like '*自身の時刻*3 件*子ノードの時刻*1 件*' }).Count -eq 1) 'summary separates missing times'
    }
    It '見出しなしの経過時間と単位付きの応答時間を区別し、上限値の対象を明示する' {
        Initialize-XRayTraceListDefs
        $id = '1-12345678-000000000000000000000001'
        $line = "$id`tOK`t3 s ago`t200`t< 1 ms`t2 s`tGET`t/items"
        $entry = Read-TraceListEntries -Text $line -Source 'test'
        Assert-Equal '3 s ago' $entry.Age
        Assert-Equal 1.0 $entry.ResponseMs
        Assert-Equal 2000.0 $entry.DurationMs
        Assert-True ($entry.Other -like '*応答時間*上限値*') 'response time bound'
        $entry = Read-TraceListEntries -Text ($line.Replace('3 s ago','たった今')) -Source 'test'
        Assert-Equal 'たった今' $entry.Age
    }
    It '単位指定の有無を列ごとに守り、数値列の上限・ゼロ・桁区切りと不正な HTTP コードを扱う' {
        Initialize-XRayTraceListDefs
        $text = @(
            "Trace ID`tResponse time [ms]`tDuration`tResponse code",
            "1-12345678-000000000000000000000001`t< 1`t1 ms`t200",
            "1-12345678-000000000000000000000002`t0`t0`t2０0",
            "1-12345678-000000000000000000000003`t1,250.5`t0.5 s`t204"
        ) -join "`n"
        $items = @(Read-TraceListEntries -Text $text -Source 'test' 3>$null)
        Assert-Equal 3 $items.Count
        Assert-Equal 1.0 $items[0].ResponseMs
        Assert-True ($items[0].Other -like '*上限値*') 'upper bound'
        Assert-Equal 0.0 $items[1].ResponseMs
        Assert-Equal $null $items[1].DurationMs 'bare zero in a column requiring units'
        Assert-Equal $null $items[1].Code 'mixed Unicode digits'
        Assert-Equal 1250.5 $items[2].ResponseMs
        Assert-Equal 500.0 $items[2].DurationMs
        Assert-Equal 2 $script:TraceListInvalidRows 'only bad values'
    }
    It '明示した入力が空または競合するとき、既定フォルダやクリップボードを読み込まない' {
        $cli = Join-Root 'scripts\XRayTool.ps1'
        $out = Join-Path $outDir 'conflict.xlsx'
        function Get-Clipboard { throw 'unexpected clipboard access' }
        foreach ($argsForTest in @(
            @{ Action = 'FormatList'; InputPath = (Join-Root 'samples'); Clipboard = $true },
            @{ Action = 'FormatList'; InputPath = @('  ') },
            @{ Action = 'Convert'; Path = @() },
            @{ Action = 'Convert'; InputDir = (Join-Root 'samples'); Path = (Join-Root 'samples') }
        )) {
            $message = ''
            try { & $cli @argsForTest -OutputPath $out -NoOpen } catch { $message = $_.Exception.Message }
            Assert-True ($message -match '同時に指定できません|空のパス') ("input validation: " + $message)
            Assert-True (-not [IO.File]::Exists($out)) 'no accidental output'
        }
    }
    It 'パスの別名とリージョン指定が両ブックに反映され、SQL が Index の URL 欄に混入しない' {
        $cli = Join-Root 'scripts\XRayTool.ps1'
        $id = '1-12345678-000000000000000000000001'
        $file = Join-Path $outDir 'direct.json'
        $book = Join-Path $outDir 'direct.xlsx'
        [IO.File]::WriteAllText($file, ('{"id":"db","trace_id":"' + $id + '","name":"db","start_time":0,"end_time":1,"sql":{"sanitized_query":"SELECT 1"}}'))
        & $cli Convert -InputPath $file -OutputPath $book -NoTraceMap -NoOpen -Region us-west-2
        Assert-Equal 0 $LASTEXITCODE 'Convert accepts InputPath'
        $wb = Read-XlsxWorkbook $book
        Assert-Equal '' ([string](Get-XlsxCell $wb.sheets[0] 6 20).v) 'no URL for a DB entry'
        Assert-True ((Get-XlsxCell $wb.sheets[0] 6 3).v -like '*us-west-2*') 'Index region'
        $out = Join-Path $outDir 'by-path.xlsx'
        & $cli FormatList -Path (Join-Root 'samples\sample_tracelist_tab.txt') -OutputPath $out -NoOpen -Region us-west-2
        Assert-Equal 0 $LASTEXITCODE 'FormatList accepts Path'
        $wb = Read-XlsxWorkbook $out
        Assert-True ((Get-XlsxCell $wb.sheets[0] 2 2).v -like '*us-west-2*') 'List region'
        Assert-Equal '応答時間のP95[ms]' (Get-XlsxCell $wb.sheets[1] 1 8).v
    }
    It 'ReplaceFile は PowerShell の現在のフォルダを基準に入力・出力・バックアップを解決する' {
        $dir = Join-Path $outDir 'relative-replace'
        [void][IO.Directory]::CreateDirectory($dir)
        Push-Location $dir
        try {
            [IO.File]::WriteAllText((Join-Path $dir 'a.tmp'), 'new')
            [IO.File]::WriteAllText((Join-Path $dir 'old.txt'), 'old')
            & (Join-Root 'scripts\XRayTool.ps1') ReplaceFile -TempPath a.tmp -OutputPath old.txt -BackupPath old.bak
            Assert-Equal 'new' ([IO.File]::ReadAllText((Join-Path $dir 'old.txt')))
            Assert-Equal 'old' ([IO.File]::ReadAllText((Join-Path $dir 'old.bak')))
        } finally { Pop-Location }
    }
    It '新しいプロセスではオンデマンドの再試行に頼らずバックグラウンドで C# のコンパイルを完了できる' {
        $probe = Join-Path $outDir 'native-compile.ps1'
        $dir = (Join-Root 'scripts').Replace("'", "''")
        [IO.File]::WriteAllText($probe, (@(
            ". '$dir\XRayTool.ps1'",
            'Start-XRayNativeCompile',
            'if ($null -eq $script:XRayNativeJob) { throw "Background compilation did not start" }',
            'Wait-XRayNativeCompile',
            'if (-not (''XRayTool.XlsxSheetWriter'' -as [type])) { throw "Background compilation failed" }'
        ) -join "`r`n"), [Text.UTF8Encoding]::new($true))
        $exe = (Get-Process -Id $PID).Path
        & $exe -NoProfile -ExecutionPolicy Bypass -File $probe
        Assert-Equal 0 $LASTEXITCODE 'compiled before the first call to Initialize-XlsxSerializer'
    }
    It 'scripts 配下が XRayTool.ps1 と XRayCore.ps1 の 2 ファイルに統合され、XRayTool.ps1 単体でも Base64 変換・復元が動作する' {
        $scriptFiles = @(Get-ChildItem -LiteralPath (Join-Root 'scripts') -File | Sort-Object Name)
        Assert-Equal 'XRayCore.ps1,XRayTool.ps1' (($scriptFiles | ForEach-Object { $_.Name }) -join ',') 'only 2 scripts in scripts folder'
        # 全 .bat が XRayTool.ps1 の有効なアクションを指定していること
        foreach ($bat in @(Get-ChildItem -LiteralPath (Get-ToolRoot) -Filter '*.bat' -File)) {
            $raw = [IO.File]::ReadAllText($bat.FullName)
            Assert-True ($raw -match 'scripts\\XRayTool\.ps1"\s+(SaveClipboard|Convert|FormatList|RestoreBase64)\b') ('bat points to XRayTool.ps1: ' + $bat.Name)
        }
        # アクション未指定の直接実行は案内エラーを出し、dot-source 時は何も出力せずに読み込めること
        $noActionMsg = ''
        try { & (Join-Root 'scripts\XRayTool.ps1') } catch { $noActionMsg = $_.Exception.Message }
        Assert-True ($noActionMsg -like '*実行する操作を指定してください*') ('missing action error: ' + $noActionMsg)
        # XRayCore.ps1 が無い単体フォルダでも XRayTool.ps1 だけで EncodeBase64 / RestoreBase64 / ReplaceFile が完結すること
        $soloRoot = (New-Item -ItemType Directory -Path (Join-Path $outDir 'solo-tool')).FullName
        $soloScripts = (New-Item -ItemType Directory -Path (Join-Path $soloRoot 'scripts')).FullName
        $soloTool = Join-Path $soloScripts 'XRayTool.ps1'
        Copy-Item -LiteralPath (Join-Root 'scripts\XRayTool.ps1') -Destination $soloTool
        Copy-Item -LiteralPath (Join-Root 'XRay_Guide.xlsx.base64.txt') -Destination (Join-Path $soloRoot 'XRay_Guide.xlsx.base64.txt')
        $exe = (Get-Process -Id $PID).Path
        & $exe -NoProfile -ExecutionPolicy Bypass -File $soloTool RestoreBase64
        Assert-Equal 0 $LASTEXITCODE 'standalone RestoreBase64 succeeded without XRayCore.ps1'
        $soloGuide = Join-Path $soloRoot 'XRay_Guide.xlsx'
        Assert-Equal (Get-FileHash -LiteralPath (Join-Root 'XRay_Guide.xlsx')).Hash (Get-FileHash -LiteralPath $soloGuide).Hash 'standalone restored guide matches'
        $reB64 = Join-Path $soloRoot 're.base64.txt'
        & $exe -NoProfile -ExecutionPolicy Bypass -File $soloTool EncodeBase64 -InputPath $soloGuide -OutputPath $reB64
        Assert-Equal 0 $LASTEXITCODE 'standalone EncodeBase64 succeeded without XRayCore.ps1'
        Assert-Equal ([IO.File]::ReadAllText((Join-Root 'XRay_Guide.xlsx.base64.txt'))) ([IO.File]::ReadAllText($reB64)) 'standalone encoded text matches'
    }
} finally {
    Remove-Item -LiteralPath $outDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ''
$scope = ''; if ($Shards -gt 1) { $scope = ' ({0} 分割の {1} 番目。全 {2} 件)' -f $Shards, $Shard, $script:itIndex }
Write-Host ("結果: {0} 件成功 / {1} 件失敗{2}" -f $script:pass, $script:fail, $scope)
if ($script:fail -gt 0) { exit 1 }
exit 0
