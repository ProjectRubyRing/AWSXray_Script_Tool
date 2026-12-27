# XRayNative.ps1 - C# で書いた部分 (JSON の読み取り・ノードの型・属性の展開・シートと図形の XML の書き出し) のソースと、そのコンパイル
# XRayCommon.ps1 から dot-source される。変換と一覧のスクリプトは、最初にこのファイルだけを読んで Start-XRayNativeCompile を呼ぶ。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 性能: C# のコンパイルには 0.4〜1 秒かかり、小さな入力では処理時間の大きな部分を占めていた。別のランスペースで先に始めておき、
#   その間に残りのスクリプトとモジュールを読み込む (使う直前の Wait-XRayNativeCompile で終わるのを待つ)。型はプロセス全体で共有される。
#   裏で始められない・失敗した環境では、従来どおり使うときにコンパイルし、それもできなければ PowerShell の実装を使う。
#   続けて Start-XRayWarmUp を呼ぶと、PowerShell の関数の初回の実行も裏で先に済ませる (XRayWarmUp.ps1)。

$script:XRayNativeJob = $null
$script:XRayWarmUpGate = $null

function Start-XRayNativeCompile {
    # C# のコンパイルを裏で始める (コンパイル済みなら何もしない)
    if ($null -ne $script:XRayNativeJob) { return }
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) { if ($null -ne $asm.GetType('XRayTool.XlsxSheetWriter', $false)) { return } }
    try {
        # PowerShell 7 では JSON の読み取り部も同時にコンパイルする (2 回に分けると約 0.2 秒長い。5.1 は .NET Framework の JavaScriptSerializer を使う)
        $source = $script:XlsxSerializerSource
        if ($PSVersionTable.PSEdition -ne 'Desktop') { $source = $script:XRayJsonReaderSource + "`n" + $source }
        $shell = [powershell]::Create()
        [void]$shell.AddScript('param($Source) Add-Type -TypeDefinition $Source -ErrorAction Stop').AddArgument($source)
        $script:XRayNativeJob = [pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke() }
    } catch { Write-Verbose ('C# のコンパイルを裏で始められません (使うときにコンパイルします): {0}' -f $_.Exception.Message) }
}

function Wait-XRayNativeCompile {
    # 裏で始めたコンパイルが終わるのを待つ (始めていなければ何もしない)。成否は型の有無で判定する
    $job = $script:XRayNativeJob
    if ($null -eq $job) { return }
    $script:XRayNativeJob = $null
    try { [void]$job.Shell.EndInvoke($job.Handle) } catch { Write-Verbose $_.Exception.Message } finally { $job.Shell.Dispose() }
}

function Start-XRayWarmUp {
    # 後の工程で使う関数を、裏で小さなデータを使って 1 回動かしておく (XRayWarmUp.ps1)。Parts: 'Map' / 'Book' / 'List'
    # Start-XRayNativeCompile の後、残りのスクリプトを読み込む前に呼び、読み終えたら Open-XRayWarmUpGate で合図する
    param([string[]]$Parts)
    # C# のコンパイルを始めていないときは、このプロセスで一度変換している。論理プロセッサが少ない PC では、表側と取り合いになるので始めない
    if ($null -eq $script:XRayNativeJob -or [Environment]::ProcessorCount -lt 4) { return }
    try {
        $gate = [Threading.ManualResetEvent]::new($false)
        # 表側と同じ作り (CreateDefault2) のランスペース: 標準のコマンドをモジュールとして読み込むので、その準備も表側と共有される
        $state = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
        foreach ($part in $Parts) {
            $shell = [powershell]::Create($state)
            [void]$shell.AddCommand("$PSScriptRoot\XRayWarmUp.ps1").AddParameter('Ready', $gate).AddParameter('Native', $script:XRayNativeJob.Handle).AddParameter('Part', $part)
            [void]$shell.BeginInvoke()   # 終わりは待たない (結果は使わない。プロセスが先に終わってもよい)
        }
        $script:XRayWarmUpGate = $gate
    } catch { Write-Verbose ('関数の初回の実行を裏で始められません (処理時間が延びるだけで、結果は変わりません): {0}' -f $_.Exception.Message) }
}

function Open-XRayWarmUpGate {
    # スクリプトを読み終えたことを裏に知らせる
    if ($null -ne $script:XRayWarmUpGate) { [void]$script:XRayWarmUpGate.Set() }
}

# using は名前空間の中に書く (PowerShell 7 では下の 2 つを 1 つのソースにまとめてコンパイルする)
$script:XRayJsonReaderSource = @'
namespace XRayTool {
    using System;
    using System.Collections.Generic;
    using System.Text.Json;
    // JSON を Dictionary<string,object> / object[] / long / decimal / double / string / bool / null に変換する。
    // 文字列は書かれたまま (日時に変換しない)。キーは大文字小文字を区別し、重複キーは後勝ち。
    public static class JsonReader {
        public static object Parse(string text) {
            var opt = new JsonDocumentOptions { MaxDepth = 1000, AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip };
            using (var doc = JsonDocument.Parse(ReplaceLoneSurrogates(text), opt)) { return Convert(doc.RootElement); }
        }
        // 片方だけのサロゲート (文字数で切り詰めた文字列の末尾に残った絵文字の半分など) は、\ud83d と書かれていると GetString が例外を投げ、
        // そのトレース全体を読めなくなる。元の表記から自分で復元し、Windows PowerShell 5.1 と同じく「�」(U+FFFD) に置き換える
        static string Text(JsonElement e) {
            try { return e.GetString(); } catch (InvalidOperationException) { return Unescape(e.GetRawText()); }
        }
        static string Name(JsonProperty p) {
            try { return p.Name; } catch (InvalidOperationException) { return Unescape(p.ToString()); }
        }
        // raw: 先頭が " の JSON の文字列 (閉じる " の後ろは見ない)
        static string Unescape(string raw) {
            var sb = new System.Text.StringBuilder(raw.Length);
            for (int i = 1; i < raw.Length && raw[i] != '"'; i++) {
                char c = raw[i];
                if (c != '\\') { sb.Append(c); continue; }
                c = raw[++i];
                if (c == 'u') { sb.Append((char)System.Convert.ToInt32(raw.Substring(i + 1, 4), 16)); i += 4; }
                else if (c == 'n') sb.Append('\n');
                else if (c == 'r') sb.Append('\r');
                else if (c == 't') sb.Append('\t');
                else if (c == 'b') sb.Append('\b');
                else if (c == 'f') sb.Append('\f');
                else sb.Append(c);   // " \ /
            }
            return ReplaceLoneSurrogates(sb.ToString());
        }
        static string ReplaceLoneSurrogates(string s) {
            System.Text.StringBuilder sb = null;
            for (int i = 0; i < s.Length; i++) {
                if (!char.IsSurrogate(s[i])) continue;
                if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) { i++; continue; }
                if (sb == null) sb = new System.Text.StringBuilder(s);
                sb[i] = '\uFFFD';
            }
            return sb == null ? s : sb.ToString();
        }
        static object Convert(JsonElement e) {
            switch (e.ValueKind) {
                case JsonValueKind.Object:
                    var d = new Dictionary<string, object>(StringComparer.Ordinal);
                    foreach (var p in e.EnumerateObject()) { d[Name(p)] = Convert(p.Value); }
                    return d;
                case JsonValueKind.Array:
                    var list = new List<object>();
                    foreach (var x in e.EnumerateArray()) { list.Add(Convert(x)); }
                    return list.ToArray();
                case JsonValueKind.String: return Text(e);
                case JsonValueKind.Number:
                    long n; if (e.TryGetInt64(out n)) { return n; }
                    decimal m; if (e.TryGetDecimal(out m)) { return m; }
                    return e.GetDouble();
                case JsonValueKind.True: return true;
                case JsonValueKind.False: return false;
                default: return null;
            }
        }
    }
}
'@

$script:XlsxSerializerSource = @'
namespace XRayTool {
    using System;
    using System.Collections;
    using System.Collections.Generic;
    using System.Globalization;
    using System.IO;
    using System.Text;
    using System.Text.RegularExpressions;

    // トレースのノード 1 つ (XRayCommon.ps1 の New-XRayNode が作る)。Excel の書き出しには使わないが、必ずコンパイルするこのソースに置く。
    // 項目の多い [pscustomobject] は 1 個 0.1 ms 以上かかり、ノードの多いトレースでは秒単位になる
    public sealed class TraceNode {
        public object Id, ParentId, Name, Kind, Origin, Start, End, Status, Method, HttpStatus, Resource, Doc, Parent;
        public object Category, DurationMs, SelfMs, SelfIntervals;
        public bool InProgress, SlowBorrow, SelfIncomplete;
        public int Depth, Order, Row, CategoryCode;
        public string Note = "", HierarchyNote = "";
        public readonly List<object> Children = new List<object>();
    }

    // トレース一覧の 1 行 (Format-TraceList.ps1 が作る)。行数の多い一覧で [pscustomobject] の作成負荷を避ける
    public sealed class TraceListEntry {
        public string TraceId = "", Status = "", Timestamp = "", Age = "", Method = "", Url = "", ClientIp = "", Other = "", Source = "", IdNote = "", ResolvedId = "";
        public object Code, ResponseMs, DurationMs;
        public bool IdAbbreviated;
    }

    // HYPERLINK 数式 1 つ (XRayCommon.ps1 の New-XRayLinkFormula が作る)。入力の文字列と区別する
    public sealed class LinkFormula {
        public string Location, Text, Formula;
        public LinkFormula() { }
        public LinkFormula(string location, string text, string formula) { Location = location; Text = text; Formula = formula; }
    }

    // ノードの属性を「キー.パス, 値」の行に展開する (XRayCommon.ps1 の Expand-XRayDetailRows の PowerShell 版と同じ規則・同じ結果)。
    // 属性の多いトレースでは数万行になり、PowerShell のループでは秒単位かかる
    public static class DetailFlattener {
        public static string[][] Flatten(IDictionary doc, IDictionary skipKeys, IComparer keyComparer) {
            var rows = new List<string[]>();
            foreach (string k in SortedKeys(doc, keyComparer)) { if (!skipKeys.Contains(k)) Add(rows, k, doc[k], keyComparer); }
            return rows.ToArray();
        }
        static string[] SortedKeys(IDictionary d, IComparer cmp) {
            var keys = new string[d.Count];
            int i = 0;
            foreach (object k in d.Keys) keys[i++] = Text(k);
            if (keys.Length > 1) Array.Sort(keys, cmp);
            return keys;
        }
        static string Text(object v) {
            if (v == null) return "";
            var s = v as string;
            if (s != null) return s;
            if (v is bool) return (bool)v ? "true" : "false";
            var f = v as IFormattable;
            return f != null ? f.ToString(null, CultureInfo.InvariantCulture) : v.ToString();
        }
        static void Add(List<string[]> rows, string path, object v, IComparer cmp) {
            var d = v as IDictionary;
            if (d != null) {
                if (d.Count == 0) { rows.Add(new[] { path, "{}" }); return; }
                foreach (string k in SortedKeys(d, cmp)) Add(rows, path.Length == 0 ? k : path + "." + k, d[k], cmp);
                return;
            }
            var e = v is string ? null : v as IEnumerable;
            if (e == null) { rows.Add(new[] { path, Text(v) }); return; }
            // 値だけの配列は「, 」でつなぎ、入れ子を含む配列は [i] で展開する
            var items = new List<object>();
            bool nested = false;
            foreach (object x in e) { items.Add(x); if (x is IEnumerable && !(x is string)) nested = true; }
            if (items.Count == 0) { rows.Add(new[] { path, "[]" }); return; }
            if (nested) {
                for (int i = 0; i < items.Count; i++) Add(rows, path + "[" + i.ToString(CultureInfo.InvariantCulture) + "]", items[i], cmp);
                return;
            }
            var texts = new string[items.Count];
            for (int i = 0; i < texts.Length; i++) texts[i] = Text(items[i]);
            rows.Add(new[] { path, string.Join(", ", texts) });
        }
    }

    public sealed class XlsxStyleOp {
        public int R1, C1, R2, C2;
        public string FontName;
        public double FontSize;
        public int Bold;        // -1=unset, 0=false, 1=true
        public int Italic;
        public int Underline;
        public string FontRgb;
        public string FillRgb;
        public string NumFmt;
        public string HAlign;
        public string VAlign;
        public int Wrap;
        public int Indent;      // -1=unset
        public HashSet<int> RowSet;
    }

    public sealed class XlsxBorderOp {
        public int R1, C1, R2, C2;
        public int EdgeMask;    // 1=L, 2=R, 4=T, 8=B, 16=InsideH, 32=InsideV
        public string Style;
        public string Rgb;
        public HashSet<int> RowSet;
    }

    public sealed class XlsxRowBlock {
        public int Row;
        public int Col;
        public int RowCount;
        public int ColCount;
        public byte[,] Kinds;       // 0=Empty, 1=String, 2=Number, 3=Formula
        public string[,] Strs;
        public double[,] Nums;
        public string[,] Displays;
    }

    public sealed class XlsxRowBlockResult {
        public XlsxRowBlock Block;
        public byte[] ColKinds;     // 0=text, 1=num, 2=formula
    }

    // Write-XlsxRows のセル配列 (Kinds / Strs / Nums / Displays) を C# で構築する (XRayXlsx.ps1 の PowerShell 版と同じ規則)
    public static class XlsxRowBlockBuilder {
        static string CleanCellText(string s) {
            if (string.IsNullOrEmpty(s)) return "";
            bool needClean = s.Length > 32000;
            if (!needClean) {
                for (int i = 0; i < s.Length; i++) {
                    char c = s[i];
                    if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') { needClean = true; break; }
                }
            }
            if (!needClean) return s;
            StringBuilder sb = null;
            for (int i = 0; i < s.Length; i++) {
                char c = s[i];
                if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') {
                    if (sb == null) { sb = new StringBuilder(s.Length); sb.Append(s, 0, i); }
                } else if (sb != null) {
                    sb.Append(c);
                }
            }
            string res = sb == null ? s : sb.ToString();
            if (res.Length > 32000) {
                int len = 32000;
                if (char.IsHighSurrogate(res[len - 1])) len--;
                res = res.Substring(0, len) + "...(truncated)";
            }
            return res;
        }

        static string ScalarText(object v) {
            if (v == null) return "";
            if (v is bool) return (bool)v ? "true" : "false";
            var f = v as IFormattable;
            return f != null ? f.ToString(null, CultureInfo.InvariantCulture) : v.ToString();
        }

        static bool TryAsNumber(object v, out double d) {
            if (v is double) { d = (double)v; return true; }
            if (v is int) { d = (int)v; return true; }
            if (v is long) { d = (long)v; return true; }
            if (v is decimal) { d = (double)(decimal)v; return true; }
            if (v is float) { d = (float)v; return true; }
            d = 0.0;
            return false;
        }

        // PSObject の LinkFormula 等が混在した場合は null を返し、呼び出し側で PowerShell 実装へフォールバックする
        public static XlsxRowBlockResult Build(object[] rows, int row, int col, bool asText, int headerRows, int[] formulaColumns) {
            int rowCount = rows.Length;
            if (rowCount == 0) return null;
            int maxC = 0;
            var rLists = new IList[rowCount];
            for (int i = 0; i < rowCount; i++) {
                var rObj = rows[i];
                if (rObj == null) continue;
                var rList = rObj as IList;
                if (rList == null) return null;
                rLists[i] = rList;
                if (rList.Count > maxC) maxC = rList.Count;
            }
            if (maxC == 0) return null;
            if (row < 1 || col < 1 || ((long)row + rowCount - 1) > 1048576 || ((long)col + maxC - 1) > 16384) {
                throw new InvalidOperationException("Excel の行数・列数上限を超えています。入力を分割してください。");
            }
            var isFormula = new bool[maxC];
            if (formulaColumns != null) {
                for (int i = 0; i < formulaColumns.Length; i++) {
                    int fc = formulaColumns[i];
                    if (fc >= 0 && fc < maxC) isFormula[fc] = true;
                }
            }
            var kinds = new byte[rowCount, maxC];
            var strs = new string[rowCount, maxC];
            var nums = new double[rowCount, maxC];
            var disps = new string[rowCount, maxC];
            var hasNum = new bool[maxC];
            var hasStr = new bool[maxC];
            var hasObj = new bool[maxC];

            for (int i = 0; i < rowCount; i++) {
                var rList = rLists[i];
                if (rList == null) continue;
                bool isData = i >= headerRows;
                int n = rList.Count;
                for (int j = 0; j < n; j++) {
                    object v = rList[j];
                    if (v == null) continue;
                    var lf = v as LinkFormula;
                    if (lf != null) {
                        if (isData && isFormula[j]) {
                            string f = lf.Formula ?? "";
                            if (f.StartsWith("=", StringComparison.Ordinal)) f = f.Substring(1);
                            kinds[i, j] = 3;
                            strs[i, j] = f;
                            disps[i, j] = lf.Text ?? "";
                            continue;
                        }
                        return null;
                    }
                    var s = v as string;
                    if (s != null) {
                        kinds[i, j] = 1;
                        strs[i, j] = CleanCellText(s);
                        if (isData && !isFormula[j]) hasStr[j] = true;
                        continue;
                    }
                    double d;
                    if (TryAsNumber(v, out d)) {
                        if (!double.IsNaN(d) && !double.IsInfinity(d)) {
                            kinds[i, j] = 2;
                            nums[i, j] = d;
                            if (isData) hasNum[j] = true;
                        }
                        continue;
                    }
                    // PSObject / PSCustomObject がそのまま渡された場合は安全に PowerShell 側へフォールバック
                    if (v.GetType().FullName == "System.Management.Automation.PSObject") return null;
                    kinds[i, j] = 1;
                    strs[i, j] = CleanCellText(ScalarText(v));
                    if (isData) hasObj[j] = true;
                }
            }

            byte[] colKinds = null;
            if (asText) {
                colKinds = new byte[maxC];
                for (int j = 0; j < maxC; j++) {
                    if (isFormula[j]) colKinds[j] = 2;
                    else if (hasNum[j] && !hasStr[j] && !hasObj[j]) colKinds[j] = 1;
                    else colKinds[j] = 0;
                    int upto = headerRows;
                    if (colKinds[j] == 0 && hasNum[j]) upto = rowCount;
                    if (upto > rowCount) upto = rowCount;
                    for (int i = 0; i < upto; i++) {
                        if (kinds[i, j] == 2) {
                            kinds[i, j] = 1;
                            strs[i, j] = nums[i, j].ToString(null, CultureInfo.InvariantCulture);
                            nums[i, j] = 0.0;
                        }
                    }
                }
            }

            return new XlsxRowBlockResult {
                Block = new XlsxRowBlock {
                    Row = row, Col = col, RowCount = rowCount, ColCount = maxC,
                    Kinds = kinds, Strs = strs, Nums = nums, Displays = disps
                },
                ColKinds = colKinds
            };
        }
    }

    public sealed class XlsxSingleCell {
        public int Row;
        public int Col;
        public byte Kind;
        public string Str;
        public double Num;
        public string Display;
    }

    public sealed class XlsxStyleRegistry {
        static readonly Regex HexEscapeRx = new Regex("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant);

        public readonly string DefaultFontName;
        public readonly double DefaultFontSize;

        public readonly List<KeyValuePair<int, string>> CustomNumFmts = new List<KeyValuePair<int, string>>();
        readonly Dictionary<string, int> _numFmtMap = new Dictionary<string, int>(StringComparer.Ordinal);
        int _nextNumFmtId = 164;

        public readonly List<string> FontXmls = new List<string>();
        readonly Dictionary<string, int> _fontMap = new Dictionary<string, int>(StringComparer.Ordinal);

        public readonly List<string> FillXmls = new List<string>();
        readonly Dictionary<string, int> _fillMap = new Dictionary<string, int>(StringComparer.Ordinal);

        public readonly List<string> BorderXmls = new List<string>();
        readonly Dictionary<string, int> _borderMap = new Dictionary<string, int>(StringComparer.Ordinal);

        public readonly List<string> XfXmls = new List<string>();
        readonly Dictionary<string, int> _xfMap = new Dictionary<string, int>(StringComparer.Ordinal);

        public readonly List<string> DxfXmls = new List<string>();
        readonly Dictionary<string, int> _dxfMap = new Dictionary<string, int>(StringComparer.Ordinal);

        public readonly List<string> SharedStrings = new List<string>();
        readonly Dictionary<string, int> _ssMap = new Dictionary<string, int>(StringComparer.Ordinal);
        public long SharedStringCount = 0;

        public XlsxStyleRegistry(string defaultFontName, double defaultFontSize) {
            DefaultFontName = string.IsNullOrEmpty(defaultFontName) ? "Meiryo UI" : defaultFontName;
            DefaultFontSize = defaultFontSize > 0 ? defaultFontSize : 10.0;

            _numFmtMap[""] = 0;
            _numFmtMap["General"] = 0;
            _numFmtMap["0"] = 1;
            _numFmtMap["@"] = 49;

            GetFontId(DefaultFontName, DefaultFontSize, false, false, false, null);
            FillXmls.Add("<fill><patternFill patternType=\"none\"/></fill>");
            FillXmls.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
            _fillMap[""] = 0;
            BorderXmls.Add("<border><left/><right/><top/><bottom/><diagonal/></border>");
            _borderMap[""] = 0;
            GetXfId(0, 0, 0, 0, null, null, false, 0);
        }

        public static string CleanXmlText(string s) {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = null;
            int len = s.Length;
            for (int i = 0; i < len; i++) {
                char ch = s[i];
                bool valid;
                if (char.IsHighSurrogate(ch)) {
                    if (i + 1 < len && char.IsLowSurrogate(s[i + 1])) {
                        if (sb != null) { sb.Append(ch); sb.Append(s[i + 1]); }
                        i++;
                        continue;
                    }
                    valid = false;
                } else if (char.IsLowSurrogate(ch)) {
                    valid = false;
                } else {
                    valid = ch == 0x09 || ch == 0x0A || ch == 0x0D || (ch >= 0x20 && ch <= 0xD7FF) || (ch >= 0xE000 && ch <= 0xFFFD);
                }
                if (!valid) {
                    if (sb == null) { sb = new StringBuilder(len); sb.Append(s, 0, i); }
                } else if (sb != null) {
                    sb.Append(ch);
                }
            }
            return sb == null ? s : sb.ToString();
        }

        public static string EscapeXml(string s, bool attr) {
            if (string.IsNullOrEmpty(s)) return "";
            s = CleanXmlText(s);
            StringBuilder sb = null;
            for (int i = 0; i < s.Length; i++) {
                char c = s[i];
                string rep = null;
                if (c == '&') rep = "&amp;";
                else if (c == '<') rep = "&lt;";
                else if (c == '>') rep = "&gt;";
                else if (attr && c == '"') rep = "&quot;";
                if (rep != null) {
                    if (sb == null) { sb = new StringBuilder(s.Length + 16); sb.Append(s, 0, i); }
                    sb.Append(rep);
                } else if (sb != null) {
                    sb.Append(c);
                }
            }
            return sb == null ? s : sb.ToString();
        }

        public static string EscapeSharedString(string s) {
            s = CleanXmlText(s);
            if (s.IndexOf("_x", StringComparison.Ordinal) >= 0) {
                s = HexEscapeRx.Replace(s, "_x005F_x$1_");
            }
            return EscapeXml(s, false);
        }

        public int InternString(string s) {
            if (s == null) s = "";
            SharedStringCount++;
            int id;
            if (!_ssMap.TryGetValue(s, out id)) {
                id = SharedStrings.Count;
                _ssMap[s] = id;
                SharedStrings.Add(s);
            }
            return id;
        }

        public int GetNumFmtId(string fmt) {
            if (string.IsNullOrEmpty(fmt)) return 0;
            int id;
            if (!_numFmtMap.TryGetValue(fmt, out id)) {
                id = _nextNumFmtId++;
                _numFmtMap[fmt] = id;
                CustomNumFmts.Add(new KeyValuePair<int, string>(id, fmt));
            }
            return id;
        }

        public int GetFontId(string name, double size, bool bold, bool italic, bool underline, string rgb) {
            if (string.IsNullOrEmpty(name)) name = DefaultFontName;
            if (size <= 0) size = DefaultFontSize;
            string key = name + "|" + size.ToString("R", CultureInfo.InvariantCulture) + "|" + (bold ? "1" : "0") + (italic ? "1" : "0") + (underline ? "1" : "0") + "|" + (rgb ?? "");
            int id;
            if (!_fontMap.TryGetValue(key, out id)) {
                var sb = new StringBuilder("<font>");
                if (bold) sb.Append("<b/>");
                if (italic) sb.Append("<i/>");
                if (underline) sb.Append("<u/>");
                sb.Append("<sz val=\"").Append(size.ToString("R", CultureInfo.InvariantCulture)).Append("\"/>");
                if (!string.IsNullOrEmpty(rgb)) sb.Append("<color rgb=\"FF").Append(rgb).Append("\"/>");
                sb.Append("<name val=\"").Append(EscapeXml(name, true)).Append("\"/>");
                sb.Append("</font>");
                id = FontXmls.Count;
                _fontMap[key] = id;
                FontXmls.Add(sb.ToString());
            }
            return id;
        }

        public int GetFillId(string rgb) {
            if (string.IsNullOrEmpty(rgb)) return 0;
            int id;
            if (!_fillMap.TryGetValue(rgb, out id)) {
                id = FillXmls.Count;
                _fillMap[rgb] = id;
                FillXmls.Add("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF" + rgb + "\"/><bgColor indexed=\"64\"/></patternFill></fill>");
            }
            return id;
        }

        static void AppendSide(StringBuilder sb, string tag, string style, string rgb) {
            if (string.IsNullOrEmpty(style)) {
                sb.Append('<').Append(tag).Append("/>");
            } else {
                sb.Append('<').Append(tag).Append(" style=\"").Append(style).Append("\">");
                if (!string.IsNullOrEmpty(rgb)) sb.Append("<color rgb=\"FF").Append(rgb).Append("\"/>");
                sb.Append("</").Append(tag).Append('>');
            }
        }

        public int GetBorderId(string ls, string lc, string rs, string rc, string ts, string tc, string bs, string bc) {
            if (ls == null && rs == null && ts == null && bs == null) return 0;
            string key = (ls ?? "") + ":" + (lc ?? "") + "|" + (rs ?? "") + ":" + (rc ?? "") + "|" + (ts ?? "") + ":" + (tc ?? "") + "|" + (bs ?? "") + ":" + (bc ?? "");
            int id;
            if (!_borderMap.TryGetValue(key, out id)) {
                var sb = new StringBuilder("<border>");
                AppendSide(sb, "left", ls, lc);
                AppendSide(sb, "right", rs, rc);
                AppendSide(sb, "top", ts, tc);
                AppendSide(sb, "bottom", bs, bc);
                sb.Append("<diagonal/></border>");
                id = BorderXmls.Count;
                _borderMap[key] = id;
                BorderXmls.Add(sb.ToString());
            }
            return id;
        }

        public int GetXfId(int numFmtId, int fontId, int fillId, int borderId, string hAlign, string vAlign, bool wrap, int indent) {
            string key = numFmtId + "|" + fontId + "|" + fillId + "|" + borderId + "|" + (hAlign ?? "") + "|" + (vAlign ?? "") + "|" + (wrap ? "1" : "0") + "|" + indent;
            int id;
            if (!_xfMap.TryGetValue(key, out id)) {
                var sb = new StringBuilder("<xf numFmtId=\"");
                sb.Append(numFmtId).Append("\" fontId=\"").Append(fontId).Append("\" fillId=\"").Append(fillId).Append("\" borderId=\"").Append(borderId).Append("\" xfId=\"0\"");
                if (numFmtId != 0) sb.Append(" applyNumberFormat=\"1\"");
                if (fontId != 0) sb.Append(" applyFont=\"1\"");
                if (fillId != 0) sb.Append(" applyFill=\"1\"");
                if (borderId != 0) sb.Append(" applyBorder=\"1\"");
                bool hasAlign = !string.IsNullOrEmpty(hAlign) || !string.IsNullOrEmpty(vAlign) || wrap || indent > 0;
                if (hasAlign) {
                    sb.Append(" applyAlignment=\"1\"><alignment");
                    if (!string.IsNullOrEmpty(hAlign)) sb.Append(" horizontal=\"").Append(hAlign).Append('"');
                    if (!string.IsNullOrEmpty(vAlign)) sb.Append(" vertical=\"").Append(vAlign).Append('"');
                    if (wrap) sb.Append(" wrapText=\"1\"");
                    if (indent > 0) sb.Append(" indent=\"").Append(indent).Append('"');
                    sb.Append("/></xf>");
                } else {
                    sb.Append("/>");
                }
                id = XfXmls.Count;
                _xfMap[key] = id;
                XfXmls.Add(sb.ToString());
            }
            return id;
        }

        public int GetDxfId(string fillRgb, string fontRgb, bool bold) {
            string key = (fillRgb ?? "") + "|" + (fontRgb ?? "") + "|" + (bold ? "1" : "0");
            int id;
            if (!_dxfMap.TryGetValue(key, out id)) {
                var sb = new StringBuilder("<dxf>");
                if (bold || !string.IsNullOrEmpty(fontRgb)) {
                    sb.Append("<font>");
                    if (bold) sb.Append("<b/><i val=\"0\"/>");
                    if (!string.IsNullOrEmpty(fontRgb)) sb.Append("<color rgb=\"FF").Append(fontRgb).Append("\"/>");
                    sb.Append("</font>");
                }
                if (!string.IsNullOrEmpty(fillRgb)) {
                    sb.Append("<fill><patternFill><bgColor rgb=\"FF").Append(fillRgb).Append("\"/></patternFill></fill>");
                }
                sb.Append("</dxf>");
                id = DxfXmls.Count;
                _dxfMap[key] = id;
                DxfXmls.Add(sb.ToString());
            }
            return id;
        }
    }

    public static class XlsxSheetWriter {
        static readonly string[] ColCache = BuildColCache();
        static string[] BuildColCache() {
            var a = new string[1025];
            for (int c = 1; c <= 1024; c++) a[c] = ColName(c);
            return a;
        }
        static string ColName(int col) {
            if (col >= 1 && col <= 1024 && ColCache != null) return ColCache[col];
            var chars = new char[4];
            int p = 4;
            int n = col;
            while (n > 0) {
                int r = (n - 1) % 26;
                chars[--p] = (char)('A' + r);
                n = (n - 1) / 26;
            }
            return new string(chars, p, 4 - p);
        }

        struct CellSlot {
            public byte Kind;
            public string Str;
            public double Num;
            public string Display;
        }

        // 同じ組み合わせのスタイル操作・罫線操作が当たる行で共有する計算結果
        sealed class RowStyleCache {
            public bool[] Active;      // 値が無くても書き出す列 (塗り・罫線がある)
            public int MinC, MaxC;     // Active の最初と最後の列 (無ければ MinC > MaxC)
            public int[] Xf;           // 列ごとのスタイル番号。-1 = 未計算 (値・文字列・空のセル)
            public int[] XfFormula;    // 列ごとのスタイル番号 (数式のセル。リンクの下線と色を既定にする)
        }

        static void AddToRow<T>(List<T>[] byRow, int r, T item) {
            var list = byRow[r];
            if (list == null) { list = new List<T>(); byRow[r] = list; }
            list.Add(item);
        }

        // 行 r の列 c のセルのスタイル番号を、当たる操作を追加順に重ねて求める (後の操作が前の操作を上書きする)
        static int ResolveXf(XlsxStyleRegistry reg, int r, int c, bool formula, List<int> rStyles, List<int> rBorders, XlsxStyleOp[] styleOps, XlsxBorderOp[] borderOps) {
            string fontName = null; double fontSize = 0;
            bool bold = false, italic = false, underline = false;
            string fontRgb = null, fillRgb = null, numFmt = null, hAlign = null, vAlign = null;
            bool wrap = false; int indent = 0;

            if (formula) {
                underline = true;
                fontRgb = "0563C1";
            }
            if (rStyles != null) {
                for (int i = 0; i < rStyles.Count; i++) {
                    var op = styleOps[rStyles[i]];
                    if (c < op.C1 || c > op.C2) continue;
                    if (!string.IsNullOrEmpty(op.FontName)) fontName = op.FontName;
                    if (op.FontSize > 0) fontSize = op.FontSize;
                    if (op.Bold >= 0) bold = op.Bold == 1;
                    if (op.Italic >= 0) italic = op.Italic == 1;
                    if (op.Underline >= 0) underline = op.Underline == 1;
                    if (!string.IsNullOrEmpty(op.FontRgb)) fontRgb = op.FontRgb;
                    if (!string.IsNullOrEmpty(op.FillRgb)) fillRgb = op.FillRgb;
                    if (!string.IsNullOrEmpty(op.NumFmt)) numFmt = op.NumFmt;
                    if (!string.IsNullOrEmpty(op.HAlign)) hAlign = op.HAlign;
                    if (!string.IsNullOrEmpty(op.VAlign)) vAlign = op.VAlign;
                    if (op.Wrap >= 0) wrap = op.Wrap == 1;
                    if (op.Indent >= 0) indent = op.Indent;
                }
            }

            string ls = null, lc = null, rs = null, rc = null, ts = null, tc = null, bs = null, bc = null;
            if (rBorders != null) {
                for (int i = 0; i < rBorders.Count; i++) {
                    var op = borderOps[rBorders[i]];
                    if (c < op.C1 || c > op.C2) continue;
                    int m = op.EdgeMask;
                    if ((m & 1) != 0 && c == op.C1) { ls = op.Style; lc = op.Rgb; }
                    if ((m & 2) != 0 && c == op.C2) { rs = op.Style; rc = op.Rgb; }
                    if ((m & 4) != 0 && (op.RowSet != null || r == op.R1)) { ts = op.Style; tc = op.Rgb; }
                    if ((m & 8) != 0 && (op.RowSet != null || r == op.R2)) { bs = op.Style; bc = op.Rgb; }
                    if ((m & 16) != 0 && op.RowSet == null && r < op.R2) { bs = op.Style; bc = op.Rgb; }
                    if ((m & 32) != 0 && c < op.C2) { rs = op.Style; rc = op.Rgb; }
                }
            }

            int nfId = reg.GetNumFmtId(numFmt);
            int fId = reg.GetFontId(fontName, fontSize, bold, italic, underline, fontRgb);
            int flId = reg.GetFillId(fillRgb);
            int bId = reg.GetBorderId(ls, lc, rs, rc, ts, tc, bs, bc);
            return reg.GetXfId(nfId, fId, flId, bId, hAlign, vAlign, wrap, indent);
        }

        public static void WriteSheetData(
            TextWriter writer,
            XlsxStyleRegistry reg,
            int maxRow,
            int maxCol,
            XlsxRowBlock[] blocks,
            XlsxSingleCell[] singles,
            XlsxStyleOp[] styleOps,
            XlsxBorderOp[] borderOps,
            Dictionary<int, double> rowHeights,
            HashSet<int> customHeightRows)
        {
            var singleByRow = new Dictionary<int, List<XlsxSingleCell>>();
            if (singles != null) {
                for (int i = 0; i < singles.Length; i++) {
                    var sc = singles[i];
                    List<XlsxSingleCell> list;
                    if (!singleByRow.TryGetValue(sc.Row, out list)) { list = new List<XlsxSingleCell>(); singleByRow[sc.Row] = list; }
                    list.Add(sc);
                }
            }

            // 性能: 行ごとに当たる行ブロック・スタイル操作・罫線操作を前もって一覧にする (各行で全操作を走査しない)。
            // 一覧の中は追加順のまま (後の操作が前の操作を上書きする順序を変えない)。
            var blocksByRow = new List<XlsxRowBlock>[maxRow + 1];
            if (blocks != null) {
                for (int i = 0; i < blocks.Length; i++) {
                    var b = blocks[i];
                    int r2 = Math.Min(maxRow, b.Row + b.RowCount - 1);
                    for (int r = Math.Max(1, b.Row); r <= r2; r++) AddToRow(blocksByRow, r, b);
                }
            }
            var stylesByRow = new List<int>[maxRow + 1];
            if (styleOps != null) {
                for (int i = 0; i < styleOps.Length; i++) {
                    var op = styleOps[i];
                    if (op.RowSet != null) {
                        foreach (int r in op.RowSet) { if (r >= 1 && r <= maxRow) AddToRow(stylesByRow, r, i); }
                    } else {
                        int r2 = Math.Min(maxRow, op.R2);
                        for (int r = Math.Max(1, op.R1); r <= r2; r++) AddToRow(stylesByRow, r, i);
                    }
                }
            }
            var bordersByRow = new List<int>[maxRow + 1];
            if (borderOps != null) {
                for (int i = 0; i < borderOps.Length; i++) {
                    var op = borderOps[i];
                    if (op.RowSet != null) {
                        foreach (int r in op.RowSet) { if (r >= 1 && r <= maxRow) AddToRow(bordersByRow, r, i); }
                    } else {
                        int r2 = Math.Min(maxRow, op.R2);
                        for (int r = Math.Max(1, op.R1); r <= r2; r++) AddToRow(bordersByRow, r, i);
                    }
                }
            }

            // 性能: 当たる操作 (と、その行で上・下・内側の横罫線が付くか) が同じ行は、列ごとのスタイル番号が同じになる。
            // その組み合わせごとに、書き出す列と列ごとのスタイル番号を 1 回だけ求めて使い回す。
            // スタイルの登録順 (styles.xml の番号) は、組み合わせが最初に現れたセルで登録するので、使い回さない場合と同じ。
            var caches = new Dictionary<string, RowStyleCache>(StringComparer.Ordinal);
            RowStyleCache emptyCache = null;
            var sig = new StringBuilder();
            var slots = new CellSlot[maxCol + 1];
            var hasSlot = new bool[maxCol + 1];
            var buf = new StringBuilder(65536);

            buf.Append("<sheetData>");
            for (int r = 1; r <= maxRow; r++) {
                List<int> rStyles = stylesByRow[r];
                List<int> rBorders = bordersByRow[r];
                RowStyleCache cache;
                if (rStyles == null && rBorders == null) {
                    if (emptyCache == null) {
                        emptyCache = new RowStyleCache();
                        emptyCache.Active = new bool[maxCol + 1];
                        emptyCache.MinC = maxCol + 1;
                        emptyCache.MaxC = 0;
                        emptyCache.Xf = new int[maxCol + 1];
                        emptyCache.XfFormula = new int[maxCol + 1];
                        for (int c = 0; c <= maxCol; c++) { emptyCache.Xf[c] = -1; emptyCache.XfFormula[c] = -1; }
                    }
                    cache = emptyCache;
                } else {
                    sig.Clear();
                    if (rStyles != null) {
                        for (int i = 0; i < rStyles.Count; i++) sig.Append(rStyles[i]).Append(',');
                    }
                    sig.Append('|');
                    if (rBorders != null) {
                        for (int i = 0; i < rBorders.Count; i++) {
                            var op = borderOps[rBorders[i]];
                            int m = op.EdgeMask;
                            int f = 0;
                            if ((m & 4) != 0 && (op.RowSet != null || r == op.R1)) f |= 1;
                            if ((m & 8) != 0 && (op.RowSet != null || r == op.R2)) f |= 2;
                            if ((m & 16) != 0 && op.RowSet == null && r < op.R2) f |= 4;
                            sig.Append(rBorders[i]).Append(':').Append(f).Append(',');
                        }
                    }
                    string key = sig.ToString();
                    if (!caches.TryGetValue(key, out cache)) {
                        cache = new RowStyleCache();
                        cache.Active = new bool[maxCol + 1];
                        cache.MinC = maxCol + 1;
                        cache.MaxC = 0;
                        cache.Xf = new int[maxCol + 1];
                        cache.XfFormula = new int[maxCol + 1];
                        for (int c = 0; c <= maxCol; c++) { cache.Xf[c] = -1; cache.XfFormula[c] = -1; }
                        if (rStyles != null) {
                            for (int i = 0; i < rStyles.Count; i++) {
                                var op = styleOps[rStyles[i]];
                                if (!string.IsNullOrEmpty(op.FillRgb)) {
                                    for (int c = op.C1; c <= op.C2; c++) { cache.Active[c] = true; }
                                    if (op.C1 < cache.MinC) cache.MinC = op.C1;
                                    if (op.C2 > cache.MaxC) cache.MaxC = op.C2;
                                }
                            }
                        }
                        if (rBorders != null) {
                            for (int i = 0; i < rBorders.Count; i++) {
                                var op = borderOps[rBorders[i]];
                                int m = op.EdgeMask;
                                bool horiz = ((m & 4) != 0 && (op.RowSet != null || r == op.R1))
                                          || ((m & 8) != 0 && (op.RowSet != null || r == op.R2))
                                          || ((m & 16) != 0 && op.RowSet == null && r < op.R2);
                                if (horiz || (m & 32) != 0) {
                                    for (int c = op.C1; c <= op.C2; c++) { cache.Active[c] = true; }
                                    if (op.C1 < cache.MinC) cache.MinC = op.C1;
                                    if (op.C2 > cache.MaxC) cache.MaxC = op.C2;
                                } else {
                                    if ((m & 1) != 0) { cache.Active[op.C1] = true; if (op.C1 < cache.MinC) cache.MinC = op.C1; if (op.C1 > cache.MaxC) cache.MaxC = op.C1; }
                                    if ((m & 2) != 0) { cache.Active[op.C2] = true; if (op.C2 < cache.MinC) cache.MinC = op.C2; if (op.C2 > cache.MaxC) cache.MaxC = op.C2; }
                                }
                            }
                        }
                        caches[key] = cache;
                    }
                }
                List<XlsxRowBlock> rBlocks = blocksByRow[r];
                List<XlsxSingleCell> rSingles;
                singleByRow.TryGetValue(r, out rSingles);

                int minC = cache.MinC;
                int maxC = cache.MaxC;

                if (rBlocks != null) {
                    for (int i = 0; i < rBlocks.Count; i++) {
                        var b = rBlocks[i];
                        int ri = r - b.Row;
                        for (int j = 0; j < b.ColCount; j++) {
                            byte k = b.Kinds[ri, j];
                            if (k == 0) continue;
                            int c = b.Col + j;
                            slots[c].Kind = k;
                            slots[c].Str = b.Strs[ri, j];
                            slots[c].Num = b.Nums[ri, j];
                            slots[c].Display = b.Displays[ri, j];
                            hasSlot[c] = true;
                            if (c < minC) minC = c;
                            if (c > maxC) maxC = c;
                        }
                    }
                }
                if (rSingles != null) {
                    for (int i = 0; i < rSingles.Count; i++) {
                        var sc = rSingles[i];
                        int c = sc.Col;
                        slots[c].Kind = sc.Kind;
                        slots[c].Str = sc.Str;
                        slots[c].Num = sc.Num;
                        slots[c].Display = sc.Display;
                        hasSlot[c] = true;
                        if (c < minC) minC = c;
                        if (c > maxC) maxC = c;
                    }
                }

                double ht = 0;
                bool hasHt = rowHeights != null && rowHeights.TryGetValue(r, out ht);
                if (maxC == 0 && !hasHt) continue;

                buf.Append("<row r=\"").Append(r).Append('"');
                if (hasHt) {
                    buf.Append(" ht=\"").Append(ht.ToString("R", CultureInfo.InvariantCulture)).Append('"');
                    if (customHeightRows != null && customHeightRows.Contains(r)) {
                        buf.Append(" customHeight=\"1\"");
                    }
                }
                if (maxC == 0) {
                    buf.Append("/>");
                    if (buf.Length >= 32768) { writer.Write(buf.ToString()); buf.Clear(); }
                    continue;
                }
                buf.Append('>');

                for (int c = minC; c <= maxC; c++) {
                    if (!hasSlot[c] && !cache.Active[c]) continue;
                    byte kind = hasSlot[c] ? slots[c].Kind : (byte)0;

                    int[] xfs = kind == 3 ? cache.XfFormula : cache.Xf;
                    int xfId = xfs[c];
                    if (xfId < 0) {
                        xfId = ResolveXf(reg, r, c, kind == 3, rStyles, rBorders, styleOps, borderOps);
                        xfs[c] = xfId;
                    }

                    buf.Append("<c r=\"").Append(ColName(c)).Append(r).Append('"');
                    if (xfId != 0) { buf.Append(" s=\"").Append(xfId).Append('"'); }

                    if (kind == 0) {
                        buf.Append("/>");
                    } else if (kind == 1) {
                        int ssId = reg.InternString(slots[c].Str);
                        buf.Append(" t=\"s\"><v>").Append(ssId).Append("</v></c>");
                    } else if (kind == 2) {
                        double d = slots[c].Num;
                        if (double.IsNaN(d) || double.IsInfinity(d)) {
                            buf.Append("/>");
                        } else {
                            if (d == 0.0) d = 0.0;
                            buf.Append("><v>").Append(d.ToString("R", CultureInfo.InvariantCulture)).Append("</v></c>");
                        }
                    } else if (kind == 3) {
                        buf.Append(" t=\"str\"><f>")
                           .Append(XlsxStyleRegistry.EscapeXml(slots[c].Str, false))
                           .Append("</f><v>")
                           .Append(XlsxStyleRegistry.EscapeXml(slots[c].Display ?? "", false))
                           .Append("</v></c>");
                    }

                    hasSlot[c] = false;
                }
                buf.Append("</row>");
                if (buf.Length >= 32768) { writer.Write(buf.ToString()); buf.Clear(); }
            }
            buf.Append("</sheetData>");
            writer.Write(buf.ToString());
        }

        public static void WriteSharedStrings(TextWriter writer, XlsxStyleRegistry reg) {
            var buf = new StringBuilder(65536);
            buf.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"")
               .Append(reg.SharedStringCount)
               .Append("\" uniqueCount=\"")
               .Append(reg.SharedStrings.Count)
               .Append("\">");
            var list = reg.SharedStrings;
            for (int i = 0; i < list.Count; i++) {
                buf.Append("<si><t xml:space=\"preserve\">")
                   .Append(XlsxStyleRegistry.EscapeSharedString(list[i]))
                   .Append("</t></si>");
                if (buf.Length >= 32768) { writer.Write(buf.ToString()); buf.Clear(); }
            }
            buf.Append("</sst>");
            writer.Write(buf.ToString());
        }
    }

    // 図形 1 つ (XRayXlsx.ps1 の Add-XlsxShape / Add-XlsxPath / Add-XlsxBars / Add-XlsxConnector が作る)。項目は New-XlsxShapeObject の [pscustomobject] と同じ
    public sealed class XlsxShape {
        public string Kind, Name, Description, Geometry, FillRgb, LineRgb, Ops, FontName = "", HAlign = "ctr", VAnchor = "ctr";
        public double X, Y, Width, Height, LineWidth = 1, FillAlpha = 1, LineSpacing;
        public bool LineDash, Arrow;
        public object[] Adjust;
        public double[] Pts, RunSizes;
        public string[] RunTexts, RunRgbs;
        public bool[] RunBolds;
        public int[] RunLines;
        public int LineCount;
    }

    // グループの中の図形の XML (XRayXlsx.ps1 の Get-XlsxShapeXml と同じ XML を書く)
    public static class XlsxDrawingWriter {
        const double Emu = 9525;
        static string N(double v) { return Convert.ToInt64(v).ToString(CultureInfo.InvariantCulture); }   // 最も近い整数 (中間は偶数。PowerShell の [long] と同じ)
        static double[] Bounds(XlsxShape s) {
            if (s.Kind == "Shape") return new[] { s.X, s.Y, s.X + s.Width, s.Y + s.Height };
            double l = s.Pts[0], t = s.Pts[1], r = l, b = t;
            for (int i = 2; i < s.Pts.Length; i += 2) {
                double x = s.Pts[i], y = s.Pts[i + 1];
                if (x < l) l = x; else if (x > r) r = x;
                if (y < t) t = y; else if (y > b) b = y;
            }
            if (s.Kind == "Path" && s.LineRgb != null) {
                double pad = Math.Max(2.0, s.LineWidth * 96.0 / 72.0);
                return new[] { l - pad, t - pad, r + pad, b + pad };
            }
            return new[] { l, t, r, b };
        }
        public static double[] Extent(XlsxShape[] shapes, double w, double h) {
            foreach (var s in shapes) { var b = Bounds(s); if (b[2] > w) w = b[2]; if (b[3] > h) h = b[3]; }
            return new[] { w, h };
        }
        static void Fill(StringBuilder sb, string rgb, double alpha) {
            if (string.IsNullOrEmpty(rgb)) { sb.Append("<a:noFill/>"); return; }
            sb.Append("<a:solidFill><a:srgbClr val=\"").Append(rgb);
            if (alpha < 1.0) sb.Append("\"><a:alpha val=\"").Append(N(Math.Max(0.0, alpha) * 100000)).Append("\"/></a:srgbClr></a:solidFill>");
            else sb.Append("\"/></a:solidFill>");
        }
        static void Line(StringBuilder sb, XlsxShape s, bool dash, bool arrow, bool round) {
            if (string.IsNullOrEmpty(s.LineRgb)) { sb.Append("<a:ln><a:noFill/></a:ln>"); return; }
            sb.Append("<a:ln w=\"").Append(N(s.LineWidth * 12700)).Append('"');
            if (round) sb.Append(" cap=\"rnd\"");
            sb.Append("><a:solidFill><a:srgbClr val=\"").Append(s.LineRgb).Append("\"/></a:solidFill>");
            if (dash) sb.Append("<a:prstDash val=\"dash\"/>");
            if (round) sb.Append("<a:round/>");
            if (arrow) sb.Append("<a:tailEnd type=\"triangle\" w=\"med\" len=\"med\"/>");
            sb.Append("</a:ln>");
        }
        static void Pt(StringBuilder sb, double x, double y) { sb.Append("<a:pt x=\"").Append(N(x * Emu)).Append("\" y=\"").Append(N(y * Emu)).Append("\"/>"); }
        static void Geometry(StringBuilder sb, XlsxShape s, double l, double t) {
            var p = s.Pts;
            if (s.Kind == "Bars") {
                for (int i = 0; i < p.Length; i += 4) {
                    double x0 = p[i] - l, y0 = p[i + 1] - t, x1 = p[i + 2] - l, y1 = p[i + 3] - t;
                    sb.Append("<a:moveTo>"); Pt(sb, x0, y0); sb.Append("</a:moveTo><a:lnTo>"); Pt(sb, x1, y0);
                    sb.Append("</a:lnTo><a:lnTo>"); Pt(sb, x1, y1); sb.Append("</a:lnTo><a:lnTo>"); Pt(sb, x0, y1); sb.Append("</a:lnTo><a:close/>");
                }
                return;
            }
            int at = 0;
            foreach (char op in s.Ops) {
                if (op == 'Z') { sb.Append("<a:close/>"); continue; }
                string tag = op == 'M' ? "moveTo" : op == 'C' ? "cubicBezTo" : "lnTo";
                sb.Append("<a:").Append(tag).Append('>');
                for (int k = op == 'C' ? 3 : 1; k > 0; k--) { Pt(sb, p[at] - l, p[at + 1] - t); at += 2; }
                sb.Append("</a:").Append(tag).Append('>');
            }
        }
        static void Text(StringBuilder sb, XlsxShape s) {
            sb.Append("<xdr:txBody><a:bodyPr vertOverflow=\"overflow\" horzOverflow=\"overflow\" wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"")
              .Append(s.VAnchor).Append("\" anchorCtr=\"0\" rtlCol=\"0\"><a:noAutofit/></a:bodyPr><a:lstStyle/>");
            string font = "";
            if (!string.IsNullOrEmpty(s.FontName)) {
                string face = XlsxStyleRegistry.EscapeXml(s.FontName, true);
                font = "<a:latin typeface=\"" + face + "\"/><a:ea typeface=\"" + face + "\"/><a:cs typeface=\"" + face + "\"/>";
            }
            int i = 0;
            for (int line = 0; line < s.LineCount; line++) {
                sb.Append("<a:p><a:pPr algn=\"").Append(s.HAlign);
                if (s.LineSpacing > 0) sb.Append("\"><a:lnSpc><a:spcPts val=\"").Append(N(s.LineSpacing * 100)).Append("\"/></a:lnSpc></a:pPr>"); else sb.Append("\"/>");
                double size = 9;
                for (; i < s.RunTexts.Length && s.RunLines[i] == line; i++) {
                    size = s.RunSizes[i];
                    if (string.IsNullOrEmpty(s.RunTexts[i])) continue;
                    sb.Append("<a:r><a:rPr lang=\"ja-JP\" altLang=\"en-US\" sz=\"").Append(N(size * 100)).Append('"');
                    if (s.RunBolds[i]) sb.Append(" b=\"1\"");
                    sb.Append('>');
                    if (!string.IsNullOrEmpty(s.RunRgbs[i])) sb.Append("<a:solidFill><a:srgbClr val=\"").Append(s.RunRgbs[i]).Append("\"/></a:solidFill>");
                    sb.Append(font).Append("</a:rPr><a:t>").Append(XlsxStyleRegistry.EscapeXml(s.RunTexts[i], false)).Append("</a:t></a:r>");
                }
                sb.Append("<a:endParaRPr lang=\"ja-JP\" altLang=\"en-US\" sz=\"").Append(N(size * 100)).Append("\"/></a:p>");
            }
            sb.Append("</xdr:txBody>");
        }
        public static void Append(StringBuilder sb, XlsxShape[] shapes, double baseX, double baseY, int id) {
            foreach (var s in shapes) {
                bool connector = s.Kind == "Connector";
                var b = Bounds(s);
                string cx = N((b[2] - b[0]) * Emu), cy = N((b[3] - b[1]) * Emu);
                sb.Append(connector ? "<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr>" : "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr>");
                sb.Append("<xdr:cNvPr id=\"").Append((id++).ToString(CultureInfo.InvariantCulture)).Append("\" name=\"").Append(XlsxStyleRegistry.EscapeXml(s.Name, true))
                  .Append("\" descr=\"").Append(XlsxStyleRegistry.EscapeXml(s.Description, true)).Append("\"/>");
                sb.Append(connector ? "<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>" : "<xdr:cNvSpPr/></xdr:nvSpPr>").Append("<xdr:spPr><a:xfrm");
                if (connector && s.Pts[2] < s.Pts[0]) sb.Append(" flipH=\"1\"");
                if (connector && s.Pts[3] < s.Pts[1]) sb.Append(" flipV=\"1\"");
                sb.Append("><a:off x=\"").Append(N((baseX + b[0]) * Emu)).Append("\" y=\"").Append(N((baseY + b[1]) * Emu))
                  .Append("\"/><a:ext cx=\"").Append(cx).Append("\" cy=\"").Append(cy).Append("\"/></a:xfrm>");
                if (connector) {
                    sb.Append("<a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom>");
                    Line(sb, s, false, s.Arrow, false);
                    sb.Append("</xdr:spPr></xdr:cxnSp>");
                    continue;
                }
                if (s.Kind != "Shape") {
                    sb.Append("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"l\" t=\"t\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"").Append(cx).Append("\" h=\"").Append(cy).Append('"');
                    if (string.IsNullOrEmpty(s.FillRgb)) sb.Append(" fill=\"none\"");
                    sb.Append('>');
                    Geometry(sb, s, b[0], b[1]);
                    sb.Append("</a:path></a:pathLst></a:custGeom>");
                    Fill(sb, s.FillRgb, 1);
                    Line(sb, s, s.LineDash, s.Arrow, true);
                    sb.Append("</xdr:spPr></xdr:sp>");
                    continue;
                }
                sb.Append("<a:prstGeom prst=\"").Append(s.Geometry).Append("\"><a:avLst>");
                if (s.Adjust != null) for (int i = 0; i < s.Adjust.Length; i += 2) sb.Append("<a:gd name=\"").Append(s.Adjust[i]).Append("\" fmla=\"val ").Append(Convert.ToInt64(s.Adjust[i + 1]).ToString(CultureInfo.InvariantCulture)).Append("\"/>");
                sb.Append("</a:avLst></a:prstGeom>");
                Fill(sb, s.FillRgb, s.FillAlpha);
                Line(sb, s, s.LineDash, false, false);
                sb.Append("</xdr:spPr>");
                if (s.LineCount > 0) Text(sb, s);
                sb.Append("</xdr:sp>");
            }
        }
    }
}
'@
