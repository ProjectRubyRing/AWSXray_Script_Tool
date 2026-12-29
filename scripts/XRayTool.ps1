<#
.SYNOPSIS
  AWS X-Ray トレース調査ツール 統合エントリポイント (CLI / .bat 起動 / C# 並列コンパイル基盤 / Base64 単体復元)。
.DESCRIPTION
  アクション (第 1 引数または -Action):
    SaveClipboard : クリップボードの Raw data JSON / トレース一覧を監視・保存 (1_SaveRawJsonFromClipboard.bat)
    Convert       : Raw data JSON を Excel ブックに変換 (2_ConvertJsonToExcel.bat / 2_ConvertJsonToExcel_Clipboard.bat)
    FormatList    : トレース一覧テキストを Excel ブックに整形・集計 (3_FormatTraceList.bat / 3_FormatTraceList_Clipboard.bat)
    RestoreBase64 : Base64 テキストから Excel ファイルを復元 (4_RestoreExcelFromBase64.bat。このファイル単体でも動作)
    EncodeBase64  : Excel ファイルを配布用 Base64 テキストに変換 (このファイル単体でも動作)
    BuildGuide    : XRay_Guide.xlsx を生成
    ReplaceFile   : 同一フォルダ内の一時ファイルを既存ファイルと安全に置換
    WarmUp        : バックグラウンドランスペースでの初回 JIT ウォームアップ (内部用)
  注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#>
[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(Position = 0)]
    [ValidateSet('SaveClipboard', 'Convert', 'FormatList', 'RestoreBase64', 'EncodeBase64', 'BuildGuide', 'ReplaceFile', 'WarmUp')]
    [string]$Action,
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$RemainingArgs,
    [string[]]$Path,
    [string[]]$InputPath,
    [string]$InputDir,
    [string]$OutputPath,
    [string]$OutputDir,
    [string]$TraceListDir,
    [string]$Region,
    [ValidateSet('InputOrder', 'ResponseTime', 'Duration')]
    [string]$SortBy,
    [int]$Buckets = 0,
    [double]$SlowBorrowMs = -1,
    [ValidateRange(100, 10000)]
    [int]$PollMs = 500,
    [int]$MaxPolls = 0,
    [int]$LineLength = 76,
    [switch]$Clipboard,
    [switch]$Force,
    [switch]$NoOpen,
    [switch]$NoIndex,
    [switch]$Visible,
    [switch]$NoDetails,
    [switch]$NoTraceMap,
    [switch]$Once,
    [switch]$Manual,
    [switch]$NoSound,
    [scriptblock]$ClipboardProvider,
    [scriptblock]$SequenceProvider,
    [string]$TempPath,
    [string]$BackupPath,
    [Threading.WaitHandle]$Ready,
    $Native,
    [ValidateSet('Map', 'Book', 'List')]
    [string]$Part
)

$ErrorActionPreference = 'Stop'

# ================================================================ C# ソースとバックグラウンドコンパイル基盤 (旧 XRayNative.ps1)
if ($null -eq $script:XRayNativeJob) { $script:XRayNativeJob = $null }
if ($null -eq $script:XRayWarmUpGate) { $script:XRayWarmUpGate = $null }
if ($null -eq $script:XRayWarmUpJobs) { $script:XRayWarmUpJobs = $null }
if ($null -eq $script:XRayInitialState) { $script:XRayInitialState = $null }

function Clear-XRayWarmUpJobs {
    # 完了済みの裏ランスペースを破棄し、対話セッションでの連続実行時にメモリを残さない
    if ($null -eq $script:XRayWarmUpJobs) { return }
    $stillRunning = $false
    foreach ($w in $script:XRayWarmUpJobs) {
        if ($null -eq $w.Shell) { continue }
        if ($w.Handle.IsCompleted) {
            try { $w.Shell.Dispose() } catch { Write-Verbose $_.Exception.Message }
            $w.Shell = $null
        } else {
            $stillRunning = $true
        }
    }
    if (-not $stillRunning) {
        $script:XRayWarmUpJobs = $null
        if ($null -ne $script:XRayWarmUpGate) {
            try { $script:XRayWarmUpGate.Dispose() } catch { Write-Verbose $_.Exception.Message }
            $script:XRayWarmUpGate = $null
        }
    }
}

function Start-XRayNativeCompile {
    # C# のコンパイルを裏で始める (コンパイル済みなら何もしない)
    Clear-XRayWarmUpJobs
    if ($null -ne $script:XRayNativeJob) { return }
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) { if ($null -ne $asm.GetType('XRayTool.XlsxSheetWriter', $false)) { return } }
    try {
        if ($PSVersionTable.PSEdition -eq 'Desktop') {
            # Windows PowerShell 5.1: 空の InitialSessionState (数 ms で起動) から CSharpCodeProvider を直接呼び、
            # CreateDefault() のスナップイン読込 (約 0.4 秒のメインスレッド停止) を避ける
            $emptyState = [Management.Automation.Runspaces.InitialSessionState]::Create()
            $shell = [powershell]::Create($emptyState)
            [void]$shell.AddScript(@'
param([string]$Source)
$cp = New-Object System.CodeDom.Compiler.CompilerParameters -ArgumentList @(,[string[]]@('System.dll', 'System.Core.dll'))
$cp.GenerateInMemory = $true
$cp.GenerateExecutable = $false
$cp.TreatWarningsAsErrors = $false
$cp.CompilerOptions = '/optimize+'
$prov = New-Object Microsoft.CSharp.CSharpCodeProvider
try {
    $res = $prov.CompileAssemblyFromSource($cp, $Source)
    if ($res.Errors.HasErrors) { throw $res.Errors[0].ErrorText }
    [void]$res.CompiledAssembly
} finally {
    $prov.Dispose()
}
'@).AddArgument($script:XlsxSerializerSource)
            $script:XRayNativeJob = [pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke() }
            return
        }
        # PowerShell 7 では JSON の読み取り部も同時にコンパイルする (CreateDefault2 を WarmUp と共有して起動負荷を抑える)
        $source = $script:XRayJsonReaderSource + "`n" + $script:XlsxSerializerSource
        if ($null -eq $script:XRayInitialState) {
            $script:XRayInitialState = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
        }
        $shell = [powershell]::Create($script:XRayInitialState)
        [void]$shell.AddScript('param($Source) Add-Type -TypeDefinition $Source -ErrorAction Stop').AddArgument($source)
        $script:XRayNativeJob = [pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke() }
    } catch { Write-Verbose ('C# のコンパイルを裏で始められません (使うときにコンパイルします): {0}' -f $_.Exception.Message) }
}

function Wait-XRayNativeCompile {
    # 裏で始めたコンパイルが終わるのを待つ (始めていなければ何もしない)。成否は型の有無で判定する
    $job = $script:XRayNativeJob
    if ($null -eq $job) { Clear-XRayWarmUpJobs; return }
    $script:XRayNativeJob = $null
    try { [void]$job.Shell.EndInvoke($job.Handle) } catch { Write-Verbose $_.Exception.Message } finally { $job.Shell.Dispose(); Clear-XRayWarmUpJobs }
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
        if ($null -eq $script:XRayInitialState) {
            $script:XRayInitialState = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
        }
        $jobs = [System.Collections.Generic.List[object]]::new()
        foreach ($part in $Parts) {
            $shell = [powershell]::Create($script:XRayInitialState)
            [void]$shell.AddCommand("$PSScriptRoot\XRayTool.ps1").AddParameter('Action', 'WarmUp').AddParameter('Ready', $gate).AddParameter('Native', $script:XRayNativeJob.Handle).AddParameter('Part', $part)
            $jobs.Add([pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke() })
        }
        $script:XRayWarmUpGate = $gate
        $script:XRayWarmUpJobs = $jobs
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
                    var arr = new object[e.GetArrayLength()];
                    int ai = 0;
                    foreach (var x in e.EnumerateArray()) { arr[ai++] = Convert(x); }
                    return arr;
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

        struct StackItem {
            public IDictionary Doc;
            public string Kind;
            public TraceNode Parent;
            public StackItem(IDictionary doc, string kind, TraceNode parent) { Doc = doc; Kind = kind; Parent = parent; }
        }

        public static string AsPsString(object v) {
            if (v == null) return "";
            var s = v as string;
            if (s != null) return s;
            if (v is bool) return (bool)v ? "True" : "False";
            var f = v as IFormattable;
            return f != null ? f.ToString(null, CultureInfo.InvariantCulture) : v.ToString();
        }

        static string NonBlankScalar(object v) {
            if (v == null || v is IDictionary) return null;
            string s = AsPsString(v);
            return string.IsNullOrWhiteSpace(s) ? null : s;
        }

        static object ToEpochDouble(object tv) {
            if (tv == null || tv is bool) return null;
            if (tv is double) {
                double d = (double)tv;
                return (double.IsNaN(d) || double.IsInfinity(d)) ? null : (object)d;
            }
            if (tv is decimal) {
                decimal dv = (decimal)tv;
                decimal whole = decimal.Truncate(dv);
                if (whole != dv && whole < 9007199254740992m && whole > -9007199254740992m) {
                    return (object)((double)whole + (double)(dv - whole));
                }
                return (object)(double)dv;
            }
            if (tv is long) return (object)(double)(long)tv;
            if (tv is int) return (object)(double)(int)tv;
            var s = tv as string;
            if (s != null) {
                if (string.IsNullOrWhiteSpace(s)) return null;
                double parsed;
                if (!double.TryParse(s.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out parsed) || double.IsNaN(parsed) || double.IsInfinity(parsed)) return null;
                return (object)parsed;
            }
            try {
                double num = Convert.ToDouble(tv, CultureInfo.InvariantCulture);
                return (double.IsNaN(num) || double.IsInfinity(num)) ? null : (object)num;
            } catch { return null; }
        }

        // ConvertTo-CellText -SingleLine と同一の整形 (制御文字の除去、改行・タブの単一空白化、32000 文字制限。再実行しても同じ結果になる冪等な整形)
        public static string CleanSingleLine(string s) {
            if (string.IsNullOrEmpty(s)) return "";
            bool alreadyTrunc = s.Length <= 32014 && s.EndsWith("...(truncated)", StringComparison.Ordinal);
            bool need = s.Length > 32000 && !alreadyTrunc;
            if (!need) {
                for (int i = 0; i < s.Length; i++) {
                    if (s[i] < 0x20) { need = true; break; }
                }
            }
            if (!need) return s;
            var sb = new StringBuilder(Math.Min(s.Length, 32032));
            bool pendingSpace = false;
            for (int i = 0; i < s.Length; i++) {
                char c = s[i];
                if (c < 0x20) {
                    if (c == '\r' || c == '\n' || c == '\t') pendingSpace = true;
                    continue;
                }
                if (pendingSpace) {
                    sb.Append(' ');
                    pendingSpace = false;
                }
                sb.Append(c);
            }
            if (pendingSpace) sb.Append(' ');
            string res = sb.ToString();
            if (res.Length > 32000 && !(res.Length <= 32014 && res.EndsWith("...(truncated)", StringComparison.Ordinal))) {
                int len = 32000;
                if (char.IsHighSurrogate(res[len - 1])) len--;
                res = res.Substring(0, len) + "...(truncated)";
            }
            return res;
        }

        public static TraceNode BuildTree(IDictionary rootDoc, string rootKind, TraceNode rootParent, IList nodes) {
            var stack = new Stack<StackItem>();
            stack.Push(new StackItem(rootDoc, rootKind, rootParent));
            TraceNode first = null;
            while (stack.Count > 0) {
                StackItem cur = stack.Pop();
                IDictionary src = cur.Doc;
                TraceNode par = cur.Parent;
                string id = AsPsString(src["id"]);
                if (string.IsNullOrWhiteSpace(id)) throw new InvalidOperationException("セグメント ID がありません。");

                var http = src["http"] as IDictionary;
                var req = http != null ? http["request"] as IDictionary : null;
                var resp = http != null ? http["response"] as IDictionary : null;

                object httpStatus = null;
                object rawStatus = resp != null ? resp["status"] : null;
                if (rawStatus != null && !(rawStatus is bool)) {
                    var rsStr = rawStatus as string;
                    if (rsStr != null) {
                        string rs = rsStr.Trim();
                        if (rs.Length == 3 && rs[0] >= '1' && rs[0] <= '5' && char.IsDigit(rs[1]) && char.IsDigit(rs[2])) {
                            int parsedCode;
                            if (int.TryParse(rs, NumberStyles.None, CultureInfo.InvariantCulture, out parsedCode) && parsedCode >= 100 && parsedCode <= 599) {
                                httpStatus = parsedCode;
                            }
                        }
                    } else if (rawStatus is int) {
                        int iv = (int)rawStatus;
                        if (iv >= 100 && iv <= 599) httpStatus = iv;
                    } else if (rawStatus is long) {
                        long lv = (long)rawStatus;
                        if (lv >= 100 && lv <= 599) httpStatus = (int)lv;
                    } else if (rawStatus is decimal || rawStatus is double || rawStatus is float) {
                        double dv = Convert.ToDouble(rawStatus, CultureInfo.InvariantCulture);
                        if (!double.IsNaN(dv) && !double.IsInfinity(dv) && dv == Math.Truncate(dv) && dv >= 100.0 && dv <= 599.0) {
                            httpStatus = (int)dv;
                        }
                    }
                }

                bool fault = (src["fault"] is bool) && (bool)src["fault"];
                bool err = (src["error"] is bool) && (bool)src["error"];
                bool thr = (src["throttle"] is bool) && (bool)src["throttle"];
                bool inProgress = (src["in_progress"] is bool) && (bool)src["in_progress"];
                if (httpStatus != null) {
                    int hs = (int)httpStatus;
                    if (hs >= 500) fault = true;
                    else if (hs == 429) { thr = true; err = true; }
                    else if (hs >= 400) err = true;
                }
                string status = fault ? "Fault" : (thr ? "Throttle" : (err ? "Error" : (inProgress ? "Pending" : "OK")));

                string origin = AsPsString(src["origin"]);
                if (origin.Length == 0) origin = AsPsString(src["namespace"]);

                var aws = src["aws"] as IDictionary;
                var sql = src["sql"] as IDictionary;
                string resource = req != null ? NonBlankScalar(req["url"]) : null;
                if (resource == null && aws != null) {
                    string op = NonBlankScalar(aws["operation"]);
                    if (op != null) {
                        string target = NonBlankScalar(aws["table_name"]);
                        if (target == null) {
                            var tNames = aws["table_names"] as IList;
                            if (tNames != null && tNames.Count > 0) {
                                var parts = new string[tNames.Count];
                                for (int ti = 0; ti < tNames.Count; ti++) parts[ti] = AsPsString(tNames[ti]);
                                string joined = string.Join(", ", parts);
                                if (!string.IsNullOrWhiteSpace(joined)) target = joined;
                            }
                        }
                        if (target == null) target = NonBlankScalar(aws["queue_url"]);
                        if (target == null) {
                            string bucket = NonBlankScalar(aws["bucket_name"]);
                            if (bucket != null) {
                                string objKey = NonBlankScalar(aws["key"]);
                                target = objKey != null ? (bucket + "/" + objKey) : bucket;
                            }
                        }
                        if (target == null) target = NonBlankScalar(aws["function_name"]);
                        if (target == null) target = NonBlankScalar(aws["topic_arn"]);
                        if (target == null) target = NonBlankScalar(aws["stream_name"]);
                        if (target == null) target = NonBlankScalar(aws["state_machine_arn"]);
                        resource = target != null ? (op + " (" + target + ")") : op;
                    }
                }
                if (resource == null && sql != null) resource = NonBlankScalar(sql["sanitized_query"]);
                if (resource == null && sql != null) resource = NonBlankScalar(sql["url"]);
                if (resource == null) {
                    var meta = src["metadata"] as IDictionary;
                    if (meta != null) {
                        foreach (object mns in meta.Keys) {
                            var md = meta[mns] as IDictionary;
                            if (md == null) continue;
                            string q = NonBlankScalar(md["db.query.text"]);
                            if (q == null) q = NonBlankScalar(md["db.statement"]);
                            if (q != null) { resource = q; break; }
                        }
                    }
                    if (resource == null) {
                        var ann = src["annotations"] as IDictionary;
                        if (ann != null) {
                            string q = NonBlankScalar(ann["db_query_text"]);
                            if (q == null) q = NonBlankScalar(ann["db_statement"]);
                            if (q != null) resource = q;
                        }
                    }
                }
                if (resource == null) resource = NonBlankScalar(src["resource_arn"]);
                if (resource == null) resource = "";

                string parentId = AsPsString(src["parent_id"]);
                string hierarchyNote = "";
                if (par != null) {
                    string parId = (string)par.Id;
                    if (parentId.Length > 0 && !string.Equals(parentId, parId, StringComparison.OrdinalIgnoreCase)) {
                        hierarchyNote = "親ノードの ID と parent_id が不一致 (記載値: " + parentId + ") のため、埋め込み先の親ノード配下に表示";
                    }
                    parentId = parId;
                }
                string method = req != null ? AsPsString(req["method"]) : "";

                var node = new TraceNode();
                node.Id = id;
                node.ParentId = parentId;
                node.Name = AsPsString(src["name"]);
                node.Kind = cur.Kind;
                node.Origin = origin;
                node.Start = ToEpochDouble(src["start_time"]);
                node.End = ToEpochDouble(src["end_time"]);
                node.InProgress = inProgress;
                node.Status = status;
                node.Method = method;
                node.HttpStatus = httpStatus;
                node.Resource = resource;
                node.Doc = src;
                node.Parent = par;
                node.Order = nodes.Count;
                node.HierarchyNote = hierarchyNote;

                nodes.Add(node);
                if (first == null) first = node;
                else par.Children.Add(node);

                object subs = src["subsegments"];
                if (subs != null) {
                    var subDict = subs as IDictionary;
                    if (subDict != null) {
                        stack.Push(new StackItem(subDict, "Subsegment", node));
                    } else {
                        var subList = subs as IList;
                        if (subList != null) {
                            for (int k = subList.Count - 1; k >= 0; k--) {
                                object sub = subList[k];
                                var sd = sub as IDictionary;
                                if (sd != null) stack.Push(new StackItem(sd, "Subsegment", node));
                                else if (sub != null) throw new InvalidOperationException("subsegments に不正な要素があります。");
                            }
                        } else {
                            throw new InvalidOperationException("subsegments に不正な要素があります。");
                        }
                    }
                }
            }
            return first;
        }

        public static bool ComputeSelfTimes(IList nodes, IDictionary codesByCat) {
            int count = nodes.Count;
            for (int i = 0; i < count; i++) {
                if (!(nodes[i] is TraceNode)) return false;
            }
            for (int i = 0; i < count; i++) {
                var n = (TraceNode)nodes[i];
                n.Row = i + 1;
                object codeObj = codesByCat[n.Category];
                n.CategoryCode = codeObj != null ? Convert.ToInt32(codeObj, CultureInfo.InvariantCulture) : 0;
                n.DurationMs = null;
                n.SelfMs = null;
                n.SelfIntervals = null;
                n.SlowBorrow = false;
                n.SelfIncomplete = false;
                if (n.Start != null && n.End != null) {
                    double s = (double)n.Start, e = (double)n.End;
                    if (e >= s) n.DurationMs = (e - s) * 1000.0;
                }
            }
            for (int i = 0; i < count; i++) {
                var n = (TraceNode)nodes[i];
                if (n.DurationMs == null) continue;
                List<object> kids = n.Children;
                int kc = kids.Count;
                double ns = (double)n.Start, ne = (double)n.End;
                double dur = (double)n.DurationMs;
                if (kc == 0) {
                    n.SelfMs = n.DurationMs;
                    if (dur > 0.0) n.SelfIntervals = new object[] { new object[] { ns, ne } };
                    continue;
                }
                var starts = new double[kc];
                var ends = new double[kc];
                int m = 0;
                bool inOrder = true;
                for (int ki = 0; ki < kc; ki++) {
                    var c = (TraceNode)kids[ki];
                    if (c.Start != null && c.End != null && (double)c.End < (double)c.Start) {
                        n.SelfIncomplete = true;
                        break;
                    }
                    if ((c.Start != null && (double)c.Start >= ne) || (c.End != null && (double)c.End <= ns)) continue;
                    if (c.Start == null || c.End == null) {
                        n.SelfIncomplete = true;
                        break;
                    }
                    double s = (double)c.Start; if (s < ns) s = ns;
                    double e = (double)c.End; if (e > ne) e = ne;
                    if (e > s) {
                        if (m > 0 && s < starts[m - 1]) inOrder = false;
                        starts[m] = s;
                        ends[m] = e;
                        m++;
                    }
                }
                if (n.SelfIncomplete) continue;
                if (!inOrder) Array.Sort(starts, ends, 0, m);
                double cursor = ns;
                double sum = 0.0;
                var ivs = new List<object>();
                for (int k = 0; k < m; k++) {
                    if (starts[k] > cursor) {
                        ivs.Add(new object[] { cursor, starts[k] });
                        sum += starts[k] - cursor;
                    }
                    if (ends[k] > cursor) cursor = ends[k];
                }
                if (ne > cursor) {
                    ivs.Add(new object[] { cursor, ne });
                    sum += ne - cursor;
                }
                n.SelfIntervals = ivs.ToArray();
                n.SelfMs = sum * 1000.0;
            }
            return true;
        }
    }

    public static class XlsxTextMetrics {
        public static double GetTextWidth(string s, bool bold) {
            if (string.IsNullOrEmpty(s)) return 0.0;
            int w = s.Length;
            for (int i = 0; i < s.Length; i++) {
                if (s[i] > 0x7F) w++;
            }
            return bold ? w * 1.08 : (double)w;
        }

        public static double GetFitWidth(IList texts, double min, double max, double pad, bool bold) {
            double boldFactor = bold ? 1.08 : 1.0;
            double m = 0.0;
            if (texts != null) {
                for (int ti = 0; ti < texts.Count; ti++) {
                    string s = TraceNode.AsPsString(texts[ti]);
                    int raw = s.Length;
                    for (int i = 0; i < s.Length; i++) {
                        if (s[i] > 0x7F) raw++;
                    }
                    double w = raw * boldFactor;
                    if (w + pad >= max) return max;
                    if (w > m) m = w;
                }
            }
            double res = Math.Ceiling(m + pad);
            if (res < min) res = min;
            if (res > max) res = max;
            return res;
        }
    }

    public static class MapTextMetrics {
        static readonly int[] GlyphW = new int[] {
            340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
            430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
            636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
            618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804
        };
        static readonly int[] GlyphWBold = new int[] {
            332, 385, 537, 833, 677, 1141, 828, 296, 492, 492, 677, 833, 347, 468, 347, 594, 677, 677, 677, 677, 677, 677, 677, 677, 677, 677,
            404, 404, 833, 833, 833, 582, 1003, 740, 731, 688, 790, 653, 616, 775, 806, 509, 507, 743, 603, 908, 810, 801, 687, 801, 750, 674,
            661, 783, 729, 1051, 729, 702, 673, 492, 677, 492, 833, 677, 677, 630, 666, 547, 666, 620, 391, 666, 680, 305, 374, 625, 305, 1026,
            680, 649, 666, 666, 470, 550, 426, 680, 609, 895, 641, 609, 567, 652, 500, 652, 833
        };

        static bool IsBreakChar(char c) {
            return c == ' ' || c == '\u3001' || c == '\u3002' || c == ':' || c == '.' || c == '-' || c == '_' || c == '@' || c == '/';
        }

        public static int MeasureEm(string text, bool bold) {
            if (string.IsNullOrEmpty(text)) return 0;
            int[] tbl = bold ? GlyphWBold : GlyphW;
            int kana = bold ? 900 : 816;
            int em = 0;
            for (int i = 0; i < text.Length; i++) {
                int c = text[i];
                if (c >= 0x20 && c <= 0x7E) em += tbl[c - 0x20];
                else if (c >= 0xDC00 && c <= 0xDFFF) continue;
                else if (c == 0xB7) em += 350;
                else if (c >= 0x3040 && c <= 0x30FF) em += kana;
                else if (c < 0x2000) em += 620;
                else em += 1000;
            }
            return em;
        }

        public static int[] CharWidths(string text, bool bold) {
            if (text == null) return new int[0];
            int[] tbl = bold ? GlyphWBold : GlyphW;
            int kana = bold ? 900 : 816;
            var outArr = new int[text.Length];
            for (int i = 0; i < text.Length; i++) {
                int c = text[i];
                if (c >= 0x20 && c <= 0x7E) outArr[i] = tbl[c - 0x20];
                else if (c >= 0xDC00 && c <= 0xDFFF) outArr[i] = 0;
                else if (c == 0xB7) outArr[i] = 350;
                else if (c >= 0x3040 && c <= 0x30FF) outArr[i] = kana;
                else if (c < 0x2000) outArr[i] = 620;
                else outArr[i] = 1000;
            }
            return outArr;
        }

        public static string FitText(string text, double size, double maxWidth, bool bold) {
            string s = TraceNode.CleanSingleLine(text);
            if (MeasureEm(s, bold) * size / 750.0 <= maxWidth) return s;
            const string ell = "\u2026";
            double budget = maxWidth - (1000.0 * size / 750.0);
            int[] em = CharWidths(s, bold);
            double w = 0.0;
            int i = 0;
            while (i < em.Length) {
                double cw = em[i] * size / 750.0;
                if (w + cw > budget) break;
                w += cw;
                i++;
                while (i < em.Length && em[i] == 0) i++;
            }
            return s.Substring(0, i).TrimEnd() + ell;
        }

        public static string[] SplitText(string text, double size, double maxBoxWidth, bool bold) {
            if (string.IsNullOrEmpty(text)) return new string[0];
            double limit = Math.Floor(maxBoxWidth);
            int[] em = CharWidths(text, bold);
            int totalEm = 0;
            for (int k = 0; k < em.Length; k++) totalEm += em[k];
            double totalW = totalEm * size / 750.0;
            double totalPad = totalW * 0.08;
            if (totalPad < 12.0) totalPad = 12.0;
            if (totalW + totalPad <= limit) return new string[] { text };

            var lines = new List<string>();
            string rest = text;
            int baseIdx = 0;
            while (rest.Length > 0) {
                int n = rest.Length;
                int i = 0;
                double w = 0.0;
                while (i < n) {
                    double cw = em[baseIdx + i] * size / 750.0;
                    if (i > 0) {
                        double sum = w + cw;
                        double pad = sum * 0.08;
                        if (pad < 12.0) pad = 12.0;
                        if (sum + pad > limit) break;
                    }
                    w += cw;
                    i++;
                    while (i < n && em[baseIdx + i] == 0) i++;
                }
                if (i == n) { lines.Add(rest); break; }
                int cut = i;
                int half = i / 2;
                for (int j = i; j > half && j > 1; j--) {
                    if (IsBreakChar(rest[j - 1])) { cut = j; break; }
                    if (j < n && rest[j] == '(') { cut = j; break; }
                }
                if (cut > 1 && cut < n && char.IsHighSurrogate(rest[cut - 1]) && char.IsLowSurrogate(rest[cut])) cut--;
                lines.Add(rest.Substring(0, cut).TrimEnd());
                rest = rest.Substring(cut).TrimStart();
                baseIdx += n - rest.Length;
            }
            return lines.ToArray();
        }
    }

    public static class MapLayoutHelper {
        public static double[] GetStripRuns(IList spans, double start, double totalMs, double width) {
            int cnt = spans.Count;
            var lo = new double[cnt];
            var hi = new double[cnt];
            int m = 0;
            double scale = width * 1000.0 / totalMs;
            for (int idx = 0; idx < cnt; idx++) {
                var sp = spans[idx] as IList;
                if (sp == null || sp[0] == null) continue;
                double s = Convert.ToDouble(sp[0], CultureInfo.InvariantCulture);
                bool hasEnd = sp[1] != null;
                double e = hasEnd ? Convert.ToDouble(sp[1], CultureInfo.InvariantCulture) : 0.0;
                if (hasEnd && e < s) continue;
                double x0 = (s - start) * scale;
                double x1 = hasEnd ? (e - start) * scale : width;
                if (x0 < 0.0) x0 = 0.0;
                if (x1 < x0 + 1.5) x1 = x0 + 1.5;
                if (x1 > width) {
                    x1 = width;
                    if (x0 > x1 - 1.5) x0 = x1 - 1.5;
                }
                lo[m] = x0;
                hi[m] = x1;
                m++;
            }
            if (m > 1) Array.Sort(lo, hi, 0, m);
            var runs = new List<double>();
            for (int i = 0; i < m; i++) {
                int last = runs.Count - 1;
                if (last > 0 && lo[i] < runs[last] + 1.0) {
                    if (hi[i] > runs[last]) runs[last] = hi[i];
                } else {
                    runs.Add(lo[i]);
                    runs.Add(hi[i]);
                }
            }
            return runs.ToArray();
        }

        public static double[] GetPortOffsets(int[] partners, double[] desired, double step, double pairStep, double maxHalf) {
            int k = partners.Length;
            var at = new double[k];
            for (int j = 1; j < k; j++) {
                double gapY = partners[j] == partners[j - 1] ? pairStep : step;
                at[j] = at[j - 1] + gapY;
            }
            if (k == 0) return at;
            double span = at[k - 1];
            if (span > 2.0 * maxHalf) {
                double scale = 2.0 * Math.Max(0.0, maxHalf) / span;
                for (int j = 0; j < k; j++) at[j] = at[j] * scale;
                span = at[k - 1];
            }
            var sum = new double[k];
            var cnt = new int[k];
            var mean = new double[k];
            int nb = 0;
            for (int j = 0; j < k; j++) {
                double want = Math.Max(-maxHalf, Math.Min(maxHalf, desired[j])) - at[j];
                sum[nb] = want; cnt[nb] = 1; mean[nb] = want; nb++;
                while (nb > 1 && mean[nb - 2] > mean[nb - 1]) {
                    sum[nb - 2] += sum[nb - 1];
                    cnt[nb - 2] += cnt[nb - 1];
                    mean[nb - 2] = sum[nb - 2] / cnt[nb - 2];
                    nb--;
                }
            }
            int idx = 0;
            for (int b = 0; b < nb; b++) {
                double baseVal = Math.Max(-maxHalf, Math.Min(maxHalf - span, mean[b]));
                for (int m = 0; m < cnt[b]; m++) { at[idx] += baseVal; idx++; }
            }
            return at;
        }

        public static void SetLayerY(int[] ids, double[] desired, double[] up, double[] down, bool[] isDummy, double sep, double dummySep, double top, double bottom, double[] y) {
            int k = ids.Length;
            if (k == 0) return;
            var g = new double[k];
            for (int i = 1; i < k; i++) {
                int a = ids[i - 1], b = ids[i];
                double s = (isDummy[a] || isDummy[b]) ? dummySep : sep;
                g[i] = g[i - 1] + down[a] + s + up[b];
            }
            var size = new int[k];
            var weight = new double[k];
            var mean = new double[k];
            int nb = 0;
            for (int i = 0; i < k; i++) {
                size[nb] = 1;
                mean[nb] = desired[i] - g[i];
                weight[nb] = isDummy[ids[i]] ? 1.0 : 20.0;
                nb++;
                while (nb > 1 && mean[nb - 2] > mean[nb - 1]) {
                    double w = weight[nb - 2] + weight[nb - 1];
                    mean[nb - 2] = (mean[nb - 2] * weight[nb - 2] + mean[nb - 1] * weight[nb - 1]) / w;
                    weight[nb - 2] = w;
                    size[nb - 2] += size[nb - 1];
                    nb--;
                }
            }
            double minQ = top + up[ids[0]];
            double maxQ = bottom - down[ids[k - 1]] - g[k - 1];
            if (maxQ < minQ) maxQ = minQ;
            int idx = 0;
            for (int b = 0; b < nb; b++) {
                double q = mean[b];
                if (q < minQ) q = minQ;
                else if (q > maxQ) q = maxQ;
                for (int j = 0; j < size[b]; j++) { y[ids[idx]] = q + g[idx]; idx++; }
            }
        }
    }

    public static class TimelineBuilder {
        public static object[][] BuildTimelineRows(IList nodes, double totalMs, object traceStartObj, int buckets, IDictionary labelsByCat, IDictionary codesByCat, int pendingCode) {
            int count = nodes.Count;
            for (int i = 0; i < count; i++) {
                if (!(nodes[i] is TraceNode)) return null;
            }
            bool hasStart = traceStartObj != null;
            double t0 = hasStart ? Convert.ToDouble(traceStartObj, CultureInfo.InvariantCulture) : 0.0;
            int lastBucket = buckets - 1;
            int width = 8 + buckets + 6;
            var result = new object[count][];
            for (int i = 0; i < count; i++) {
                var n = (TraceNode)nodes[i];
                var vals = new object[width];
                string name = TraceNode.AsPsString(n.Name);
                if (n.Depth > 0) {
                    name = (n.Depth > 1 ? new string(' ', (n.Depth - 1) * 2) : "") + "\u2514 " + name;
                }
                vals[0] = n.Row;
                vals[1] = TraceNode.CleanSingleLine(name);
                vals[2] = labelsByCat[n.Category];
                vals[3] = n.Status;
                if (n.HttpStatus != null) vals[4] = TraceNode.AsPsString(n.HttpStatus);
                if (n.DurationMs != null) vals[6] = Math.Round((double)n.DurationMs, 3);
                if (n.SelfMs != null) vals[7] = Math.Round((double)n.SelfMs, 3);

                if (hasStart && n.Start != null) {
                    double startMs = ((double)n.Start - t0) * 1000.0;
                    vals[5] = Math.Round(startMs, 3);
                    if (n.End == null || n.DurationMs != null) {
                        object codeBoxed = codesByCat[n.Category];
                        if (totalMs > 0.0) {
                            double endMs = n.DurationMs != null ? ((double)n.End - t0) * 1000.0 : totalMs;
                            int b0 = (int)Math.Floor(startMs / totalMs * buckets + 1e-9);
                            int b1 = (int)Math.Ceiling(endMs / totalMs * buckets - 1e-9) - 1;
                            if (b0 < 0) b0 = 0;
                            if (b0 > lastBucket) b0 = lastBucket;
                            if (b1 < b0) b1 = b0;
                            if (b1 > lastBucket) b1 = lastBucket;
                            if (n.DurationMs != null) {
                                for (int b = b0; b <= b1; b++) vals[8 + b] = codeBoxed;
                            } else {
                                object pendBoxed = pendingCode;
                                vals[8 + b0] = codeBoxed;
                                for (int b = b0 + 1; b <= b1; b++) vals[8 + b] = pendBoxed;
                            }
                        } else {
                            vals[8] = codeBoxed;
                        }
                    }
                }
                int k = 8 + buckets;
                vals[k++] = TraceNode.CleanSingleLine(n.Note ?? "");
                vals[k++] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.Origin));
                vals[k++] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.Method));
                vals[k++] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.Resource));
                vals[k++] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.Id));
                vals[k++] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.ParentId));
                result[i] = vals;
            }
            return result;
        }

        public static int[] BuildCompositeCodes(IList nodes, double totalMs, object traceStartObj, int buckets) {
            var codes = new int[buckets];
            if (totalMs <= 0.0 || traceStartObj == null || nodes == null || nodes.Count == 0) return codes;
            for (int i = 0; i < nodes.Count; i++) {
                if (!(nodes[i] is TraceNode)) return null;
            }
            double t0 = Convert.ToDouble(traceStartObj, CultureInfo.InvariantCulture);
            var cov = new double[buckets, 10];
            int lastBucket = buckets - 1;
            var edge = new double[buckets + 1];
            for (int b = 0; b <= buckets; b++) edge[b] = totalMs * b / buckets;
            for (int i = 0; i < nodes.Count; i++) {
                var n = (TraceNode)nodes[i];
                var ivs = n.SelfIntervals as IList;
                if (ivs == null) continue;
                int code = n.CategoryCode;
                if (code <= 0 || code >= 10) continue;
                for (int j = 0; j < ivs.Count; j++) {
                    var iv = ivs[j] as IList;
                    if (iv == null) continue;
                    double s = (Convert.ToDouble(iv[0], CultureInfo.InvariantCulture) - t0) * 1000.0;
                    double e = (Convert.ToDouble(iv[1], CultureInfo.InvariantCulture) - t0) * 1000.0;
                    if (e <= s) continue;
                    int b0 = (int)Math.Floor(s / totalMs * buckets + 1e-9);
                    int b1 = (int)Math.Ceiling(e / totalMs * buckets - 1e-9) - 1;
                    if (b0 < 0) b0 = 0;
                    if (b0 > lastBucket) b0 = lastBucket;
                    if (b1 < b0) b1 = b0;
                    if (b1 > lastBucket) b1 = lastBucket;
                    for (int b = b0; b <= b1; b++) {
                        double lo = edge[b]; if (s > lo) lo = s;
                        double hi = edge[b + 1]; if (e < hi) hi = e;
                        if (hi > lo) cov[b, code] += hi - lo;
                    }
                }
            }
            for (int b = 0; b < buckets; b++) {
                int best = 0;
                double bestV = 0.0;
                for (int c = 1; c < 10; c++) {
                    if (cov[b, c] > bestV) { bestV = cov[b, c]; best = c; }
                }
                codes[b] = best;
            }
            return codes;
        }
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

    public sealed class DetailSectionResult {
        public XlsxRowBlock Block;
        public int[] SepRows;
        public int[] WrapAbsRows;
        public int[] WrapLines;
    }

    // ノードの属性を「キー.パス, 値」の行に展開する (XRayCommon.ps1 の Expand-XRayDetailRows の PowerShell 版と同じ規則・同じ結果)。
    // 属性の多いトレースでは数万行になり、PowerShell のループでは秒単位かかる
    public static class DetailFlattener {
        public static string[][] Flatten(IDictionary doc, IDictionary skipKeys, IComparer keyComparer) {
            var rows = new List<string[]>();
            foreach (string k in SortedKeys(doc, keyComparer)) { if (!skipKeys.Contains(k)) Add(rows, k, doc[k], keyComparer); }
            return rows.ToArray();
        }
        public static object[] FlattenAll(IList nodes, IDictionary skipKeys, IComparer keyComparer) {
            int count = nodes.Count;
            var result = new object[count];
            for (int i = 0; i < count; i++) {
                var tn = nodes[i] as TraceNode;
                var dict = tn != null ? tn.Doc as Dictionary<string, object> : null;
                if (dict != null) result[i] = Flatten(dict, skipKeys, keyComparer);
            }
            return result;
        }
        public static double MeasureKeyWidths(object[] detailByNode, Dictionary<string, double> keyWidths) {
            double keyMax = 0.0;
            if (detailByNode == null) return 0.0;
            for (int ni = 0; ni < detailByNode.Length; ni++) {
                var kvs = detailByNode[ni] as IList;
                if (kvs == null) continue;
                for (int ki = 0; ki < kvs.Count; ki++) {
                    var kv = kvs[ki] as IList;
                    if (kv == null || kv.Count == 0) continue;
                    string ks = TraceNode.AsPsString(kv[0]);
                    if (keyWidths.ContainsKey(ks)) continue;
                    double w = XlsxTextMetrics.GetTextWidth(ks, false);
                    keyWidths[ks] = w;
                    if (w > keyMax) keyMax = w;
                }
            }
            return keyMax;
        }
        public static DetailSectionResult BuildDetailSection(
            IList nodes,
            object[] detailByNode,
            IDictionary labelsByCat,
            int dFirst,
            double keyAvail,
            int maxLines,
            bool needWrapCheck,
            Dictionary<string, double> keyWidths)
        {
            int nodeCount = nodes.Count;
            int totalRows = 0;
            for (int ni = 0; ni < nodeCount; ni++) {
                if (!(nodes[ni] is TraceNode)) return null;
                var kvs = detailByNode[ni] as IList;
                if (kvs != null) totalRows += kvs.Count;
            }
            if (totalRows == 0) return new DetailSectionResult();
            if (dFirst < 1 || ((long)dFirst + totalRows - 1) > 1048576) {
                throw new InvalidOperationException("Excel の行数・列数上限を超えています。入力を分割してください。");
            }
            var kinds = new byte[totalRows, 9];
            var strs = new string[totalRows, 9];
            var nums = new double[totalRows, 9];
            var disps = new string[totalRows, 9];
            var sepRows = new List<int>();
            var wrapAbs = new List<int>();
            var wrapLines = new List<int>();
            int ri = 0;
            for (int ni = 0; ni < nodeCount; ni++) {
                var n = (TraceNode)nodes[ni];
                var kvs = detailByNode[ni] as IList;
                if (kvs == null || kvs.Count == 0) continue;
                if (ri > 0) sepRows.Add(dFirst + ri);
                bool firstOfNode = true;
                for (int ki = 0; ki < kvs.Count; ki++) {
                    var kv = (IList)kvs[ki];
                    string key = TraceNode.CleanSingleLine(TraceNode.AsPsString(kv[0]));
                    string val = TraceNode.CleanSingleLine(TraceNode.AsPsString(kv[1]));
                    if (needWrapCheck) {
                        double kw;
                        if (!keyWidths.TryGetValue(key, out kw)) kw = XlsxTextMetrics.GetTextWidth(key, false);
                        if (kw > keyAvail) {
                            wrapAbs.Add(dFirst + ri);
                            int lines = (int)Math.Min((double)maxLines, Math.Ceiling(kw / keyAvail));
                            wrapLines.Add(lines);
                        }
                    }
                    if (firstOfNode) {
                        kinds[ri, 0] = 2;
                        nums[ri, 0] = n.Row;
                        kinds[ri, 1] = 1;
                        strs[ri, 1] = TraceNode.CleanSingleLine(TraceNode.AsPsString(n.Name));
                        kinds[ri, 2] = 1;
                        strs[ri, 2] = TraceNode.AsPsString(labelsByCat[n.Category]);
                        firstOfNode = false;
                    }
                    kinds[ri, 3] = 1;
                    strs[ri, 3] = key;
                    kinds[ri, 8] = 1;
                    strs[ri, 8] = val;
                    ri++;
                }
            }
            return new DetailSectionResult {
                Block = new XlsxRowBlock {
                    Row = dFirst, Col = 1, RowCount = totalRows, ColCount = 9,
                    Kinds = kinds, Strs = strs, Nums = nums, Displays = disps
                },
                SepRows = sepRows.ToArray(),
                WrapAbsRows = wrapAbs.ToArray(),
                WrapLines = wrapLines.ToArray()
            };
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
            bool alreadyTrunc = s.Length <= 32014 && s.EndsWith("...(truncated)", StringComparison.Ordinal);
            bool needClean = s.Length > 32000 && !alreadyTrunc;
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
            if (res.Length > 32000 && !(res.Length <= 32014 && res.EndsWith("...(truncated)", StringComparison.Ordinal))) {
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

        static void FlushBuffer(TextWriter writer, StringBuilder buf, ref char[] scratch) {
            int len = buf.Length;
            if (len == 0) return;
            if (scratch == null || scratch.Length < len) scratch = new char[Math.Max(len, 131072)];
            buf.CopyTo(0, scratch, 0, len);
            writer.Write(scratch, 0, len);
            buf.Clear();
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
            var colNames = new string[maxCol + 1];
            for (int c = 1; c <= maxCol; c++) colNames[c] = ColName(c);
            var xfOpen = new List<string>(64);
            var xfEmpty = new List<string>(64);
            xfOpen.Add("\"");
            xfEmpty.Add("\"/>");
            var buf = new StringBuilder(131072);
            char[] scratch = null;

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
                                    int c1 = Math.Max(1, op.C1), c2 = Math.Min(maxCol, op.C2);
                                    for (int c = c1; c <= c2; c++) { cache.Active[c] = true; }
                                    if (c1 <= c2) {
                                        if (c1 < cache.MinC) cache.MinC = c1;
                                        if (c2 > cache.MaxC) cache.MaxC = c2;
                                    }
                                }
                            }
                        }
                        if (rBorders != null) {
                            for (int i = 0; i < rBorders.Count; i++) {
                                var op = borderOps[rBorders[i]];
                                int m = op.EdgeMask;
                                int c1 = Math.Max(1, op.C1), c2 = Math.Min(maxCol, op.C2);
                                if (c1 > c2) continue;
                                bool horiz = ((m & 4) != 0 && (op.RowSet != null || r == op.R1))
                                          || ((m & 8) != 0 && (op.RowSet != null || r == op.R2))
                                          || ((m & 16) != 0 && op.RowSet == null && r < op.R2);
                                if (horiz || (m & 32) != 0) {
                                    for (int c = c1; c <= c2; c++) { cache.Active[c] = true; }
                                    if (c1 < cache.MinC) cache.MinC = c1;
                                    if (c2 > cache.MaxC) cache.MaxC = c2;
                                } else {
                                    if ((m & 1) != 0 && op.C1 >= 1 && op.C1 <= maxCol) { cache.Active[op.C1] = true; if (op.C1 < cache.MinC) cache.MinC = op.C1; if (op.C1 > cache.MaxC) cache.MaxC = op.C1; }
                                    if ((m & 2) != 0 && op.C2 >= 1 && op.C2 <= maxCol) { cache.Active[op.C2] = true; if (op.C2 < cache.MinC) cache.MinC = op.C2; if (op.C2 > cache.MaxC) cache.MaxC = op.C2; }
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

                string rStr = r.ToString(CultureInfo.InvariantCulture);
                buf.Append("<row r=\"").Append(rStr).Append('"');
                if (hasHt) {
                    buf.Append(" ht=\"").Append(ht.ToString("R", CultureInfo.InvariantCulture)).Append('"');
                    if (customHeightRows != null && customHeightRows.Contains(r)) {
                        buf.Append(" customHeight=\"1\"");
                    }
                }
                if (maxC == 0) {
                    buf.Append("/>");
                    if (buf.Length >= 65536) FlushBuffer(writer, buf, ref scratch);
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
                        while (xfOpen.Count <= xfId) {
                            string idText = xfOpen.Count.ToString(CultureInfo.InvariantCulture);
                            xfOpen.Add("\" s=\"" + idText + "\"");
                            xfEmpty.Add("\" s=\"" + idText + "\"/>");
                        }
                    }

                    if (kind == 0) {
                        buf.Append("<c r=\"").Append(colNames[c]).Append(rStr).Append(xfEmpty[xfId]);
                    } else if (kind == 1) {
                        int ssId = reg.InternString(slots[c].Str);
                        buf.Append("<c r=\"").Append(colNames[c]).Append(rStr).Append(xfOpen[xfId]).Append(" t=\"s\"><v>").Append(ssId).Append("</v></c>");
                    } else if (kind == 2) {
                        double d = slots[c].Num;
                        if (double.IsNaN(d) || double.IsInfinity(d)) {
                            buf.Append("<c r=\"").Append(colNames[c]).Append(rStr).Append(xfEmpty[xfId]);
                        } else {
                            if (d == 0.0) d = 0.0;
                            buf.Append("<c r=\"").Append(colNames[c]).Append(rStr).Append(xfOpen[xfId]).Append("><v>").Append(d.ToString("R", CultureInfo.InvariantCulture)).Append("</v></c>");
                        }
                    } else if (kind == 3) {
                        buf.Append("<c r=\"").Append(colNames[c]).Append(rStr).Append(xfOpen[xfId]).Append(" t=\"str\"><f>")
                           .Append(XlsxStyleRegistry.EscapeXml(slots[c].Str, false))
                           .Append("</f><v>")
                           .Append(XlsxStyleRegistry.EscapeXml(slots[c].Display ?? "", false))
                           .Append("</v></c>");
                    }

                    hasSlot[c] = false;
                }
                buf.Append("</row>");
                if (buf.Length >= 65536) FlushBuffer(writer, buf, ref scratch);
            }
            buf.Append("</sheetData>");
            FlushBuffer(writer, buf, ref scratch);
        }

        public static void WriteSharedStrings(TextWriter writer, XlsxStyleRegistry reg) {
            var buf = new StringBuilder(131072);
            char[] scratch = null;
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
                if (buf.Length >= 65536) FlushBuffer(writer, buf, ref scratch);
            }
            buf.Append("</sst>");
            FlushBuffer(writer, buf, ref scratch);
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

        public static XlsxShape CreatePath(IList commands, string lineRgb, double lineWidth, bool arrow, bool lineDash, string fillRgb, string name, string description) {
            int cmdCount = commands != null ? commands.Count : 0;
            var opsChars = new char[cmdCount];
            int ptTotal = 0;
            for (int ci = 0; ci < cmdCount; ci++) {
                var c = commands[ci] as IList;
                string opStr = (c != null && c.Count > 0 && c[0] != null) ? c[0].ToString() : "";
                char op = opStr.Length == 1 ? opStr[0] : '?';
                int n = (op == 'M' || op == 'L') ? 2 : (op == 'C' ? 6 : (op == 'Z' ? 0 : -1));
                if (n < 0 || c.Count != n + 1) {
                    var parts = new List<string>();
                    if (c != null) for (int k = 0; k < c.Count; k++) parts.Add(TraceNode.AsPsString(c[k]));
                    throw new InvalidOperationException("線の指定が正しくありません: " + string.Join(" ", parts.ToArray()));
                }
                if (ci == 0 && op != 'M') throw new InvalidOperationException("線の指定は M (始点) から始めてください。");
                opsChars[ci] = op;
                ptTotal += n;
            }
            if (cmdCount < 2) throw new InvalidOperationException("線には始点と 1 つ以上の線分が必要です。");
            var pts = new double[ptTotal];
            int pi = 0;
            for (int ci = 0; ci < cmdCount; ci++) {
                var c = (IList)commands[ci];
                for (int k = 1; k < c.Count; k++) pts[pi++] = Convert.ToDouble(c[k], CultureInfo.InvariantCulture);
            }
            var s = new XlsxShape();
            s.Kind = "Path";
            s.Name = name;
            s.Description = description;
            s.Ops = new string(opsChars);
            s.Pts = pts;
            s.Arrow = arrow;
            if (!string.IsNullOrEmpty(lineRgb)) {
                s.LineRgb = lineRgb;
                s.LineWidth = lineWidth;
                s.LineDash = lineDash;
            }
            if (!string.IsNullOrEmpty(fillRgb)) {
                s.FillRgb = fillRgb;
            }
            return s;
        }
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


$script:XRayWindowsFileRenameSource = @'
using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
namespace XRay {
    public static class WindowsFileRename {
        [DllImport("kernel32.dll", EntryPoint = "MoveFileExW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileEx(string source, string destination, uint flags);

        public static void Replace(string source, string destination) {
            const uint MOVEFILE_REPLACE_EXISTING = 1;
            if (!MoveFileEx(source, destination, MOVEFILE_REPLACE_EXISTING)) {
                var error = new Win32Exception(Marshal.GetLastWin32Error());
                if (error.NativeErrorCode == 5) throw new UnauthorizedAccessException(error.Message, error);
                throw new IOException(error.Message, error);
            }
        }
    }
}
'@

# ================================================================ ファイル置換・Base64 変換/復元 (単体動作可能)
function Resolve-XRayLocalPath {
    param([string]$TargetPath)
    if ([IO.Path]::DirectorySeparatorChar -eq '\' -and $TargetPath -match '^[\\/](?![\\/])') {
        $drive = [IO.Path]::GetPathRoot($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath)
        return [IO.Path]::GetFullPath([IO.Path]::Combine($drive, $TargetPath.TrimStart([char[]]'\/')))
    }
    if ([IO.Path]::IsPathRooted($TargetPath) -and $TargetPath -notmatch '^[A-Za-z]:[^\\/]') { return [IO.Path]::GetFullPath($TargetPath) }
    if ([IO.Path]::IsPathRooted($TargetPath)) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($TargetPath) }
    return [IO.Path]::GetFullPath([IO.Path]::Combine($ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath, $TargetPath))
}

function Get-XRaySha256Hex {
    # Get-FileHash は Windows PowerShell 5.1 ではスクリプトモジュールの関数で PSModulePath 汚染時に失敗するため .NET で計算する
    param([string]$FilePath)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $fs = [IO.File]::OpenRead($FilePath)
        try { return [BitConverter]::ToString($sha.ComputeHash($fs)).Replace('-', '') } finally { $fs.Dispose() }
    } finally { $sha.Dispose() }
}

function Test-XRayMatchingWindowsFiles {
    param([string]$Source, [string]$Destination)
    try {
        if ($env:OS -ne 'Windows_NT' -or
            [IO.Path]::GetDirectoryName($Source) -ine [IO.Path]::GetDirectoryName($Destination)) { return $false }
        $mask = [int]([IO.FileAttributes]::Normal -bor [IO.FileAttributes]::Archive -bor [IO.FileAttributes]::NotContentIndexed)
        $sourceAttr = [IO.File]::GetAttributes($Source)
        $destAttr = [IO.File]::GetAttributes($Destination)
        if ($sourceAttr -ne $destAttr -or (([int]$destAttr) -band (-bnot $mask)) -ne 0) { return $false }
        $sections = [System.Security.AccessControl.AccessControlSections]::All
        $destAcl = (Get-Acl -LiteralPath $Destination -Audit -ErrorAction Stop).GetSecurityDescriptorSddlForm($sections)
        if (-not $destAcl -or $destAcl -cne (Get-Acl -LiteralPath $Source -Audit -ErrorAction Stop).GetSecurityDescriptorSddlForm($sections)) { return $false }
        foreach ($itemPath in @($Destination, $Source)) {
            $streams = @(Get-Item -LiteralPath $itemPath -Stream '*')
            if ($streams.Count -ne 1 -or $streams[0].Stream -cne ':$DATA') { return $false }
        }
        return $true
    } catch {
        Write-Verbose $_.Exception.Message
        return $false
    }
}

function Invoke-XRayReplaceFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TempPath,
        [Parameter(Mandatory)][string]$OutputPath,
        [string]$BackupPath
    )
    $TempPath = [IO.Path]::GetFullPath($TempPath)
    $OutputPath = [IO.Path]::GetFullPath($OutputPath)
    if (-not $BackupPath -and (Test-XRayMatchingWindowsFiles $TempPath $OutputPath)) {
        if (-not ('XRay.WindowsFileRename' -as [type])) {
            Add-Type -ErrorAction Stop -TypeDefinition $script:XRayWindowsFileRenameSource
        }
        [IO.File]::SetCreationTimeUtc($TempPath, [IO.File]::GetCreationTimeUtc($OutputPath))
        [XRay.WindowsFileRename]::Replace($TempPath, $OutputPath)
        return
    }
    $backup = [System.Management.Automation.Language.NullString]::Value
    if ($BackupPath) { $backup = $BackupPath }
    try {
        [IO.File]::Replace($TempPath, $OutputPath, $backup)
    } catch [UnauthorizedAccessException] {
        $originalError = $_
        $retry = $false
        try {
            if ($env:OS -eq 'Windows_NT' -and
                [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($TempPath)) -ieq [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($OutputPath)) -and
                (-not $BackupPath -or -not [IO.File]::Exists($BackupPath))) {
                $acl = (Get-Acl -LiteralPath $OutputPath).Sddl
                $retry = $acl -and $acl -ceq (Get-Acl -LiteralPath $TempPath).Sddl
                $allowedAttrMask = [int]([IO.FileAttributes]::Normal -bor [IO.FileAttributes]::Archive -bor [IO.FileAttributes]::NotContentIndexed)
                $outAttr = [IO.File]::GetAttributes($OutputPath)
                $tmpAttr = [IO.File]::GetAttributes($TempPath)
                if ($outAttr -ne $tmpAttr -or (([int]$outAttr) -band (-bnot $allowedAttrMask)) -ne 0) {
                    $retry = $false
                }
                if ($retry) {
                    foreach ($itemPath in @($OutputPath, $TempPath)) {
                        $streams = @(Get-Item -LiteralPath $itemPath -Stream '*')
                        if ($streams.Count -ne 1 -or $streams[0].Stream -cne ':$DATA') {
                            $retry = $false
                            break
                        }
                    }
                }
            }
        } catch {
            Write-Verbose $_.Exception.Message
            throw $originalError
        }
        if (-not $retry) { throw }
        [IO.File]::Replace($TempPath, $OutputPath, $backup, $true)
    }
}

function Invoke-XRayEncodeBase64 {
    param(
        [string]$InputPath,
        [string]$OutputPath,
        [int]$LineLength = 76,
        [switch]$Force
    )
    $root = Split-Path -Parent $PSScriptRoot
    if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx' }
    $InputPath = Resolve-XRayLocalPath $InputPath
    if (-not $OutputPath) { $OutputPath = $InputPath + '.base64.txt' }
    $OutputPath = Resolve-XRayLocalPath $OutputPath
    if ([string]::Equals($InputPath, $OutputPath, [StringComparison]::OrdinalIgnoreCase)) { throw '入力と出力に同じパスは指定できません。' }
    if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw '同じ名前のファイルが既にあります。上書きする場合は -Force を付けてください。' }
    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) { throw "入力ファイルがありません: $InputPath" }
    if ($LineLength -lt 4) { throw 'LineLength は4以上にしてください。' }
    $LineLength = $LineLength - ($LineLength % 4)

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

    $bytes = [System.IO.File]::ReadAllBytes($InputPath)
    $b64 = [System.Convert]::ToBase64String($bytes)
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $b64.Length; $i += $LineLength) {
        [void]$sb.Append($b64.Substring($i, [Math]::Min($LineLength, $b64.Length - $i))).Append("`r`n")
    }
    $tmp = Join-Path $outDir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllText($tmp, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
        if ($Force -and [IO.File]::Exists($OutputPath)) {
            Invoke-XRayReplaceFile -TempPath $tmp -OutputPath $OutputPath
        } else { [IO.File]::Move($tmp, $OutputPath) }
    } finally { if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) } }
    Write-Host ("作成しました: {0}" -f $OutputPath) -ForegroundColor Green
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $hex = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '') } finally { $sha.Dispose() }
    Write-Host ("元ファイル SHA256: {0}" -f $hex)
    $script:XRayLastExitCode = 0
}

function Invoke-XRayRestoreBase64 {
    param(
        [string]$InputPath,
        [string]$OutputPath,
        [switch]$Force
    )
    $root = Split-Path -Parent $PSScriptRoot
    if (-not $InputPath) { $InputPath = Join-Path $root 'XRay_Guide.xlsx.base64.txt' }
    if (-not $OutputPath) { $OutputPath = Join-Path $root 'XRay_Guide.xlsx' }
    $InputPath = Resolve-XRayLocalPath $InputPath
    $OutputPath = Resolve-XRayLocalPath $OutputPath

    if ([string]::Equals($InputPath, $OutputPath, [StringComparison]::OrdinalIgnoreCase)) { throw '入力と出力に同じパスは指定できません。' }
    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
        Write-Host "Base64ファイルが見つかりません: $InputPath" -ForegroundColor Red
        $script:XRayLastExitCode = 1
        return
    }

    try {
        $bytes = [Convert]::FromBase64String([IO.File]::ReadAllText($InputPath))
    } catch {
        Write-Host ("Base64のデコードに失敗しました: {0}" -f $_.Exception.Message) -ForegroundColor Red
        $script:XRayLastExitCode = 2
        return
    }

    try {
        Add-Type -AssemblyName System.IO.Compression
        $stream = [IO.MemoryStream]::new($bytes, $false)
        try {
            $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
            try {
                foreach ($required in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml')) {
                    if ($null -eq $zip.GetEntry($required)) { throw "必要な部品がありません: $required" }
                }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }
    } catch {
        Write-Host ("復元したデータが Excel ファイル (.xlsx) の形式になっていません: {0}" -f $_.Exception.Message) -ForegroundColor Red
        $script:XRayLastExitCode = 3
        return
    }

    $dir = Split-Path -Parent $OutputPath
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    $tmp = Join-Path $dir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllBytes($tmp, $bytes)
        $hash = Get-XRaySha256Hex $tmp
        if ([IO.File]::Exists($OutputPath)) {
            if ((Get-XRaySha256Hex $OutputPath) -eq $hash) {
                Write-Host ("復元済み: {0} (SHA256: {1})" -f $OutputPath, $hash)
                $script:XRayLastExitCode = 0
                return
            }
            $backup = [System.Management.Automation.Language.NullString]::Value
            if (-not $Force) {
                $backup = '{0}.{1:yyyyMMdd_HHmmss_fff}.{2}.bak' -f $OutputPath, (Get-Date), [guid]::NewGuid().ToString('N').Substring(0, 8)
            }
            Invoke-XRayReplaceFile -TempPath $tmp -OutputPath $OutputPath -BackupPath $backup
            if (-not $Force) {
                Write-Host ("既存ファイルを退避しました: {0}" -f $backup) -ForegroundColor Yellow
            }
        } else {
            [IO.File]::Move($tmp, $OutputPath)
        }
    } catch [System.IO.IOException], [UnauthorizedAccessException] {
        throw ("{0} に復元できません。Excel で開いている場合は閉じてください。既存ファイルの置換が制限されている場合は -OutputPath で新しいファイル名を指定してください。" -f $OutputPath)
    } finally {
        if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) }
    }

    $hash = Get-XRaySha256Hex $OutputPath
    Write-Host ("復元しました: {0} ({1:N0} bytes)" -f $OutputPath, $bytes.Length) -ForegroundColor Green
    Write-Host ("SHA256: {0}" -f $hash)
    $script:XRayLastExitCode = 0
}

# ================================================================ クリップボード自動保存 (旧 Save-RawJsonFromClipboard.ps1)
function Read-XRayClipboardText {
    param([switch]$Watch)
    if ($null -ne $script:XRayClipboardProvider) {
        $v = & $script:XRayClipboardProvider
        if ($Watch -and $null -eq $v) { return $null }
        return [string]$v
    }
    if ($Watch -and $script:XRayClipboardDirectRead) { return [XRayTool.ClipboardWatch]::TryReadText(3, 20) }
    return [string](Get-Clipboard -Raw)
}

function Find-XRaySameContentFile {
    param([string]$Dir, [byte[]]$Bytes, [string]$Filter)
    $key = $null
    foreach ($f in @(Get-ChildItem -LiteralPath $Dir -Filter $Filter -File -ErrorAction SilentlyContinue)) {
        if ($f.Length -ne $Bytes.Length) { continue }
        $other = [IO.File]::ReadAllBytes($f.FullName)
        if ($other.Length -ne $Bytes.Length) { continue }
        if ($null -eq $key) { $key = [Convert]::ToBase64String($Bytes) }
        if ([string]::Equals($key, [Convert]::ToBase64String($other), [StringComparison]::Ordinal)) { return $f.FullName }
    }
    return $null
}

function Save-XRayNewFile {
    param([string]$Dir, [string]$Stem, [string]$Ext, [byte[]]$Bytes)
    if ($Stem.Length -gt 100) { $Stem = $Stem.Substring(0, 100) }
    $destPath = Join-Path $Dir ($Stem + $Ext)
    $temp = Join-Path $Dir ('.xray-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllBytes($temp, $Bytes)
        try { [IO.File]::Move($temp, $destPath) }
        catch [IO.IOException] {
            if (-not [IO.File]::Exists($destPath)) { throw }
            $suffix = [guid]::NewGuid().ToString('N').Substring(0, 8)
            $destPath = Join-Path $Dir ("${Stem}_$suffix$Ext")
            [IO.File]::Move($temp, $destPath)
        }
    } finally {
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
    return $destPath
}

function Save-XRayRawJsonText {
    param([string]$Text)
    $traceId = $null
    try {
        $json = Get-XRayClipboardJsonText $Text
        $traces = Get-TraceObjects (ConvertFrom-JsonText $json)
        foreach ($trace in $traces) {
            if ($trace.Error) { throw $trace.Error }
            if ($trace.Docs.Count -eq 0) { throw 'セグメントが含まれていません。' }
            $traceId = Get-XRayTraceIdFast -TraceInfo $trace
        }
    } catch {
        Write-Host ("  Raw data (JSON) として読み取れません: {0}" -f $_.Exception.Message) -ForegroundColor Red
        Write-Host '  Raw data の表示欄で Ctrl+A → Ctrl+C を使い、先頭の { から末尾の } まで全体をコピーしてください。' -ForegroundColor Yellow
        return 'invalid'
    }

    $outDir = $script:XRaySaveOutputDir
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $same = Find-XRaySameContentFile -Dir $outDir -Bytes $bytes -Filter '*.json'
    if (-not $same) { $same = Find-XRaySameContentFile -Dir $outDir -Bytes $bytes -Filter '*.txt' }
    if ($same) {
        Write-Host ("  保存済みです (同じ内容): {0}" -f $same) -ForegroundColor DarkGray
        return 'duplicate'
    }
    if ($traces.Count -gt 1) { $traceId = 'traces_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    if (-not $traceId) { $traceId = 'trace_' + (Get-Date -Format 'yyyyMMdd_HHmmss') }
    $safe = ($traceId -replace '[^0-9A-Za-z\-_]', '_')
    if ($safe.Length -gt 100) { $safe = $safe.Substring(0, 100) }
    $existsSameId = Test-Path -LiteralPath (Join-Path $outDir ($safe + '.json'))
    $savedPath = Save-XRayNewFile -Dir $outDir -Stem $safe -Ext '.json' -Bytes $bytes
    Write-Host ("  [Raw data] 保存しました: {0}" -f $savedPath) -ForegroundColor Green
    if ($existsSameId) {
        Write-Host '  同じトレース ID で内容の異なるファイルがあります (処理中だったトレースの更新版など)。不要な方は削除してください。' -ForegroundColor Yellow
    }
    return 'saved'
}

function Save-XRayTraceListText {
    param([string]$Text)
    $listDir = $script:XRaySaveTraceListDir
    $body = ($Text.Trim([char[]]@("`r", "`n", [char]0xFEFF)) -split "\r?\n") -join "`r`n"
    $enc = [Text.UTF8Encoding]::new($true)
    $bytes = [byte[]]($enc.GetPreamble() + $enc.GetBytes($body + "`r`n"))
    if (-not (Test-Path -LiteralPath $listDir)) { New-Item -ItemType Directory -Path $listDir -Force | Out-Null }
    $same = Find-XRaySameContentFile -Dir $listDir -Bytes $bytes -Filter '*.txt'
    if ($same) {
        Write-Host ("  保存済みです (同じ内容): {0}" -f $same) -ForegroundColor DarkGray
        return 'duplicate'
    }
    $savedPath = Save-XRayNewFile -Dir $listDir -Stem ('tracelist_{0:yyyyMMdd_HHmmss_fff}' -f (Get-Date)) -Ext '.txt' -Bytes $bytes
    Write-Host ("  [トレース一覧] 保存しました: {0}" -f $savedPath) -ForegroundColor Green
    Write-Host '  一覧の Excel 化: 3_FormatTraceList.bat (input\tracelist のファイルをまとめて整形)' -ForegroundColor DarkGray
    return 'saved'
}

function Import-XRayClipboardText {
    param([string]$Text, [switch]$Quiet)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        if (-not $Quiet) { Write-Host '  クリップボードが空です。X-Ray の Raw data またはトレース一覧をコピーしてください。' -ForegroundColor Yellow }
        return 'ignored'
    }
    $kind = Get-ClipboardContentKind $Text
    if ($Quiet -and $kind -eq 'json' -and -not (Test-XRayRawDataText $Text)) { $kind = $null }
    if ($kind -eq 'tracelist') {
        $r = Save-XRayTraceListText $Text
        if ($r -eq 'saved') { return 'tracelist' }
        return $r
    }
    if ($kind -eq 'json') {
        $r = Save-XRayRawJsonText $Text
        if ($r -eq 'saved') { return 'json' }
        return $r
    }
    if (-not $Quiet) {
        Write-Host '  X-Ray の Raw data (JSON) でもトレース一覧でもないため取り込みません。' -ForegroundColor Yellow
    } else {
        Write-Host '  (X-Ray のデータではないコピーを無視しました)' -ForegroundColor DarkGray
    }
    return 'ignored'
}

function Add-XRayWatchCount { param([string]$Result) if ($script:XRayWatchCounts.ContainsKey($Result)) { $script:XRayWatchCounts[$Result]++ } }
function Get-XRayWatchCountText { return ('Raw data {0} 件 / 一覧 {1} 件' -f $script:XRayWatchCounts['json'], $script:XRayWatchCounts['tracelist']) }

function Invoke-XRayWatchSound {
    param([string]$Result)
    if (-not $script:XRayWatchSoundOn) { return }
    try {
        if ($Result -eq 'json' -or $Result -eq 'tracelist') { [System.Media.SystemSounds]::Asterisk.Play() }
        elseif ($Result -eq 'duplicate') { [System.Media.SystemSounds]::Exclamation.Play() }
        elseif ($Result -eq 'invalid') { [System.Media.SystemSounds]::Hand.Play() }
    } catch { Write-Verbose $_.Exception.Message }
}

function Set-XRayWatchTitle {
    param([string]$Title)
    try { $Host.UI.RawUI.WindowTitle = $Title } catch { Write-Verbose $_.Exception.Message }
}

function Invoke-XRaySaveClipboard {
    param(
        [string]$OutputDir,
        [string]$TraceListDir,
        [switch]$Once,
        [switch]$Manual,
        [int]$PollMs = 500,
        [switch]$NoSound,
        [scriptblock]$ClipboardProvider,
        [int]$MaxPolls = 0,
        [scriptblock]$SequenceProvider
    )
    $root = Get-ToolRoot
    $cfg = Get-ToolConfig
    if (-not $OutputDir) { $OutputDir = Join-Path (Join-Path $root 'input') 'json' }
    if (-not $TraceListDir) { $TraceListDir = Join-Path (Join-Path $root 'input') 'tracelist' }
    $OutputDir = Resolve-ToolPath $OutputDir
    $TraceListDir = Resolve-ToolPath $TraceListDir
    if (-not (Test-Path -LiteralPath $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null }

    $script:XRaySaveOutputDir = $OutputDir
    $script:XRaySaveTraceListDir = $TraceListDir
    $script:XRayClipboardProvider = $ClipboardProvider
    $script:XRayWatchCounts = @{ json = 0; tracelist = 0 }
    $script:XRayWatchSoundOn = $false
    $script:XRayClipboardDirectRead = $false
    try {
        Write-Host '=== X-Ray Raw data / トレース一覧 をクリップボードから保存 ==='
        Write-Host ("保存先: {0}" -f $OutputDir)
        Write-Host ("        {0} (トレース一覧)" -f $TraceListDir)
        if ($Once) {
            $r = Import-XRayClipboardText (Read-XRayClipboardText)
            if ($r -in @('json', 'tracelist', 'duplicate')) { $script:XRayLastExitCode = 0; return }
            $script:XRayLastExitCode = 1
            return
        }

        $canWatch = -not $Manual
        if ($canWatch -and -not $ClipboardProvider) {
            try { [void][Console]::KeyAvailable } catch { $canWatch = $false }
        }

        if (-not $canWatch) {
            Write-Host 'X-Ray のトレース詳細で Raw data (またはトレース一覧) をコピー(Ctrl+C)してから Enter を押してください。'
            Write-Host '(終了するときは q を入力して Enter)'
            while ($true) {
                $in = Read-Host ('[{0}] コピーしたら Enter (終了: q + Enter)' -f (Get-XRayWatchCountText))
                if ($in -match '^[qQ]') { break }
                try { Add-XRayWatchCount (Import-XRayClipboardText (Read-XRayClipboardText)) }
                catch { Write-Warning ('取り込みに失敗しました: {0}' -f $_.Exception.Message) }
            }
            Write-Host ("終了: {0} を保存しました。" -f (Get-XRayWatchCountText))
            $script:XRayLastExitCode = 0
            return
        }

        $useSequence = $false
        if (-not $ClipboardProvider) {
            $useSequence = Initialize-XRayClipboardWatch
            $script:XRayWatchSoundOn = [bool]$cfg.ClipboardSound -and -not $NoSound
        } elseif ($SequenceProvider) {
            $useSequence = $true
        }
        $quickEditMode = -1
        if ($useSequence -and -not $ClipboardProvider) { try { $quickEditMode = [XRayTool.ClipboardWatch]::DisableQuickEdit() } catch { Write-Verbose $_.Exception.Message } }
        $originalTitle = $null
        try { $originalTitle = $Host.UI.RawUI.WindowTitle } catch { Write-Verbose $_.Exception.Message }

        Write-Host ''
        Write-Host '自動取り込み中: ブラウザで Raw data やトレース一覧をコピー(Ctrl+C)するだけで保存します。この画面に戻る必要はありません。' -ForegroundColor Cyan
        Write-Host '  Enter: 今のクリップボードを取り込み直す    q: 終了' -ForegroundColor Cyan
        if ($script:XRayWatchSoundOn) { Write-Host '  保存すると通知音、保存済みの内容は別の音、取り込めなかったときは警告音が鳴ります (止める: config.psd1 の ClipboardSound = $false)' -ForegroundColor DarkGray }
        $last = $null
        $lastAt = [datetime]::MinValue
        $lastSeq = $null
        $polls = 0
        $force = $false
        $quit = $false
        try {
            Set-XRayWatchTitle ('X-Ray 取り込み中 - {0} (q で終了)' -f (Get-XRayWatchCountText))
            while (-not $quit) {
                if (-not $ClipboardProvider) {
                    while ([Console]::KeyAvailable) {
                        $key = [Console]::ReadKey($true)
                        if ($key.KeyChar -eq 'q' -or $key.KeyChar -eq 'Q' -or $key.Key -eq [ConsoleKey]::Escape) { $quit = $true; break }
                        if ($key.Key -eq [ConsoleKey]::Enter) { $force = $true }
                    }
                    if ($quit) { break }
                }
                $seq = $null
                $changed = $true
                if ($useSequence) {
                    $seq = if ($SequenceProvider) { [uint32](& $SequenceProvider) } else { [XRayTool.ClipboardWatch]::SequenceNumber() }
                    if (-not $force) { $changed = $seq -ne $lastSeq }
                }
                if ($changed) {
                    $text = $null
                    try { $text = Read-XRayClipboardText -Watch } catch { Write-Verbose $_.Exception.Message }
                    if ($null -ne $text) {
                        if ($null -ne $seq) { $lastSeq = $seq }
                        if (Test-XRayClipboardImport -Text $text -LastText $last -LastAt $lastAt -Now (Get-Date) -UseSequence:$useSequence -Force:$force) {
                            $last = $text
                            $lastAt = Get-Date
                            if ($force -or -not [string]::IsNullOrWhiteSpace($text)) {
                                $watchMsg = if ($force) { 'クリップボードを再取り込みします' } else { 'クリップボードが変わりました' }
                                Write-Host ('{0:HH:mm:ss} {1}' -f (Get-Date), $watchMsg)
                                try {
                                    $result = Import-XRayClipboardText $text -Quiet:(-not $force)
                                    Add-XRayWatchCount $result
                                    Invoke-XRayWatchSound $result
                                    Write-Host ('  [{0}]' -f (Get-XRayWatchCountText)) -ForegroundColor DarkGray
                                    Set-XRayWatchTitle ('X-Ray 取り込み中 - {0} (q で終了)' -f (Get-XRayWatchCountText))
                                } catch {
                                    Invoke-XRayWatchSound 'invalid'
                                    Write-Warning ('取り込みに失敗しました。原因を解消し、Enter で同じ内容を再試行できます。詳細: {0}' -f $_.Exception.Message)
                                }
                            }
                        }
                        $force = $false
                    }
                }
                $polls++
                if ($MaxPolls -gt 0 -and $polls -ge $MaxPolls) { break }
                Start-Sleep -Milliseconds $PollMs
            }
        } finally {
            if ($quickEditMode -ge 0) { try { [XRayTool.ClipboardWatch]::RestoreConsoleMode($quickEditMode) } catch { Write-Verbose $_.Exception.Message } }
            if ($null -ne $originalTitle) { Set-XRayWatchTitle $originalTitle }
        }
        Write-Host ("終了: {0} を保存しました。" -f (Get-XRayWatchCountText))
        $script:XRayLastExitCode = 0
    } finally {
        $script:XRayClipboardProvider = $null
    }
}

# ================================================================ Raw data JSON → Excel 変換 (旧 ConvertTo-XRayExcel.ps1)
function Invoke-XRayConvertExcel {
    param(
        [string]$InputDir,
        [switch]$InputDirExplicit,
        [switch]$Clipboard,
        [string[]]$Path,
        [switch]$PathExplicit,
        [string]$OutputPath,
        [int]$Buckets = 0,
        [double]$SlowBorrowMs = -1,
        [switch]$NoIndex,
        [switch]$Visible,
        [switch]$Force,
        [switch]$NoDetails,
        [switch]$NoTraceMap,
        [switch]$NoOpen
    )
    $inputWasExplicit = [bool]$InputDirExplicit
    if ($Clipboard -and ($inputWasExplicit -or $PathExplicit)) {
        throw '-Clipboard と -InputDir または -Path は同時に指定できません。'
    }
    $root = Get-ToolRoot
    $cfg = Get-ToolConfig
    if (-not $script:RegionRx.IsMatch(([string]$cfg.Region).Trim())) { throw 'config.psd1 の Region に正しい AWS リージョン名を指定してください。' }
    if (-not $InputDir) { $InputDir = Join-Path (Join-Path $root 'input') 'json' }
    if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_Trace_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
    $OutputPath = Resolve-ToolPath $OutputPath
    if ([IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
    if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "同じ名前のファイルが既にあります。別の名前を指定するか、上書きする場合は -Force を付けてください: $OutputPath" }
    if ($Buckets -le 0) { $Buckets = [int][math]::Max(10.0, [math]::Min(200.0, [math]::Round([double]$cfg.TimelineBuckets))) }
    if ($Buckets -lt 10) { $Buckets = 10 }
    if ($Buckets -gt 200) { $Buckets = 200 }
    if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = [double]$cfg.SlowBorrowMs }
    if ($SlowBorrowMs -lt 0) { $SlowBorrowMs = 0 }

    $files = [System.Collections.Generic.List[object]]::new()
    $inputLabel = $InputDir
    $failed = [System.Collections.Generic.List[string]]::new()
    $isJsonLike = { param($f) $f.Extension -in @('.json', '.txt') }
    if ($Clipboard) {
        $inputLabel = 'クリップボード'
        $files.Add([pscustomobject]@{ Name = 'クリップボード' })
    } elseif ($Path -and $Path.Count -gt 0) {
        $inputLabel = ($Path -join ', ')
        $seenPaths = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($p in $Path) {
            if ([string]::IsNullOrWhiteSpace($p)) { continue }
            $full = Resolve-ToolPath $p.Trim().Trim('"')
            if (Test-Path -LiteralPath $full -PathType Container) {
                foreach ($f in @(Get-ChildItem -LiteralPath $full -File | Where-Object { & $isJsonLike $_ } | Sort-Object Name)) {
                    if ($seenPaths.Add($f.FullName)) { $files.Add($f) }
                }
            } elseif (Test-Path -LiteralPath $full -PathType Leaf) {
                $item = Get-Item -LiteralPath $full
                if ($seenPaths.Add($item.FullName)) { $files.Add($item) }
            } else {
                $failed.Add($full)
                Write-Warning "ファイルまたはフォルダが見つかりません: $full"
            }
        }
        if ($files.Count -eq 0) { Write-Host '変換できるファイル (*.json / *.txt) がありません。' -ForegroundColor Yellow; $script:XRayLastExitCode = 1; return }
    } else {
        if (-not (Test-Path -LiteralPath $InputDir)) {
            if ($inputWasExplicit) { throw "入力フォルダがありません: $InputDir" }
            New-Item -ItemType Directory -Path $InputDir -Force | Out-Null
            Write-Host ("入力フォルダを作成しました: {0}" -f $InputDir)
        }
        foreach ($f in @(Get-ChildItem -LiteralPath $InputDir -File | Where-Object { & $isJsonLike $_ } | Sort-Object Name)) { $files.Add($f) }
        if ($files.Count -eq 0) {
            Write-Host "JSON ファイルが見つかりません: $InputDir" -ForegroundColor Yellow
            Write-Host 'X-Ray のトレース詳細で「Raw data」をコピーし、1_SaveRawJsonFromClipboard.bat で保存するか、*.json ファイルとしてこのフォルダに置いてください。'
            Write-Host '(ファイルやフォルダを 2_ConvertJsonToExcel.bat にドラッグ＆ドロップしても変換できます)'
            $script:XRayLastExitCode = 1
            return
        }
    }

    $outDir = Split-Path -Parent $OutputPath
    if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

    Write-Host ("対象の JSON: {0} 件  (入力: {1})" -f $files.Count, $inputLabel)

    $models = [System.Collections.Generic.List[object]]::new()
    $seenHashes = @{}
    $seenTraceIds = @{}
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        foreach ($f in $files) {
            try {
                if ($Clipboard) {
                    $clip = Get-Clipboard -Raw
                    if ([string]::IsNullOrWhiteSpace($clip)) {
                        throw 'クリップボードが空です。X-Ray のトレース詳細で「Raw data」全体をコピーしてから再実行してください。'
                    }
                    if ((Get-ClipboardContentKind $clip) -eq 'tracelist') {
                        throw 'トレース一覧のようです。3_FormatTraceList_Clipboard.bat で整形してください。'
                    }
                    $text = Get-XRayClipboardJsonText $clip
                } else {
                    $bytes = [IO.File]::ReadAllBytes($f.FullName)
                    $text = ConvertFrom-ToolTextBytes -Bytes $bytes -Path $f.FullName
                    if ($files.Count -gt 1) {
                        $hash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)))
                        if ($seenHashes.ContainsKey($hash)) {
                            Write-Host ("  [スキップ] {0} : {1} と同じ内容" -f $f.Name, $seenHashes[$hash]) -ForegroundColor DarkGray
                            continue
                        }
                        $seenHashes[$hash] = $f.Name
                    }
                }
                if (-not $Clipboard -and (Get-ClipboardContentKind $text) -eq 'tracelist') {
                    $failed.Add($f.Name)
                    Write-Host ("  [読み込み失敗] {0} : トレース一覧のようです。input\tracelist に置いて 3_FormatTraceList.bat で整形してください。" -f $f.Name) -ForegroundColor Red
                    continue
                }
                $parsed = ConvertFrom-JsonText $text
                $traces = Get-TraceObjects $parsed
                $idx = 1
                $okCount = 0
                foreach ($t in $traces) {
                    $name = Get-XRaySheetBaseName ([System.IO.Path]::GetFileNameWithoutExtension($f.Name))
                    if ($traces.Count -gt 1) { $name = "${name}_$idx" }
                    $idx++
                    try {
                        if ($t.Error) { throw $t.Error }
                        $m = New-XRayTraceModel -TraceInfo $t -SourceName $f.Name
                        if ($m.Nodes.Count -eq 0) { throw 'セグメントが含まれていません。' }
                        if ($Clipboard -and $script:IdFullRx.IsMatch([string]$m.TraceId)) {
                            $name = Get-XRaySheetBaseName $m.TraceId
                        }
                        [void](Invoke-XRayTraceAnalysis -Model $m -SlowBorrowMs $SlowBorrowMs)
                        if ($m.TraceId -and $seenTraceIds.ContainsKey($m.TraceId)) {
                            Write-Warning ('{0} : トレース {1} は {2} にもあります (内容が異なるため両方出力します)。' -f $f.Name, $m.TraceId, $seenTraceIds[$m.TraceId])
                        } elseif ($m.TraceId) { $seenTraceIds[$m.TraceId] = $f.Name }
                        $models.Add([pscustomobject]@{ SheetBase = $name; Model = $m })
                        $okCount++
                    } catch {
                        $failed.Add(('{0} ({1})' -f $f.Name, $t.TraceId))
                        Write-Warning ('{0} : トレース {1} : {2}' -f $f.Name, $t.TraceId, $_.Exception.Message)
                    }
                }
                if ($okCount -gt 0) { Write-Host ("  [読み込み] {0} ({1}/{2} トレース)" -f $f.Name, $okCount, $traces.Count) }
            } catch {
                $failed.Add($f.Name)
                Write-Host ("  [読み込み失敗] {0} : {1}" -f $f.Name, $_.Exception.Message) -ForegroundColor Red
            }
        }
    } finally {
        $sha.Dispose()
    }
    if ($models.Count -eq 0) { Write-Host '読み込めたトレースがないため、ブックを作成しませんでした。理由は上のメッセージを確認してください。' -ForegroundColor Red; $script:XRayLastExitCode = 2; return }

    $OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -WriteWorkbook {
        param($savePath)
        [void](Export-XRayTraceWorkbook -Models $models -OutputPath $savePath -Buckets $Buckets -NoIndex:$NoIndex -NoDetails:$NoDetails -NoTraceMap:($NoTraceMap -or -not [bool]$cfg.TraceMap) -Region ([string]$cfg.Region) `
                -RoleNames @{ Front = $cfg.FrontServices; Back = $cfg.BackServices; Client = $cfg.ClientServices })
    }
    Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
    if ($failed.Count -gt 0) { Write-Host ("処理できなかった入力: {0}" -f ($failed -join ', ')) -ForegroundColor Yellow }
    if ($Visible -or (-not $NoOpen -and [bool]$cfg.OpenOutput)) { Open-XRayOutput $OutputPath }
    if ($failed.Count -gt 0) { $script:XRayLastExitCode = 3; return }
    $script:XRayLastExitCode = 0
}

# ================================================================ トレース一覧整形・集計 (旧 Format-TraceList.ps1)
function Test-IpAddress {
    # IPv4 / IPv6 を厳密に判定する。時刻表記 (20:50:35) や単一整数を IP と誤認しないようにする。
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    $t = $Text.Trim()
    if (-not ($t.Contains('.') -or $t.Contains(':'))) { return $false }
    if ($t.Contains('.') -and -not $t.Contains(':') -and ($t -notmatch '^\d{1,3}(\.\d{1,3}){3}\z')) { return $false }
    if ($t.Contains(':') -and -not $t.Contains('.')) {
        # 時刻 (HH:MM:SS) はコロン区切り3要素のため、IPv6 はコロン3つ以上または '::' を必須にする
        $colonCount = ($t.Length - $t.Replace(':', '').Length)
        if ($colonCount -lt 3 -and -not $t.Contains('::')) { return $false }
    }
    $ip = $null
    return [System.Net.IPAddress]::TryParse($t, [ref]$ip)
}

function ConvertTo-Ms {
    param([string]$Text)
    $m = $script:XRayListTimeRx.Match($Text.Trim())
    if (-not $m.Success) { return $null }
    # ConvertTo-Double と同じ解釈 (InvariantCulture)。関数を呼ばずに直接変換する (性能)
    $v = 0.0
    if (-not [double]::TryParse($m.Groups[1].Value.Replace(',', '') + $m.Groups[2].Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $null }
    if ([double]::IsNaN($v) -or [double]::IsInfinity($v) -or $v -lt 0 -or $v -gt ([double]::MaxValue / 60000.0)) { return $null }
    $unit = $m.Groups[3].Value.ToLowerInvariant()
    if ($unit -eq 'ms' -or $unit -eq 'ミリ秒') { return $v }
    if ($unit -eq 's' -or $unit -eq 'sec' -or $unit -eq 'secs' -or $unit -eq 'second' -or $unit -eq 'seconds' -or $unit -eq '秒') { return $v * 1000.0 }
    if ($unit -eq 'min' -or $unit -eq 'mins' -or $unit -eq 'minute' -or $unit -eq 'minutes' -or $unit -eq '分') { return $v * 60000.0 }
    return $v / 1000.0   # µs / μs / us / マイクロ秒
}

function Read-TraceListRecords {
    param([string[]]$Lines, [string]$Source)
    $records = [System.Collections.Generic.List[object]]::new()
    $cur = $null
    foreach ($line in $Lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $cells = @(Split-LineCells $line)
        # 性能: 行ごとのパイプライン (Where-Object) は起動コストが大きいため foreach で最初の一致だけを探す
        $hasId = $false
        foreach ($cellText in $cells) { if ($null -ne (Get-TraceIdKind $cellText)) { $hasId = $true; break } }
        if ($hasId) {
            $cur = [pscustomobject]@{ Cells = ([System.Collections.Generic.List[string]]::new()); Source = $Source }
            $records.Add($cur)
        }
        if ($null -eq $cur) { continue }   # ヘッダ行などID出現前は読み飛ばす
        foreach ($c in $cells) {
            $t = $c.Trim()
            if ($t) { $cur.Cells.Add($t) }
        }
    }
    return $records
}

function New-TraceEntry {
    # 一覧の 1 行 (空の値で初期化)。C# 型を使えるときは [pscustomobject] の作成負荷を避ける
    param([string]$Source)
    if ($script:XlsxSerializerReady) {
        $entry = [XRayTool.TraceListEntry]::new()
        $entry.Source = $Source
        return $entry
    }
    return [pscustomobject]@{
        TraceId = ''; Status = ''; Timestamp = ''; Age = ''; Method = ''; Url = ''; Code = $null
        ResponseMs = $null; DurationMs = $null; ClientIp = ''; Other = ''; Source = $Source
        IdAbbreviated = $false; IdNote = ''; ResolvedId = ''
    }
}

function ConvertTo-TraceEntry {
    param($Record)
    $e = [ordered]@{
        TraceId = ''; Status = ''; Timestamp = ''; Age = ''; Method = ''; Url = ''; Code = $null
        ResponseMs = $null; DurationMs = $null; ClientIp = ''; Other = ''; Source = $Record.Source
        IdAbbreviated = $false; IdNote = ''; ResolvedId = ''
    }
    $others = [System.Collections.Generic.List[string]]::new()
    $times = [System.Collections.Generic.List[double]]::new()
    # 単位が Age と時間の両方に該当する値は、コードより前にあり後続の時間値が2個以上ある場合だけ Age と推定する。
    $remainingTimes = 0
    $cellTimes = [object[]]::new($Record.Cells.Count)
    for ($i = 0; $i -lt $Record.Cells.Count; $i++) {
        $cellTimes[$i] = ConvertTo-Ms $Record.Cells[$i]
        if ($null -ne $cellTimes[$i]) { $remainingTimes++ }
    }
    for ($i = 0; $i -lt $Record.Cells.Count; $i++) {
        $c = $Record.Cells[$i]
        if (-not $e.TraceId) {
            $kind = Get-TraceIdKind $c
            if ($kind -eq 'full') {
                $e.TraceId = $c.Trim().ToLowerInvariant()
                continue
            }
            if ($kind -eq 'abbreviated') {
                # 表示された省略表記をそのまま残す (完全な ID は分からないので作り出さない)
                $e.TraceId = $c.Trim()
                $e.IdAbbreviated = $true
                continue
            }
        }
        if ($script:XRayListDashPlaceholderRx.IsMatch($c)) { continue }
        $mAge = $script:XRayListTimestampInCellRx.Match($c)
        if ($mAge.Success -and -not $e.Timestamp) {
            $agePart = $mAge.Groups[1].Value.Trim()
            if (-not $e.Age -and $agePart) { $e.Age = $agePart }
            $e.Timestamp = $mAge.Groups[2].Value.Trim()
            continue
        }
        $mTsFirst = $script:XRayListTimestampFirstInCellRx.Match($c)
        if ($mTsFirst.Success -and -not $e.Timestamp) {
            $parenVal = $mTsFirst.Groups[2].Value.Trim()
            if ($script:XRayListParenAgeRx.IsMatch($parenVal)) {
                $e.Timestamp = $mTsFirst.Groups[1].Value.Trim()
                if (-not $e.Age) { $e.Age = $parenVal }
            } else {
                $e.Timestamp = $c
            }
            continue
        }
        if ($c -match $script:XRayListStatusRegex -and -not $e.Status) { $e.Status = $c; continue }
        if (-not $e.Timestamp -and $script:XRayListTimestampStartRx.IsMatch($c)) { $e.Timestamp = $c; continue }
        $ms = $cellTimes[$i]
        if ($null -ne $ms) { $remainingTimes-- }
        if ($c -match $script:XRayListAgeRegex -and -not $e.Age -and ($null -eq $ms -or ($null -eq $e.Code -and $remainingTimes -ge 2))) { $e.Age = $c; continue }
        if ($null -ne $ms -and $times.Count -lt 2) {
            $times.Add($ms)
            if ($c -match '^<') { $others.Add(('時間{0}: {1} (上限値で集計)' -f $times.Count, $c)) }
            continue
        }
        if ($c -match '^[1-5]\d{2}\z' -and $null -eq $e.Code) { $e.Code = [int]$c; continue }
        if ($c -match $script:XRayListMethodRegex -and -not $e.Method) { $e.Method = $c.ToUpperInvariant(); continue }
        if ((Test-IpAddress $c) -and -not $e.ClientIp) { $e.ClientIp = $c; continue }
        if ($c -match '^(https?://|/)' -and -not $e.Url) { $e.Url = $c; continue }
        $others.Add($c)
    }
    if ($times.Count -ge 1) { $e.ResponseMs = $times[0] }
    if ($times.Count -ge 2) { $e.DurationMs = $times[1] }
    $e.Other = ($others -join ' ; ')
    return [pscustomobject]$e
}

# CSV / 見出し付き TSV は列名でマッピングする。位置や値の見た目では推測しない。
# 見出しは空白を除いて比べる (「トレース ID」と「トレースID」、「HTTP メソッド」と「HTTPメソッド」など、コンソールの表示言語や時期による表記の差を同じとみなす)
function ConvertTo-TraceListHeaderKey { param([string]$Label) return ($Label.Trim().Trim('"') -replace '\s+', '') }

function Initialize-XRayTraceListDefs {
    $script:TraceListInvalidRows = 0
    if ($null -ne $script:XRayTraceListHeaders) { return }
    $script:XRayListStatusRegex = '^(OK|Error|Fault|Throttle|Throttled|Pending|Partial|正常|エラー|障害|スロットル|スロットリング|保留中|部分的)\z'
    $script:XRayListTimestampRegex = '\d{4}-\d{2}-\d{2}[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?'
    $script:XRayListAgeRegex = '^\d+(\.\d+)?\s*(sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(\s*ago|前)?\z'
    $script:XRayListTimeRegex = '^(?:<\s*)?(\d{1,3}(?:,\d{3})*|\d+)(\.\d+)?\s*(ms|ミリ秒|µs|μs|us|マイクロ秒|s|sec|secs|second|seconds|秒|min|mins|minute|minutes|分)\z'
    $script:XRayListMethodRegex = '^(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\z'
    $script:XRayListDashPlaceholderRx = [regex]::new('^(?:-|–|—|--)\z')
    $script:XRayListTimeRx = [regex]::new($script:XRayListTimeRegex, 'IgnoreCase, CultureInvariant')
    $script:XRayListTimestampInCellRx = [regex]::new('^(.*?)\s*\((' + $script:XRayListTimestampRegex + '[^)]*)\)\z')
    $script:XRayListTimestampFirstInCellRx = [regex]::new('^(' + $script:XRayListTimestampRegex + '[^()]*?)\s*\(([^)]+)\)\z')
    $script:XRayListParenAgeRx = [regex]::new('^(?:(?:<\s*)?\d+(?:\.\d+)?\s*(?:ms|ミリ秒|µs|μs|us|マイクロ秒|s|sec|secs|second|seconds|min|mins|minute|minutes|hr|hrs|hour|hours|day|days|秒|分|時間|日)(?:\s*(?:ago|前))?|just\s+now|直前|たった今)\z', 'IgnoreCase, CultureInvariant')
    $script:XRayListTimestampStartRx = [regex]::new('^' + $script:XRayListTimestampRegex, 'IgnoreCase, CultureInvariant')
    $script:XRayListMsCache = [System.Collections.Generic.Dictionary[string, double]]::new([StringComparer]::Ordinal)
    $headers = @{}
    foreach ($names in @(
            @('TraceId', 'Trace ID', 'トレース ID', 'ID'),
            @('Status', 'Trace status', 'Status', 'ステータス', 'トレースステータス', 'トレースのステータス'),
            @('Timestamp', 'Timestamp (Age)', 'Timestamp', 'Start time', 'タイムスタンプ', 'タイムスタンプ (経過時間)', '開始時刻'),
            @('Age', 'Age', '経過時間', '経過(Age)', '経過時間(Age)'),
            @('Code', 'Response code', 'レスポンスコード', 'HTTP status code', 'HTTP status', 'Status code', 'ステータスコード', 'HTTP ステータスコード', 'レスポンス'),
            @('ResponseMs', 'Response time', 'レスポンスタイム', 'レスポンス時間', '応答時間'),
            @('ResponseMsNumber', 'Response time [ms]', 'Response time (ms)', 'レスポンスタイム[ms]', 'レスポンスタイム (ms)', '応答時間[ms]', '応答時間 (ms)'),
            @('DurationMs', 'Duration', '所要時間', '期間', '所要時間(Duration)'),
            @('DurationMsNumber', 'Duration [ms]', 'Duration (ms)', '所要時間[ms]', '所要時間 (ms)', '所要時間(Duration)[ms]', '所要時間(Duration) (ms)'),
            @('Method', 'HTTP method', 'Method', 'HTTP メソッド', 'メソッド'),
            @('Url', 'URL address', 'URL', 'URI', 'URL アドレス'),
            @('ClientIp', 'Client IP', 'クライアント IP', 'クライアント IP アドレス')
        )) {
        for ($i = 1; $i -lt $names.Count; $i++) { $headers[(ConvertTo-TraceListHeaderKey $names[$i])] = $names[0] }
    }
    $script:XRayTraceListHeaders = $headers
}

function ConvertTo-TraceListMsNumber {
    param([string]$Text)
    if ($Text -match '^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?\z') {
        $num = ConvertTo-Double ($Text -replace ',', '')
        if ($null -ne $num -and $num -ge 0) { return $num }
    }
    return ConvertTo-Ms $Text
}

function Split-TsvLineFields {
    # ブラウザからコピーした TSV には CSV 引用符規則に従わない「"」が含まれることがある。
    # タブ区切りでは TextFieldParser に頼らず行単位で分割し、正しく引用符で囲まれたセルだけ外す。
    # (「"」の無い行は、呼び出し側が分割だけで済ませる)
    param([string]$Line)
    $raw = $Line.Split([char]"`t")
    for ($i = 0; $i -lt $raw.Count; $i++) {
        $s = $raw[$i].Trim()
        if ($s.Length -ge 2 -and $s[0] -eq '"' -and $s[$s.Length - 1] -eq '"') {
            $inner = $s.Substring(1, $s.Length - 2)
            $balanced = $true
            $p = 0
            while ($p -lt $inner.Length) {
                if ($inner[$p] -eq '"') {
                    if ($p + 1 -lt $inner.Length -and $inner[$p + 1] -eq '"') { $p += 2; continue }
                    $balanced = $false
                    break
                }
                $p++
            }
            if ($balanced) { $s = $inner.Replace('""', '"') }
        }
        $raw[$i] = $s
    }
    return , $raw
}

function Test-SameHeaderRow {
    param([string[]]$Values, [string[]]$Header)
    if ($Values.Count -ne $Header.Count) { return $false }
    for ($i = 0; $i -lt $Header.Count; $i++) {
        if (-not [string]::Equals($Values[$i].Trim(), $Header[$i].Trim(), [StringComparison]::OrdinalIgnoreCase)) { return $false }
    }
    return $true
}

function Read-TabularTraceEntries {
    param([string]$Text, [string]$Source, [string]$Delimiter)
    $isTsv = ($Delimiter -eq "`t")
    $tsvLines = $null; $tsvPos = 0
    $reader = $null; $parser = $null
    try {
        if ($isTsv) {
            $tsvLines = $Text -split "\r?\n"
        } else {
            if ($PSVersionTable.PSVersion.Major -le 5) { Add-Type -AssemblyName Microsoft.VisualBasic }
            $reader = [IO.StringReader]::new($Text)
            $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
            $parser.SetDelimiters($Delimiter)
        }
        # 先頭の空行をスキップして見出し行を取得する
        $header = $null
        if ($isTsv) {
            while ($tsvPos -lt $tsvLines.Count) {
                $ln = $tsvLines[$tsvPos]; $tsvPos++
                if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                $header = Split-TsvLineFields $ln
                break
            }
        } else {
            while (-not $parser.EndOfData) {
                $cand = $parser.ReadFields()
                if ($null -ne $cand -and @($cand | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0) {
                    $header = $cand
                    break
                }
            }
        }
        if ($null -eq $header) { throw "見出し行が見つかりません: $Source" }
        # 既知でない列も空のプレースホルダーを保持し、後続列の位置をずらさない。
        $fields = @($header | ForEach-Object { [string]$script:XRayTraceListHeaders[(ConvertTo-TraceListHeaderKey $_)] })
        if (@($fields | Where-Object { $_ -eq 'TraceId' }).Count -ne 1) {
            throw "Trace ID 列を1つ含む見出しが必要です: $Source"
        }
        $seenFields = @{}
        foreach ($field in $fields) {
            if (-not $field) { continue }
            $key = $field -replace 'Number\z'
            if ($seenFields.ContainsKey($key)) { throw "同じ意味の列が複数あります ($key): $Source" }
            $seenFields[$key] = $true
        }
        $invalid = 0
        $tab = [char]"`t"
        $rxFullId = $script:IdFullRx
        $idColumn = [array]::IndexOf($fields, 'TraceId')
        $idHeader = $header[$idColumn].Trim()
        $useEntryClass = Initialize-XlsxSerializer
        while ($true) {
            if ($isTsv) {
                if ($tsvPos -ge $tsvLines.Count) { break }
                $ln = $tsvLines[$tsvPos]; $tsvPos++
                if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                # 性能: 引用符の無い行 (ほとんどの行) は分割するだけでよい (前後の空白は下で除く)
                if ($ln.IndexOf([char]'"') -ge 0) {
                    $values = Split-TsvLineFields $ln
                    $blank = $true
                    foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
                    if ($blank) { continue }
                } else { $values = $ln.Split($tab) }
            } else {
                if ($parser.EndOfData) { break }
                try { $values = $parser.ReadFields() }
                catch [Microsoft.VisualBasic.FileIO.MalformedLineException] { $invalid++; continue }
                if ($null -eq $values) { continue }
                $blank = $true
                foreach ($v in $values) { if (-not [string]::IsNullOrWhiteSpace($v)) { $blank = $false; break } }
                if ($blank) { continue }
            }
            # 区切り文字の無い 1 項目だけの行 (ページごとに一緒にコピーされた表のタイトルなど) はデータではないので読み飛ばす
            if ($values.Count -eq 1 -and $header.Count -gt 1 -and $null -eq (Get-TraceIdKind $values[0])) { continue }
            if ($values.Count -ne $header.Count) { $invalid++; continue }
            # 複数ページを追記したファイルには途中にも同じ見出しが入る。
            $idVal = $values[$idColumn].Trim()
            if ($idVal -eq $idHeader -and (Test-SameHeaderRow $values $header)) { continue }
            # トレース ID が不正・空の行は他列の警告を出す前に除外する (除外行に対する誤警告・二重計上を防ぐ)
            $traceIdVal = ''
            $idAbbrev = $false
            if ($rxFullId.IsMatch($idVal)) { $traceIdVal = $idVal.ToLowerInvariant() }
            elseif ((Get-TraceIdKind $idVal) -eq 'abbreviated') { $traceIdVal = $idVal; $idAbbrev = $true }
            else { $invalid++; continue }

            if ($useEntryClass) {
                $e = [XRayTool.TraceListEntry]::new()
                $e.Source = $Source
            } else {
                $e = New-TraceEntry $Source
            }
            $e.TraceId = $traceIdVal
            $e.IdAbbreviated = $idAbbrev
            $other = $null
            for ($i = 0; $i -lt $values.Count; $i++) {
                if ($i -eq $idColumn) { continue }
                $v = $values[$i].Trim()
                if (-not $v) { continue }
                # AWS コンソールで値が無いセルのハイフン表記 ("-" / "—" 等) は欠測として扱う (未知列はそのまま保持)
                $field = $fields[$i]
                if ($field -and $v.Length -le 2 -and ($v -ceq '-' -or $v -ceq '--' -or $v -ceq '–' -or $v -ceq '—')) { continue }
                if ($field -eq 'ResponseMs') {
                    $ms = $script:XRayListMsCache[$v]
                    if ($null -eq $ms) { $ms = ConvertTo-Ms $v; if ($null -ne $ms) { $script:XRayListMsCache[$v] = $ms } }
                    if ($null -eq $ms) {
                        if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                        $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                        $script:TraceListInvalidRows++
                        Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                    } else {
                        $e.ResponseMs = $ms
                        if ($v[0] -eq '<') {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                        }
                    }
                } elseif ($field -eq 'DurationMs') {
                    $ms = $script:XRayListMsCache[$v]
                    if ($null -eq $ms) { $ms = ConvertTo-Ms $v; if ($null -ne $ms) { $script:XRayListMsCache[$v] = $ms } }
                    if ($null -eq $ms) {
                        if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                        $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                        $script:TraceListInvalidRows++
                        Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                    } else {
                        $e.DurationMs = $ms
                        if ($v[0] -eq '<') {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                        }
                    }
                } else {
                    switch ($field) {
                        'Status' { $e.Status = $v }
                        'Age' { $e.Age = $v }
                        'Method' { $e.Method = $v.ToUpperInvariant() }
                        'Url' { $e.Url = $v }
                        'ClientIp' { $e.ClientIp = $v }
                        'Code' {
                            if ($v -match '^[1-5]\d{2}\z') { $e.Code = [int]$v }
                            else {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            }
                        }
                        'ResponseMsNumber' {
                            $ms = ConvertTo-TraceListMsNumber $v
                            if ($null -eq $ms) {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            } else {
                                $e.ResponseMs = $ms
                                if ($v[0] -eq '<') {
                                    if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                    $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                                }
                            }
                        }
                        'DurationMsNumber' {
                            $ms = ConvertTo-TraceListMsNumber $v
                            if ($null -eq $ms) {
                                if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                $other.Add(('{0} を読み取れません: {1}' -f $header[$i], $v))
                                $script:TraceListInvalidRows++
                                Write-Warning ('{0}: 「{1}」の値を読み取れないため、空欄として扱います: {2}' -f $Source, $header[$i], $v)
                            } else {
                                $e.DurationMs = $ms
                                if ($v[0] -eq '<') {
                                    if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                                    $other.Add(('{0}: {1} (上限値で集計)' -f $header[$i], $v))
                                }
                            }
                        }
                        'Timestamp' {
                            if ($v.IndexOf([char]'(') -ge 0) {
                                $mIn = $script:XRayListTimestampInCellRx.Match($v)
                                if ($mIn.Success) {
                                    $e.Timestamp = $mIn.Groups[2].Value.Trim()
                                    $agePart = $mIn.Groups[1].Value.Trim()
                                    if (-not $e.Age -and $agePart) { $e.Age = $agePart }
                                } else {
                                    $mFirst = $script:XRayListTimestampFirstInCellRx.Match($v)
                                    if ($mFirst.Success) {
                                        $parenVal = $mFirst.Groups[2].Value.Trim()
                                        if ($script:XRayListParenAgeRx.IsMatch($parenVal)) {
                                            $e.Timestamp = $mFirst.Groups[1].Value.Trim()
                                            if (-not $e.Age) { $e.Age = $parenVal }
                                        } else { $e.Timestamp = $v }
                                    } else { $e.Timestamp = $v }
                                }
                            } else { $e.Timestamp = $v }
                        }
                        default {
                            if ($null -eq $other) { $other = [System.Collections.Generic.List[string]]::new() }
                            $other.Add($v)
                        }
                    }
                }
            }
            if ($null -ne $other) { $e.Other = $other -join ' ; ' }
            $e
        }
        $script:TraceListInvalidRows += $invalid
        if ($invalid -gt 0) { Write-Warning "$Source : 引用符・列の数・トレース ID のいずれかが正しくない $invalid 行を除きました。" }
    } finally {
        if ($null -ne $parser) { $parser.Dispose() }
        if ($null -ne $reader) { $reader.Dispose() }
    }
}

function Find-TraceListHeader {
    # 見出し行 (Trace ID 列を含む、区切り文字のある行) を探す。戻り値: @(行の位置, 区切り文字) / 見つからなければ $null
    # 表の上に一緒にコピーされたタイトル行 (例: "トレース (1,000+)") やフィルタ式の行は読み飛ばす。
    # 最初のデータ行 (トレース ID のセルがある行) より後は探さない (見出しなしの一覧の推測処理を変えない)。
    param([string[]]$Lines, [string[]]$Delimiters)
    $limit = [math]::Min($Lines.Count, 50)
    for ($i = 0; $i -lt $limit; $i++) {
        $line = $Lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        foreach ($delimiter in $Delimiters) {
            if (-not $line.Contains($delimiter)) { continue }
            foreach ($label in $line.Split([char]$delimiter)) {
                if ($script:XRayTraceListHeaders[(ConvertTo-TraceListHeaderKey $label)] -eq 'TraceId') { return , @($i, $delimiter) }
            }
        }
        $cells = @(Split-LineCells $line)
        if ($cells.Count -eq 1 -and $line.Contains(',')) { $cells = $line -split ',' }
        foreach ($cell in $cells) { if ($null -ne (Get-TraceIdKind ($cell.Trim().Trim('"')))) { return $null } }
    }
    return $null
}

function Read-TraceListEntries {
    param([string]$Text, [string]$Source, [switch]$Csv)
    $lines = $Text -split "\r?\n"
    # クリップボード経由で .txt に保存された CSV も、見出しがあれば列名で読む。.csv はカンマ区切りだけ
    $delimiters = @("`t", ',')
    if ($Csv) { $delimiters = @(',') }
    $found = Find-TraceListHeader -Lines $lines -Delimiters $delimiters
    if ($null -ne $found) {
        $body = $Text
        if ($found[0] -gt 0) { $body = $lines[$found[0]..($lines.Count - 1)] -join "`n" }
        Read-TabularTraceEntries -Text $body -Source $Source -Delimiter $found[1]
        return
    }
    # .csv は見出し必須 (見出しが無い場合は Read-TabularTraceEntries が理由を示して失敗する)
    if ($Csv) { Read-TabularTraceEntries -Text $Text -Source $Source -Delimiter ','; return }
    foreach ($r in (Read-TraceListRecords -Lines $lines -Source $Source)) { ConvertTo-TraceEntry $r }
}


function Invoke-XRayFormatTraceList {
    param(
        [string[]]$InputPath,
        [string]$OutputPath,
        [string]$Region,
        [switch]$Clipboard,
        [switch]$Force,
        [string]$SortBy,
        [switch]$SortByExplicit,
        [switch]$NoOpen
    )
    Initialize-XRayTraceListDefs
    $root = Get-ToolRoot
    $cfg = Get-ToolConfig
    if (-not $SortByExplicit) { $SortBy = ([string]$cfg.TraceListSortBy).Trim() }
    if ($SortBy -notin @('InputOrder', 'ResponseTime', 'Duration')) { throw 'TraceListSortBy は InputOrder、ResponseTime、Duration のいずれかを指定してください。' }
    if (-not $Region) { $Region = [string]$cfg.Region }
    $Region = $Region.Trim()
    if (-not $script:RegionRx.IsMatch($Region)) { throw "AWS リージョン名が不正です: $Region" }
    $InputPath = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().Trim('"') })
    $inputWasExplicit = $InputPath.Count -gt 0
    if (-not $inputWasExplicit) { $InputPath = @(Join-Path (Join-Path $root 'input') 'tracelist') }
    if (-not $OutputPath) { $OutputPath = Join-Path (Join-Path $root 'output') ('XRay_TraceList_{0:yyyyMMdd_HHmmss_fff}.xlsx' -f (Get-Date)) }
    $OutputPath = Resolve-ToolPath $OutputPath
    if ([IO.Path]::GetExtension($OutputPath) -ne '.xlsx') { throw '出力には .xlsx ファイルを指定してください。' }
    if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) { throw "同じ名前のファイルが既にあります。別の名前を指定するか、上書きする場合は -Force を付けてください: $OutputPath" }
    # ================================================================ 入力
    $useClipboard = [bool]$Clipboard
    $fileList = @()
    $failedFiles = 0
    if (-not $useClipboard) {
        # 複数のファイル・フォルダを受け付ける (bat へのドラッグ＆ドロップ)。フォルダは直下の *.txt / *.tsv / *.csv (同一パスは重複除外)
        $seenInputPaths = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $fileList = @(foreach ($ip in $InputPath) {
                $fullIp = Resolve-ToolPath $ip
                if (Test-Path -LiteralPath $fullIp -PathType Container) {
                    foreach ($fi in @(Get-ChildItem -LiteralPath $fullIp -File | Where-Object { $_.Extension -in '.txt', '.tsv', '.csv' } | Sort-Object Name)) {
                        if ($seenInputPaths.Add($fi.FullName)) { $fi }
                    }
                } elseif (Test-Path -LiteralPath $fullIp -PathType Leaf) {
                    $fi = Get-Item -LiteralPath $fullIp
                    if ($seenInputPaths.Add($fi.FullName)) { $fi }
                } elseif ($inputWasExplicit) {
                    $failedFiles++
                    Write-Warning "ファイルまたはフォルダが見つかりません: $ip"
                }
            })
        if ($fileList.Count -eq 0) {
            if ($inputWasExplicit) { throw ("指定した場所に、読み込めるファイル (*.txt / *.tsv / *.csv) がありません: {0}" -f ($InputPath -join ', ')) }
            # input\ は Git の管理対象外のため、取得直後は既定の input\tracelist が無い。次回から .txt を置けるよう作っておく。
            if (-not (Test-Path -LiteralPath $InputPath[0])) { New-Item -ItemType Directory -Path $InputPath[0] -Force | Out-Null }
            $useClipboard = $true
        }
    }

    $rawJsonInputs = 0
    $parsedEntries = if ($useClipboard) {
        $text = Get-Clipboard -Raw
        if ([string]::IsNullOrWhiteSpace($text)) {
            Write-Host "入力がありません。$InputPath にトレース一覧を貼り付けた .txt を置くか、一覧をコピーしてください。" -ForegroundColor Yellow
            $script:XRayLastExitCode = 1; return
        }
        Write-Host '入力: クリップボード'
        if ((Get-ClipboardContentKind $text) -eq 'json') { $rawJsonInputs++ }
        else { Read-TraceListEntries -Text $text -Source 'クリップボード' }
    } else {
        foreach ($f in $fileList) {
            Write-Host ("入力: {0}" -f $f.FullName)
            try {
                $fileText = Read-ToolTextFile -Path $f.FullName
                if ((Get-ClipboardContentKind $fileText) -eq 'json') {
                    $rawJsonInputs++
                    $failedFiles++
                    Write-Warning ('{0} は Raw data (JSON) のようです。input\json に置いて 2_ConvertJsonToExcel.bat で変換してください。' -f $f.Name)
                    continue
                }
                $fileEntries = Read-TraceListEntries -Text $fileText -Source $f.Name -Csv:($f.Extension -eq '.csv')
                if ($null -eq $fileEntries) {
                    $failedFiles++
                    Write-Warning ('{0} に有効な行がありません。トレース ID を含む範囲をコピーしてください。' -f $f.Name)
                    continue
                }
                $fileEntries
            } catch {
                $failedFiles++
                Write-Warning ('{0} の読み込みを続行できません: {1}' -f $f.Name, $_.Exception.Message)
            }
        }
    }

    $entries = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    $dups = 0
    foreach ($e in $parsedEntries) {
        if (-not $e.TraceId) { continue }
        if (-not $e.IdAbbreviated) {
            if ($seen.ContainsKey($e.TraceId)) { $dups++; continue }
            $seen[$e.TraceId] = $true
        }
        $entries.Add($e)
    }
    if ($entries.Count -eq 0) {
        Write-Host '有効なトレース ID を持つ行が見つかりませんでした。' -ForegroundColor Red
        if ($rawJsonInputs -gt 0) {
            # よくある取り違え: トレース詳細の Raw data (JSON) を一覧として渡した
            Write-Host '入力はトレース詳細の Raw data (JSON) のようです。1_SaveRawJsonFromClipboard.bat で保存し、2_ConvertJsonToExcel.bat で Excel にしてください。' -ForegroundColor Yellow
        } else {
            Write-Host 'X-Ray コンソールの「トレース」一覧で、トレース ID の列を含めて表の行を選択してコピーしてください。' -ForegroundColor Yellow
        }
        $script:XRayLastExitCode = 2; return
    }
    $dupText = ''; if ($dups -gt 0) { $dupText = ' (同じトレース ID の {0} 行を除きました)' -f $dups }
    Write-Host ('トレース: {0} 件{1}' -f $entries.Count, $dupText)

    # ================================================================ 省略表記のトレース ID
    # 表示された省略表記はそのまま残し、「ID表記」列に省略であることと、一意に対応する完全な ID が見つかったかを書く。
    # 候補は同じ一覧と、保存済み Raw data が表すトレース。任意のファイル名や metadata の参照先 ID は根拠にならない。
    $abbrevCount = @($entries | Where-Object { $_.IdAbbreviated }).Count
    if ($abbrevCount -gt 0) {
        $known = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
        foreach ($e in $entries) {
            if (-not $e.IdAbbreviated -and $script:IdFullRx.IsMatch($e.TraceId)) { $known[$e.TraceId.ToLowerInvariant()] = '同じ一覧' }
        }
        $jsonDir = Join-Path (Join-Path $root 'input') 'json'
        if (Test-Path -LiteralPath $jsonDir -PathType Container) {
            foreach ($jf in (Get-ChildItem -LiteralPath $jsonDir -File -ErrorAction Continue)) {
                if ($jf.Extension -notin @('.json', '.txt')) { continue }
                if ($jf.Length -gt 50MB) { Write-Warning ("ID 照合を省略しました (50 MB 超): {0}" -f $jf.Name); continue }
                try {
                    $traces = Get-TraceObjects (ConvertFrom-JsonText (Read-ToolTextFile -Path $jf.FullName))
                } catch { Write-Warning ("ID を読み取れません: {0}" -f $jf.Name); continue }
                foreach ($trace in $traces) {
                    if ($trace.Error -or $trace.Docs.Count -eq 0) { continue }
                    try { $id = Get-XRayTraceIdFast -TraceInfo $trace }
                    catch { Write-Warning ("ID の整合性を確認できません: {0}" -f $jf.Name); continue }
                    if ($id -and $script:IdFullRx.IsMatch($id) -and -not $known.ContainsKey($id)) {
                        $known[$id.ToLowerInvariant()] = 'input\json'
                    }
                }
            }
        }
        # 同じ列幅では見える先頭・末尾の長さが共通。長さの組ごとに既知 ID を一度だけ走査する。
        # Get-TraceIdKind で検証済みの表記だけを照合し、同じ表記の別行は出力時に残す。
        $patterns = @{}
        $lookups = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($e in $entries) {
            if (-not $e.IdAbbreviated) { continue }
            $parts = $script:EllipsisRx.Split($e.TraceId)
            $left = $parts[0].Length; $right = $parts[1].Length
            $patterns["$left-$right"] = @($left, $right)
            $lookups[($parts -join '...')] = [pscustomobject]@{ Hits = 0; Id = '' }
        }
        foreach ($pattern in $patterns.get_Values()) {
            $left = $pattern[0]; $right = $pattern[1]
            foreach ($candidate in $known.get_Keys()) {
                $key = $candidate.Substring(0, $left) + '...' + $candidate.Substring($candidate.Length - $right)
                $hit = $lookups[$key]
                if ($null -ne $hit) { $hit.Hits++; $hit.Id = $candidate }
            }
        }
        foreach ($e in $entries) {
            if (-not $e.IdAbbreviated) { continue }
            $hit = $lookups[$script:EllipsisRx.Replace($e.TraceId, '...')]
            if ($hit.Hits -eq 1) {
                $e.ResolvedId = $hit.Id
                $e.IdNote = ('省略表記 (完全な ID: {0} — {1} の ID と一意に一致。リンクはこの ID で作成)' -f $hit.Id, $known[$hit.Id])
            } elseif ($hit.Hits -gt 1) {
                $e.IdNote = ('省略表記 (完全な ID は不明: 一致する候補が {0} 件。リンクなし)' -f $hit.Hits)
            } else {
                $e.IdNote = '省略表記 (完全な ID は不明。リンクなし)'
            }
        }
        Write-Host ("省略表記のトレース ID: {0} 件 (表示のまま出力します。リンクは、完全な ID と一意に一致した場合だけ付けます)" -f $abbrevCount) -ForegroundColor Yellow
    }

    # ================================================================ 集計
    $groups = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($e in $entries) {
        # メソッド + URL (クエリ文字列を除く。クエリのみの URL も「(URLなし)」として扱う)
        $u = ([string]$e.Url).Trim()
        $q = $u.IndexOf([char]'?')
        if ($q -ge 0) { $u = $u.Substring(0, $q).Trim() }
        if (-not $u) { $u = '(URLなし)' }
        $key = ([string]$e.Method + ' ' + $u).Trim()
        $g = $groups[$key]
        if ($null -eq $g) {
            $g = [pscustomobject]@{
                Count = 0; Fault = 0; Error = 0; Throttle = 0
                Times = [System.Collections.Generic.List[double]]::new()
                Sum = 0.0
            }
            $groups[$key] = $g
        }
        $g.Count++
        $st = $e.Status
        if ($st -match '^(?:Fault|障害)\z') { $g.Fault++ }
        elseif ($st -match '^(?:Error|エラー)\z') { $g.Error++ }
        elseif ($st -match '^(?:Throttle|Throttled|スロットル|スロットリング)\z') { $g.Throttle++ }
        if ($null -ne $e.ResponseMs) {
            $g.Times.Add($e.ResponseMs)
            $g.Sum += $e.ResponseMs
        }
    }
    $summaryRows = [System.Collections.Generic.List[object]]::new()
    $summaryRows.Add(@('メソッド + URL (クエリ文字列を除く)', '件数', 'Fault', 'Error', 'Throttle', '平均応答[ms]', '最小[ms]', 'P95[ms]', '最大[ms]', '応答時間の集計件数'))
    foreach ($k in ($groups.get_Keys() | Sort-Object { - $groups[$_].Count }, { $_ })) {
        $g = $groups[$k]
        $rt = $g.Times
        $avg = $null; $min = $null; $max = $null; $p95 = $null
        if ($rt.Count -gt 0) {
            # 平均 = 総和 / 件数 (Excel の AVERAGE と同じ計算。一覧の応答時間は整数 ms が多く、総和は誤差なく求まる)。
            # 逐次平均 (avg += (x - avg) / n) は 1 件ごとに丸め誤差が入る (13.5 → 13.500000000000002)。総和があふれる場合だけ逐次平均にする。
            $avg = $g.Sum / $rt.Count
            if ([double]::IsInfinity($avg)) {
                # ($k は外側のループのキーなので使わない)
                $avg = 0.0; $n = 0
                foreach ($x in $rt) { $n++; $avg += ($x - $avg) / $n }
            }
            # 平均は丸めずに書き込み、表示形式 (#,##0.0) で Excel に四捨五入させる。
            # [math]::Round(x, 1) は偶数丸めで 10.25 → 10.2 (Excel の AVERAGE の表示は 10.3) になり、
            # さらに Windows PowerShell 5.1 と 7 で結果が異なる (12.35 → 12.4 / 12.3) ため使わない。
            $rt.Sort()
            $min = $rt[0]; $max = $rt[$rt.Count - 1]
            $p95 = $rt[[int][math]::Ceiling(0.95 * $rt.Count) - 1]
        }
        $summaryRows.Add(@($k, $g.Count, $g.Fault, $g.Error, $g.Throttle, $avg, $min, $p95, $max, $rt.Count))
    }

    if ($SortBy -ne 'InputOrder' -and $entries.Count -gt 1) {
        $timeProperty = if ($SortBy -eq 'ResponseTime') { 'ResponseMs' } else { 'DurationMs' }
        $arr = $entries.ToArray()
        $keys = [object[]]::new($arr.Count)
        for ($i = 0; $i -lt $arr.Count; $i++) {
            $val = $arr[$i].$timeProperty
            if ($null -eq $val) {
                $keys[$i] = [System.Tuple[int, double, int]]::new(1, 0.0, $i)
            } else {
                $keys[$i] = [System.Tuple[int, double, int]]::new(0, -[double]$val, $i)
            }
        }
        [Array]::Sort($keys, $arr)
        $entries = $arr
    }

    # ================================================================ Excel 出力 (OpenXML .xlsx 直接生成)
    $outDir = Split-Path -Parent $OutputPath
    if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

    $OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force:$Force -WriteWorkbook {
        param($savePath)
        $T = Get-XRayTheme
        $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
        $ws = Add-XlsxWorksheet -Workbook $wb -Name 'トレース一覧'

        $headerRow = @('No', 'トレースID', 'ステータス', 'タイムスタンプ', '経過時間(Age)', 'メソッド', 'URL', 'レスポンスコード', 'レスポンスタイム[ms]', '所要時間(Duration)[ms]', 'クライアントIP', 'その他', 'ソース')
        # 省略表記の ID があるときだけ「ID表記」列を末尾に付ける (通常の出力の列構成は変えない)
        $withIdNote = $abbrevCount -gt 0
        if ($withIdNote) { $headerRow += 'ID表記' }
        $rx = $script:XRayAnyCtrlRegex
        # リンク先は ID の部分だけが行ごとに違う (URL の組み立てと検査は 1 回だけ)。リンクを付ける ID は、読み込んだときに完全な形式と確かめて小文字にしてある
        $sampleId = '1-00000000-000000000000000000000000'
        $urlPrefix = (Get-XRayConsoleTraceUrl $Region $sampleId).Replace($sampleId, '')
        $useNativeLink = [bool]$script:XlsxSerializerReady
        $no = 0
        $dataRows = @(foreach ($e in $entries) {
                $no++
                $idStr = [string]$e.TraceId
                $idCell = $idStr
                $linkId = $null
                if (-not $e.IdAbbreviated) { $linkId = $idStr } elseif ($e.ResolvedId) { $linkId = $e.ResolvedId }
                if ($linkId) {
                    $loc = $urlPrefix + $linkId
                    if ($useNativeLink -and $loc.Length -le 255 -and $idStr.Length -le 255 -and $idStr -notmatch $rx) {
                        $idCell = [XRayTool.LinkFormula]::new($loc, $idStr, '=HYPERLINK("' + $loc + '","' + $idStr.Replace('"', '""') + '")')
                    } else {
                        $formula = New-XRayLinkFormula $loc $idStr
                        if ($formula) { $idCell = $formula }
                    }
                }
                if ($useNativeLink) {
                    $ts = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Timestamp)
                    $ag = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Age)
                    $ul = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Url)
                    $ot = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Other)
                    $sr = [XRayTool.TraceNode]::CleanSingleLine([string]$e.Source)
                    if ($withIdNote) {
                        $nt = [XRayTool.TraceNode]::CleanSingleLine([string]$e.IdNote)
                        , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr, $nt)
                    } else {
                        , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr)
                    }
                } else {
                    $ts = [string]$e.Timestamp; if ($ts.Length -gt 32000 -or $ts -match $rx) { $ts = ConvertTo-CellText $ts -SingleLine }
                    $ag = [string]$e.Age; if ($ag.Length -gt 32000 -or $ag -match $rx) { $ag = ConvertTo-CellText $ag -SingleLine }
                    $ul = [string]$e.Url; if ($ul.Length -gt 32000 -or $ul -match $rx) { $ul = ConvertTo-CellText $ul -SingleLine }
                    $ot = [string]$e.Other; if ($ot.Length -gt 32000 -or $ot -match $rx) { $ot = ConvertTo-CellText $ot -SingleLine }
                    $sr = [string]$e.Source; if ($sr.Length -gt 32000 -or $sr -match $rx) { $sr = ConvertTo-CellText $sr -SingleLine }
                    if ($withIdNote) {
                        $nt = [string]$e.IdNote; if ($nt.Length -gt 32000 -or $nt -match $rx) { $nt = ConvertTo-CellText $nt -SingleLine }
                        , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr, $nt)
                    } else {
                        , @($no, $idCell, $e.Status, $ts, $ag, $e.Method, $ul, $e.Code, $e.ResponseMs, $e.DurationMs, $e.ClientIp, $ot, $sr)
                    }
                }
            })
        $rows = [object[]]::new($dataRows.Count + 1)
        $rows[0] = $headerRow
        if ($dataRows.Count -gt 0) { [Array]::Copy($dataRows, 0, $rows, 1, $dataRows.Count) }
        $rng = Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $rows -AsText -HeaderRows 1 -FormulaColumns @(1)
        $last = $rows.Count
        Set-XlsxStyle -Sheet $ws -R1 2 -C1 9 -R2 $last -C2 10 -NumFmt '#,##0.0_)'
        Set-XlsxStyle -Sheet $ws -R1 2 -C1 8 -R2 $last -C2 8 -NumFmt '0'
        Set-XlsxStyle -Sheet $ws -R1 1 -C1 9 -R2 1 -C2 10 -HAlign 'right' -Indent 1
        Add-XlsxTable -Sheet $ws -Name 'TraceList' -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -ColumnNames ([string[]]$headerRow) -Style 'TableStyleMedium1'

        # 条件付き書式 (ステータス / レスポンスコード)。状態の定義 (XRayStatusDefs) の表示名と別名 (英語・日本語の表記) に、その状態の塗りを付ける
        $statusRules = [System.Collections.Generic.List[object]]::new()
        $statusWords = [System.Collections.Generic.List[string]]::new()
        foreach ($sd in (Get-XRayStatusDefs)) {
            foreach ($word in @($sd.Key) + @($sd.Aliases)) {
                $statusWords.Add($word)
                if ($null -eq $sd.Rgb) { continue }
                $statusRules.Add([pscustomobject]@{ Operator = 3; Value = $word; Fill = $T.StatusFill[$sd.Key]; FontColor = $T.White; Bold = $true })
            }
        }
        Add-XlsxConditionalFormat -Sheet $ws -Areas @([int[]]@(2, 3, $last, 3)) -Rules $statusRules
        Set-XlsxStyle -Sheet $ws -R1 1 -C1 1 -R2 $last -C2 1 -HAlign 'center'
        Set-XlsxStyle -Sheet $ws -R1 1 -C1 3 -R2 $last -C2 3 -HAlign 'center'
        Set-XlsxStyle -Sheet $ws -R1 1 -C1 6 -R2 $last -C2 6 -HAlign 'center'
        Set-XlsxStyle -Sheet $ws -R1 1 -C1 8 -R2 $last -C2 8 -HAlign 'center'
        Add-XlsxConditionalFormat -Sheet $ws -Areas @([int[]]@(2, 8, $last, 8)) -Rules @(
            [pscustomobject]@{ Operator = 7; Value = 500; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
        )

        # 列幅 (見出しの行も含めて測る)
        $urlW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[6] }) 30 110 3
        $ipW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[10] }) 16 42 3
        $otherW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[11] }) 14 60 3
        $srcW = Get-XRayFitWidth @(foreach ($r in $rows) { $r[12] }) 18 48 3
        # ステータス列: 出し得る状態の表記 (異常は条件付き書式で太字になる。スロットリング・Throttled・部分的 など) が切れない幅。下で見出しの幅とも比べる
        $statusW = Get-XRayFitWidth $statusWords 12 30 3 -Bold
        $w = @(6, 38, $statusW, 22, 12, 10, $urlW, 18, 22, 15, $ipW, $otherW, $srcW)
        if ($withIdNote) { $w += (Get-XRayFitWidth @(foreach ($r in $rows) { $r[13] }) 20 80 3) }
        for ($c = 0; $c -lt $w.Count; $c++) { $w[$c] = [math]::Max([double]$w[$c], (Get-XRayHeaderWidth ([string]$rows[0][$c]))) }
        for ($c = 0; $c -lt $w.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws -Col ($c + 1) -Width ([double]$w[$c]) }
        Set-XlsxView -Sheet $ws -SplitRow 1

        # 集計シート
        $ws2 = Add-XlsxWorksheet -Workbook $wb -Name '集計'
        $rng2 = Write-XlsxRows -Sheet $ws2 -Row 1 -Col 1 -Rows $summaryRows -AsText -HeaderRows 1
        $n2 = $summaryRows.Count
        if ($n2 -ge 2) {
            Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 2 -R2 $n2 -C2 5 -NumFmt '#,##0_)'
            Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 6 -R2 $n2 -C2 9 -NumFmt '#,##0.0_)'
            Set-XlsxStyle -Sheet $ws2 -R1 2 -C1 10 -R2 $n2 -C2 10 -NumFmt '#,##0_)'
            Set-XlsxStyle -Sheet $ws2 -R1 1 -C1 2 -R2 1 -C2 10 -HAlign 'right' -Indent 1
        }
        Add-XlsxTable -Sheet $ws2 -Name 'TraceSummary' -R1 $rng2.R1 -C1 $rng2.C1 -R2 $rng2.R2 -C2 $rng2.C2 -ColumnNames ([string[]]$summaryRows[0]) -Style 'TableStyleMedium1'
        if ($n2 -ge 2) {
            Add-XlsxConditionalFormat -Sheet $ws2 -Areas @([int[]]@(2, 3, $n2, 5)) -Rules @(
                [pscustomobject]@{ Operator = 5; Value = 0; Fill = $null; FontColor = $T.StatusFill['Fault']; Bold = $true }
            )
        }
        $keyW = Get-XRayFitWidth (@($summaryRows | ForEach-Object { $_[0] })) 36 110 3
        $w2 = @($keyW, 10, 10, 10, 12, 16, 12, 12, 12, 24)
        for ($c = 0; $c -lt $w2.Count; $c++) { $w2[$c] = [math]::Max([double]$w2[$c], (Get-XRayHeaderWidth ([string]$summaryRows[0][$c]))) }
        for ($c = 0; $c -lt $w2.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws2 -Col ($c + 1) -Width ([double]$w2[$c]) }
        Set-XlsxView -Sheet $ws2 -SplitRow 1

        $wb.ActiveSheetIndex = 0
        Save-XlsxWorkbook -Workbook $wb -Path $savePath
    }
    Write-Host ("完了: {0}" -f $OutputPath) -ForegroundColor Green
    if (-not $NoOpen -and [bool]$cfg.OpenOutput) { Open-XRayOutput $OutputPath }
    Write-Host '1 件の詳細を見るには、トレース ID のリンク先で Raw data をコピーし、2_ConvertJsonToExcel_Clipboard.bat を実行します。'
    if ($script:TraceListInvalidRows -gt 0) {
        Write-Warning ('読み取れない行または値が {0} 件ありました。集計には、読み取れたデータだけを使っています。' -f $script:TraceListInvalidRows)
    }
    if ($script:TraceListInvalidRows -gt 0 -or $failedFiles -gt 0) { $script:XRayLastExitCode = 3; return }
    $script:XRayLastExitCode = 0; return
}

# ================================================================ ガイド Excel 生成 (旧 Build-GuideWorkbook.ps1)
function Invoke-XRayBuildGuide {
    param([string]$OutputPath)
    if (-not $OutputPath) { $OutputPath = Join-Path (Get-ToolRoot) 'XRay_Guide.xlsx' }
    $OutputPath = Resolve-ToolPath $OutputPath
    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
    # ------------------------------------------------------------ 使い方
    $usage = ([System.Collections.Generic.List[object]]::new())
    $usage.Add(@('手順', '操作', '詳細'))
    $usage.Add(@('0', '前提', 'AWS CLI / SDK は使わず、マネジメントコンソールの閲覧だけで調べる。AWS 側の設定は変更しない (CloudWatch Logs への出力や Transaction Search も不要)。必要なもの: Windows 11、Excel、PowerShell 5.1 (標準搭載) または 7。'))
    $usage.Add(@('準備', '自動取り込みを起動', '1_SaveRawJsonFromClipboard.bat を起動し、ウィンドウを開いたままにする。以降はブラウザで Ctrl+C するだけで、Raw data は input\json、トレース一覧は input\tracelist に保存される (同じ内容は二重に保存せず、X-Ray と関係のないコピーは無視する。q で終了)。保存すると通知音、保存済みの内容は別の音、取り込めなかったとき (コピーが途中で切れているなど) は警告音が鳴り、ウィンドウのタイトルに件数が出る。'))
    $usage.Add(@('1', 'トレースを検索', 'CloudWatch コンソール > X-Ray トレース > トレースで期間とフィルタ式を指定。完全なトレース ID が分かっていれば検索欄に入力し、該当する詳細を開いて手順 4 へ。'))
    $usage.Add(@('2', 'トレース一覧をコピー', '検索結果の一覧表をマウスで範囲選択して Ctrl+C (ページごとに保存される)。1_ を使わない場合は、メモ帳に貼り付けて input\tracelist\ に .txt で保存するか、コピーした状態で 3_FormatTraceList_Clipboard.bat を実行する。'))
    $usage.Add(@('3', '一覧を整形', '3_FormatTraceList.bat をダブルクリック (ファイルのドラッグ＆ドロップも可)。output\XRay_TraceList_*.xlsx が作られて Excel で開く (「トレース一覧」シートに経過時間(Age)・レスポンスタイム[ms]・所要時間(Duration)[ms] など、「集計」シートに URL 別の件数・平均・P95・最大)。'))
    $usage.Add(@('4', 'Raw data をコピー', '整形した Excel のトレース ID のリンクからトレース詳細画面を開き (リージョンは config.psd1)、「Raw data」(未加工データ) の表示欄で Ctrl+A → Ctrl+C。続けて別のトレースを開いてコピーするだけで連続保存できる。'))
    $usage.Add(@('5', 'Excel に変換', '2_ConvertJsonToExcel.bat をダブルクリック (JSON ファイルのドラッグ＆ドロップも可)。1 件だけ直接変換する場合はコピー後に 2_ConvertJsonToExcel_Clipboard.bat を実行。output\XRay_Trace_*.xlsx を直接生成して Excel で開く。'))
    $usage.Add(@('6', '分析', 'Index シートで全体を比べ、気になるトレースのシートでトレースマップ・サマリ・タイムライン・例外・詳細属性を確認する。'))
    $usage.Add(@('', '', ''))
    $usage.Add(@('補足', '古い入力', 'input\json と input\tracelist のファイルは毎回すべて読み込まれる。調査対象が変わったら古いファイルを移すか削除する。'))
    $usage.Add(@('補足', '実行ポリシー', 'bat が -ExecutionPolicy Bypass を付けて起動する (そのプロセスだけに有効で、PC の設定は変えない)。ps1 を直接実行する必要はない。'))
    $usage.Add(@('補足', 'この Excel の復元', 'XRay_Guide.xlsx.base64.txt と scripts\XRayTool.ps1 があれば 4_RestoreExcelFromBase64.bat で復元できる。'))

    # ------------------------------------------------------------ フィルタ式
    $f = ([System.Collections.Generic.List[object]]::new())
    $f.Add(@('分類', '構文', '説明', '例', '備考'))
    $f.Add(@('真偽キーワード', 'ok', 'リクエスト全体の結果が正常 (HTTP 2xx)', 'ok', ''))
    $f.Add(@('真偽キーワード', 'error', 'リクエスト全体の結果がクライアントエラー (4xx)', 'error', '下流で起きて途中で処理されたエラーは見つからない。その場合は service("名前") { error } を使う'))
    $f.Add(@('真偽キーワード', 'fault', 'リクエスト全体の結果がサーバーエラー (5xx)', 'fault', '同上。どこかで起きた障害をすべて探すには service() { fault }'))
    $f.Add(@('真偽キーワード', 'throttle', 'リクエスト全体の結果がスロットリング (429)', 'throttle', ''))
    $f.Add(@('真偽キーワード', 'partial / inferred / first / remote / root', '未完了のセグメントを含む / 推論されたセグメントを含む / その他の補助的な真偽キーワード', 'partial', '意味の詳細は公式ドキュメント「Filter expressions」を参照'))
    $f.Add(@('数値キーワード', 'responsetime', 'リクエスト処理時間 (秒)', 'responsetime > 5', 'ミリ秒ではなく秒'))
    $f.Add(@('数値キーワード', 'duration', 'トレース全体の所要時間 (秒)', 'duration >= 10', ''))
    $f.Add(@('数値キーワード', 'http.status', 'HTTP ステータスコード', 'http.status = 502', ''))
    $f.Add(@('文字列キーワード', 'http.method', 'HTTP メソッド', 'http.method = "POST"', 'POSTのみに絞る代表例'))
    $f.Add(@('文字列キーワード', 'http.url', 'リクエスト URL', 'http.url CONTAINS "/orders"', ''))
    $f.Add(@('文字列キーワード', 'http.useragent', 'User-Agent', 'http.useragent CONTAINS "curl"', ''))
    $f.Add(@('文字列キーワード', 'http.clientip', 'クライアント IP', 'http.clientip = "203.0.113.10"', ''))
    $f.Add(@('文字列キーワード', 'user', 'セグメントの user フィールド', 'user = "alice"', ''))
    $f.Add(@('注釈', 'annotation[キー]', 'アプリが付与した annotations で検索 (文字列/数値/真偽)', 'annotation[tenant] = "acme"', 'annotations はインデックス化され検索可能。metadata は検索不可'))
    $f.Add(@('サービス', 'service("名前")', '指定サービスを通ったトレース', 'service("orders-fn")', ''))
    $f.Add(@('サービス', 'service("名前") { 条件 }', '指定サービスの中で条件を満たすもの', 'service("orders-fn") { fault }', '波括弧内の書き方は画面のヘルプで要確認'))
    $f.Add(@('エッジ', 'edge("送信元","送信先")', '2サービス間の呼び出しに限定', 'edge("orders-api/prod","orders-fn")', '同上'))
    $f.Add(@('根本原因', 'rootcause.fault.service { 条件 }', '障害の根本原因として記録されたサービスで絞り込み', 'rootcause.fault.service { name = "payment-api" }', ''))
    $f.Add(@('演算子', '= != < <= > >=', '数値・文字列の比較', 'responsetime >= 3', ''))
    $f.Add(@('演算子', 'BEGINSWITH / ENDSWITH / CONTAINS', '文字列の前方一致 / 後方一致 / 部分一致', 'http.url BEGINSWITH "https://api."', ''))
    $f.Add(@('演算子', 'AND / OR / ( )', '条件の結合とグルーピング', '(error OR fault) AND http.method = "POST"', ''))
    $f.Add(@('組合せ例', 'POSTだけ', 'POSTリクエストのみ', 'http.method = "POST"', ''))
    $f.Add(@('組合せ例', 'POSTのサーバーエラー', 'POSTで5xxのもの', 'http.method = "POST" AND fault', ''))
    $f.Add(@('組合せ例', 'POSTで遅い', 'POSTで処理が3秒超', 'http.method = "POST" AND responsetime > 3', ''))
    $f.Add(@('組合せ例', '特定URLのPOST', 'URLに /orders を含むPOST', 'http.method = "POST" AND http.url CONTAINS "/orders"', ''))
    $f.Add(@('組合せ例', 'GET以外', 'GET以外のメソッド', 'http.method != "GET"', ''))
    $f.Add(@('組合せ例', '4xxまたは5xx', 'クライアント/サーバーエラー全て', 'error OR fault', ''))
    $f.Add(@('組合せ例', '特定テナントの障害', 'annotation と fault の組合せ', 'annotation[tenant] = "acme" AND fault', ''))
    $f.Add(@('組合せ例', '特定サービス経由の障害', 'サービス指定 + fault', 'service("orders-fn") AND fault', ''))

    # ------------------------------------------------------------ 調査の観点
    $v = ([System.Collections.Generic.List[object]]::new())
    $v.Add(@('観点', '見る場所', '判断のしかた'))
    $v.Add(@('どこが遅いか', '処理時間の内訳 / タイムライン 自己[ms]', 'まず内訳でアプリ自身の処理と DB のどちらが長いかを見る。次に自己[ms] の大きい行を探す。開始[ms] の間が空いているところは、記録されていない処理 (未計装) の可能性がある。'))
    $v.Add(@('フロントとバックのどちらが遅いか', 'トレースマップの「どこで時間がかかったか」', 'フロント自身・バック自身・フロント → DB・バック → DB・クライアント → DB (直接) に分けた時間と割合を比べる。割合の大きい行と同じ色の矢印・円が、調べる場所。DB への呼び出しは、回数が多くて合計が長いのか、1 回が長いのかを「平均」と「最大」で見分ける。'))
    $v.Add(@('DB 接続が遅いか', 'DB 接続イベント / タイムライン', '借り受けの所要時間と、内側の初期接続の記録を確認する。借り受けに時間がかかった原因やプールの状態は、この時間だけでは特定できない。'))
    $v.Add(@('どこで失敗したか', 'ステータス列 (Fault/Error/Throttle) と エラー/例外セクション', 'インデントが最も深い異常の行が、根本原因の候補になる。例外の種類とメッセージを確認する。'))
    $v.Add(@('リトライ・多重呼び出し', '同名サブセグメントの繰り返し', '同じ名前の呼び出しが続くときは、間隔 (開始[ms]) と annotations (retry など) を見る。'))
    $v.Add(@('下流サービスの影響', 'namespace=remote/aws の行', 'HTTP と「URL / SQL / 操作」の列で呼び出し先を特定する。Fault が多い呼び出し先は、一覧の集計シートでも確認する。'))
    $v.Add(@('再現条件', '詳細属性: http.request.*, annotations.*', 'メソッド・URL・クライアントIP・テナント等の共通点を探し、フィルタ式で同条件のトレースを再検索。'))
    $v.Add(@('データの欠落', 'サマリの「サイズ上限の超過 (LimitExceeded)」/ フィルタ式 partial', 'トレースがサイズの上限を超えると、一部のセグメントが Raw data に含まれないことがある。タイムラインに不自然な空きがないかも確認する。'))

    # ------------------------------------------------------------ 出力シートの見方
    $o = ([System.Collections.Generic.List[object]]::new())
    $o.Add(@('セクション', '列/項目', '内容'))
    $role = @{}
    foreach ($rd in (Get-XRayRoleDefs)) { $role[$rd.Key] = $rd.Label }
    $o.Add(@('トレースマップ', 'どこで時間がかかったか (左上の表)', 'トレース全体の時間を場所ごとに分けた表。フロントコンテナ自身の処理、バックコンテナ自身の処理、DB への呼び出し (呼び出し元ごと)、外部・AWS の呼び出し、サービス間の通信など。値は自己時間なので、同じ時間を 2 か所に数えない (並行して動く処理があると、合計は全体の時間を超える)。行の左の見本は、図の円・矢印と同じ色。'))
    $o.Add(@('トレースマップ', 'DB への矢印の色', ('DB へのアクセスは、呼び出し元ごとに色を分ける。{0}コンテナ → DB = 青、{1}コンテナ → DB = 赤紫、{2} → DB (直接) = 青緑の破線。矢印には必ず「呼び出し元 → DB」と、回数・所要の合計・平均を書く (同じ役割の複数のサービスが同じ DB を呼ぶときは、サービス名も書く)。同じ DB は 1 つの円柱にまとめ、矢印は呼び出し元ごとに分けて水平に並べる。サマリの「DB クエリ」の内訳と、タイムライン・DB 接続イベントの名前の色も同じ。' -f $role['Front'], $role['Back'], $role['Client'])))
    $o.Add(@('トレースマップ', 'フロント / バック / クライアント直接の決め方', '入口のリクエストを最初に受けるサービスがフロント、他のサービスから呼ばれるサービスがバック (API Gateway や Lambda サービスは飛ばす)。サービス名に front・frontend・back・backend などの語があれば、名前を優先する。違うときは config.psd1 の FrontServices / BackServices / ClientServices にサービス名を書く。クライアント直接は、どのサービスにも属さない DB 呼び出し (親の無いセグメントとして記録されたもの)。親の記録が欠けている呼び出しは「呼び出し元の記録なし」と示し、クライアント直接には含めない。'))
    $o.Add(@('トレースマップ', '円 / 円柱 / 矢印 / 配置', 'X-Ray コンソールのトレースマップを、このトレースの Raw data から再現した図。円 = サービス (セグメント名 + 種類でまとめる)、円柱 = DB (DynamoDB を含む)、灰色の円 = 下流のセグメントが記録されていない呼び出し先 (SQS・S3・外部 HTTP など)、矢印 = 呼び出し元 → 呼び出し先。呼び出しの順に左から右へ並べ、2 層以上をまたぐ呼び出しは他の円や名前を避けて回り込む。すべてのノードと数字を表示し、長い名前は折り返す。1 層に 4 つ以上あるときは小さな円を縦に並べ、名前を右に書く。'))
    $o.Add(@('トレースマップ', '枠の色 / 中の数字 / 名前の下', '枠 = 状態の内訳。コンソールと同じく OK (緑)・Error (橙)・Throttle (黄土)・Fault (赤)・処理中 (灰色の破線) の回数の割合で塗り分ける。中 = 所要の合計と回数 (小さな円のときは名前の下)。2 回以上なら平均と最大も書く。「自身の処理」 = 下流の呼び出しを除いた、そのサービスだけの時間 (DB のプール借り受け・接続の時間を含む)。名前の下の帯 = いつ動いていたか (左端がトレースの開始、右端が終了。濃い色は自身の処理、薄い色は呼び出し先の応答待ち)。'))
    $o.Add(@('トレースマップ', '矢印の数字', '呼び出し側で測った時間。DB 以外の矢印には、呼び出し先の円と値や状態が違うときだけ書く (呼び出し側 640 ms / 呼び出し先 624 ms の差は、通信などの時間)。DB への矢印は常に表示する。図の数字は概数 (10 ms 以上は整数ミリ秒、1 秒以上は秒) で、正確な値はタイムライン。'))
    $o.Add(@('トレースマップ', 'スクロールと表示設定', 'トレース詳細シートは左 2 列だけを固定する。時間の表と図の見方は A〜B 列、図は C 列から右にあり、サマリとタイムラインは図の下に続く。図の円・矢印・名前は 1 つの図形グループなので、表示倍率や列幅が違ってもずれない。config.psd1 の TraceMap = $false (または -NoTraceMap) で図を省略できる。'))
    $o.Add(@('サマリ', 'トレースID / 開始時刻 / 所要時間', '所要時間は 2 種類: セグメントの最も早い開始から最も遅い終了までの値と、JSON の Duration (秒) をミリ秒に換算した値。'))
    $o.Add(@('サマリ', 'ステータス', 'Fault > Throttle > Error > Pending > OK の順で最も重いノード。異常は色付き。入口セグメントの結果がこれと違うときだけ「入口セグメントのステータス」を追加する (コンソール一覧のバッジは入口側)。'))
    $o.Add(@('サマリ', 'DB クエリ / DB プール借り受け / DB 初期接続', 'DB クエリは、下の「うち …から」の行で呼び出し元 (フロント・バック・クライアントから直接) ごとに分ける。件数・所要合計・最大所要 (外側のノードの所要時間で、自己時間ではない。同じ分類の入れ子は外側で 1 回と数える)。初期接続が 1 件以上あれば紫の太字。借り受けのうち、SlowBorrowMs (既定 50 ms) 以上かかり、初期接続の記録がないものは件数を併記する (物理接続の新規作成またはプールの空き待ちと推定)。'))
    $o.Add(@('サマリ', 'Fault / Error / Throttle / 処理中 (ノード数)', '状態ごとのノード数。終了時刻のない処理中のノードも数える (処理中だけのトレースはステータスが Pending)。'))
    $o.Add(@('サマリ', 'サイズ上限の超過 (LimitExceeded)', '「あり」は、トレースがサイズの上限を超えたことを示す。一部のセグメントが Raw data に含まれず、所要時間や件数が実際より少ない可能性がある。'))
    $o.Add(@('処理時間の内訳', '自己時間', '所要時間から子ノードの区間を除いた時間を分類ごとに合計。バーは割合。並行処理があると合計が全体の所要を超えることがある。最大所要[ms] は 1 回の所要時間の最大 (自己時間ではない)。'))
    # 分類の名前は分類の定義 (XRayAnalysis.ps1 の XRayCategoryDefs) の表示名と同じにする
    $cat = @{}
    foreach ($cd in (Get-XRayCategoryDefs)) { $cat[$cd.Key] = $cd.Label }
    $o.Add(@('分類 (色)', ('{0} (グレー)' -f $cat['App']), 'サービス自身の処理 (Java に限らない。Lambda の関数セグメントを含む)。セグメント本体とローカルのサブセグメント。API Gateway や Lambda サービス自体のセグメントは外部/AWS。'))
    $o.Add(@('分類 (色)', ('{0} (青)' -f $cat['DbQuery']), 'sql 属性 / db.* 属性を持つサブセグメント、DynamoDB 呼び出し。'))
    $o.Add(@('分類 (色)', ('{0} (黄土)' -f $cat['DbBorrow']), 'getConnection / borrowConnection などのサブセグメント (コネクションプールからの借り受け)。'))
    $o.Add(@('分類 (色)', ('{0} (紫)' -f $cat['DbConnect']), 'DB コンテキストでの connect / createConnection などのサブセグメント (物理接続の新規作成)。'))
    $o.Add(@('分類 (色)', ('{0} (淡いグレー)' -f $cat['Remote']), 'HTTP・AWS SDK の呼び出し (namespace が remote / aws) と、API Gateway・Lambda サービスなどのセグメント。'))
    $o.Add(@('分類 (色)', ('{0} (茶灰)' -f $cat['Init']), ('名前が Initialization / Init / Restore / Cold Start と完全一致するサブセグメント (コールドスタート)。Java の init や restore は{0}。' -f $cat['App'])))
    $o.Add(@('DB 接続イベント', '借り受け・初期接続の一覧', 'トレースに記録されたものだけを表示する。標準の SQL 計装 (X-Ray SDK for Java の TracingDataSource など) はクエリのみを記録するため、借り受け・初期接続はデータソースや接続プールへの追加計装があるときだけ表示される。'))
    $o.Add(@('タイムライン', '全体 行', '各時点で最も時間を占めた処理の分類を色で表示。'))
    $o.Add(@('タイムライン', '名前', 'インデント(└)が親子関係。サービスと DB の行の文字の色は呼び出し元 (フロント = 青、バック = 赤紫、クライアントから直接 = 青緑)。セグメントは太字・淡いグレー行。他サービスのセグメントは呼び出し元サブセグメントの下に配置。'))
    $o.Add(@('タイムライン', '開始[ms] / 所要[ms] / 自己[ms]', 'トレースの開始からの経過ミリ秒 / そのノードの所要時間 / 子を除いた自己時間。処理中 (in_progress) のノードは所要が空欄で、バーはトレースの終わりまで薄いグレーになる。'))
    $o.Add(@('タイムライン', 'バー (ガント)', '横軸はトレース全体を config.psd1 の TimelineBuckets の列数に分けたもの。色は分類。'))
    $o.Add(@('タイムライン', '注記', '「借り受け中に初期接続が発生 (配下スパンからの推定)」「借り受けが 50 ms 以上 (推定: 物理接続の新規作成またはプールの空き待ち)」「終了時刻なし (処理中)」「時刻不整合 (終了時刻が開始時刻より前)」など。'))
    $o.Add(@('エラー / 例外', '例外の種類 / メッセージ / スタック', 'cause.exceptions の内容 (ステータスが OK でも例外記録があれば表示する。type が省略されている場合は「(例外の種類記載なし)」)。スタックは上位 32 フレーム。cause が例外 ID だけのときは、同じトレース内の例外を参照する。例外の記録がない異常の行には、HTTP ステータスと「(例外の記録なし)」を表示する。'))
    $o.Add(@('詳細属性', 'キー / 値', 'http / aws / sql / annotations / metadata / cause (作業ディレクトリ、全スタック、remote) を「キー.パス」形式で展開したもの。No はタイムラインと対応している。D〜H 列に入らない長いキーは折り返して行を高くする。'))
    $idxSelf = (@(Get-XRayCategoryDefs) | ForEach-Object { $_.IndexTitle }) -join '・'
    $o.Add(@('Index', 'シート別一覧', ('各トレースシートへのリンク付き。完全なトレース ID はコンソールの該当トレースへのリンク。所要[ms] はトレースの経過時間。分類ごとの自己時間 ({0}) と DB初期接続[件] (物理接続の新規作成と判定された件数) で比較できる。分類の自己時間は、その分類のノードが無ければ 0、ノードはあるが自己時間を算出できなければ空欄。Fault / Error / Throttle / 処理中 はノード数。' -f $idxSelf)))
    $o.Add(@('トレースシート', '上部のリンク', '4 行目のリンクからタイムライン / DB接続 / 例外 / 詳細属性 / Index へ直接移動できる。完全なトレース ID のときは「コンソール」で CloudWatch の該当トレースを開く (リージョンは config.psd1)。'))
    $o.Add(@('Index', 'シート名', 'JSON のファイル名。1_ で保存した <トレースID>.json は、トレース ID の末尾 24 桁 (コンソールの一覧で ID が省略表示されるときに見える部分)。完全な ID は Index と各シートの 2 行目。'))

    $T = Get-XRayTheme
    $defs = @(
        @{ Name = '使い方'; Table = 'GuideUsage'; Rows = $usage; Widths = @(8, 28, 130) },
        @{ Name = 'フィルタ式'; Table = 'GuideFilter'; Rows = $f; Widths = @(18, 40, 55, 55, 55) },
        @{ Name = '調査の観点'; Table = 'GuideView'; Rows = $v; Widths = @(24, 48, 100) },
        @{ Name = '出力シートの見方'; Table = 'GuideOutput'; Rows = $o; Widths = @(16, 36, 120) }
    )

    $OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force -WriteWorkbook {
        param($savePath)
        $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
        for ($i = 0; $i -lt $defs.Count; $i++) {
            $d = $defs[$i]
            $ws = Add-XlsxWorksheet -Workbook $wb -Name $d.Name
            $rng = Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $d.Rows -AsText -HeaderRows 1
            Set-XlsxStyle -Sheet $ws -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -WrapText $true -VAlign 'top'
            Add-XlsxTable -Sheet $ws -Name $d.Table -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -ColumnNames ([string[]]$d.Rows[0]) -Style 'TableStyleMedium1'
            for ($c = 0; $c -lt $d.Widths.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws -Col ($c + 1) -Width ([double]$d.Widths[$c]) }
            # 折り返し行数から初期の行高を見積もる (customHeight=0 のため Excel が開く際にも自動調整される)
            for ($r = 0; $r -lt $d.Rows.Count; $r++) {
                $maxLines = 1
                $rowVals = $d.Rows[$r]
                for ($c = 0; $c -lt $rowVals.Count; $c++) {
                    $cw = [math]::Max(4.0, [double]$d.Widths[$c] - 2.0)
                    $tw = Get-XRayTextWidth ([string]$rowVals[$c])
                    $lines = [int][math]::Ceiling([math]::Max(1.0, $tw / $cw))
                    if ($lines -gt $maxLines) { $maxLines = $lines }
                }
                if ($maxLines -gt 1) {
                    Set-XlsxRowHeight -Sheet $ws -Row ($r + 1) -Height ([math]::Round($maxLines * 14.4, 1)) -CustomHeight $false
                }
            }
            Set-XlsxView -Sheet $ws -SplitRow 1
        }
        $wb.ActiveSheetIndex = 0
        Save-XlsxWorkbook -Workbook $wb -Path $savePath
    }
    Write-Host ("作成しました: {0}" -f $OutputPath) -ForegroundColor Green
    $script:XRayLastExitCode = 0; return
}

# ================================================================ CLI エントリポイント ディスパッチ
if ($MyInvocation.InvocationName -eq '.' -and [string]::IsNullOrEmpty($Action)) {
    return
}
if ([string]::IsNullOrEmpty($Action)) {
    throw '実行する操作を指定してください: SaveClipboard / Convert / FormatList / RestoreBase64 / EncodeBase64 / BuildGuide'
}

$script:XRayLastExitCode = 0
switch ($Action) {
    'WarmUp' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        [void](Join-Path 'a' 'b')
        [void](Get-Date)
        if ($null -ne $Ready -and -not $Ready.WaitOne(30000)) { return }
        . "$PSScriptRoot\XRayCore.ps1"
        Invoke-XRayWarmUp -Native $Native -Part $Part
        return
    }
    'ReplaceFile' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        Invoke-XRayReplaceFile -TempPath $TempPath -OutputPath $OutputPath -BackupPath $BackupPath
        return
    }
    'RestoreBase64' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        if ($null -ne $InputPath -and $InputPath.Count -gt 1) { throw '-InputPath には 1 つのファイルだけを指定してください。' }
        $singleIn = if ($null -ne $InputPath -and $InputPath.Count -eq 1) { $InputPath[0] } else { '' }
        Invoke-XRayRestoreBase64 -InputPath $singleIn -OutputPath $OutputPath -Force:$Force
        exit $script:XRayLastExitCode
    }
    'EncodeBase64' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        if ($null -ne $InputPath -and $InputPath.Count -gt 1) { throw '-InputPath には 1 つのファイルだけを指定してください。' }
        $singleIn = if ($null -ne $InputPath -and $InputPath.Count -eq 1) { $InputPath[0] } else { '' }
        Invoke-XRayEncodeBase64 -InputPath $singleIn -OutputPath $OutputPath -LineLength $LineLength -Force:$Force
        exit $script:XRayLastExitCode
    }
    'Convert' {
        Start-XRayNativeCompile
        Start-XRayWarmUp 'Map', 'Book'
        . "$PSScriptRoot\XRayCore.ps1"
        Open-XRayWarmUpGate
        $allPaths = [System.Collections.Generic.List[string]]::new()
        if ($PSBoundParameters.ContainsKey('Path') -and $null -ne $Path) { foreach ($item in $Path) { $allPaths.Add($item) } }
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { foreach ($item in $RemainingArgs) { $allPaths.Add($item) } }
        $hasExplicitPath = $PSBoundParameters.ContainsKey('Path') -or ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0)
        Invoke-XRayConvertExcel -InputDir $InputDir -InputDirExplicit:($PSBoundParameters.ContainsKey('InputDir')) `
            -Clipboard:$Clipboard -Path ($allPaths.ToArray()) -PathExplicit:$hasExplicitPath -OutputPath $OutputPath `
            -Buckets $Buckets -SlowBorrowMs $SlowBorrowMs -NoIndex:$NoIndex -Visible:$Visible -Force:$Force `
            -NoDetails:$NoDetails -NoTraceMap:$NoTraceMap -NoOpen:$NoOpen
        exit $script:XRayLastExitCode
    }
    'FormatList' {
        Start-XRayNativeCompile
        Start-XRayWarmUp 'List'
        . "$PSScriptRoot\XRayCore.ps1"
        Open-XRayWarmUpGate
        $allInputs = [System.Collections.Generic.List[string]]::new()
        if ($PSBoundParameters.ContainsKey('InputPath') -and $null -ne $InputPath) { foreach ($item in $InputPath) { $allInputs.Add($item) } }
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { foreach ($item in $RemainingArgs) { $allInputs.Add($item) } }
        Invoke-XRayFormatTraceList -InputPath ($allInputs.ToArray()) -OutputPath $OutputPath -Region $Region `
            -Clipboard:$Clipboard -Force:$Force -SortBy $SortBy -SortByExplicit:($PSBoundParameters.ContainsKey('SortBy')) `
            -NoOpen:$NoOpen
        exit $script:XRayLastExitCode
    }
    'SaveClipboard' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        . "$PSScriptRoot\XRayCore.ps1"
        Invoke-XRaySaveClipboard -OutputDir $OutputDir -TraceListDir $TraceListDir -Once:$Once -Manual:$Manual `
            -PollMs $PollMs -NoSound:$NoSound -ClipboardProvider $ClipboardProvider -MaxPolls $MaxPolls `
            -SequenceProvider $SequenceProvider
        exit $script:XRayLastExitCode
    }
    'BuildGuide' {
        if ($null -ne $RemainingArgs -and $RemainingArgs.Count -gt 0) { throw ("不明な引数です: {0}" -f ($RemainingArgs -join ' ')) }
        . "$PSScriptRoot\XRayCore.ps1"
        Invoke-XRayBuildGuide -OutputPath $OutputPath
        exit $script:XRayLastExitCode
    }
}
