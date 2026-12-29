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
$script:XRayWarmUpJobs = $null
$script:XRayInitialState = $null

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
            [void]$shell.AddCommand("$PSScriptRoot\XRayWarmUp.ps1").AddParameter('Ready', $gate).AddParameter('Native', $script:XRayNativeJob.Handle).AddParameter('Part', $part)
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
