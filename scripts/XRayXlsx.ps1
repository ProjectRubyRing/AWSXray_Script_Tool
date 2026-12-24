# XRayXlsx.ps1 - 外部依存なしの OpenXML (.xlsx) 直接生成エンジン (XRayCommon.ps1 から dot-source して使用)
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# 特徴:
#  - Excel COM (Excel.Application) を起動せず、.NET 標準の System.IO.Compression.ZipArchive で本物の .xlsx を生成する。
#  - Windows PowerShell 5.1 / PowerShell 7 のどちらでも同じ .xlsx を高速に生成でき、COM の 0x80080005・
#    他ブック編集中の RPC_E_CALL_REJECTED・ロケール依存書式・先頭アポストロフィ除去などの問題を根本解消する。
#  - シートデータの XML 書き出しには C# (Add-Type) の高速シリアライザを使用し、C# コンパイルが制限された
#    環境 (AppLocker 等) でも純 PowerShell (.NET BCL のみ) へ自動でフォールバックして同一の .xlsx を生成する。

Add-Type -AssemblyName System.IO.Compression

$script:XlsxXmlEscapeRx = [regex]::new('_x([0-9A-Fa-f]{4})_')
$script:XlsxSerializerReady = $null

$script:XlsxSerializerSource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace XRayTool {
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

    // シートに書く行の組み立てのうち、値の数だけ繰り返す処理 (PowerShell 版と同じ結果になる)
    public static class XRayRowBuilder {
        sealed class Frame {
            public string Prefix;
            public string[] Keys;      // 辞書のキー (昇順)。配列のときは null
            public object[] Items;     // 配列の要素
            public IDictionary Dict;
            public int Pos;
        }

        static string ToText(object v) {
            if (v == null) return "";
            var s = v as string;
            if (s != null) return s;
            if (v is bool) return (bool)v ? "true" : "false";
            var f = v as IFormattable;
            if (f != null) return f.ToString(null, CultureInfo.InvariantCulture);
            return v.ToString();
        }

        static string[] SortedKeys(IDictionary d, IComparer<string> cmp, HashSet<string> skip) {
            var list = new List<string>(d.Count);
            foreach (object k in d.Keys) {
                string s = ToText(k);
                if (skip == null || !skip.Contains(s)) list.Add(s);
            }
            string[] a = list.ToArray();
            if (a.Length > 1) Array.Sort(a, cmp);
            return a;
        }

        // 属性 (http / aws / sql / annotations / metadata など) を「キー.パス, 値」の行にする。
        // 配列は [i] で展開し、値だけの配列は「, 」でつなぐ (Get-NodeDetailRowsPs と同じ)
        public static object[] DetailRows(IDictionary doc, HashSet<string> skip, IComparer<string> cmp) {
            var rows = new List<object>();
            var frames = new Stack<Frame>();
            frames.Push(new Frame { Prefix = "", Keys = SortedKeys(doc, cmp, skip), Dict = doc });
            while (frames.Count > 0) {
                Frame f = frames.Peek();
                int n = f.Keys != null ? f.Keys.Length : f.Items.Length;
                if (f.Pos >= n) { frames.Pop(); continue; }
                int pos = f.Pos++;
                string p; object v;
                if (f.Keys != null) {
                    p = f.Prefix.Length > 0 ? f.Prefix + "." + f.Keys[pos] : f.Keys[pos];
                    v = f.Dict[f.Keys[pos]];
                } else {
                    p = f.Prefix + "[" + pos.ToString(CultureInfo.InvariantCulture) + "]";
                    v = f.Items[pos];
                }
                var dict = v as IDictionary;
                if (dict != null) {
                    if (dict.Count == 0) rows.Add(new object[] { p, "{}" });
                    else frames.Push(new Frame { Prefix = p, Keys = SortedKeys(dict, cmp, null), Dict = dict });
                    continue;
                }
                if (v is IEnumerable && !(v is string)) {
                    var items = new List<object>();
                    bool complex = false;
                    foreach (object x in (IEnumerable)v) {
                        items.Add(x);
                        if (x is IEnumerable && !(x is string)) complex = true;
                    }
                    if (items.Count == 0) { rows.Add(new object[] { p, "[]" }); continue; }
                    if (complex) { frames.Push(new Frame { Prefix = p, Items = items.ToArray() }); continue; }
                    var texts = new string[items.Count];
                    for (int j = 0; j < texts.Length; j++) texts[j] = ToText(items[j]);
                    rows.Add(new object[] { p, string.Join(", ", texts) });
                    continue;
                }
                rows.Add(new object[] { p, ToText(v) });
            }
            return rows.ToArray();
        }

        // Write-XlsxRows の値の振り分け (文字列と数値だけの行)。扱えない値 (数式のリンク・真偽値・制御文字を含む文字列など) が
        // 1 つでもあれば false を返し、呼び出し側が PowerShell の処理で最初からやり直す
        public static bool TryFillRows(object[] rows, int headerRows, byte[,] kinds, string[,] strs, double[,] nums, bool[] hasNum, bool[] hasStr, Regex ctrl) {
            for (int i = 0; i < rows.Length; i++) {
                var r = rows[i] as object[];
                if (r == null) return false;
                bool data = i >= headerRows;
                for (int j = 0; j < r.Length; j++) {
                    object v = r[j];
                    if (v == null) continue;
                    var s = v as string;
                    if (s != null) {
                        if (s.Length > 32000 || ctrl.IsMatch(s)) return false;
                        kinds[i, j] = 1; strs[i, j] = s;
                        if (data) hasStr[j] = true;
                        continue;
                    }
                    double d;
                    if (v is double) d = (double)v;
                    else if (v is int) d = (int)v;
                    else if (v is long) d = (long)v;
                    else if (v is decimal) d = (double)(decimal)v;
                    else if (v is float) d = (float)v;
                    else return false;
                    if (double.IsNaN(d) || double.IsInfinity(d)) continue;
                    kinds[i, j] = 2; nums[i, j] = d;
                    if (data) hasNum[j] = true;
                }
            }
            return true;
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
            var sig = new StringBuilder();
            var slots = new CellSlot[maxCol + 1];
            var hasSlot = new bool[maxCol + 1];

            writer.Write("<sheetData>");
            for (int r = 1; r <= maxRow; r++) {
                List<int> rStyles = stylesByRow[r];
                List<int> rBorders = bordersByRow[r];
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
                RowStyleCache cache;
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

                writer.Write("<row r=\"");
                writer.Write(r);
                writer.Write('"');
                if (hasHt) {
                    writer.Write(" ht=\"");
                    writer.Write(ht.ToString("R", CultureInfo.InvariantCulture));
                    writer.Write('"');
                    if (customHeightRows != null && customHeightRows.Contains(r)) {
                        writer.Write(" customHeight=\"1\"");
                    }
                }
                if (maxC == 0) {
                    writer.Write("/>");
                    continue;
                }
                writer.Write('>');

                for (int c = minC; c <= maxC; c++) {
                    if (!hasSlot[c] && !cache.Active[c]) continue;
                    byte kind = hasSlot[c] ? slots[c].Kind : (byte)0;

                    int[] xfs = kind == 3 ? cache.XfFormula : cache.Xf;
                    int xfId = xfs[c];
                    if (xfId < 0) {
                        xfId = ResolveXf(reg, r, c, kind == 3, rStyles, rBorders, styleOps, borderOps);
                        xfs[c] = xfId;
                    }

                    writer.Write("<c r=\"");
                    writer.Write(ColName(c));
                    writer.Write(r);
                    writer.Write('"');
                    if (xfId != 0) { writer.Write(" s=\""); writer.Write(xfId); writer.Write('"'); }

                    if (kind == 0) {
                        writer.Write("/>");
                    } else if (kind == 1) {
                        int ssId = reg.InternString(slots[c].Str);
                        writer.Write(" t=\"s\"><v>");
                        writer.Write(ssId);
                        writer.Write("</v></c>");
                    } else if (kind == 2) {
                        double d = slots[c].Num;
                        if (double.IsNaN(d) || double.IsInfinity(d)) {
                            writer.Write("/>");
                        } else {
                            if (d == 0.0) d = 0.0;
                            writer.Write("><v>");
                            writer.Write(d.ToString("R", CultureInfo.InvariantCulture));
                            writer.Write("</v></c>");
                        }
                    } else if (kind == 3) {
                        writer.Write(" t=\"str\"><f>");
                        writer.Write(XlsxStyleRegistry.EscapeXml(slots[c].Str, false));
                        writer.Write("</f><v>");
                        writer.Write(XlsxStyleRegistry.EscapeXml(slots[c].Display ?? "", false));
                        writer.Write("</v></c>");
                    }

                    hasSlot[c] = false;
                }
                writer.Write("</row>");
            }
            writer.Write("</sheetData>");
        }
    }
}
'@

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
    # 列 (1 始まり) の左端のピクセル位置 (見積もり)
    param($Sheet, [int]$Col)
    $acc = 0.0
    for ($c = 1; $c -lt $Col; $c++) { $acc += Get-XlsxColumnPixels $Sheet $c }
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

function Add-XlsxShape {
    # 図形 (楕円・四角・角丸四角・円弧の帯) を追加する。Sheet はシート、または Add-XlsxShapeGroup のグループ (位置はグループの左上から)。
    # FillColor / LineColor が $null なら塗り・線なし。FillAlpha: 塗りの不透明度 (0〜1)。
    # Adjust: 図形の調整値 (名前 → 値)。例: blockArc (円弧の帯) は adj1 = 開始角、adj2 = 終了角 (1/60000 度。3 時の方向が 0 で時計回り)、
    #   adj3 = 帯の太さ (図形の短辺に対する割合 × 100000)。
    # Paragraphs: 1 要素 = 1 行。@{ Text; Size (pt); Bold; Color }、または 1 行に色や太さの違う文字を並べる @{ Runs = @(@{ Text; Size; Bold; Color }, ...) }
    param($Sheet, [double]$X, [double]$Y, [double]$Width, [double]$Height, [string]$Geometry = 'rect',
        $FillColor = $null, [double]$FillAlpha = 1.0, $LineColor = $null, [double]$LineWidth = 1.0, [switch]$LineDash,
        $Adjust = $null,
        $Paragraphs = @(), [string]$HAlign = 'ctr', [string]$VAnchor = 'ctr', [string]$FontName = '',
        [string]$Name = 'Shape', [string]$Description = '')
    $adj = $null
    if ($null -ne $Adjust) {
        # 保存する XML の順序を決定的にする (Hashtable の列挙順に依存しない)
        $keys = [string[]]@($Adjust.Keys)
        [Array]::Sort($keys, [StringComparer]::Ordinal)
        $adj = [System.Collections.Generic.List[object]]::new()
        foreach ($k in $keys) { $adj.Add(@($k, [long]$Adjust[$k])) }
    }
    $Sheet.Shapes.Add([pscustomobject]@{
        Kind = 'Shape'; X = $X; Y = $Y; Width = $Width; Height = $Height; Geometry = $Geometry
        FillColor = $FillColor; FillAlpha = $FillAlpha; LineColor = $LineColor; LineWidth = $LineWidth; LineDash = [bool]$LineDash
        Adjust = $adj
        Paragraphs = @($Paragraphs); HAlign = $HAlign; VAnchor = $VAnchor; FontName = $FontName
        Name = $Name; Description = $Description
    })
}

function Add-XlsxConnector {
    # 直線の矢印 (X1,Y1 → X2,Y2。終点に矢じり) を追加する
    param($Sheet, [double]$X1, [double]$Y1, [double]$X2, [double]$Y2, $LineColor = 0, [double]$LineWidth = 1.0,
        [switch]$NoArrow, [string]$Name = 'Connector', [string]$Description = '')
    $Sheet.Shapes.Add([pscustomobject]@{
        Kind = 'Connector'; X1 = $X1; Y1 = $Y1; X2 = $X2; Y2 = $Y2; LineColor = $LineColor; LineWidth = $LineWidth
        Arrow = (-not $NoArrow); Name = $Name; Description = $Description
    })
}

function Add-XlsxPath {
    # 開いた線 (直線と 3 次ベジェ曲線の連なり) を追加する。終点に矢じりを付ける (-NoArrow で付けない)。
    # Commands: @('M', x, y) / @('L', x, y) / @('C', x1, y1, x2, y2, x, y) の並び (ピクセル。先頭は M)。List[object] などの入れ物に入れて渡す。
    param($Sheet, $Commands, $LineColor = 0, [double]$LineWidth = 1.0, [switch]$NoArrow, [switch]$LineDash,
        [string]$Name = 'Path', [string]$Description = '')
    $cmds = [System.Collections.Generic.List[object]]::new()
    foreach ($c in $Commands) {
        $op = [string]$c[0]
        $n = switch ($op) { 'M' { 2 } 'L' { 2 } 'C' { 6 } default { -1 } }
        if ($n -lt 0 -or $c.Count -ne $n + 1) { throw ('線の指定が正しくありません: {0}' -f ($c -join ' ')) }
        if ($cmds.Count -eq 0 -and $op -ne 'M') { throw '線の指定は M (始点) から始めてください。' }
        $pts = [double[]]::new($n)
        for ($i = 0; $i -lt $n; $i++) { $pts[$i] = [double]$c[$i + 1] }
        $cmds.Add([pscustomobject]@{ Op = $op; Pts = $pts })
    }
    if ($cmds.Count -lt 2) { throw '線には始点と 1 つ以上の線分が必要です。' }
    $Sheet.Shapes.Add([pscustomobject]@{
        Kind = 'Path'; Commands = $cmds.ToArray(); LineColor = $LineColor; LineWidth = $LineWidth
        Arrow = (-not $NoArrow); LineDash = [bool]$LineDash; Name = $Name; Description = $Description
    })
}

function Get-XlsxShapeBounds {
    # 図形の外接矩形 @(左, 上, 右, 下) (入れ物の左上からのピクセル)。線は制御点も含める (曲線は制御点の凸包の内側にある)
    param($Shape)
    switch ($Shape.Kind) {
        'Connector' {
            return @([math]::Min($Shape.X1, $Shape.X2), [math]::Min($Shape.Y1, $Shape.Y2), [math]::Max($Shape.X1, $Shape.X2), [math]::Max($Shape.Y1, $Shape.Y2))
        }
        'Path' {
            $l = [double]::MaxValue; $t = [double]::MaxValue; $r = [double]::MinValue; $b = [double]::MinValue
            foreach ($c in $Shape.Commands) {
                for ($i = 0; $i -lt $c.Pts.Count; $i += 2) {
                    $x = $c.Pts[$i]; $y = $c.Pts[$i + 1]
                    if ($x -lt $l) { $l = $x }; if ($x -gt $r) { $r = $x }
                    if ($y -lt $t) { $t = $y }; if ($y -gt $b) { $b = $y }
                }
            }
            # 水平・垂直の線でも大きさが 0 にならないよう、線の太さの分だけ広げる
            $pad = [math]::Max(2.0, [double]$Shape.LineWidth * 96.0 / 72.0)
            return @(($l - $pad), ($t - $pad), ($r + $pad), ($b + $pad))
        }
        default { return @($Shape.X, $Shape.Y, ($Shape.X + $Shape.Width), ($Shape.Y + $Shape.Height)) }
    }
}

function Get-XlsxLineXml {
    param($Color, [double]$Width, [bool]$Dash, [bool]$Arrow, [bool]$Round)
    if ($null -eq $Color) { return '<a:ln><a:noFill/></a:ln>' }
    $w = [long][math]::Round($Width * 12700)
    $x = '<a:ln w="' + $w + '"'
    if ($Round) { $x += ' cap="rnd"' }
    $x += '><a:solidFill><a:srgbClr val="' + (ConvertTo-XlsxRgbHex $Color) + '"/></a:solidFill>'
    if ($Dash) { $x += '<a:prstDash val="dash"/>' }
    if ($Round) { $x += '<a:round/>' }
    if ($Arrow) { $x += '<a:tailEnd type="triangle" w="med" len="med"/>' }
    return $x + '</a:ln>'
}

function Get-XlsxFillXml {
    param($Color, [double]$Alpha = 1.0)
    if ($null -eq $Color) { return '<a:noFill/>' }
    $x = '<a:solidFill><a:srgbClr val="' + (ConvertTo-XlsxRgbHex $Color) + '"'
    if ($Alpha -lt 1.0) {
        $a = [int][math]::Round([math]::Max(0.0, $Alpha) * 100000)
        return $x + '><a:alpha val="' + $a + '"/></a:srgbClr></a:solidFill>'
    }
    return $x + '/></a:solidFill>'
}

function Add-XlsxAnchorFromXml {
    param([Text.StringBuilder]$Sb, [string]$Tag, $A)
    [void]$Sb.Append('<xdr:').Append($Tag).Append('><xdr:col>').Append($A[0]).Append('</xdr:col><xdr:colOff>').Append($A[1])
    [void]$Sb.Append('</xdr:colOff><xdr:row>').Append($A[2]).Append('</xdr:row><xdr:rowOff>').Append($A[3]).Append('</xdr:rowOff></xdr:').Append($Tag).Append('>')
}

function Add-XlsxShapeXml {
    # 図形 1 つ (xdr:sp / xdr:cxnSp) の XML を Sb に追加する。
    # BaseX / BaseY: 図形の座標の原点 (シートまたはグループの左上) のシート上のピクセル位置 (a:xfrm の値にだけ使う)
    param([Text.StringBuilder]$Sb, $Shape, [double]$BaseX, [double]$BaseY, [int]$Id)
    $emu = $script:XlsxEmuPerPx
    $name = ConvertTo-XlsxXmlText ([string]$Shape.Name) -Attribute
    $descr = ConvertTo-XlsxXmlText ([string]$Shape.Description) -Attribute
    if ($Shape.Kind -eq 'Connector') {
        $minX = [math]::Min($Shape.X1, $Shape.X2); $minY = [math]::Min($Shape.Y1, $Shape.Y2)
        $maxX = [math]::Max($Shape.X1, $Shape.X2); $maxY = [math]::Max($Shape.Y1, $Shape.Y2)
        [void]$Sb.Append('<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="').Append($Id).Append('" name="').Append($name).Append('" descr="').Append($descr).Append('"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>')
        [void]$Sb.Append('<xdr:spPr><a:xfrm')
        if ($Shape.X2 -lt $Shape.X1) { [void]$Sb.Append(' flipH="1"') }
        if ($Shape.Y2 -lt $Shape.Y1) { [void]$Sb.Append(' flipV="1"') }
        [void]$Sb.Append('><a:off x="').Append([long][math]::Round(($BaseX + $minX) * $emu)).Append('" y="').Append([long][math]::Round(($BaseY + $minY) * $emu))
        [void]$Sb.Append('"/><a:ext cx="').Append([long][math]::Round(($maxX - $minX) * $emu)).Append('" cy="').Append([long][math]::Round(($maxY - $minY) * $emu)).Append('"/></a:xfrm>')
        [void]$Sb.Append('<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>')
        [void]$Sb.Append((Get-XlsxLineXml $Shape.LineColor $Shape.LineWidth $false $Shape.Arrow $false))
        [void]$Sb.Append('</xdr:spPr></xdr:cxnSp>')
        return
    }
    if ($Shape.Kind -eq 'Path') {
        $bd = Get-XlsxShapeBounds $Shape
        $cx = [long][math]::Round(($bd[2] - $bd[0]) * $emu); $cy = [long][math]::Round(($bd[3] - $bd[1]) * $emu)
        [void]$Sb.Append('<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="').Append($Id).Append('" name="').Append($name).Append('" descr="').Append($descr).Append('"/><xdr:cNvSpPr/></xdr:nvSpPr>')
        [void]$Sb.Append('<xdr:spPr><a:xfrm><a:off x="').Append([long][math]::Round(($BaseX + $bd[0]) * $emu)).Append('" y="').Append([long][math]::Round(($BaseY + $bd[1]) * $emu))
        [void]$Sb.Append('"/><a:ext cx="').Append($cx).Append('" cy="').Append($cy).Append('"/></a:xfrm>')
        # 線の座標は外接矩形の左上からの EMU (パスの座標系 = 図形の大きさ)
        [void]$Sb.Append('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="').Append($cx).Append('" h="').Append($cy).Append('" fill="none">')
        foreach ($c in $Shape.Commands) {
            $tag = switch ($c.Op) { 'M' { 'moveTo' } 'L' { 'lnTo' } default { 'cubicBezTo' } }
            [void]$Sb.Append('<a:').Append($tag).Append('>')
            for ($i = 0; $i -lt $c.Pts.Count; $i += 2) {
                [void]$Sb.Append('<a:pt x="').Append([long][math]::Round(($c.Pts[$i] - $bd[0]) * $emu)).Append('" y="').Append([long][math]::Round(($c.Pts[$i + 1] - $bd[1]) * $emu)).Append('"/>')
            }
            [void]$Sb.Append('</a:').Append($tag).Append('>')
        }
        [void]$Sb.Append('</a:path></a:pathLst></a:custGeom><a:noFill/>')
        [void]$Sb.Append((Get-XlsxLineXml $Shape.LineColor $Shape.LineWidth $Shape.LineDash $Shape.Arrow $true))
        [void]$Sb.Append('</xdr:spPr></xdr:sp>')
        return
    }
    $cx = [long][math]::Round($Shape.Width * $emu); $cy = [long][math]::Round($Shape.Height * $emu)
    [void]$Sb.Append('<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="').Append($Id).Append('" name="').Append($name).Append('" descr="').Append($descr).Append('"/><xdr:cNvSpPr/></xdr:nvSpPr>')
    [void]$Sb.Append('<xdr:spPr><a:xfrm><a:off x="').Append([long][math]::Round(($BaseX + $Shape.X) * $emu)).Append('" y="').Append([long][math]::Round(($BaseY + $Shape.Y) * $emu)).Append('"/><a:ext cx="').Append($cx).Append('" cy="').Append($cy).Append('"/></a:xfrm>')
    $geom = $Shape.Geometry; if ($geom -notin @('rect', 'ellipse', 'roundRect', 'blockArc')) { $geom = 'rect' }
    [void]$Sb.Append('<a:prstGeom prst="').Append($geom).Append('"><a:avLst>')
    if ($null -ne $Shape.Adjust) {
        foreach ($av in $Shape.Adjust) { [void]$Sb.Append('<a:gd name="').Append($av[0]).Append('" fmla="val ').Append($av[1]).Append('"/>') }
    }
    [void]$Sb.Append('</a:avLst></a:prstGeom>')
    $alpha = 1.0; if ($null -ne $Shape.FillAlpha) { $alpha = [double]$Shape.FillAlpha }
    [void]$Sb.Append((Get-XlsxFillXml $Shape.FillColor $alpha))
    [void]$Sb.Append((Get-XlsxLineXml $Shape.LineColor $Shape.LineWidth $Shape.LineDash $false $false))
    [void]$Sb.Append('</xdr:spPr>')
    $paras = @($Shape.Paragraphs)
    if ($paras.Count -gt 0) {
        $anchor = $Shape.VAnchor; if ($anchor -notin @('t', 'ctr', 'b')) { $anchor = 'ctr' }
        $algn = $Shape.HAlign; if ($algn -notin @('l', 'ctr', 'r')) { $algn = 'ctr' }
        [void]$Sb.Append('<xdr:txBody><a:bodyPr vertOverflow="overflow" horzOverflow="overflow" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="').Append($anchor).Append('" anchorCtr="0" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>')
        $font = ''
        if ($Shape.FontName) {
            $f = ConvertTo-XlsxXmlText $Shape.FontName -Attribute
            $font = '<a:latin typeface="' + $f + '"/><a:ea typeface="' + $f + '"/><a:cs typeface="' + $f + '"/>'
        }
        foreach ($p in $paras) {
            [void]$Sb.Append('<a:p><a:pPr algn="').Append($algn).Append('"/>')
            # 1 行の文字の並び。Runs が無ければ行そのものを 1 つの並びとみなす
            $runs = @($p)
            if ($null -ne $p.Runs) { $runs = @($p.Runs) }
            $size = 9.0
            foreach ($r in $runs) {
                $text = [string]$r.Text
                $rs = 9.0; if ($r.Size) { $rs = [double]$r.Size } elseif ($p.Size) { $rs = [double]$p.Size }
                $size = $rs
                if ($text.Length -eq 0) { continue }
                [void]$Sb.Append('<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="').Append([int][math]::Round($rs * 100)).Append('"')
                if ($r.Bold) { [void]$Sb.Append(' b="1"') }
                [void]$Sb.Append('>')
                if ($null -ne $r.Color) { [void]$Sb.Append('<a:solidFill><a:srgbClr val="').Append((ConvertTo-XlsxRgbHex $r.Color)).Append('"/></a:solidFill>') }
                [void]$Sb.Append($font).Append('</a:rPr><a:t>').Append((ConvertTo-XlsxXmlText $text)).Append('</a:t></a:r>')
            }
            [void]$Sb.Append('<a:endParaRPr lang="ja-JP" altLang="en-US" sz="').Append([int][math]::Round($size * 100)).Append('"/></a:p>')
        }
        [void]$Sb.Append('</xdr:txBody>')
    }
    [void]$Sb.Append('</xdr:sp>')
}

function Get-XlsxDrawingXml {
    # シートの図形を DrawingML (xl/drawings/drawingN.xml) にする
    param($Sheet)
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
            foreach ($child in $sh.Shapes) {
                $bd = Get-XlsxShapeBounds $child
                if ($bd[2] -gt $w) { $w = $bd[2] }
                if ($bd[3] -gt $h) { $h = $bd[3] }
            }
            $gx = (Get-XlsxColumnLeft $Sheet $sh.Col) + $sh.OffsetX
            $gy = (Get-XlsxRowTop $Sheet $sh.Row) + $sh.OffsetY
            $cx = [long][math]::Round($w * $emu); $cy = [long][math]::Round($h * $emu)
            $ox = [long][math]::Round($gx * $emu); $oy = [long][math]::Round($gy * $emu)
            [void]$sb.Append('<xdr:oneCellAnchor>')
            Add-XlsxAnchorFromXml $sb 'from' @(($sh.Col - 1), [long][math]::Round($sh.OffsetX * $emu), ($sh.Row - 1), [long][math]::Round($sh.OffsetY * $emu))
            [void]$sb.Append('<xdr:ext cx="').Append($cx).Append('" cy="').Append($cy).Append('"/>')
            [void]$sb.Append('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="').Append($id).Append('" name="').Append((ConvertTo-XlsxXmlText ([string]$sh.Name) -Attribute))
            [void]$sb.Append('" descr="').Append((ConvertTo-XlsxXmlText ([string]$sh.Description) -Attribute)).Append('"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>')
            [void]$sb.Append('<xdr:grpSpPr><a:xfrm><a:off x="').Append($ox).Append('" y="').Append($oy).Append('"/><a:ext cx="').Append($cx).Append('" cy="').Append($cy)
            [void]$sb.Append('"/><a:chOff x="').Append($ox).Append('" y="').Append($oy).Append('"/><a:chExt cx="').Append($cx).Append('" cy="').Append($cy).Append('"/></a:xfrm></xdr:grpSpPr>')
            $id++
            foreach ($child in $sh.Shapes) {
                Add-XlsxShapeXml -Sb $sb -Shape $child -BaseX $gx -BaseY $gy -Id $id
                $id++
            }
            [void]$sb.Append('</xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>')
            continue
        }
        if ($sh.Kind -eq 'Connector' -or $sh.Kind -eq 'Path') {
            $bd = Get-XlsxShapeBounds $sh
            [void]$sb.Append('<xdr:twoCellAnchor editAs="oneCell">')
            Add-XlsxAnchorFromXml $sb 'from' (ConvertTo-XlsxAnchor $Sheet $bd[0] $bd[1] $grid)
            Add-XlsxAnchorFromXml $sb 'to' (ConvertTo-XlsxAnchor $Sheet $bd[2] $bd[3] $grid)
            Add-XlsxShapeXml -Sb $sb -Shape $sh -BaseX 0 -BaseY 0 -Id $id
            [void]$sb.Append('<xdr:clientData/></xdr:twoCellAnchor>')
            $id++
            continue
        }
        $cx = [long][math]::Round($sh.Width * $emu); $cy = [long][math]::Round($sh.Height * $emu)
        [void]$sb.Append('<xdr:oneCellAnchor>')
        Add-XlsxAnchorFromXml $sb 'from' (ConvertTo-XlsxAnchor $Sheet $sh.X $sh.Y $grid)
        [void]$sb.Append('<xdr:ext cx="').Append($cx).Append('" cy="').Append($cy).Append('"/>')
        Add-XlsxShapeXml -Sb $sb -Shape $sh -BaseX 0 -BaseY 0 -Id $id
        [void]$sb.Append('<xdr:clientData/></xdr:oneCellAnchor>')
        $id++
    }
    [void]$sb.Append('</xdr:wsDr>')
    return $sb.ToString()
}

function Initialize-XlsxSerializer {
    param([switch]$ForcePowerShell)
    if ($ForcePowerShell) { return $false }
    if ($null -ne $script:XlsxSerializerReady) { return $script:XlsxSerializerReady }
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
    $r = $v -band 0xFF
    $g = ($v -shr 8) -band 0xFF
    $b = ($v -shr 16) -band 0xFF
    return ('{0:X2}{1:X2}{2:X2}' -f $r, $g, $b)
}

function ConvertTo-XlsxCleanText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $sb = $null
    $len = $Text.Length
    for ($i = 0; $i -lt $len; $i++) {
        $ch = $Text[$i]
        $valid = $false
        if ([char]::IsHighSurrogate($ch)) {
            if ($i + 1 -lt $len -and [char]::IsLowSurrogate($Text[$i + 1])) {
                if ($null -ne $sb) { [void]$sb.Append($ch).Append($Text[$i + 1]) }
                $i++
                continue
            }
        } elseif (-not [char]::IsLowSurrogate($ch)) {
            $code = [int]$ch
            $valid = ($code -eq 0x09 -or $code -eq 0x0A -or $code -eq 0x0D -or ($code -ge 0x20 -and $code -le 0xD7FF) -or ($code -ge 0xE000 -and $code -le 0xFFFD))
        }
        if (-not $valid) {
            if ($null -eq $sb) { $sb = [System.Text.StringBuilder]::new($len); [void]$sb.Append($Text, 0, $i) }
        } elseif ($null -ne $sb) {
            [void]$sb.Append($ch)
        }
    }
    if ($null -eq $sb) { return $Text }
    return $sb.ToString()
}

function ConvertTo-XlsxXmlText {
    param([string]$Text, [switch]$Attribute, [switch]$SharedString)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $s = ConvertTo-XlsxCleanText $Text
    if ($SharedString -and $s.IndexOf('_x', [StringComparison]::Ordinal) -ge 0) {
        $s = $script:XlsxXmlEscapeRx.Replace($s, '_x005F_x$1_')
    }
    $s = $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
    if ($Attribute) { $s = $s.Replace('"', '&quot;') }
    return $s
}

function New-XlsxWorkbook {
    param([string]$DefaultFontName = 'Meiryo UI', [double]$DefaultFontSize = 10)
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
    if ($Value.PSObject.TypeNames[0] -eq 'XRay.LinkFormula') {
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
    if ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() } else { $list = @($Rows) }
    $rowCount = $list.Count
    if ($rowCount -eq 0) { return $null }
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

    # 性能: 文字列と数値だけの表 (タイムライン・詳細属性など) は C# で振り分ける。使えないときは下の PowerShell の処理で行う
    $filled = $false
    if ($null -eq $FormulaColumns -and $rowCount -ge 20 -and (Initialize-XlsxSerializer)) {
        $filled = [XRayTool.XRayRowBuilder]::TryFillRows($list, $HeaderRows, $kinds, $strs, $nums, $hasNum, $hasStr, $ctrl)
        if (-not $filled) {
            # 途中まで書いた内容を捨てて最初からやり直す
            [Array]::Clear($kinds, 0, $kinds.Length); [Array]::Clear($strs, 0, $strs.Length); [Array]::Clear($nums, 0, $nums.Length)
            [Array]::Clear($hasNum, 0, $maxC); [Array]::Clear($hasStr, 0, $maxC)
        }
    }
    for ($i = 0; $i -lt $rowCount -and -not $filled; $i++) {
        $r = $list[$i]
        $isData = $i -ge $HeaderRows
        $n = $r.Count
        for ($j = 0; $j -lt $n; $j++) {
            $v = $r[$j]
            if ($null -eq $v) { continue }
            if ($isData -and $isFormula[$j] -and $v.PSObject.TypeNames[0] -eq 'XRay.LinkFormula') {
                $f = [string]$v.Formula
                if ($f.StartsWith('=')) { $f = $f.Substring(1) }
                $kinds[$i, $j] = [byte]3
                $strs[$i, $j] = $f
                $disps[$i, $j] = [string]$v.Text
                continue
            }
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [string]) {
                if ($v.Length -gt 32000 -or $ctrl.IsMatch($v)) { $v = ConvertTo-CellText $v }
                $kinds[$i, $j] = [byte]1
                $strs[$i, $j] = $v
                if ($isData -and -not $isFormula[$j]) { $hasStr[$j] = $true }
            } elseif (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal]) -or ($v -is [single])) {
                $d = [double]$v
                if (-not [double]::IsNaN($d) -and -not [double]::IsInfinity($d)) {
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
    if ($C2 -le 0) { $C2 = $C1 }
    if ($null -ne $Rows -and $Rows.Count -gt 0) {
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        $R1 = 0; $R2 = 0
    } else {
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    $boldInt = -1; if ($null -ne $Bold) { $boldInt = if ([bool]$Bold) { 1 } else { 0 } }
    $italInt = -1; if ($null -ne $Italic) { $italInt = if ([bool]$Italic) { 1 } else { 0 } }
    $undInt = -1; if ($null -ne $Underline) { $undInt = if ([bool]$Underline) { 1 } else { 0 } }
    $wrapInt = -1; if ($null -ne $WrapText) { $wrapInt = if ([bool]$WrapText) { 1 } else { 0 } }
    $Sheet.StyleOps.Add([pscustomobject]@{
        R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet
        FontName = $(if ($FontName) { $FontName } else { $null })
        FontSize = $FontSize
        Bold = $boldInt; Italic = $italInt; Underline = $undInt
        FontRgb = (ConvertTo-XlsxRgbHex $FontColor)
        FillRgb = (ConvertTo-XlsxRgbHex $FillColor)
        NumFmt = $(if ($NumFmt) { $NumFmt } else { $null })
        HAlign = $(if ($HAlign) { $HAlign } else { $null })
        VAlign = $(if ($VAlign) { $VAlign } else { $null })
        Wrap = $wrapInt; Indent = $Indent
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
    if ($C2 -le 0) { $C2 = $C1 }
    if ($null -ne $Rows -and $Rows.Count -gt 0) {
        $rowSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($rr in $Rows) {
            [void]$rowSet.Add($rr)
            if ($rr -gt $Sheet.MaxRow) { $Sheet.MaxRow = $rr }
        }
        $R1 = 0; $R2 = 0
    } else {
        if ($R2 -le 0) { $R2 = $R1 }
        if ($R2 -gt $Sheet.MaxRow) { $Sheet.MaxRow = $R2 }
    }
    if ($C2 -gt $Sheet.MaxCol) { $Sheet.MaxCol = $C2 }
    $Sheet.BorderOps.Add([pscustomobject]@{
        R1 = $R1; C1 = $C1; R2 = $R2; C2 = $C2; RowSet = $rowSet
        EdgeMask = $EdgeMask; Style = $Style; Rgb = (ConvertTo-XlsxRgbHex $Color)
    })
}

function Add-XlsxConditionalFormat {
    # Areas: @(r1, c1, r2, c2) の 1 範囲、またはその一覧。Rules: @{ Operator; Value; Fill; FontColor; Bold } の一覧
    param($Sheet, $Areas, $Rules)
    if ($null -eq $Areas -or $Areas.Count -eq 0 -or $null -eq $Rules -or $Rules.Count -eq 0) { return }
    $refs = [System.Collections.Generic.List[string]]::new()
    if ($Areas[0] -is [int] -or $Areas[0] -is [long]) {
        $refs.Add((Get-XRayAddress $Areas[0] $Areas[1] $Areas[2] $Areas[3]))
    } else {
        foreach ($a in $Areas) { $refs.Add((Get-XRayAddress $a[0] $a[1] $a[2] $a[3])) }
    }
    $ruleList = [System.Collections.Generic.List[object]]::new()
    foreach ($rule in $Rules) {
        $opName = switch ($rule.Operator) {
            3 { 'equal' }
            5 { 'greaterThan' }
            7 { 'greaterThanOrEqual' }
            default { [string]$rule.Operator }
        }
        $v = $rule.Value
        $formula = if ($v -is [string]) { '"' + $v.Replace('"', '""') + '"' } else { ConvertTo-ScalarText $v }
        $ruleList.Add([pscustomobject]@{
            Operator = $opName
            Formula  = $formula
            FillRgb  = (ConvertTo-XlsxRgbHex $rule.Fill)
            FontRgb  = (ConvertTo-XlsxRgbHex $rule.FontColor)
            Bold     = [bool]$rule.Bold
        })
    }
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
    param($Workbook, [Parameter(Mandatory)][string]$Path, [switch]$ForcePowerShell)
    if ($Workbook.Sheets.Count -eq 0) { throw 'シートが 1 つもないブックは保存できません。' }
    $useCs = Initialize-XlsxSerializer -ForcePowerShell:$ForcePowerShell
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $reg = if ($useCs) { [XRayTool.XlsxStyleRegistry]::new($Workbook.DefaultFontName, $Workbook.DefaultFontSize) }
           else { New-PsStyleRegistry $Workbook.DefaultFontName $Workbook.DefaultFontSize }

    $tableOverrides = [System.Collections.Generic.List[string]]::new()
    $nextTableId = 1
    $nextDrawingId = 1

    $fs = [IO.File]::Create($Path)
    try {
        $zip = [System.IO.Compression.ZipArchive]::new($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            # 1. 各シートとテーブルを先に書き出し、共有文字列・スタイル・dxf を確定させる
            for ($si = 0; $si -lt $Workbook.Sheets.Count; $si++) {
                $ws = $Workbook.Sheets[$si]
                $sheetNo = $si + 1
                $pendingEntries = [System.Collections.Generic.List[object]]::new()
                $sheetEntry = $zip.CreateEntry("xl/worksheets/sheet$sheetNo.xml", [System.IO.Compression.CompressionLevel]::Optimal)
                $sw = [IO.StreamWriter]::new($sheetEntry.Open(), [Text.UTF8Encoding]::new($false))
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

                    # drawing (図形) と tableParts。シートのリレーションは 1 つの .rels にまとめる
                    $relsSb = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
                    $relCount = 0
                    if ($ws.Shapes.Count -gt 0) {
                        $did = $nextDrawingId++
                        $relCount++
                        $drid = "rId$relCount"
                        $sw.Write('<drawing r:id="'); $sw.Write($drid); $sw.Write('"/>')
                        [void]$relsSb.Append('<Relationship Id="').Append($drid).Append('" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing').Append($did).Append('.xml"/>')
                        $pendingEntries.Add(@("xl/drawings/drawing$did.xml", (Get-XlsxDrawingXml -Sheet $ws)))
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
            $sw = [IO.StreamWriter]::new($ssEntry.Open(), [Text.UTF8Encoding]::new($false))
            try {
                $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
                $sw.Write('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="')
                $sw.Write($reg.SharedStringCount)
                $sw.Write('" uniqueCount="')
                $sw.Write($reg.SharedStrings.Count)
                $sw.Write('">')
                if ($useCs) {
                    foreach ($s in $reg.SharedStrings) {
                        $sw.Write('<si><t xml:space="preserve">')
                        $sw.Write([XRayTool.XlsxStyleRegistry]::EscapeSharedString($s))
                        $sw.Write('</t></si>')
                    }
                } else {
                    foreach ($s in $reg.SharedStrings) {
                        $sw.Write('<si><t xml:space="preserve">')
                        $sw.Write((ConvertTo-XlsxXmlText $s -SharedString))
                        $sw.Write('</t></si>')
                    }
                }
                $sw.Write('</sst>')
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
