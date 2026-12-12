// MockExcel.cs - Excel COM オブジェクトモデルの最小限の模擬 (テスト・プレビュー専用)
// 本番では使われない。Excel の無い環境 (Linux / CI) でシート生成コードをそのまま動かし、
// 書き込まれたセル値・書式を JSON に記録するために使う。C# 5 互換 (Windows PowerShell 5.1 でも Add-Type 可)。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace XRayMock
{
    public class BorderSide { public int Style = 0; public int Color = 0; public int Weight = 2; }

    public class CellData
    {
        public object Value;
        public bool IsFormula;
        public int Fill = -1;
        public bool Bold;
        public bool Italic;
        public double Size = 0;
        public int FontColor = -1;
        public string FontName;
        public string NumberFormat;
        public int HAlign;
        public int VAlign;
        public bool Wrap;
        public int Indent;
        public BorderSide[] Sides = new BorderSide[4]; // 0=left 1=top 2=right 3=bottom
    }

    public class Counter { public static long Calls = 0; }

    public class Application
    {
        public bool Visible; public bool DisplayAlerts = true; public bool ScreenUpdating = true;
        public int SheetsInNewWorkbook = 1;
        public Workbooks Workbooks;
        public Workbook LastWorkbook;
        public Application() { Workbooks = new Workbooks(this); }
        public Window ActiveWindow { get { return LastWorkbook == null ? null : LastWorkbook.Windows.Item(1); } }
        public void Quit() { }
        public static long CallCount { get { return Counter.Calls; } }
        public static void ResetCallCount() { Counter.Calls = 0; }
    }

    public class Workbooks
    {
        Application _app;
        public Workbooks(Application app) { _app = app; }
        public Workbook Add() { var wb = new Workbook(_app.SheetsInNewWorkbook); _app.LastWorkbook = wb; return wb; }
    }

    public class Style { public FontObj Font = new FontObj(null); }
    public class Styles { public Style Normal = new Style(); public Style Item(string name) { return Normal; } }

    public class Workbook
    {
        public Sheets Worksheets;
        public Windows Windows;
        public Styles Styles = new Styles();
        public string SavedPath;
        public Worksheet Active;
        public Workbook(int n)
        {
            Worksheets = new Sheets(this);
            for (int i = 0; i < Math.Max(1, n); i++) Worksheets.List.Add(new Worksheet(this, "Sheet" + (i + 1)));
            Active = Worksheets.List[0];
            Windows = new Windows(this);
        }
        public void SaveAs(string path, object fmt) { Counter.Calls++; SavedPath = path; System.IO.File.WriteAllText(path, ToJson(), new UTF8Encoding(false)); }
        public void Close(object save) { }

        public string ToJson()
        {
            var sb = new StringBuilder();
            sb.Append("{\"defaultFont\":").Append(Q(Styles.Normal.Font.Name)).Append(",\"defaultSize\":").Append(N(Styles.Normal.Font.Size));
            sb.Append(",\"comCalls\":").Append(Counter.Calls).Append(",\"sheets\":[");
            for (int i = 0; i < Worksheets.List.Count; i++) { if (i > 0) sb.Append(','); Worksheets.List[i].AppendJson(sb); }
            sb.Append("]}");
            return sb.ToString();
        }
        internal static string N(double d) { return d.ToString("R", CultureInfo.InvariantCulture); }
        internal static string Q(string s)
        {
            if (s == null) return "null";
            var sb = new StringBuilder("\"");
            foreach (char c in s)
            {
                if (c == '"') sb.Append("\\\""); else if (c == '\\') sb.Append("\\\\");
                else if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4")); else sb.Append(c);
            }
            return sb.Append('"').ToString();
        }
        internal static string V(object v)
        {
            if (v == null) return "null";
            if (v is bool) return ((bool)v) ? "true" : "false";
            if (v is double || v is float || v is int || v is long || v is decimal || v is short)
            {
                double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                if (double.IsNaN(d) || double.IsInfinity(d)) return "null";
                return N(d);
            }
            return Q(Convert.ToString(v, CultureInfo.InvariantCulture));
        }
    }

    public class Windows { Workbook _wb; Window _w; public Windows(Workbook wb) { _wb = wb; _w = new Window(wb); } public Window Item(int i) { return _w; } }

    public class Window
    {
        Workbook _wb;
        public Window(Workbook wb) { _wb = wb; }
        public bool DisplayGridlines { get { return _wb.Active.Gridlines; } set { Counter.Calls++; _wb.Active.Gridlines = value; } }
        public int SplitRow { get { return _wb.Active.SplitRow; } set { Counter.Calls++; _wb.Active.SplitRow = value; } }
        public int SplitColumn { get { return _wb.Active.SplitColumn; } set { Counter.Calls++; _wb.Active.SplitColumn = value; } }
        public bool FreezePanes { get { return _wb.Active.Freeze; } set { Counter.Calls++; _wb.Active.Freeze = value; } }
        public double Zoom { get { return _wb.Active.Zoom; } set { Counter.Calls++; _wb.Active.Zoom = value; } }
    }

    public class Sheets
    {
        Workbook _wb;
        public List<Worksheet> List = new List<Worksheet>();
        public Sheets(Workbook wb) { _wb = wb; }
        public int Count { get { return List.Count; } }
        public Worksheet Item(object idx)
        {
            if (idx is string) { foreach (var s in List) if (s.Name == (string)idx) return s; throw new ArgumentException("no sheet " + idx); }
            return List[Convert.ToInt32(idx) - 1];
        }
        public Worksheet Add(object before, object after)
        {
            Counter.Calls++;
            var ws = new Worksheet(_wb, "Sheet" + (List.Count + 1));
            var a = after as Worksheet;
            var b = before as Worksheet;
            if (a != null) List.Insert(List.IndexOf(a) + 1, ws);
            else if (b != null) List.Insert(List.IndexOf(b), ws);
            else List.Insert(List.IndexOf(_wb.Active), ws);
            _wb.Active = ws;
            return ws;
        }
    }

    public class TabObj { public int ColorValue = -1; public object Color { get { return ColorValue; } set { Counter.Calls++; ColorValue = Convert.ToInt32(value); } } }

    public class Hyperlink { public int Row, Col; public string Address, SubAddress, Tip, Text; }
    public class Hyperlinks
    {
        public List<Hyperlink> List = new List<Hyperlink>();
        public Hyperlink Add(object anchor, string address, string sub, string tip, string text)
        {
            Counter.Calls++;
            var r = (Range)anchor;
            var h = new Hyperlink { Row = r.R1, Col = r.C1, Address = address, SubAddress = sub, Tip = tip, Text = text };
            List.Add(h);
            if (text != null) r.Sheet.Cell(r.R1, r.C1).Value = text;
            return h;
        }
    }

    public class CondFormat
    {
        public int R1, C1, R2, C2, Type, Op; public string Formula;
        public InteriorCF Interior = new InteriorCF(); public FontCF Font = new FontCF();
        public bool StopIfTrue;
    }
    public class InteriorCF { public int ColorValue = -1; public object Color { get { return ColorValue; } set { Counter.Calls++; ColorValue = Convert.ToInt32(value); } } }
    public class FontCF
    {
        public int ColorValue = -1; public bool? BoldValue;
        public object Color { get { return ColorValue; } set { Counter.Calls++; ColorValue = Convert.ToInt32(value); } }
        public bool Bold { get { return BoldValue ?? false; } set { Counter.Calls++; BoldValue = value; } }
    }
    public class FormatConditions
    {
        Range _r;
        public FormatConditions(Range r) { _r = r; }
        public CondFormat Add(int type, int op, string f1)
        {
            Counter.Calls++;
            // 複数範囲に付けた 1 つのルールは、範囲ごとの記録にする (同じ色の設定を共有する)
            CondFormat first = null;
            foreach (var a in _r.AreaList())
            {
                var cf = new CondFormat { R1 = a[0], C1 = a[1], R2 = a[2], C2 = a[3], Type = type, Op = op, Formula = f1 };
                if (first == null) first = cf; else { cf.Interior = first.Interior; cf.Font = first.Font; }
                _r.Sheet.CFs.Add(cf);
            }
            return first;
        }
        public void Delete() { Counter.Calls++; }
    }

    public class ListObject { public string Name; public string TableStyle; public int R1, C1, R2, C2; public bool ShowTableStyleRowStripes = true; }
    public class ListObjects
    {
        Worksheet _ws; public ListObjects(Worksheet ws) { _ws = ws; }
        public ListObject Add(object srcType, object source, object linkSource, object hasHeaders)
        {
            Counter.Calls++;
            var r = (Range)source;
            var lo = new ListObject { R1 = r.R1, C1 = r.C1, R2 = r.R2, C2 = r.C2 };
            _ws.Tables.Add(lo);
            return lo;
        }
    }

    public class Worksheet
    {
        public Workbook Book;
        string _name;
        public string Name { get { return _name; } set { Counter.Calls++; if (value.Length > 31) throw new ArgumentException("sheet name > 31"); _name = value; } }
        public Dictionary<long, CellData> Data = new Dictionary<long, CellData>();
        public Dictionary<int, double> ColWidths = new Dictionary<int, double>();
        public Dictionary<int, double> RowHeights = new Dictionary<int, double>();
        public List<int[]> Merges = new List<int[]>();
        public List<CondFormat> CFs = new List<CondFormat>();
        public List<ListObject> Tables = new List<ListObject>();
        public List<int[]> AutoFilters = new List<int[]>();
        public Hyperlinks Hyperlinks = new Hyperlinks();
        public ListObjects ListObjects;
        public TabObj Tab = new TabObj();
        public bool Gridlines = true; public int SplitRow; public int SplitColumn; public bool Freeze; public double Zoom = 100;
        public CellsObj Cells;
        public ColumnsObj Columns;
        public RowsObj Rows;
        public Worksheet(Workbook wb, string name)
        {
            Book = wb; _name = name; Cells = new CellsObj(this); Columns = new ColumnsObj(this); Rows = new RowsObj(this); ListObjects = new ListObjects(this);
        }
        public CellData Cell(int r, int c)
        {
            long k = ((long)r * 1048576L) + (long)c;
            CellData d;
            if (!Data.TryGetValue(k, out d)) { d = new CellData(); Data[k] = d; }
            return d;
        }
        public Range Range(object a, object b)
        {
            Counter.Calls++;
            var x = (Range)a; var y = (Range)b;
            return new Range(this, Math.Min(x.R1, y.R1), Math.Min(x.C1, y.C1), Math.Max(x.R2, y.R2), Math.Max(x.C2, y.C2));
        }
        // Range("B4") / Range("B4:H20") / Range("C6:C9,C20:C30") (複数範囲)。Excel と同じく番地の文字列は 255 文字まで。
        public Range Range(object a)
        {
            Counter.Calls++;
            var s = a as string;
            if (s == null) { var x = (Range)a; return new Range(this, x.R1, x.C1, x.R2, x.C2); }
            if (s.Length == 0 || s.Length > 255) throw new ArgumentException("address length " + s.Length);
            var areas = new List<int[]>();
            foreach (var part in s.Split(','))
            {
                var ends = part.Trim().Replace("$", "").Split(':');
                if (ends.Length > 2) throw new ArgumentException("bad address " + part);
                int r1, c1, r2, c2;
                ParseCell(ends[0], out r1, out c1);
                if (ends.Length == 2) ParseCell(ends[1], out r2, out c2); else { r2 = r1; c2 = c1; }
                areas.Add(new int[] { Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2) });
            }
            var f = areas[0];
            var rng = new Range(this, f[0], f[1], f[2], f[3]);
            if (areas.Count > 1) rng.Areas = areas;
            return rng;
        }
        static void ParseCell(string a, out int row, out int col)
        {
            int i = 0; col = 0;
            while (i < a.Length && a[i] >= 'A' && a[i] <= 'Z') { col = col * 26 + (a[i] - 'A' + 1); i++; }
            if (i == 0 || i == a.Length) throw new ArgumentException("bad address " + a);
            row = int.Parse(a.Substring(i), NumberStyles.None, CultureInfo.InvariantCulture);
            if (row < 1 || row > 1048576 || col < 1 || col > 16384) throw new ArgumentException("bad cell " + a);
        }
        public void Activate() { Counter.Calls++; Book.Active = this; }

        internal void AppendJson(StringBuilder sb)
        {
            sb.Append("{\"name\":").Append(Workbook.Q(_name));
            sb.Append(",\"gridlines\":").Append(Gridlines ? "true" : "false");
            sb.Append(",\"freeze\":").Append(Freeze ? "true" : "false").Append(",\"splitRow\":").Append(SplitRow).Append(",\"splitCol\":").Append(SplitColumn);
            sb.Append(",\"zoom\":").Append(Workbook.N(Zoom));
            sb.Append(",\"tab\":").Append(Tab.ColorValue);
            sb.Append(",\"colWidths\":{"); bool f = true;
            foreach (var kv in ColWidths) { if (!f) sb.Append(','); f = false; sb.Append('"').Append(kv.Key).Append("\":").Append(Workbook.N(kv.Value)); }
            sb.Append("},\"rowHeights\":{"); f = true;
            foreach (var kv in RowHeights) { if (!f) sb.Append(','); f = false; sb.Append('"').Append(kv.Key).Append("\":").Append(Workbook.N(kv.Value)); }
            sb.Append("},\"merges\":["); f = true;
            foreach (var m in Merges) { if (!f) sb.Append(','); f = false; sb.Append('[').Append(m[0]).Append(',').Append(m[1]).Append(',').Append(m[2]).Append(',').Append(m[3]).Append(']'); }
            sb.Append("],\"autofilters\":["); f = true;
            foreach (var m in AutoFilters) { if (!f) sb.Append(','); f = false; sb.Append('[').Append(m[0]).Append(',').Append(m[1]).Append(',').Append(m[2]).Append(',').Append(m[3]).Append(']'); }
            sb.Append("],\"tables\":["); f = true;
            foreach (var t in Tables) { if (!f) sb.Append(','); f = false; sb.Append("{\"name\":").Append(Workbook.Q(t.Name)).Append(",\"style\":").Append(Workbook.Q(t.TableStyle)).Append(",\"stripes\":").Append(t.ShowTableStyleRowStripes ? "true" : "false").Append(",\"ref\":[").Append(t.R1).Append(',').Append(t.C1).Append(',').Append(t.R2).Append(',').Append(t.C2).Append("]}"); }
            sb.Append("],\"links\":["); f = true;
            foreach (var h in Hyperlinks.List) { if (!f) sb.Append(','); f = false; sb.Append("{\"r\":").Append(h.Row).Append(",\"c\":").Append(h.Col).Append(",\"address\":").Append(Workbook.Q(h.Address)).Append(",\"sub\":").Append(Workbook.Q(h.SubAddress)).Append(",\"tip\":").Append(Workbook.Q(h.Tip)).Append('}'); }
            sb.Append("],\"cfs\":["); f = true;
            foreach (var c in CFs) { if (!f) sb.Append(','); f = false; sb.Append("{\"ref\":[").Append(c.R1).Append(',').Append(c.C1).Append(',').Append(c.R2).Append(',').Append(c.C2).Append("],\"type\":").Append(c.Type).Append(",\"op\":").Append(c.Op).Append(",\"formula\":").Append(Workbook.Q(c.Formula)).Append(",\"fill\":").Append(c.Interior.ColorValue).Append(",\"font\":").Append(c.Font.ColorValue).Append(",\"bold\":").Append(c.Font.BoldValue.HasValue ? (c.Font.BoldValue.Value ? "true" : "false") : "null").Append('}'); }
            sb.Append("],\"cells\":["); f = true;
            foreach (var kv in Data)
            {
                var d = kv.Value; int r = (int)(kv.Key >> 20); int c = (int)(kv.Key & 0xFFFFF);
                if (!f) sb.Append(','); f = false;
                sb.Append("{\"r\":").Append(r).Append(",\"c\":").Append(c).Append(",\"v\":").Append(Workbook.V(d.Value));
                if (d.IsFormula) sb.Append(",\"isFormula\":true");
                if (d.Fill >= 0) sb.Append(",\"fill\":").Append(d.Fill);
                if (d.Bold) sb.Append(",\"b\":true");
                if (d.Italic) sb.Append(",\"i\":true");
                if (d.Size > 0) sb.Append(",\"sz\":").Append(Workbook.N(d.Size));
                if (d.FontColor >= 0) sb.Append(",\"fc\":").Append(d.FontColor);
                if (d.FontName != null) sb.Append(",\"fn\":").Append(Workbook.Q(d.FontName));
                if (d.NumberFormat != null) sb.Append(",\"nf\":").Append(Workbook.Q(d.NumberFormat));
                if (d.HAlign != 0) sb.Append(",\"ha\":").Append(d.HAlign);
                if (d.VAlign != 0) sb.Append(",\"va\":").Append(d.VAlign);
                if (d.Wrap) sb.Append(",\"wrap\":true");
                if (d.Indent > 0) sb.Append(",\"ind\":").Append(d.Indent);
                bool any = false; foreach (var s in d.Sides) if (s != null && s.Style != 0) any = true;
                if (any)
                {
                    sb.Append(",\"bd\":[");
                    for (int i = 0; i < 4; i++)
                    {
                        if (i > 0) sb.Append(',');
                        var s = d.Sides[i];
                        if (s == null || s.Style == 0) sb.Append("null"); else sb.Append('[').Append(s.Style).Append(',').Append(s.Color).Append(',').Append(s.Weight).Append(']');
                    }
                    sb.Append(']');
                }
                sb.Append('}');
            }
            sb.Append("]}");
        }
    }

    public class CellsObj { Worksheet _ws; public CellsObj(Worksheet ws) { _ws = ws; } public Range Item(int r, int c) { Counter.Calls++; if (r < 1 || c < 1) throw new ArgumentException("bad cell " + r + "," + c); return new Range(_ws, r, c, r, c); } }
    public class ColumnsObj { Worksheet _ws; public ColumnsObj(Worksheet ws) { _ws = ws; } public Range Item(int c) { Counter.Calls++; return new Range(_ws, 1, c, 1048576, c) { IsColumn = true }; } }
    public class RowsObj { Worksheet _ws; public RowsObj(Worksheet ws) { _ws = ws; } public Range Item(int r) { Counter.Calls++; return new Range(_ws, r, 1, r, 16384) { IsRow = true }; } public object AutoFit() { Counter.Calls++; return true; } }

    public class Range
    {
        public Worksheet Sheet; public int R1, C1, R2, C2; public bool IsColumn, IsRow;
        // 複数範囲 (Range("A1:B2,D4:E5")) のときの各範囲 {r1, c1, r2, c2}。null なら R1..R2 x C1..C2 の 1 範囲
        public List<int[]> Areas;
        public Range(Worksheet ws, int r1, int c1, int r2, int c2) { Sheet = ws; R1 = r1; C1 = c1; R2 = r2; C2 = c2; }
        public int Row { get { return R1; } }
        public int Column { get { return C1; } }
        internal List<int[]> AreaList() { return Areas ?? new List<int[]> { new int[] { R1, C1, R2, C2 } }; }
        internal IEnumerable<CellData> Each()
        {
            if (IsColumn || IsRow) throw new InvalidOperationException("whole row/column formatting is not supported by the mock");
            foreach (var a in AreaList()) for (int r = a[0]; r <= a[2]; r++) for (int c = a[1]; c <= a[3]; c++) yield return Sheet.Cell(r, c);
        }
        // Excel は文字列の先頭の ' を「文字列として扱う印」として取り除き、値には残さない (文字列書式のセルでも同じ)
        static void Enter(CellData cell, object v)
        {
            var s = v as string;
            cell.IsFormula = s != null && s.Length > 0 && s[0] == '=' && cell.NumberFormat != "@";
            cell.Value = s != null && s.Length > 0 && s[0] == '\'' ? s.Substring(1) : v;
        }
        public object Value2
        {
            get { return Sheet.Cell(R1, C1).Value; }
            set
            {
                Counter.Calls++;
                var arr = value as object[,];
                if (arr != null)
                {
                    int rows = arr.GetLength(0), cols = arr.GetLength(1);
                    if (rows != R2 - R1 + 1 || cols != C2 - C1 + 1) throw new ArgumentException("array size mismatch");
                    for (int i = 0; i < rows; i++) for (int j = 0; j < cols; j++) Enter(Sheet.Cell(R1 + i, C1 + j), arr[i, j]);
                }
                else foreach (var d in Each()) Enter(d, value);
            }
        }
        public object Value { get { return Value2; } set { Value2 = value; } }
        public string NumberFormat { get { return Sheet.Cell(R1, C1).NumberFormat; } set { Counter.Calls++; foreach (var d in Each()) d.NumberFormat = value; } }
        public int HorizontalAlignment { get { return Sheet.Cell(R1, C1).HAlign; } set { Counter.Calls++; foreach (var d in Each()) d.HAlign = value; } }
        public int VerticalAlignment { get { return Sheet.Cell(R1, C1).VAlign; } set { Counter.Calls++; foreach (var d in Each()) d.VAlign = value; } }
        public bool WrapText { get { return Sheet.Cell(R1, C1).Wrap; } set { Counter.Calls++; foreach (var d in Each()) d.Wrap = value; } }
        public int IndentLevel { get { return Sheet.Cell(R1, C1).Indent; } set { Counter.Calls++; foreach (var d in Each()) d.Indent = value; } }
        public double ColumnWidth
        {
            get { double w; return Sheet.ColWidths.TryGetValue(C1, out w) ? w : 8.43; }
            set { Counter.Calls++; for (int c = C1; c <= C2; c++) Sheet.ColWidths[c] = value; }
        }
        public double RowHeight
        {
            get { double h; return Sheet.RowHeights.TryGetValue(R1, out h) ? h : 15; }
            set { Counter.Calls++; for (int r = R1; r <= R2; r++) Sheet.RowHeights[r] = value; }
        }
        public InteriorObj Interior { get { return new InteriorObj(this); } }
        public FontObj Font { get { return new FontObj(this); } }
        public BordersObj Borders { get { return new BordersObj(this); } }
        public FormatConditions FormatConditions { get { return new FormatConditions(this); } }
        public object Merge() { Counter.Calls++; Sheet.Merges.Add(new int[] { R1, C1, R2, C2 }); return true; }
        public object AutoFilter() { Counter.Calls++; Sheet.AutoFilters.Add(new int[] { R1, C1, R2, C2 }); return true; }
        public object Select() { return true; }
    }

    public class InteriorObj
    {
        Range _r; public InteriorObj(Range r) { _r = r; }
        public object Color { get { return _r.Sheet.Cell(_r.R1, _r.C1).Fill; } set { Counter.Calls++; int v = Convert.ToInt32(value); foreach (var d in _r.Each()) d.Fill = v; } }
        public int Pattern { get { return 1; } set { Counter.Calls++; if (value == -4142) foreach (var d in _r.Each()) d.Fill = -1; } }
    }

    public class FontObj
    {
        Range _r; public FontObj(Range r) { _r = r; }
        string _name; double _size;
        CellData First { get { return _r == null ? null : _r.Sheet.Cell(_r.R1, _r.C1); } }
        public bool Bold { get { return First != null && First.Bold; } set { Counter.Calls++; if (_r != null) foreach (var d in _r.Each()) d.Bold = value; } }
        public bool Italic { get { return First != null && First.Italic; } set { Counter.Calls++; if (_r != null) foreach (var d in _r.Each()) d.Italic = value; } }
        public double Size { get { return _r == null ? _size : First.Size; } set { Counter.Calls++; if (_r == null) _size = value; else foreach (var d in _r.Each()) d.Size = value; } }
        public string Name { get { return _r == null ? _name : First.FontName; } set { Counter.Calls++; if (_r == null) _name = value; else foreach (var d in _r.Each()) d.FontName = value; } }
        public object Color { get { return First == null ? 0 : First.FontColor; } set { Counter.Calls++; int v = Convert.ToInt32(value); if (_r != null) foreach (var d in _r.Each()) d.FontColor = v; } }
    }

    public class BordersObj
    {
        Range _r; public BordersObj(Range r) { _r = r; }
        // Range.Borders.<prop> は外枠 + 内側すべて
        void All(Action<BorderSide> f) { foreach (var d in _r.Each()) for (int i = 0; i < 4; i++) { if (d.Sides[i] == null) d.Sides[i] = new BorderSide { Style = 1 }; f(d.Sides[i]); } }
        public int LineStyle { get { return 1; } set { Counter.Calls++; All(s => s.Style = value); if (value == -4142) All(s => s.Style = 0); } }
        public object Color { get { return 0; } set { Counter.Calls++; int v = Convert.ToInt32(value); All(s => s.Color = v); } }
        public int Weight { get { return 2; } set { Counter.Calls++; All(s => s.Weight = value); } }
        public Border Item(int idx) { return new Border(_r, idx); }
    }

    public class Border
    {
        Range _r; int _idx;
        public Border(Range r, int idx) { _r = r; _idx = idx; }
        // 7=xlEdgeLeft 8=xlEdgeTop 9=xlEdgeBottom 10=xlEdgeRight 11=xlInsideVertical 12=xlInsideHorizontal
        void Apply(Action<BorderSide> f)
        {
            // 複数範囲では範囲ごとの外枠・内側に引く (Excel と同じ)
            foreach (var a in _r.AreaList())
                for (int r = a[0]; r <= a[2]; r++)
                    for (int c = a[1]; c <= a[3]; c++)
                    {
                        int side = -1;
                        if (_idx == 7 && c == a[1]) side = 0;
                        else if (_idx == 8 && r == a[0]) side = 1;
                        else if (_idx == 10 && c == a[3]) side = 2;
                        else if (_idx == 9 && r == a[2]) side = 3;
                        else if (_idx == 11 && c < a[3]) side = 2;
                        else if (_idx == 12 && r < a[2]) side = 3;
                        if (side < 0) continue;
                        var d = _r.Sheet.Cell(r, c);
                        if (d.Sides[side] == null) d.Sides[side] = new BorderSide { Style = 1 };
                        f(d.Sides[side]);
                    }
        }
        public int LineStyle { get { return 1; } set { Counter.Calls++; Apply(s => s.Style = (value == -4142 ? 0 : value)); } }
        public object Color { get { return 0; } set { Counter.Calls++; int v = Convert.ToInt32(value); Apply(s => s.Color = v); } }
        public int Weight { get { return 2; } set { Counter.Calls++; Apply(s => s.Weight = value); } }
    }
}
