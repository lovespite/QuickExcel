using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Presentation;

/// <summary>Summarizes the format dialog's four outside, two inside and two diagonal strokes.</summary>
public static class SelectionBorderSummary
{
    public static BorderStroke?[] Read(WorkbookSnapshot book, SheetId sheetId, CellRectangle[] ranges)
    {
        var sheet = book.GetSheet(sheetId);
        var strokes = new BorderStroke?[8];
        var seen = new bool[8];
        if (ranges.Length == 0) return strokes;
        var bounds = new CellRectangle(ranges.Min(r => r.Top), ranges.Min(r => r.Left), ranges.Max(r => r.Bottom), ranges.Max(r => r.Right));
        bool Overlaps(CellRectangle r) => r.Top <= bounds.Bottom && r.Bottom >= bounds.Top && r.Left <= bounds.Right && r.Right >= bounds.Left;
        var merges = sheet.MergedCells.Select(CellRectangle.Parse).Where(Overlaps).ToArray();

        bool Contains(int row, int col)
        {
            foreach (var range in ranges) if (range.Contains(row, col)) return true;
            return false;
        }
        void Add(int i, int kind, string? color)
        {
            if (!seen[i]) { seen[i] = true; strokes[i] = new(kind, color); }
            else if (strokes[i] is { } stroke && (stroke.Style != kind || stroke.Color != color)) strokes[i] = null;
        }
        void Visit(int row, int col)
        {
            var s = book.Styles[sheet.GetStyleId(row, col)];
            CellRectangle? merge = null;
            foreach (var m in merges) if (m.Contains(row, col)) { merge = m; break; }
            void Edge(int i, int nr, int nc, int kind, string? color)
            {
                if (merge?.Contains(nr, nc) == true) return;
                Add(Contains(nr, nc) ? i < 2 ? 5 : 4 : i, kind, color);
            }
            Edge(0, row, col - 1, s.LeftBorder, s.LeftBorderColor);
            Edge(1, row, col + 1, s.RightBorder, s.RightBorderColor);
            Edge(2, row - 1, col, s.TopBorder, s.TopBorderColor);
            Edge(3, row + 1, col, s.BottomBorder, s.BottomBorderColor);
            if (merge is null || row == merge.Value.Top && col == merge.Value.Left)
            {
                Add(6, s.DiagonalUp ? s.DiagonalBorder : 0, s.DiagonalBorderColor);
                Add(7, s.DiagonalDown ? s.DiagonalBorder : 0, s.DiagonalBorderColor);
            }
        }

        // Keep the dialog responsive on fragmented sheets. When uniformity cannot be
        // established within the preview budget, leave all strokes indeterminate.
        var budget = Math.Min(50_000, 4_000_000 / (5L * ranges.Length + merges.Length));
        if (ranges.Sum(r => r.Count) <= budget)
        {
            foreach (var r in ranges)
                for (var row = r.Top; row <= r.Bottom; row++)
                    for (var col = r.Left; col <= r.Right; col++) Visit(row, col);
        }
        else
        {
            // Style and neighbor membership are constant between consecutive cuts.
            // Isolate both sides of selection and merge edges to distinguish inside strokes.
            var rows = new HashSet<int>(); var cols = new HashSet<int>();
            void Cut(CellRectangle r, bool edges)
            {
                for (var offset = edges ? -1 : 0; offset <= (edges ? 1 : 0); offset++)
                {
                    rows.Add(r.Top + offset); rows.Add(r.Bottom + 1 + offset);
                    cols.Add(r.Left + offset); cols.Add(r.Right + 1 + offset);
                }
            }
            foreach (var r in ranges.Concat(merges)) Cut(r, true);
            foreach (var tile in sheet.Data.RangeStyles) if (Overlaps(tile.Range)) Cut(tile.Range, false);
            foreach (var (row, metadata) in sheet.Rows)
                if (metadata.ApplyStyle && row >= bounds.Top && row <= bounds.Bottom) { rows.Add(row); rows.Add(row + 1); }
            foreach (var (col, metadata) in sheet.Columns)
                if (metadata.StyleId != 0 && col >= bounds.Left && col <= bounds.Right) { cols.Add(col); cols.Add(col + 1); }
            rows.RemoveWhere(row => row < bounds.Top || row > bounds.Bottom);
            cols.RemoveWhere(col => col < bounds.Left || col > bounds.Right);
            if ((long)rows.Count * cols.Count > budget) return strokes;
            var differences = new Dictionary<(int Direct, int Inherited), bool>();
            foreach (var (p, cell) in sheet.Cells)
            {
                if (!bounds.Contains(p.Row, p.Column)) continue;
                var direct = cell.Content.StyleId;
                var inherited = sheet.GetInheritedStyleId(p.Row, p.Column);
                if (direct == inherited) continue;
                // Fonts and number formats can differ on every row of a large
                // table even when the border is uniform throughout.
                if (!differences.TryGetValue((direct, inherited), out var different))
                    differences[(direct, inherited)] = different = !SameBorders(book.Styles[direct], book.Styles[inherited]);
                if (!different) continue;
                rows.Add(p.Row); if (p.Row < bounds.Bottom) rows.Add(p.Row + 1);
                cols.Add(p.Column); if (p.Column < bounds.Right) cols.Add(p.Column + 1);
                if ((long)rows.Count * cols.Count > budget) return strokes;
            }
            foreach (var row in rows)
                foreach (var col in cols)
                    if (Contains(row, col)) Visit(row, col);
        }
        for (var i = 0; i < strokes.Length; i++) if (!seen[i]) strokes[i] = new(0);
        return strokes;
    }

    private static bool SameBorders(StyleDefinition a, StyleDefinition b) =>
        a.LeftBorder == b.LeftBorder && a.RightBorder == b.RightBorder && a.TopBorder == b.TopBorder &&
        a.BottomBorder == b.BottomBorder && a.LeftBorderColor == b.LeftBorderColor && a.RightBorderColor == b.RightBorderColor &&
        a.TopBorderColor == b.TopBorderColor && a.BottomBorderColor == b.BottomBorderColor &&
        a.DiagonalUp == b.DiagonalUp && a.DiagonalDown == b.DiagonalDown &&
        a.DiagonalBorder == b.DiagonalBorder && a.DiagonalBorderColor == b.DiagonalBorderColor;
}
