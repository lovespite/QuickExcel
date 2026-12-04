using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using QuickExcel.Domain;

namespace QuickExcel.Presentation;

/// <summary>Search projects the selection onto a tree. Only expanded rows enter the virtualized list.</summary>
public sealed class FilterChecklist(IReadOnlyList<FilterCandidate> candidates, AutoFilterColumn? original)
{
    private readonly bool[] _selected = candidates.Select(c => c.Selected).ToArray();
    private readonly Dictionary<AutoFilterDateGroup, bool> _expanded = [];
    private readonly HashSet<AutoFilterDateGroup> _periods = original?.DateGroups.Where(d => d.Day is null).ToHashSet() ?? [];
    private bool _searching;
    private int[] _shown = [];
    public ObservableCollection<Row> Rows { get; private set; } = [];
    public Row Root { get; private set; } = null!;

    public sealed class Row : INotifyPropertyChanged
    {
        private readonly FilterChecklist _owner;
        private readonly Row? _parent;
        private readonly int[] _projection;
        private readonly int _start, _end;
        private int _checked;
        internal List<Row>? Children { get; set; }
        public AutoFilterDateGroup? Date { get; }
        public string Label { get; }
        public int Count { get; }
        public int Depth { get; }
        public bool Expandable => Children is not null;
        public bool Expanded { get; internal set; }
        public event PropertyChangedEventHandler? PropertyChanged;

        internal Row(FilterChecklist owner, Row? parent, int start, int end, string label, AutoFilterDateGroup? date, int count)
        {
            _owner = owner; _parent = parent; _start = start; _end = end;
            _projection = owner._shown;
            Label = label; Date = date; Count = count; Depth = parent is null ? -1 : parent.Depth + 1;
            for (var i = start; i < end; i++) if (owner._selected[owner._shown[i]]) _checked++;
        }

        public bool? Selected
        {
            get => _checked == 0 ? false : _checked == _end - _start ? true : null;
            set
            {
                if (_projection != _owner._shown || value is not { } on || Selected == on) return;
                if (on && !_owner._searching && Date is { Day: null }) _owner._periods.Add(Date);
                for (var i = _start; i < _end; i++) _owner.Select(_projection[i], on);
                var before = _checked;
                SetBranch(on);
                for (var p = _parent; p is not null; p = p._parent) p.Update(p._checked + _checked - before);
            }
        }

        private void Update(int count)
        {
            var old = Selected;
            _checked = count;
            if (old != Selected) PropertyChanged?.Invoke(this, new(nameof(Selected)));
        }

        private void SetBranch(bool on)
        {
            Update(on ? _end - _start : 0);
            if (Children is not null) foreach (var child in Children) child.SetBranch(on);
        }

        internal IEnumerable<Row> VisibleChildren()
        {
            if (Children is null) yield break;
            foreach (var child in Children)
            {
                yield return child;
                if (child.Expanded) foreach (var descendant in child.VisibleChildren()) yield return descendant;
            }
        }

        public void Toggle()
        {
            if (!Expandable || Date is null) return;
            var rows = _owner.Rows;
            var next = rows.IndexOf(this) + 1;
            if (next == 0) return;
            Expanded = !Expanded;
            if (!_owner._searching) _owner._expanded[Date] = Expanded;
            if (Expanded) foreach (var child in VisibleChildren()) rows.Insert(next++, child);
            else while (next < rows.Count && rows[next].Depth > Depth) rows.RemoveAt(next);
        }
    }

    private void Select(int index, bool on)
    {
        _selected[index] = on;
        if (!on && _periods.Count > 0 && candidates[index] is { CalendarNumber: true, Date: { } date })
        {
            _periods.Remove(new(date.Year));
            _periods.Remove(new(date.Year, date.Month));
        }
    }

    public void Search(string query)
    {
        _searching = query.Length > 0;
        string Month(int m) => CultureInfo.CurrentUICulture.DateTimeFormat.GetMonthName(m);
        bool Contains(string label) => label.Contains(query, StringComparison.OrdinalIgnoreCase);
        bool Matches(FilterCandidate c) => Contains(c.Label) || c.Date is { } d &&
            (Contains(d.ToString()) || Contains(Month(d.Month!.Value)));
        _shown = Enumerable.Range(0, candidates.Count).Where(i => Matches(candidates[i])).ToArray();
        FilterCandidate At(int i) => candidates[_shown[i]];
        Root = new(this, null, 0, _shown.Length, "", null, 0);
        // PersistentFiltering returns calendar days in chronological order, followed by ordinary labels.
        void Build(Row parent, int start, int end)
        {
            parent.Children = [];
            while (start < end)
            {
                var candidate = At(start);
                var next = start + 1;
                var count = candidate.Count;
                var date = candidate.Date;
                var label = candidate.Label;
                if (date is not null)
                {
                    date = parent.Depth switch { -1 => new(date.Year), 0 => new(date.Year, date.Month), _ => date };
                    label = date.Day is { } day ? day.ToString("D2", CultureInfo.InvariantCulture)
                        : date.Month is { } month ? Month(month) : date.ToString();
                    while (next < end && At(next).Date is { } d && d.Year == date.Year &&
                        (date.Month is null || d.Month == date.Month) && (date.Day is null || d.Day == date.Day))
                        count += At(next++).Count;
                }
                var row = new Row(this, parent, start, next, label, date, count);
                if (date is { Day: null })
                {
                    row.Expanded = _searching || _expanded.GetValueOrDefault(date, date.Month is null && start == 0);
                    Build(row, start, next);
                }
                parent.Children.Add(row);
                start = next;
            }
        }
        Build(Root, 0, _shown.Length);
        Rows = new(Root.VisibleChildren());
    }

    public ColumnFilter Apply()
    {
        if (original is ({ Values: not null } or { Calendar: not null }) && candidates.Select(c => c.Selected).SequenceEqual(_selected))
            return new(Stored: original);
        if (!_selected.Contains(true)) throw new ArgumentException(UiText.Get("请至少选择一个值或空白。"));

        // Only use a whole period when explicitly chosen or already stored, and never widen
        // a partial day (e.g. a search for a specific time) into a calendar group.
        var excluded = new HashSet<AutoFilterDateGroup>();
        for (var i = 0; i < candidates.Count; i++)
            if (!_selected[i] && candidates[i] is { CalendarNumber: true, Date: { } d })
            {
                excluded.Add(d); excluded.Add(new(d.Year, d.Month)); excluded.Add(new(d.Year));
            }
        var groups = new HashSet<AutoFilterDateGroup>();
        var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var blank = false;
        for (var i = 0; i < candidates.Count; i++)
        {
            if (!_selected[i]) continue;
            var c = candidates[i];
            if (c.Key.Kind == CellValueKind.Blank) blank = true;
            else if (c is { CalendarNumber: true, Date: { } d } && !excluded.Contains(d))
            {
                var year = new AutoFilterDateGroup(d.Year);
                var month = new AutoFilterDateGroup(d.Year, d.Month);
                groups.Add(_periods.Contains(year) && !excluded.Contains(year) ? year :
                    _periods.Contains(month) && !excluded.Contains(month) ? month : d);
            }
            else labels.Add(c.Label);
        }
        for (var i = 0; i < candidates.Count; i++)
            if (!_selected[i] && candidates[i].CalendarNumber && labels.Contains(candidates[i].Label))
                throw new ArgumentException(UiText.Get("所选值与未选日期的显示文本相同，请调整日期格式后重试。"));
        return new(Stored: new(labels.Order(StringComparer.OrdinalIgnoreCase), blank, dateGroups: groups));
    }
}
