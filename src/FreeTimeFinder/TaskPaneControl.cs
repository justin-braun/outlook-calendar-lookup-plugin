using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using FreeTime.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace FreeTimeFinder
{
    public class TaskPaneControl : UserControl
    {
        private static readonly float DpiScale = Dpi();
        private static float Dpi() { using (var g = Graphics.FromHwnd(IntPtr.Zero)) return g.DpiX / 96f; }
        private static int S(int px) { return (int)Math.Round(px * DpiScale); }

        private readonly Outlook.Application _app;
        private readonly OutlookAvailabilityProvider _provider;

        private readonly TextBox _add = new TextBox { AutoSize = false };
        private readonly Button _addButton = new Button { Text = "Add" };
        private readonly Button _bookButton = new Button { Text = "Address book…" };
        private readonly Button _removeButton = new Button { Text = "Remove" };
        private readonly ListBox _people = new ListBox { Height = S(90), IntegralHeight = false, SelectionMode = SelectionMode.MultiExtended, HorizontalScrollbar = true };
        private readonly Label _peopleNote = new Label { AutoSize = true, MaximumSize = new Size(S(350), 0), ForeColor = SystemColors.GrayText };
        private readonly DateTimePicker _from = new DateTimePicker { Format = DateTimePickerFormat.Short };
        private readonly DateTimePicker _to = new DateTimePicker { Format = DateTimePickerFormat.Short };
        private readonly NumericUpDown _length = new NumericUpDown { Minimum = 15, Maximum = 480, Increment = 15, Value = 60 };
        private readonly NumericUpDown _max = new NumericUpDown { Minimum = 1, Maximum = 50, Value = 8 };
        private readonly DateTimePicker _workStart = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "h:mm tt", ShowUpDown = true };
        private readonly DateTimePicker _workEnd = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "h:mm tt", ShowUpDown = true };
        private readonly CheckBox _tentative = new CheckBox { Text = "Treat tentative as free", AutoSize = true, Checked = true };
        private readonly CheckBox _weekdays = new CheckBox { Text = "Weekdays only", AutoSize = true, Checked = true };
        private readonly Button _find = new Button { Text = "Find times" };
        private readonly Label _summary = new Label { AutoSize = true, Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold) };
        private readonly RadioButton _byDay = new RadioButton { Text = "By day", Checked = true, AutoSize = true };
        private readonly RadioButton _perLine = new RadioButton { Text = "One per line", AutoSize = true };
        private readonly TextBox _results = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Height = S(150), BackColor = SystemColors.Window };
        private readonly Label _warnings = new Label { AutoSize = true, ForeColor = Color.FromArgb(133, 79, 11), MaximumSize = new Size(S(350), 0) };
        private readonly Button _copy = new Button { Text = "Copy", Enabled = false };
        private readonly Button _clear = new Button { Text = "Clear" };
        private readonly Label _version = new Label { AutoSize = true, ForeColor = SystemColors.GrayText, Margin = new Padding(0, 8, 0, 0) };
        private readonly Button _email = new Button { Text = "New email with times", Enabled = false };

        private List<TimeSlot> _slots = new List<TimeSlot>();
        private List<TimeSlot> _windows = new List<TimeSlot>();
        private string _tzLabel = "";

        public TaskPaneControl(Outlook.Application app)
        {
            _app = app;
            _provider = new OutlookAvailabilityProvider(app);
            _provider.Progress += name => { _summary.Text = "Checking " + name + "…"; _summary.Refresh(); };

            Font = SystemFonts.MessageBoxFont;
            AutoScroll = true;

            var today = DateTime.Today;
            _from.Value = today;
            _to.Value = today.AddDays(7);
            _workStart.Value = today.AddHours(9);
            _workEnd.Value = today.AddHours(17);

            // One control height for every textbox, button and picker so rows line up.
            Font = new Font("Segoe UI", 9f);
            int H;
            using (var t1 = new TextBox { Font = Font })
            using (var t2 = new NumericUpDown { Font = Font })
            using (var t3 = new DateTimePicker { Font = Font })
                H = Math.Max(t1.PreferredHeight, Math.Max(t2.PreferredSize.Height, t3.PreferredSize.Height));
            _rowHeight = H;

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1,
                Padding = new Padding(10), AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            AddLabel(root, "People (type a name or email and press Enter)");
            var addRow = Grid(2, root);
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(70)));
            _add.Height = H; _add.Anchor = AnchorStyles.Left | AnchorStyles.Right; _add.Margin = new Padding(0, 0, S(6), 0);
            Fit(_addButton, H, 0);
            addRow.Controls.Add(_add, 0, 0);
            addRow.Controls.Add(_addButton, 1, 0);
            _peopleNote.Margin = new Padding(0, S(3), 0, 0);
            root.Controls.Add(_peopleNote);

            var bookRow = Grid(2, root);
            bookRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(120)));
            bookRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(90)));
            bookRow.Dock = DockStyle.None; bookRow.Anchor = AnchorStyles.Left;
            bookRow.Margin = new Padding(0, S(6), 0, S(8));
            Fit(_bookButton, H, S(6)); Fit(_removeButton, H, 0);
            bookRow.Controls.Add(_bookButton, 0, 0);
            bookRow.Controls.Add(_removeButton, 1, 0);

            _people.Dock = DockStyle.Fill;
            root.Controls.Add(_people);
            _peopleNote.Text = "You're included automatically.";
            _add.KeyDown += (s2, e2) =>
            {
                if (e2.KeyCode == Keys.Enter) { e2.SuppressKeyPress = true; AddTyped(); }
            };
            _addButton.Click += (s2, e2) => AddTyped();
            _bookButton.Click += (s2, e2) => AddFromBook();
            _removeButton.Click += (s2, e2) => RemoveSelected();
            _people.KeyDown += (s2, e2) => { if (e2.KeyCode == Keys.Delete) RemoveSelected(); };

            // Settings grid: label | control | label | control, so every row lines up.
            var grid = Grid(4, root);
            grid.Margin = new Padding(0, S(10), 0, 0);
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            GridRow(grid, 0, "From", _from, "To", _to);
            var shortcuts = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 0, S(4)) };
            shortcuts.Controls.Add(Link("Next 7 days", () => SetRange(DateTime.Today, DateTime.Today.AddDays(7))));
            shortcuts.Controls.Add(Link("Next week", NextWeek));
            grid.Controls.Add(shortcuts, 1, 1);
            grid.SetColumnSpan(shortcuts, 3);

            var presets = Grid(2, null);
            presets.Dock = DockStyle.Fill; presets.Margin = Padding.Empty;
            presets.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            presets.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            var p30 = PresetButton("30", 30); var p60 = PresetButton("60", 60);
            Fit(p30, H, S(6)); Fit(p60, H, 0);
            presets.Controls.Add(p30, 0, 0); presets.Controls.Add(p60, 1, 0);
            GridRow(grid, 2, "Meeting length", _length, "min", presets);
            GridRow(grid, 3, "Working hours", _workStart, "to", _workEnd);
            GridRow(grid, 4, "Max slots", _max, null, null);

            var checks = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = new Padding(0, S(6), 0, 0) };
            _tentative.Margin = new Padding(0, 0, 0, S(4)); _weekdays.Margin = Padding.Empty;
            checks.Controls.Add(_tentative);
            checks.Controls.Add(_weekdays);
            root.Controls.Add(checks);

            _find.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _find.AutoSize = false; _find.Height = H + S(8);
            _find.Margin = new Padding(0, S(12), 0, S(8));
            _find.Click += (s, e) => Find();
            root.Controls.Add(_find);

            root.Controls.Add(_summary);
            var layoutRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, S(4)) };
            layoutRow.Controls.Add(_byDay);
            layoutRow.Controls.Add(_perLine);
            root.Controls.Add(layoutRow);
            _byDay.CheckedChanged += (s, e) => Render();
            _perLine.CheckedChanged += (s, e) => Render();

            _results.Dock = DockStyle.Fill;
            root.Controls.Add(_results);
            root.Controls.Add(_warnings);

            var buttons = Grid(3, root);
            buttons.Margin = new Padding(0, S(8), 0, 0);
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
            Fit(_copy, H + S(4), S(6)); Fit(_email, H + S(4), S(6)); Fit(_clear, H + S(4), 0);
            buttons.Controls.Add(_copy, 0, 0);
            buttons.Controls.Add(_email, 1, 0);
            buttons.Controls.Add(_clear, 2, 0);
            _copy.Click += (s, e) => Copy();
            _email.Click += (s, e) => NewEmail();
            _clear.Click += (s, e) => ClearAll();

            var v = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            _version.Text = "Free Time Finder, version " + v.Major + "." + v.Minor + "." + v.Build;
            _version.Dock = DockStyle.Bottom;
            _version.Margin = Padding.Empty;
            _version.Padding = new Padding(S(10), S(4), S(10), S(6));

            Controls.Add(root);
            Controls.Add(_version);
            ApplyTheme();
        }

        // Office UI theme: 0 Colorful, 3 Dark Gray, 4 Black, 5 White, 6 Use system setting.
        private static bool IsDarkOfficeTheme()
        {
            try
            {
                foreach (var ver in new[] { "16.0", "15.0" })
                {
                    using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + ver + @"\Common"))
                    {
                        var theme = key?.GetValue("UI Theme");
                        if (theme == null) continue;
                        var t = Convert.ToInt32(theme);
                        if (t == 3 || t == 4) return true;
                        if (t != 6) return false;
                        using (var p = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                            return p?.GetValue("AppsUseLightTheme") is int light && light == 0;
                    }
                }
            }
            catch { }
            return false;
        }

        // Match Outlook's task pane look: Segoe UI, Outlook surface colors, flat Office-style buttons.
        private void ApplyTheme()
        {
            var dark = IsDarkOfficeTheme();
            var back = dark ? Color.FromArgb(38, 38, 38) : Color.White;
            var fore = dark ? Color.FromArgb(240, 240, 240) : Color.FromArgb(36, 36, 36);
            var muted = dark ? Color.FromArgb(170, 170, 170) : Color.FromArgb(97, 97, 97);
            var input = dark ? Color.FromArgb(56, 56, 56) : Color.White;
            var border = dark ? Color.FromArgb(100, 100, 100) : Color.FromArgb(200, 200, 200);
            var accent = Color.FromArgb(15, 108, 189);

            BackColor = back;
            ForeColor = fore;
            Font = new Font("Segoe UI", 9f);

            void Walk(Control parent)
            {
                foreach (Control c in parent.Controls)
                {
                    if (c is Button b)
                    {
                        b.FlatStyle = FlatStyle.Flat;
                        b.FlatAppearance.BorderColor = border;
                        b.UseVisualStyleBackColor = false;
                        if (b == _find)
                        {
                            b.BackColor = accent; b.ForeColor = Color.White;
                            b.FlatAppearance.BorderColor = accent;
                        }
                        else { b.BackColor = input; b.ForeColor = fore; }
                    }
                    else if (c is TextBox || c is ListBox || c is NumericUpDown || c is DateTimePicker)
                    {
                        c.BackColor = input; c.ForeColor = fore;
                    }
                    else if (c is LinkLabel ll)
                    {
                        ll.BackColor = back;
                        ll.LinkColor = dark ? Color.FromArgb(117, 180, 240) : accent;
                        ll.ActiveLinkColor = ll.LinkColor;
                    }
                    else
                    {
                        c.BackColor = back;
                        c.ForeColor = c.ForeColor == SystemColors.GrayText ? muted : fore;
                    }
                    if (c.HasChildren) Walk(c);
                }
            }
            Walk(this);
            _summary.Font = new Font(Font, FontStyle.Bold);
            _warnings.ForeColor = dark ? Color.FromArgb(255, 185, 80) : Color.FromArgb(133, 79, 11);
        }

        private void AddTyped()
        {
            var parts = _add.Text.Split(new[] { ';', ',', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim()).Where(x => x.Length > 0).ToList();
            if (parts.Count == 0) return;
            Cursor = Cursors.WaitCursor;
            try
            {
                var misses = new List<string>();
                var notes = new List<string>();
                string myName = null;
                try { myName = _provider.CurrentUserName(); } catch { }
                foreach (var part in parts)
                {
                    if (IsMe(part, myName))
                    {
                        notes.Add("You're included automatically, so there's no need to add yourself.");
                        continue;
                    }
                    var p = _provider.Resolve(part);
                    if (!p.Resolved) misses.Add(part);
                    var note = AddPerson(p);
                    if (note != null) notes.Add(note);
                }
                _add.Text = "";
                if (misses.Count > 0)
                    notes.Add("Couldn't find " + string.Join(", ", misses) + ". If the name is common, try an email address or the Address book.");
                _peopleNote.Text = notes.Count == 0 ? "You're included automatically." : string.Join(" ", notes.Distinct());
            }
            catch (Exception ex) { _peopleNote.Text = "Couldn't look that up: " + ex.Message; }
            finally { Cursor = Cursors.Default; }
        }

        private void AddFromBook()
        {
            try
            {
                var notes = new List<string>();
                foreach (var p in _provider.PickFromAddressBook())
                {
                    var note = AddPerson(p);
                    if (note != null) notes.Add(note);
                }
                _peopleNote.Text = notes.Count == 0 ? "You're included automatically." : string.Join(" ", notes.Distinct());
            }
            catch (Exception ex) { _peopleNote.Text = "Couldn't open the address book: " + ex.Message; }
        }

        private static bool IsMe(string text, string myName)
        {
            if (string.Equals(text, "me", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.IsNullOrEmpty(myName)) return false;
            string Norm(string x) => string.Join(" ", x.Replace(",", " ").Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).OrderBy(w => w, StringComparer.OrdinalIgnoreCase)).ToLowerInvariant();
            return Norm(text) == Norm(myName);
        }

        /// <summary>Adds a person to the list. Returns a note for the user when nothing was added.</summary>
        private string AddPerson(PersonInfo p)
        {
            string me = null;
            try { me = _provider.CurrentUserSmtp(); } catch { }
            if (p.Resolved && me != null && string.Equals(p.Smtp, me, StringComparison.OrdinalIgnoreCase))
            {
                return "You're included automatically, so you weren't added to the list.";
            }
            foreach (PersonInfo existing in _people.Items)
                if (existing.Resolved == p.Resolved &&
                    (p.Resolved ? string.Equals(existing.Lookup, p.Lookup, StringComparison.OrdinalIgnoreCase)
                                : string.Equals(existing.Query, p.Query, StringComparison.OrdinalIgnoreCase)))
                    return null;
            _people.Items.Add(p);
            return null;
        }

        private void RemoveSelected()
        {
            foreach (var item in _people.SelectedItems.Cast<object>().ToList()) _people.Items.Remove(item);
        }

        /// <summary>Resets the people list and results for the next search. Dates and options are kept.</summary>
        private void ClearAll()
        {
            _people.Items.Clear();
            _add.Text = "";
            _peopleNote.Text = "You're included automatically.";
            _slots = new List<TimeSlot>();
            _windows = new List<TimeSlot>();
            _results.Text = "";
            _summary.Text = "";
            _warnings.Text = "";
            _copy.Enabled = _email.Enabled = false;
            _add.Focus();
        }

        private void SetRange(DateTime from, DateTime to) { _from.Value = from; _to.Value = to; }

        private void NextWeek()
        {
            var d = DateTime.Today;
            int daysToMonday = ((int)DayOfWeek.Monday - (int)d.DayOfWeek + 7) % 7;
            if (daysToMonday == 0) daysToMonday = 7;
            var monday = d.AddDays(daysToMonday);
            SetRange(monday, monday.AddDays(4));
        }

        private void Find()
        {
            _warnings.Text = "";
            _results.Text = "";
            _copy.Enabled = _email.Enabled = false;

            var names = new List<string> { "me" };
            var people0 = _people.Items.Cast<PersonInfo>().ToList();
            names.AddRange(people0.Where(p => p.Resolved).Select(p => p.Lookup));
            names = names.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var notFound = people0.Where(p => !p.Resolved).Select(p => p.Query).ToList();
            if (names.Count < 2)
            {
                _summary.Text = notFound.Count > 0
                    ? "None of the names were found. Remove them and try the address book."
                    : "Add at least one other person.";
                return;
            }

            var options = new SearchOptions
            {
                FirstDay = _from.Value.Date,
                LastDay = _to.Value.Date,
                DurationMinutes = (int)_length.Value,
                WorkStart = _workStart.Value.TimeOfDay,
                WorkEnd = _workEnd.Value.TimeOfDay,
                WeekdaysOnly = _weekdays.Checked,
                TentativeIsFree = _tentative.Checked,
                MaxSlots = (int)_max.Value,
                NotBefore = DateTime.Now
            };
            try { options.Validate(); }
            catch (ArgumentException ex) { _summary.Text = ex.Message; return; }

            Cursor = Cursors.WaitCursor;
            _find.Enabled = false;
            try
            {
                var people = _provider.GetAvailability(names, options.FirstDay, options.LastDay.AddDays(1));
                var ok = people.Where(p => p.IsAvailable).ToList();
                var notes = notFound.Select(n => n + ": name not found, so their calendar wasn't checked.")
                    .Concat(people.Where(p => !p.IsAvailable)
                    .Select(p => p.Name + ": " + p.Error + ", so their calendar wasn't checked.")
                    .Concat(people.Where(p => p.IsAvailable && p.Warning != null)
                    .Select(p => p.Name + ": " + p.Warning + ".")))
                    .ToList();
                _warnings.Text = string.Join("\n", notes);

                if (ok.Count == 0)
                {
                    _summary.Text = "Couldn't read anyone's calendar.";
                    return;
                }

                var all = SlotFinder.Find(ok, options);
                _slots = SlotRanker.Pick(all, options.MaxSlots);
                _windows = SlotRanker.PickWindows(all, options.MaxSlots);
                _tzLabel = TimeZoneLabel(_slots.Count > 0 ? _slots[0].Start : DateTime.Now);
                _summary.Text = _slots.Count == 0
                    ? "No common free times found"
                    : _windows.Count + (_windows.Count == 1 ? " time window, " : " time windows, ") + ok.Count + " people checked";
                Render();
            }
            catch (Exception ex)
            {
                _summary.Text = "Something went wrong";
                _warnings.Text = ex.Message;
            }
            finally
            {
                Cursor = Cursors.Default;
                _find.Enabled = true;
            }
        }

        private SlotLayout CurrentLayout => _perLine.Checked ? SlotLayout.OnePerLine : SlotLayout.ByDay;

        /// <summary>By-day shows whole free windows; one-per-line shows separate meeting-length slots.</summary>
        private List<TimeSlot> CurrentSlots => _perLine.Checked ? _slots : _windows;

        private void Render()
        {
            if (_slots.Count == 0) { _results.Text = ""; return; }
            _results.Text = SlotFormatter.ToText(CurrentSlots, CurrentLayout, _tzLabel).Replace("\r\n", "\n").Replace("\n", "\r\n");
            _copy.Enabled = _email.Enabled = true;
        }

        private void Copy()
        {
            ClipboardHelper.SetTextAndHtml(
                SlotFormatter.ToText(CurrentSlots, CurrentLayout, _tzLabel),
                SlotFormatter.ToHtml(CurrentSlots, CurrentLayout, _tzLabel));
            _summary.Text = "Copied. Paste it into your email.";
        }

        private void NewEmail()
        {
            Outlook.MailItem mail = null;
            try
            {
                mail = (Outlook.MailItem)_app.CreateItem(Outlook.OlItemType.olMailItem);
                mail.HTMLBody = "<html><body>" + SlotFormatter.ToHtml(CurrentSlots, CurrentLayout, _tzLabel) + "</body></html>";
                mail.Display(false);
            }
            catch (Exception ex) { _warnings.Text = "Couldn't open a new email: " + ex.Message; }
        }

        // "Eastern Standard Time" -> "EST"; falls back to the full name when initials look odd.
        private static string TimeZoneLabel(DateTime when)
        {
            var tz = TimeZoneInfo.Local;
            var name = tz.IsDaylightSavingTime(when) ? tz.DaylightName : tz.StandardName;
            var initials = new string(name.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(w => char.IsLetter(w[0])).Select(w => w[0]).ToArray());
            return initials.Length >= 2 && initials.Length <= 4 ? initials : name;
        }

        private static void AddLabel(TableLayoutPanel p, string text, bool muted = false)
        {
            p.Controls.Add(new Label
            {
                Text = text, AutoSize = true, MaximumSize = new Size(S(350), 0),
                ForeColor = muted ? SystemColors.GrayText : SystemColors.ControlText,
                Margin = new Padding(0, muted ? 2 : 8, 0, 2)
            });
        }

        private int _rowHeight;

        private static TableLayoutPanel Grid(int columns, TableLayoutPanel parent)
        {
            var g = new TableLayoutPanel { ColumnCount = columns, RowCount = 1, AutoSize = true, Dock = DockStyle.Fill, Margin = Padding.Empty };
            if (parent != null) parent.Controls.Add(g);
            return g;
        }

        /// <summary>Gives a control a fixed height and fills its grid cell's width.</summary>
        private static void Fit(Control c, int height, int rightGap)
        {
            c.AutoSize = false;
            c.Height = height;
            c.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            c.Margin = new Padding(0, 0, rightGap, 0);
        }

        private static Label CellLabel(string text, int rightGap)
        {
            return new Label { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, rightGap, 0) };
        }

        private void GridRow(TableLayoutPanel g, int row, string l1, Control c1, string l2, Control c2)
        {
            g.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            g.Controls.Add(CellLabel(l1, S(8)), 0, row);
            c1.Anchor = AnchorStyles.Left | AnchorStyles.Right; c1.Margin = new Padding(0, S(3), S(8), S(3));
            g.Controls.Add(c1, 1, row);
            if (l2 == null) return;
            g.Controls.Add(CellLabel(l2, S(8)), 2, row);
            c2.Anchor = AnchorStyles.Left | AnchorStyles.Right; c2.Margin = new Padding(0, S(3), 0, S(3));
            g.Controls.Add(c2, 3, row);
        }

        private LinkLabel Link(string text, Action onClick)
        {
            var l = new LinkLabel { Text = text, AutoSize = true, Margin = new Padding(0, 0, S(14), 0) };
            l.LinkClicked += (s, e) => onClick();
            return l;
        }

        private Button PresetButton(string text, int minutes)
        {
            var b = new Button { Text = text };
            b.Click += (s, e) => _length.Value = minutes;
            return b;
        }
    }
}
