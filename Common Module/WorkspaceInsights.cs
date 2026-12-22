using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace SWOT_MFG
{
    internal sealed partial class ModuleWorkspace
    {
        private sealed class Indicator
        {
            internal string Module, Title;
            internal bool Alert;
            internal int? Count;
            internal Action Open;
            internal Func<bool> Allowed;
            internal Func<Blayer, int> Read;
        }

        private readonly Button[] sections = { new Button(), new Button(), new Button() };
        private readonly Button theme = new Button(), reload = new Button();
        private readonly FlowLayoutPanel board = new FlowLayoutPanel();
        private readonly Timer poll = new Timer { Interval = 60000 };
        private readonly Label updated = WorkspaceStyle.Caption("", 10, WorkspaceStyle.Muted);
        private readonly List<Indicator> personal = new List<Indicator>();
        private readonly HashSet<string> pins = new HashSet<string>();
        private readonly List<string> history = new List<string>();
        private readonly string account = MdlAuto.StrUserName ?? "";
        private readonly string company = MdlAuto.CompanyName ?? "";
        private readonly string year = MdlAuto.StrAccYear ?? "";
        private readonly string employee = MdlAuto.StrLoginEmployeeCode ?? "";
        private List<Indicator> readings = new List<Indicator>();
        private int section;
        private bool dark, busy, localOnly;
        private DateTime checkedAt;
        private string failure = "";

        private bool SameLogin()
        {
            return account == (MdlAuto.StrUserName ?? "") && company == (MdlAuto.CompanyName ?? "") &&
                employee == (MdlAuto.StrLoginEmployeeCode ?? "") && year == (MdlAuto.StrAccYear ?? "");
        }

        private void Preferences(bool write)
        {
            if (localOnly || String.IsNullOrWhiteSpace(account) || !SameLogin()) return;
            try
            {
                string id = BitConverter.ToString(Encoding.UTF8.GetBytes(company + "\0" + account + "\0" + employee)).Replace("-", "");
                using (var key = Registry.CurrentUser.CreateSubKey(@"Software\ISmart\Workspace\" + id))
                {
                    if (key == null) { localOnly = true; return; }
                    if (write)
                    {
                        key.SetValue("Dark", dark ? 1 : 0);
                        key.SetValue("Favorites", pins.ToArray(), RegistryValueKind.MultiString);
                        key.SetValue("Recent", history.Take(12).ToArray(), RegistryValueKind.MultiString);
                    }
                    else
                    {
                        dark = Convert.ToString(key.GetValue("Dark", 0)) == "1";
                        pins.UnionWith(key.GetValue("Favorites") as string[] ?? new string[0]);
                        history.AddRange((key.GetValue("Recent") as string[] ?? new string[0]).Distinct().Take(12));
                    }
                }
            }
            catch (Exception) { localOnly = true; }
        }

        private void InitInsights(Form owner)
        {
            Preferences(false);
            string[] names = { "Modules", "Overview", "Inbox" };
            for (int i = 0; i < sections.Length; i++)
            {
                int index = i;
                WorkspaceStyle.Style(sections[i], names[i], false);
                sections[i].Click += delegate { SelectSection(index); };
                Controls.Add(sections[i]);
            }
            WorkspaceStyle.Style(theme, "Dark mode", false);
            theme.Click += delegate
            {
                dark = !dark;
                Preferences(true);
                RefreshCards();
                RenderBoard();
            };
            WorkspaceStyle.Style(reload, "Refresh", true);
            reload.Click += delegate { ReadIndicators(); };
            board.AutoScroll = true;
            Controls.AddRange(new Control[] { board, theme, updated, reload });
            board.Visible = reload.Visible = updated.Visible = false;
            poll.Tick += delegate
            {
                if (Visible && section != 0 && Form.ActiveForm == owner && owner.WindowState != FormWindowState.Minimized)
                    ReadIndicators();
            };
            Disposed += delegate { poll.Dispose(); };
            owner.Activated += delegate
            {
                if (Visible && section != 0 && (DateTime.Now - checkedAt).TotalSeconds >= 60) ReadIndicators();
            };
        }

        internal void AttachInbox(string code, LinkLabel approvals, LinkLabel notices,
            Action openApprovals, Action openNotices)
        {
            // Main.cs populates code only inside the company and role check.
            if (String.IsNullOrWhiteSpace(code) || code != employee) return;
            personal.Add(new Indicator { Title = "Pending approvals", Module = "My work", Alert = true,
                Allowed = delegate { return approvals.Visible && approvals.Enabled; }, Open = openApprovals,
                Read = b => CountRows(b.SelectDOC(code)) });
            personal.Add(new Indicator { Title = "Notifications", Module = "My work", Alert = true,
                Allowed = delegate { return notices.Visible && notices.Enabled; }, Open = openNotices,
                Read = b => CountRows(b.SelectNotific(code, "NotificCount", year)) });
        }

        private void SelectSection(int number)
        {
            section = number;
            grid.Visible = search.Visible = summary.Visible = number == 0;
            foreach (Button b in filters) b.Visible = number == 0;
            board.Visible = reload.Visible = updated.Visible = number != 0;
            poll.Enabled = number != 0;
            RefreshCards();
            Arrange();
            if (number == 0) { search.Focus(); return; }
            RenderBoard();
            if ((DateTime.Now - checkedAt).TotalSeconds >= 60) ReadIndicators();
        }

        private void LayoutInsights(int pad, int width, int y, int unit)
        {
            int step = Math.Min(144, width / 4);
            for (int i = 0; i < 3; i++) sections[i].SetBounds(pad + i * step, y, step - 5, unit);
            theme.SetBounds(pad + width - step, y, step, unit);
            y += unit + 10;
            updated.SetBounds(pad, y, Math.Max(1, width - 140), unit);
            reload.SetBounds(pad + width - 132, y, 132, unit);
            y += unit + 14;
            board.SetBounds(pad, y, width, Math.Max(1, Height - y - 10));
            SizeTiles();
        }

        private void SizeTiles()
        {
            int w = Math.Max(1, board.Width - SystemInformation.VerticalScrollBarWidth);
            int columns = Math.Max(1, Math.Min(3, w / 290));
            foreach (Control tile in board.Controls)
                tile.Size = new Size(Math.Max(100, w / columns - 14), Math.Max(146, search.Height * 5));
        }

        private static int CountRows(DataSet data)
        {
            using (data)
            {
                if (data == null || data.Tables.Count == 0) throw new InvalidOperationException();
                var table = data.Tables[0];
                if (table.Columns.Count == 0 || table.Columns.Contains("ErrorNumber") ||
                    table.Columns.Contains("ErrorLine") || table.Columns.Contains("ErrorMessage"))
                    throw new InvalidOperationException();
                return table.Rows.Count;
            }
        }

        private static int ProductionCount(Blayer b, string kind)
        {
            using (var table = b.SelectStorageReportProd("", "", kind, ""))
            {
                int count;
                if (table.Rows.Count == 0 || !table.Columns.Contains("Mcount") ||
                    !Int32.TryParse(Convert.ToString(table.Rows[0]["Mcount"]), out count) || count < 0)
                    throw new InvalidOperationException();
                return count;
            }
        }

        private void Include(List<Indicator> list, string module, string title, Func<Blayer, int> query)
        {
            var entry = entries.FirstOrDefault(item => item.Name == module && item.Allowed);
            if (entry == null) return;
            list.Add(new Indicator { Module = module, Title = title, Read = query, Alert = module != "Dashboard",
                Allowed = delegate { return entry.Allowed; }, Open = delegate { OpenEntry(entry); } });
        }

        private static bool Granted(DataTable table, string column, string name)
        {
            if (table == null || !table.Columns.Contains(column)) throw new InvalidOperationException();
            return table.Rows.Cast<DataRow>().Any(row => Convert.ToString(row[column]) == name);
        }

        private void ReadIndicators()
        {
            if (busy || IsDisposed) return;
            if (!SameLogin() || String.IsNullOrWhiteSpace(account))
            {
                readings.Clear();
                failure = "Sign in again to view ERP data.";
                RenderBoard();
                return;
            }
            var jobs = new List<Indicator>();
            Include(jobs, "Dashboard", "New production", b => ProductionCount(b, "OutwardFillGridCount"));
            Include(jobs, "Dashboard", "In process", b => ProductionCount(b, "OutwardFillGrid1Count"));
            Include(jobs, "Dashboard", "Completed", b => ProductionCount(b, "OutwardFillGrid2Count"));
            Include(jobs, "Purchase", "Minimum stock alerts", b => CountRows(b.SelectMinimumStkAlert("Fill", "", "")));
            Include(jobs, "Stores", "Inward alerts", b => CountRows(b.SelectInwardAlert("Fill", "", "")));
            Include(jobs, "Quality", "Calibration alerts", b => CountRows(b.SelectCaliEntryAlert("Fill", "", "")));
            Include(jobs, "Task", "Subcontract DC alerts", b => CountRows(b.SelectTaskEntryAlert("Fill")));
            foreach (var item in personal.Where(x => x.Allowed()))
                jobs.Add(new Indicator { Module = item.Module, Title = item.Title, Allowed = item.Allowed,
                    Open = item.Open, Alert = true, Read = item.Read });

            busy = true;
            reload.Enabled = false;
            updated.Text = "Checking ERP data…";
            var worker = new BackgroundWorker();
            worker.DoWork += delegate(object sender, DoWorkEventArgs e)
            {
                var b = new Blayer();
                var result = new List<Indicator>();
                using (var modules = !jobs.Any(j => j.Module != "My work") ? null :
                    b.SelectUserRoleMaster1(account, "ModuleRights", "", "", "", DateTime.Now.ToString("dd/MM/yyyy")))
                {
                    bool production = false;
                    if (jobs.Any(j => j.Module == "Dashboard") && Granted(modules, "ModuleDescription", "DashBoard"))
                    {
                        using (var rights = b.SelectUserRoleMaster1(account, "ScreenRights", "", "", "DashBoard", ""))
                            production = Granted(rights, "ScreenName", "Production Dashboard New");
                    }
                    foreach (var job in jobs)
                    {
                        if (!SameLogin()) return;
                        if (job.Module == "Dashboard") { if (!production) continue; }
                        else if (job.Module != "My work" && !Granted(modules, "ModuleDescription", job.Module)) continue;
                        try { job.Count = job.Read(b); }
                        catch (Exception) { job.Count = null; }
                        result.Add(job);
                    }
                }
                e.Result = result;
            };
            worker.RunWorkerCompleted += delegate(object sender, RunWorkerCompletedEventArgs e)
            {
                worker.Dispose();
                if (IsDisposed || Disposing) return;
                busy = false;
                reload.Enabled = true;
                readings.Clear();
                checkedAt = DateTime.Now;
                failure = "Data unavailable. Try Refresh.";
                if (SameLogin() && e.Error == null && e.Result is List<Indicator>)
                {
                    readings = (List<Indicator>)e.Result;
                    failure = "";
                }
                RenderBoard();
            };
            worker.RunWorkerAsync();
        }
        private Color Surface { get { return dark ? Color.FromArgb(30, 48, 70) : Color.White; } }
        private Color TextColor { get { return dark ? Color.FromArgb(236, 243, 250) : WorkspaceStyle.Ink; } }
        private Color Detail { get { return dark ? Color.FromArgb(180, 202, 222) : WorkspaceStyle.Muted; } }
        private Color Teal { get { return dark ? Color.FromArgb(96, 222, 201) : WorkspaceStyle.Accent; } }

        private void Tint(Button button, bool active)
        {
            button.BackColor = active ? WorkspaceStyle.Accent : Surface;
            button.ForeColor = active ? Color.White : TextColor;
            button.FlatAppearance.MouseOverBackColor = active ? Color.FromArgb(0, 87, 80) :
                dark ? Color.FromArgb(48, 72, 97) : Color.FromArgb(218, 240, 237);
        }

        internal static void StyleUtility(Form form)
        {
            var workspace = Application.OpenForms.Cast<Form>().SelectMany(f => f.Controls.OfType<ModuleWorkspace>())
                .FirstOrDefault(w => w.SameLogin());
            if (workspace == null || !workspace.dark || SystemInformation.HighContrast) return;
            form.BackColor = workspace.BackColor;
            foreach (Control c in form.Controls)
            {
                if (c is Label) c.ForeColor = workspace.TextColor;
                if (c is TextBox || c is ListBox)
                {
                    c.BackColor = workspace.Surface;
                    c.ForeColor = workspace.TextColor;
                }
                if (c is Button && c.BackColor != WorkspaceStyle.Accent) workspace.Tint((Button)c, false);
                var table = c as DataGridView;
                if (table == null) continue;
                table.BackgroundColor = table.DefaultCellStyle.BackColor = workspace.Surface;
                table.DefaultCellStyle.ForeColor = workspace.TextColor;
                table.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(37, 58, 82);
                table.GridColor = Color.FromArgb(58, 79, 103);
            }
        }

        private void ApplyPalette()
        {
            BackColor = dark ? Color.FromArgb(13, 24, 40) : WorkspaceStyle.Paper;
            title.ForeColor = search.ForeColor = TextColor;
            search.BackColor = Surface;
            updated.ForeColor = summary.ForeColor = Detail;
            theme.Text = dark ? "Light mode" : "Dark mode";
            Tint(theme, false);
            Tint(classic, false);
            for (int i = 0; i < sections.Length; i++) Tint(sections[i], section == i);
            for (int i = 0; i < filters.Length; i++) Tint(filters[i], mode == i);
            foreach (var entry in entries)
            {
                entry.Card.BackColor = Surface;
                Tint(entry.Launch, false);
                Tint(entry.Pin, false);
                entry.Pin.ForeColor = Teal;
                foreach (var category in entry.Card.Controls.OfType<Label>()) category.ForeColor = Teal;
            }
            if (localOnly) summary.Text = "Settings are available for this session only.";
        }

        private void RenderBoard()
        {
            if (IsDisposed) return;
            var allowed = readings.Where(r => SameLogin() && r.Allowed()).ToList();
            int alerts = allowed.Count(r => r.Alert && r.Count.GetValueOrDefault() > 0);
            sections[2].Text = alerts == 0 ? "Inbox" : "Inbox (" + alerts + ")";
            if (section == 0) return;
            var display = allowed.Where(r => section == 1 || (r.Alert && r.Count != 0)).ToList();
            updated.Text = busy ? "Checking ERP data…" : failure.Length > 0 ? failure :
                allowed.Count == 0 ? "No indicators available for your current access." :
                section == 2 && display.Count == 0 ? "No open alerts in your available categories." :
                "Checked " + checkedAt.ToString("HH:mm:ss") + "   ·   Refreshes every minute while active";
            board.SuspendLayout();
            try
            {
                foreach (var old in board.Controls.Cast<Control>().ToArray()) old.Dispose();
                var stages = allowed.Where(x => x.Module == "Dashboard").ToList();
                long total = stages.Count == 3 && stages.All(x => x.Count.HasValue) ?
                    stages.Sum(x => (long)x.Count.Value) : 0;
                foreach (var item in display) AddTile(item, total);
                SizeTiles();
            }
            finally { board.ResumeLayout(true); }
        }

        private void AddTile(Indicator item, long total)
        {
            var tile = new Panel { BackColor = Surface, Margin = new Padding(0, 0, 14, 14) };
            var name = WorkspaceStyle.Caption(item.Title, 11, TextColor);
            string value = item.Count.HasValue ? item.Count.Value.ToString("N0") : "Unavailable";
            var number = WorkspaceStyle.Caption(value, item.Count.HasValue ? 22 : 13, item.Count.HasValue ? Teal : Detail);
            var action = new Button();
            bool personalItem = item.Module == "My work";
            WorkspaceStyle.Style(action, personalItem ? "Review " + item.Title.ToLowerInvariant() :
                "Open " + item.Module, false);
            action.Enabled = !personalItem || item.Count.GetValueOrDefault() > 0;
            action.TextAlign = ContentAlignment.MiddleLeft;
            Tint(action, false);
            action.ForeColor = Teal;
            action.Click += delegate
            {
                if (SameLogin() && item.Allowed()) item.Open();
            };
            tile.Controls.AddRange(new Control[] { name, number, action });
            tile.Resize += delegate
            {
                int w = Math.Max(1, tile.Width - 32);
                name.SetBounds(16, 8, w, tile.Height / 4);
                number.SetBounds(16, tile.Height / 4 + 5, w, tile.Height / 3);
                action.SetBounds(10, tile.Height * 2 / 3, tile.Width - 20, tile.Height / 3 - 4);
            };
            if (item.Module == "Dashboard" && total > 0)
            {
                int pct = (int)Math.Round(item.Count.Value * 100.0 / total);
                number.Text += "   ·   " + pct + "%";
                tile.Paint += delegate(object sender, PaintEventArgs e)
                {
                    int width = tile.Width - 32, y = tile.Height * 5 / 8;
                    using (var track = new SolidBrush(dark ? WorkspaceStyle.Ink : WorkspaceStyle.Paper))
                    using (var fill = new SolidBrush(Teal))
                    {
                        e.Graphics.FillRectangle(track, 16, y, width, 4);
                        e.Graphics.FillRectangle(fill, 16, y, width * pct / 100, 4);
                    }
                };
            }
            board.Controls.Add(tile);
        }
    }
}
