using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using Flex = C1.Win.C1FlexGrid.C1FlexGrid;

namespace SWOT_MFG
{
    // Snapshot only. Do not sort, filter, rebind or commit the live transaction grid.
    internal sealed class GridExplorer : Form
    {
        private readonly List<string> headers = new List<string>();
        private readonly List<string[]> source = new List<string[]>();
        private List<string[]> shown = new List<string[]>();
        private readonly DataGridView table = new DataGridView();
        private readonly TextBox search = new TextBox();
        private readonly Label count = WorkspaceStyle.Caption("", 10, WorkspaceStyle.Muted);
        private readonly Button columns = new Button(), export = new Button();
        private int sort = -1;
        private bool descending;

        private static IEnumerable<Control> Grids(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                if (!c.Visible || c.IsDisposed) continue;
                if (c is DataGridView || c is Flex) yield return c;
                else if (c.HasChildren) foreach (var child in Grids(c)) yield return child;
            }
        }

        internal static void Choose(Form owner, Control container, ToolStripItem anchor)
        {
            var grids = Grids(container).OrderByDescending(g => g.ContainsFocus)
                .ThenByDescending(g => (long)g.Width * g.Height).ToArray();
            if (grids.Length == 0)
            {
                MessageBox.Show(owner, "Open a screen with a visible grid first.", "Grid tools");
                return;
            }
            if (grids.Length == 1) { Open(owner, grids[0]); return; }
            var menu = new ContextMenuStrip();
            foreach (var candidate in grids)
            {
                var grid = candidate;
                string name = String.IsNullOrWhiteSpace(grid.AccessibleName) ? grid.Name : grid.AccessibleName;
                int rows = grid is Flex ? ((Flex)grid).Rows.Count - ((Flex)grid).Rows.Fixed : ((DataGridView)grid).RowCount;
                menu.Items.Add(name + "   ·   " + rows + " rows", null, delegate { Open(owner, grid); });
            }
            menu.Closed += delegate { if (owner.IsHandleCreated && !owner.Disposing) owner.BeginInvoke((Action)menu.Dispose); };
            menu.Show(anchor.Owner, anchor.Bounds.Location, ToolStripDropDownDirection.AboveRight);
        }

        private static void Open(Form owner, Control grid)
        {
            if (grid.IsDisposed || !grid.Visible) return;
            try
            {
                using (var view = new GridExplorer())
                {
                    owner.UseWaitCursor = true;
                    try { view.ReadGrid(grid); }
                    finally { owner.UseWaitCursor = false; }
                    if (view.headers.Count == 0 || view.source.Count == 0)
                    {
                        MessageBox.Show(owner, "This grid has no visible data to display.", "Grid tools");
                        return;
                    }
                    view.Prepare();
                    view.ShowDialog(owner);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, "Could not open the grid view. " + ex.Message, "Grid tools");
            }
        }

        private void ReadGrid(Control control)
        {
            Text = "Grid tools   /   " + control.Name;
            var data = control as DataGridView;
            if (data != null)
            {
                var cols = data.Columns.Cast<DataGridViewColumn>().Where(c => c.Visible &&
                    !(c is DataGridViewButtonColumn) && !(c is DataGridViewImageColumn))
                    .OrderBy(c => c.DisplayIndex).ToArray();
                foreach (var c in cols) headers.Add(String.IsNullOrWhiteSpace(c.HeaderText) ? c.Name : c.HeaderText);
                foreach (DataGridViewRow row in data.Rows)
                    if (row.Visible && !row.IsNewRow)
                        source.Add(cols.Select(c => Convert.ToString(row.Cells[c.Index].FormattedValue) ?? "").ToArray());
                return;
            }
            var flex = (Flex)control;
            var indices = new List<int>();
            for (int col = 0; col < flex.Cols.Count; col++)
            {
                if (!flex.Cols[col].Visible || flex.Cols[col].Width == 0) continue;
                var names = new List<string>();
                for (int r = 0; r < flex.Rows.Fixed; r++)
                {
                    if (!flex.Rows[r].Visible) continue;
                    string name = flex.GetDataDisplay(r, col);
                    if (!String.IsNullOrWhiteSpace(name) && !names.Contains(name)) names.Add(name);
                }
                if (names.Count == 0 && col < flex.Cols.Fixed) continue;
                indices.Add(col);
                headers.Add(names.Count == 0 ? "Column " + (col + 1) : String.Join(" / ", names));
            }
            for (int r = flex.Rows.Fixed; r < flex.Rows.Count; r++)
            {
                if (!flex.Rows[r].Visible || flex.Rows[r].Height == 0) continue;
                source.Add(indices.Select(col => flex.GetDataDisplay(r, col) ?? "").ToArray());
            }
        }

        private void Prepare()
        {
            StartPosition = FormStartPosition.CenterParent;
            BackColor = WorkspaceStyle.Paper;
            Font = WorkspaceStyle.Face(10, false);
            ClientSize = new Size(980, 570);
            MinimumSize = new Size(730, 390);
            var title = WorkspaceStyle.Caption("Read-only grid", 16, WorkspaceStyle.Ink);
            title.SetBounds(18, 10, 230, 40);
            count.SetBounds(252, 10, 680, 40);
            count.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            var label = WorkspaceStyle.Caption("Filter", 10, WorkspaceStyle.Ink);
            label.SetBounds(18, 62, 60, 30);
            search.SetBounds(80, 64, 550, 30);
            search.Anchor = count.Anchor;
            search.AccessibleName = "Filter visible columns";
            WorkspaceStyle.Style(columns, "Columns", false);
            WorkspaceStyle.Style(export, "Export to Excel", true);
            columns.SetBounds(646, 56, 136, 40);
            export.SetBounds(794, 56, 168, 40);
            columns.Anchor = export.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            columns.Click += delegate { ChooseColumns(); };
            export.Click += delegate { Export(); };
            table.SetBounds(18, 112, 944, 438);
            table.Anchor = count.Anchor | AnchorStyles.Bottom;
            table.AutoGenerateColumns = false;
            table.AllowUserToAddRows = table.AllowUserToDeleteRows = false;
            table.ReadOnly = table.VirtualMode = table.AllowUserToOrderColumns = true;
            table.RowHeadersVisible = false;
            table.RowTemplate.Height = 30;
            table.ColumnHeadersHeight = 42;
            table.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            table.AlternatingRowsDefaultCellStyle.BackColor = WorkspaceStyle.Paper;
            ErpTheme.StyleGrid(table);
            for (int i = 0; i < headers.Count; i++)
                table.Columns.Add(new DataGridViewTextBoxColumn { Name = "C" + i, HeaderText = headers[i],
                    Width = Math.Max(130, Math.Min(300, TextRenderer.MeasureText(headers[i], Font).Width + 40)),
                    SortMode = DataGridViewColumnSortMode.Programmatic });
            table.CellValueNeeded += delegate(object sender, DataGridViewCellValueEventArgs e)
            {
                if (e.RowIndex >= 0 && e.RowIndex < shown.Count && e.ColumnIndex >= 0) e.Value = shown[e.RowIndex][e.ColumnIndex];
            };
            table.ColumnHeaderMouseClick += delegate(object sender, DataGridViewCellMouseEventArgs e)
            {
                if (e.ColumnIndex < 0 || e.Button != MouseButtons.Left) return;
                descending = sort == e.ColumnIndex && !descending;
                sort = e.ColumnIndex;
                RefreshRows();
            };
            Controls.AddRange(new Control[] { search, columns, export, title, count, label, table });
            ModuleWorkspace.StyleUtility(this);
            search.TextChanged += delegate { RefreshRows(); };
            RefreshRows();
        }

        private int[] VisibleColumns()
        {
            return table.Columns.Cast<DataGridViewColumn>().Where(c => c.Visible)
                .OrderBy(c => c.DisplayIndex).Select(c => c.Index).ToArray();
        }

        private void ChooseColumns()
        {
            using (var dialog = new Form { Text = "Choose columns", ClientSize = new Size(380, 430),
                StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false, MinimizeBox = false, Font = Font })
            {
                var list = new CheckedListBox { CheckOnClick = true };
                list.SetBounds(14, 14, 352, 350);
                for (int i = 0; i < headers.Count; i++) list.Items.Add(headers[i], table.Columns[i].Visible);
                var apply = new Button { DialogResult = DialogResult.OK };
                WorkspaceStyle.Style(apply, "Apply", true);
                apply.SetBounds(226, 376, 140, 38);
                var all = new Button();
                WorkspaceStyle.Style(all, "Select all", false);
                all.SetBounds(14, 376, 140, 38);
                all.Click += delegate { for (int i = 0; i < headers.Count; i++) list.SetItemChecked(i, true); };
                list.ItemCheck += delegate(object sender, ItemCheckEventArgs e)
                {
                    if (e.NewValue == CheckState.Unchecked && list.CheckedItems.Count == 1) e.NewValue = CheckState.Checked;
                };
                dialog.Controls.AddRange(new Control[] { list, all, apply });
                ModuleWorkspace.StyleUtility(dialog);
                if (dialog.ShowDialog(this) != DialogResult.OK || list.CheckedItems.Count == 0) return;
                foreach (int index in list.CheckedIndices) table.Columns[index].Visible = true;
                for (int i = 0; i < headers.Count; i++) table.Columns[i].Visible = list.GetItemChecked(i);
                if (sort >= 0 && !table.Columns[sort].Visible) sort = -1;
                RefreshRows();
            }
        }

        private void RefreshRows()
        {
            var indices = VisibleColumns();
            string term = search.Text.Trim();
            var rows = source.Where(row => term.Length == 0 ||
                indices.Any(i => row[i].IndexOf(term, StringComparison.CurrentCultureIgnoreCase) >= 0)).ToList();
            if (sort >= 0)
            {
                decimal number;
                DateTime date;
                var values = rows.Select(row => row[sort]).Where(v => !String.IsNullOrWhiteSpace(v)).ToList();
                bool numeric = values.All(v => Decimal.TryParse(v, out number));
                bool dates = !numeric && values.All(v => DateTime.TryParse(v, out date));
                Func<string[], IComparable> key = delegate(string[] row)
                {
                    string value = row[sort];
                    if (String.IsNullOrWhiteSpace(value)) return null;
                    if (numeric) return Decimal.Parse(value);
                    if (dates) return DateTime.Parse(value, CultureInfo.CurrentCulture);
                    return value;
                };
                rows = (descending ? rows.OrderByDescending(key) : rows.OrderBy(key)).ToList();
            }
            shown = rows;
            table.RowCount = shown.Count;
            foreach (DataGridViewColumn c in table.Columns)
                c.HeaderCell.SortGlyphDirection = c.Index != sort ? SortOrder.None : descending ? SortOrder.Descending : SortOrder.Ascending;
            table.Invalidate();
            count.Text = shown.Count + " of " + source.Count + " rows   ·   Click a header to sort or drag to reorder";
            export.Enabled = shown.Count > 0;
        }

        private void Export()
        {
            using (var save = new SaveFileDialog { Filter = "Excel workbook (*.xlsx)|*.xlsx", DefaultExt = "xlsx",
                FileName = "ISmart-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".xlsx", OverwritePrompt = true })
            {
                if (save.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    UseWaitCursor = true;
                    GridWorkbook.Save(save.FileName, headers, shown, VisibleColumns());
                    count.Text = "Exported " + shown.Count + " rows to " + System.IO.Path.GetFileName(save.FileName);
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Excel export failed"); }
                finally { UseWaitCursor = false; }
            }
        }
    }
}
