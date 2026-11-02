using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmSchDesRpt : Form
    {
        string CurrentData = "";
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();        
        DataSet DS = new DataSet();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DT = new DataTable();
        DataSet ds = new DataSet();
        

        public FrmSchDesRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,Tbl_SchMonthHd b where a.LocationCode=b.LocationCode and b.AccYear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":
                        
                        if (TxtLocationCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,A.CustomerName from ViwSchDesPnd A where A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "A.CustomerCode", "A.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,A.CustomerName from ViwSchDesPnd A where A.LocationCode='" + TxtLocationCode.Text + "' and A.PartCode='" + TxtItemCode.Text + "'", "Supplier", "A.CustomerCode", "A.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "Item":                        
                        if (TxtLocationCode.Text != "" && TxtCustName.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.PartCode,A.PartName,B.CustomerPartNo FROM ViwSchDesPnd A,Tbl_ItemHd B where A.PartCode=B.ItemCode and A.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.PartCode", "A.PartName", this, "where", "Part Code", "Part Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtCustName.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.PartCode,A.PartName,B.CustomerPartNo FROM ViwSchDesPnd A,Tbl_ItemHd B where A.PartCode=B.ItemCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.CustomerCode='" + TxtCustName.Text + "'", "Item", "A.PartCode", "A.PartName", this, "where", "Part Code", "Part Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //GrdPOFlx.DataSource = null;
                        //GrdPOFlx.Rows = 1;
                        break;

                    case "Supplier":
                        TxtCustName.Text = FrmView.listvar;
                        textBox1.Text = FrmView.ListSubVar;
                        //GrdPOFlx.DataSource = null;
                        //GrdPOFlx.Rows = 1;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        //GrdPOFlx.DataSource = null;
                        //GrdPOFlx.Rows = 1;
                        lblHelp.Visible = false;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BindSubtots()
        {
            this._POSummFlex.DataSource = DT;
            this._POSummFlex.Tree.Column = 1;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label3, lblHelp, 0);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtCustName, lblHelp, 0);
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                }
                else
                {
                    TxtCustName.Clear();
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtCustName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }
        
        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (CmbType.Text == "")
                    {
                        MessageBox.Show("Type should not be empty");
                        return;
                    }

                    if (CmbType.Text == "General")
                    {
                        GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPOFlx.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdPOFlx.Tree.Column = 0;
                        GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                        GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdPOFlx.Cols - 1, true);
                        SupplierPOProcess();
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                        GrdPOFlx.AutoSizeCols();
                        //GrdPOFlx.set_ColWidth(4, 225);  
                    }
                    else if (CmbType.Text == "Multi Level Report")
                    {
                        CurrentData = "Customer";
                        Process("Customer");
                    }
                }
                else
                {
                    MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                }
            }
             
            catch (Exception ex)
            {               
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Process(string Type)
        {
            DataSet Data = new DataSet();
            Data = BL.SelectSchDes1(TxtLocationCode.Text, TxtCustName.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "Level", Type);
            if (Data.Tables[0].Rows.Count > 0)
            {
                GrdPOFlx.DataSource = Data.Tables[0];
                GrdPOFlx[0, 0] = "SINO";
                SW.SWRowHeaderNoComp(GrdPOFlx);
                GrdPOFlx.AutoSizeCols();
            }
            else
            {
                GrdPOFlx.DataSource = null;
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //_flex.SetDataBinding(null, string.Empty);
            //ds.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtCustName.Clear();
            textBox1.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            GrdPOFlx.DataSource = null;
            GrdPOFlx.Rows = 1;
            CmbType.SelectedIndex = -1;
            //_flex.Rows.Count = 1;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPOFlx.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            _POSummFlex.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        // customize grid display to show selected columns, captions, formats, and data maps
        void _flex_SetupColumns(object sender, System.EventArgs e)
        {
            // get grid that was just bound
            C1FlexDataTree grid = sender as C1FlexDataTree;
            if (grid == null || grid.DataSource == null)
                return;

            // get source DataTable
            CurrencyManager cm = (CurrencyManager)BindingContext[grid.DataSource, grid.DataMember];
            DataTable dt = ((DataView)cm.List).Table;

            // apply custom column order, captions, format
            string[] columns = dt.ExtendedProperties["ShowColumns"] as string[];
            if (columns != null)
            {
                SetupColumns(grid, columns);
            }

            // apply custom data maps
            foreach (Column gridColumn in grid.Cols)
            {
                DataColumn dataColumn = dt.Columns[gridColumn.Name];
                if (dataColumn == null) continue;
                gridColumn.DataMap = dataColumn.ExtendedProperties["DataMap"] as IDictionary;
                if (gridColumn.DataMap != null)
                {
                    gridColumn.TextAlign = TextAlignEnum.LeftCenter;
                }
            }

            // all done, autosize to show mapped data
            if (grid.AutoResize)
            {
                grid.AutoSizeCols(12);
            }
        }

        void SetupColumns(C1FlexDataTree grid, string[] columns)
        {
            // initialize column position
            int position = grid.Cols.Fixed;

            // apply column information
            foreach (string s in columns)
            {
                // split column info (name, caption, format)
                string[] columnInfo = s.Split(',');
               Column column = grid.Cols[columnInfo[0].Trim()];
                if (column != null)
                {
                    column.Move(position);
                    position++;

                    // apply caption
                    if (columnInfo.Length > 1)
                        column.Caption = columnInfo[1].Trim();

                    // apply format
                    if (columnInfo.Length > 2)
                        column.Format = columnInfo[2].Trim();
                }
            }

            // hide all other columns
            for (int i = position; i < grid.Cols.Count; i++)
            {
                grid.Cols[i].Visible = false;
            }
        }

        private void SupplierPOProcess()
        {
            //DataSet DS = new DataSet();
            //double Rate, ScheduleQty, ScheduleValue, DespatchQty, DespatchValue, BalanceQty, BalanceValue;
            //ScheduleValue = 0.00; DespatchValue = 0.00; BalanceValue = 0.00;

            //DS = BL.SelectSchDes1(TxtLocationCode.Text, TxtCustName.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", "");
            //if (DS.Tables[0].Rows.Count > 0)
            //{
            //    GrdPOFlx.DataSource = null;
            //    GrdPOFlx.Rows = 1;
            //    GrdPOFlx.Cols = 13;
            //    GrdPOFlx.FrozenCols = 2;
          
            //    GrdPOFlx[0, 0] = "SINO";
            //    GrdPOFlx[0, 1] = "Customer Code";
            //    GrdPOFlx[0, 2] = "Customer Name";
            //    GrdPOFlx[0, 3] = "Part Code";
            //    GrdPOFlx[0, 4] = "Part Name";
            //    GrdPOFlx[0, 5] = "Customer Part No";
            //    GrdPOFlx[0, 6] = "Rate";
            //    GrdPOFlx[0, 7] = "Schedule Qty";
            //    GrdPOFlx[0, 8] = "Schedule Value";
            //    GrdPOFlx[0, 9] = "Despatch Plan Qty";
            //    GrdPOFlx[0, 10] = "Despatch Plan Value";
            //    GrdPOFlx[0, 11] = "Balance Qty";
            //    GrdPOFlx[0, 12] = "Balance Value";

            //    GrdPOFlx.OutlineCol = 0;
            //    GrdPOFlx.set_ColWidth(0, 220);

            //    ////GrdPOFlx.DataSource = DS.Tables[0];

            //    //for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    //{
            //    //    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

            //    //    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    //    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                    
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["PartCode"].ToString();
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = SW.SWGet_Name("CustomerPartNo","Tbl_ItemHd","ItemCode",DS.Tables[0].Rows[i]["PartCode"].ToString());
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[0].Rows[i]["Rate"].ToString();
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[i]["ScheduleQty"].ToString();
            //    //    Rate = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 5]);
            //    //    ScheduleQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 6]);
            //    //    ScheduleValue = ScheduleQty * Rate;
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = Convert.ToDouble(ScheduleValue).ToString("0.00");
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[0].Rows[i]["DespatchQty"].ToString();
            //    //    DespatchQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 8]);
            //    //    DespatchValue = DespatchQty * Rate;
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = Convert.ToDouble(DespatchValue).ToString("0.00");
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[i]["BalanceQty"].ToString();
            //    //    BalanceQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 10]);
            //    //    BalanceValue = BalanceQty * Rate;
            //    //    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = Convert.ToDouble(BalanceValue).ToString("0.00");
            //    //}

            //    ////GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
            //    ////GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    ////GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //    ////GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
            //    ////GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[0]["ScheduleQty"].ToString();
            //    ////GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[0].Rows[0]["DespatchQty"].ToString();
            //    ////GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[0]["BalanceQty"].ToString();
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

            //        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

            //        // Fill columns
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = i + 1; // SINO
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["PartCode"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[i]["Rate"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["ScheduleQty"].ToString();

            //        // Calculations
            //         Rate = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 6]);
            //         ScheduleQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 7]);
            //         ScheduleValue = ScheduleQty * Rate;
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ScheduleValue.ToString("0.00");

            //        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[0].Rows[i]["DespatchQty"].ToString();
            //         DespatchQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 9]);
            //         DespatchValue = DespatchQty * Rate;
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DespatchValue.ToString("0.00");

            //        GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["BalanceQty"].ToString();
            //         BalanceQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 11]);
            //         BalanceValue = BalanceQty * Rate;
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = BalanceValue.ToString("0.00");
            //    }
            //    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
            //    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 7] =ScheduleValue.ToString();
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DespatchValue.ToString();
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = BalanceValue.ToString();

            //}
            DataSet DS = new DataSet();
            double Rate = 0, ScheduleQty = 0, ScheduleValue = 0;
            double TotalScheduleValue = 0, TotalDespatchValue = 0, TotalBalanceValue = 0;
            double DespatchQty = 0, DespatchValue = 0;
            double BalanceQty = 0, BalanceValue = 0;

            DS = BL.SelectSchDes1(TxtLocationCode.Text, TxtCustName.Text, TxtFrom.Text, TxtTo.Text,
                                  TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", "");

            if (DS.Tables[0].Rows.Count > 0)
            {
                // Grid initialization
                GrdPOFlx.DataSource = null;
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 13;
                GrdPOFlx.FrozenCols = 2;

                // Header row
                GrdPOFlx[0, 0] = "SINO";
                GrdPOFlx[0, 1] = "Customer Code";
                GrdPOFlx[0, 2] = "Customer Name";
                GrdPOFlx[0, 3] = "Part Code";
                GrdPOFlx[0, 4] = "Part Name";
                GrdPOFlx[0, 5] = "Customer Part No";
                GrdPOFlx[0, 6] = "Rate";
                GrdPOFlx[0, 7] = "Schedule Qty";
                GrdPOFlx[0, 8] = "Schedule Value";
                GrdPOFlx[0, 9] = "Despatch Plan Qty";
                GrdPOFlx[0, 10] = "Despatch Plan Value";
                GrdPOFlx[0, 11] = "Balance Qty";
                GrdPOFlx[0, 12] = "Balance Value";

                GrdPOFlx.OutlineCol = 0;
                GrdPOFlx.set_ColWidth(0, 220);


                // Fill rows
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdPOFlx.Rows++;

                    // Fill columns
                    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = i + 1;
                    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["PartCode"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["PartName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode",
                                                                    DS.Tables[0].Rows[i]["PartCode"].ToString());
                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[i]["Rate"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["ScheduleQty"].ToString();

                    // Calculations
                    Rate = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 6]);
                    ScheduleQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 7]);
                    ScheduleValue = ScheduleQty * Rate;

                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ScheduleValue.ToString("0.00");
                    TotalScheduleValue += ScheduleValue;


                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[0].Rows[i]["DespatchQty"].ToString();
                    DespatchQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 9]);
                    DespatchValue = DespatchQty * Rate;

                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DespatchValue.ToString("0.00");
                    TotalDespatchValue += DespatchValue;


                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["BalanceQty"].ToString();
                    BalanceQty = Convert.ToDouble(GrdPOFlx[GrdPOFlx.Rows - 1, 11]);
                    BalanceValue = BalanceQty * Rate;

                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = BalanceValue.ToString("0.00");
                    TotalBalanceValue += BalanceValue;
                }


                // ----------- TOTAL ROW ----------
                GrdPOFlx.Rows++;

                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                GrdPOFlx[GrdPOFlx.Rows - 1, 8] = TotalScheduleValue.ToString("0.00");
                GrdPOFlx[GrdPOFlx.Rows - 1, 10] = TotalDespatchValue.ToString("0.00");
                GrdPOFlx[GrdPOFlx.Rows - 1, 12] = TotalBalanceValue.ToString("0.00");
            }

        }

        private void FrmSchDesRpt_Load(object sender, EventArgs e)
        {
            _POSummFlex.Styles.Add("Data");
            _POSummFlex.BackColor = SystemColors.Info;
            _POSummFlex.ForeColor = SystemColors.InfoText;
            _POSummFlex.Styles.Add("SourceNode");
            _POSummFlex.BackColor = Color.White;
        }

        private void FrmSchDesRpt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSchDesRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdPOFlx.RowSel > 0)
            {
                if (CmbType.Text == "Multi Level Report")
                {
                    int Row = GrdPOFlx.RowSel;
                    if ((int)e.KeyCode == (int)Keys.Enter)
                    {
                        if (CurrentData == "Customer")
                        {
                            CurrentData = "Part";
                            TxtCustName.Text = Convert.ToString(GrdPOFlx[Row, 1]);
                            textBox1.Text = Convert.ToString(GrdPOFlx[Row, 2]);
                            Process(CurrentData);
                        }
                        else if (CurrentData == "Part")
                        {
                            CurrentData = "Plan";
                            TxtCustName.Text = Convert.ToString(GrdPOFlx[Row, 1]);
                            textBox1.Text = Convert.ToString(GrdPOFlx[Row, 2]);
                            TxtItemCode.Text = Convert.ToString(GrdPOFlx[Row, 3]);
                            Process(CurrentData);
                        }
                    }
                    else if ((int)e.KeyCode == (int)Keys.Back)
                    {
                        if (CurrentData == "Part")
                        {
                            CurrentData = "Customer";
                            TxtCustName.Clear();
                            textBox1.Clear();
                            TxtItemCode.Clear();
                            Process(CurrentData);
                        }
                        else if (CurrentData == "Plan")
                        {
                            CurrentData = "Part";
                            TxtItemCode.Clear();
                            Process(CurrentData);
                        }
                    }
                }
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SchDesRpt");
                    FrmV.Show(this);
                }
                else
                {
                    TxtItemCode.Clear();
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/03/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
    }
}
