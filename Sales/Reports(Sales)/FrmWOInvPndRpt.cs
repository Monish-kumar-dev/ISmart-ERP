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
    public partial class FrmWOInvPndRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();        
        DataSet DS = new DataSet();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DT = new DataTable();
        DataSet ds = new DataSet();
        

        public FrmWOInvPndRpt()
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
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,Tbl_CustPo1Hd b where a.LocationCode=b.LocationCode and b.AccYear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":
                        
                        if (TxtLocationCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,A.CustomerName from ViwWoInvBal A where A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "A.CustomerCode", "A.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,A.CustomerName from ViwWoInvBal A where A.LocationCode='" + TxtLocationCode.Text + "' and A.PartNo='" + TxtItemCode.Text + "'", "Supplier", "A.CustomerCode", "A.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "Item":                        
                        if (TxtLocationCode.Text != "" && TxtCustName.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.PartNo,A.PartName,B.CustomerPartNo FROM ViwWoInvBal A,Tbl_ItemHd B where A.PartNo=B.ItemCode and A.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.PartNo", "A.PartName", this, "where", "Part Code", "Part Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtCustName.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.PartNo,A.PartName,B.CustomerPartNo FROM ViwWoInvBal A,Tbl_ItemHd B where A.PartNo=B.ItemCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.CustomerName='" + TxtCustName.Text + "'", "Item", "A.PartNo", "A.PartName", this, "where", "Part Code", "Part Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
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
                        //GrdPOFlx.Rows = 1;
                        break;

                    case "Supplier":
                        TxtCustName.Text = FrmView.ListSubVar;
                        //GrdPOFlx.Rows = 1;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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
                    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPOFlx.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdPOFlx.Tree.Column = 0;
                    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdPOFlx.Cols - 1, true);
                    if (CmbType.Text == "Pending")
                    {
                        SupplierPOProcess();
                    }
                    else
                    {
                       SummaryReport();
                    }
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                    GrdPOFlx.AutoSizeCols();
                    //GrdPOFlx.set_ColWidth(4, 225);  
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

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //_flex.SetDataBinding(null, string.Empty);
            //ds.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtCustName.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            GrdPOFlx.Rows = 1;
            CmbType.Text = "Pending";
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
           // DataSet DS = new DataSet();

            //DS = BL.SelectWOInvPnd(TxtLocationCode.Text, TxtCustName.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess");
            //if (DS.Tables[0].Rows.Count > 0)
            //{
            //    GrdPOFlx.Rows = 1;
            //    GrdPOFlx.Cols = 15;
            //    GrdPOFlx.FrozenCols = 2;
            //    //GrdPOFlx[0, 0] = "Work Order No";
            //    //GrdPOFlx[0, 1] = "Work Order Date";
            //    //GrdPOFlx[0, 2] = "Customer Code";
            //    //GrdPOFlx[0, 3] = "Customer Name";
            //    //GrdPOFlx[0, 4] = "Customer Work Order No";
            //    //GrdPOFlx[0, 5] = "Customer Work Order Date";
            //    //GrdPOFlx[0, 6] = "Part Code";
            //    //GrdPOFlx[0, 7] = "Part Name";
            //    //GrdPOFlx[0, 8] = "Customer Part No";
            //    //GrdPOFlx[0, 9] = "WO Qty";
            //    //GrdPOFlx[0, 10] = "Invoice Qty";
            //    //GrdPOFlx[0, 11] = "Bal Quantity";
            //    //GrdPOFlx[0, 12] = "Rate";
            //    //GrdPOFlx[0, 13] = "Uom";
            //    GrdPOFlx[0, 0] = "SINO";
            //    GrdPOFlx[0, 1] = "Work Order No";
            //    GrdPOFlx[0, 2] = "Work Order Date";
            //    GrdPOFlx[0, 3] = "Customer Code";
            //    GrdPOFlx[0, 4] = "Customer Name";
            //    GrdPOFlx[0, 5] = "Customer Work Order No";
            //    GrdPOFlx[0, 6] = "Customer Work Order Date";
            //    GrdPOFlx[0, 7] = "Part Code";
            //    GrdPOFlx[0, 8] = "Part Name";
            //    GrdPOFlx[0, 9] = "Customer Part No";
            //    GrdPOFlx[0, 10] = "WO Qty";
            //    GrdPOFlx[0, 11] = "Invoice Qty";
            //    GrdPOFlx[0, 12] = "Bal Quantity";
            //    GrdPOFlx[0, 13] = "Rate";
            //    GrdPOFlx[0, 14] = "UOM";

            //    GrdPOFlx.OutlineCol = 0;
            //    GrdPOFlx.set_ColWidth(0, 220);

            //    //GrdPOFlx.DataSource = DS.Tables[0];
            //    Double InvQty = 0.00, BalQty = 0.00, WoQty = 0.00;
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

            //       // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 0] = DS.Tables[0].Rows[i]["WoNo"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 5] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[i]["PartNo"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 8] = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[0].Rows[i]["WOQty"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[i]["InvQty"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["Qty"].ToString();
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 12] = SW.SWGet_Name("Rate", "ViwWoAmd", "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        //GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[0].Rows[i]["UOM"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = i + 1; // SINO
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["WoNo"].ToString(); // Work Order No
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy"); // Work Order Date
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[i]["WOQty"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["InvQty"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[0].Rows[i]["Qty"].ToString(); // Bal Quantity
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 13] = SW.SWGet_Name("Rate", "ViwWoAmd", "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[0].Rows[i]["UOM"].ToString();

            //        InvQty = InvQty +Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"].ToString());
            //        WoQty = WoQty + Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"].ToString());
            //        BalQty = BalQty + Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"].ToString());
            //    }
            //    //GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
            //    //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //    //GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
            //    //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = WoQty.ToString();
            //    //GrdPOFlx[GrdPOFlx.Rows - 1, 10] = InvQty.ToString();
            //    //GrdPOFlx[GrdPOFlx.Rows - 1, 11] = BalQty.ToString();
            //    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
            //   // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = WoQty.ToString();     // WO Qty
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = InvQty.ToString();    // Invoice Qty
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = BalQty.ToString();    // Bal Quantity

            //}
            DataSet DS = BL.SelectWOInvPnd(
    TxtLocationCode.Text,
    TxtCustName.Text,
    TxtFrom.Text,
    TxtTo.Text,
    TxtItemCode.Text,
    MdlAuto.StrAccYear,
    "BtnProcess"
);

            if (DS.Tables[0].Rows.Count > 0)
            {
                // Setup Grid
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 15;
                GrdPOFlx.FrozenCols = 2;

                // Header Row
                GrdPOFlx[0, 0] = "SINO";
                GrdPOFlx[0, 1] = "Work Order No";
                GrdPOFlx[0, 2] = "Work Order Date";
                GrdPOFlx[0, 3] = "Customer Code";
                GrdPOFlx[0, 4] = "Customer Name";
                GrdPOFlx[0, 5] = "Customer Work Order No";
                GrdPOFlx[0, 6] = "Customer Work Order Date";
                GrdPOFlx[0, 7] = "Part Code";
                GrdPOFlx[0, 8] = "Part Name";
                GrdPOFlx[0, 9] = "Customer Part No";
                GrdPOFlx[0, 10] = "WO Qty";
                GrdPOFlx[0, 11] = "Invoice Qty";
                GrdPOFlx[0, 12] = "Bal Quantity";
                GrdPOFlx[0, 13] = "Rate";
                GrdPOFlx[0, 14] = "UOM";

                // Column width
                GrdPOFlx.set_ColWidth(0, 220);

                double InvQty = 0.0, BalQty = 0.0, WoQty = 0.0;

                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdPOFlx.Rows++;

                    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = i + 1;
                    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[i]["WOQty"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["InvQty"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 13] = SW.SWGet_Name("Rate", "ViwWoAmd", "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString());
                    GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[0].Rows[i]["UOM"].ToString();

                    InvQty += Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"]);
                    WoQty += Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"]);
                    BalQty += Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"]);
                }

                // Total Row
                GrdPOFlx.Rows++;
                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                GrdPOFlx[GrdPOFlx.Rows - 1, 10] = WoQty.ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 11] = InvQty.ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 12] = BalQty.ToString();
            }

        }


        private void SummaryReport()
        {
            //DataSet DS = new DataSet();

            //DS = BL.SelectWOInvPnd(TxtLocationCode.Text, TxtCustName.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcessSummary");
            //if (DS.Tables[0].Rows.Count > 0)
            //{
            //    GrdPOFlx.Rows = 1;
            //    GrdPOFlx.Cols = 15;
            //    GrdPOFlx.FrozenCols = 2;
               
            //    GrdPOFlx[0, 0] = "SINo";
            //    GrdPOFlx[0, 1] = "Work Order No";
            //    GrdPOFlx[0, 2] = "Work Order Date";
            //    GrdPOFlx[0, 3] = "Customer Code";
            //    GrdPOFlx[0, 4] = "Customer Name";
            //    GrdPOFlx[0, 5] = "Customer Work Order No";
            //    GrdPOFlx[0, 6] = "Customer Work Order Date";
            //    GrdPOFlx[0, 7] = "Part Code";
            //    GrdPOFlx[0, 8] = "Part Name";
            //    GrdPOFlx[0, 9] = "Customer Part No";
            //    GrdPOFlx[0, 10] = "WO Qty";
            //    GrdPOFlx[0, 11] = "Invoice Qty";
            //    GrdPOFlx[0, 12] = "Bal Quantity";
            //    GrdPOFlx[0, 13] = "Rate";
            //    GrdPOFlx[0, 14] = "UOM";

            //    GrdPOFlx.OutlineCol = 0;
            //    GrdPOFlx.set_ColWidth(0, 220);

            //    GrdPOFlx.DataSource = DS.Tables[0];
            //    Double InvQty = 0.00, BalQty = 0.00, WoQty = 0.00;
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

            //        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = i + 1;
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 1] = DS.Tables[0].Rows[i]["WoNo"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 5] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[0].Rows[i]["PartNo"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 8] = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[0].Rows[i]["WOQty"].ToString();
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[0].Rows[i]["InvQty"].ToString();

            //        if (Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"].ToString()) != 0.00)
            //        {
            //            GrdPOFlx[GrdPOFlx.Rows - 1, 11] = (Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"].ToString())).ToString();
            //            if (Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"].ToString()) != 0.00)
            //            {
            //                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightBlue);
            //            }
            //            else
            //            {
            //                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightCoral);
            //            }
            //        }
            //        else
            //        {
            //            GrdPOFlx[GrdPOFlx.Rows - 1, 11] = "0.00";
            //            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightCoral);
            //        }
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 12] = SW.SWGet_Name("Rate", "ViwWoAmd", "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString());
            //        GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[0].Rows[i]["UOM"].ToString();
            //        InvQty = InvQty + Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"].ToString());
            //        WoQty = WoQty + Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"].ToString());
            //        BalQty = BalQty + Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"].ToString());
            //    }
            //    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
            //    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
            //    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = WoQty.ToString();
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = InvQty.ToString();
            //    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = BalQty.ToString();
            //}
            DataSet DS = new DataSet();

            DS = BL.SelectWOInvPnd(TxtLocationCode.Text, TxtCustName.Text,
                                   TxtFrom.Text, TxtTo.Text, TxtItemCode.Text,
                                   MdlAuto.StrAccYear, "BtnProcessSummary");

            if (DS.Tables[0].Rows.Count > 0)
            {
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 15;
                GrdPOFlx.FrozenCols = 2;

                // HEADER
                GrdPOFlx[0, 0] = "SINo";
                GrdPOFlx[0, 1] = "Work Order No";
                GrdPOFlx[0, 2] = "Work Order Date";
                GrdPOFlx[0, 3] = "Customer Code";
                GrdPOFlx[0, 4] = "Customer Name";
                GrdPOFlx[0, 5] = "Customer Work Order No";
                GrdPOFlx[0, 6] = "Customer Work Order Date";
                GrdPOFlx[0, 7] = "Part Code";
                GrdPOFlx[0, 8] = "Part Name";
                GrdPOFlx[0, 9] = "Customer Part No";
                GrdPOFlx[0, 10] = "WO Qty";
                GrdPOFlx[0, 11] = "Invoice Qty";
                GrdPOFlx[0, 12] = "Bal Quantity";
                GrdPOFlx[0, 13] = "Rate";
                GrdPOFlx[0, 14] = "UOM";

                GrdPOFlx.set_ColWidth(0, 220);

                double InvQty = 0.00, BalQty = 0.00, WoQty = 0.00;

                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                    int r = GrdPOFlx.Rows - 1;

                    GrdPOFlx[r, 0] = i + 1;
                    GrdPOFlx[r, 1] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                    GrdPOFlx[r, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    GrdPOFlx[r, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdPOFlx[r, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdPOFlx[r, 5] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
                    GrdPOFlx[r, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                    GrdPOFlx[r, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPOFlx[r, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
                    GrdPOFlx[r, 9] = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode",
                                                   DS.Tables[0].Rows[i]["PartNo"].ToString());
                    GrdPOFlx[r, 10] = DS.Tables[0].Rows[i]["WOQty"].ToString();
                    GrdPOFlx[r, 11] = DS.Tables[0].Rows[i]["InvQty"].ToString();

                    // Bal qty = WO - Invoice
                    double wo = Convert.ToDouble(DS.Tables[0].Rows[i]["WOQty"]);
                    double inv = Convert.ToDouble(DS.Tables[0].Rows[i]["InvQty"]);
                    double bal = wo - inv;

                    GrdPOFlx[r, 12] = bal.ToString();

                    // COLOR
                    if (bal != 0)
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor,
                                          r, 0, r, GrdPOFlx.Cols - 1, Color.LightBlue);
                    else
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor,
                                          r, 0, r, GrdPOFlx.Cols - 1, Color.LightCoral);

                    GrdPOFlx[r, 13] = SW.SWGet_Name("Rate", "ViwWoAmd", "PartNo",
                                                   DS.Tables[0].Rows[i]["PartNo"].ToString());
                    GrdPOFlx[r, 14] = DS.Tables[0].Rows[i]["UOM"].ToString();

                    // TOTALS
                    InvQty += inv;
                    WoQty += wo;
                    BalQty += bal;
                }

                // ADD TOTAL ROW
                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                int tr = GrdPOFlx.Rows - 1;

                GrdPOFlx[tr, 0] = "Total:";
                GrdPOFlx[tr, 10] = WoQty.ToString();
                GrdPOFlx[tr, 11] = InvQty.ToString();
                GrdPOFlx[tr, 12] = BalQty.ToString();
            }

        }

        private void FrmWOInvPndRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmWOInvPndRpt_Load(object sender, EventArgs e)
        {
            _POSummFlex.Styles.Add("Data");
            _POSummFlex.BackColor = SystemColors.Info;
            _POSummFlex.ForeColor = SystemColors.InfoText;
            _POSummFlex.Styles.Add("SourceNode");
            _POSummFlex.BackColor = Color.White;
            CmbType.Text = "Pending";
        }

        private void FrmWOInvPndRpt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WOInvPndRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_HideSelectionChanged(object sender, EventArgs e)
        {

        }
    }
}
