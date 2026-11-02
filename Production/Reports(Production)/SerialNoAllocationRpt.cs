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
    public partial class SerialNoAllocationRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }
        public SerialNoAllocationRpt()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Jobcard":
                    SW.SWComSearch("SerialNoAllocationRptCallsearch", "Jobcard", "Jobcard", TxtLocCode.Text, txtItemCode.Text,MdlAuto.StrAccYear, "", "", "", "", "", "");
                    break;
                case "Location":
                    SW.SWComSearch("SerialNoAllocationRptCallsearch", "Location", "Location", txtJobCard.Text, txtItemCode.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, "", "", "", "", "");
                    break;
                case "ItemCode":
                    SW.SWComSearch("SerialNoAllocationRptCallsearch", "Itemcode", "ItemCode", TxtLocCode.Text, txtJobCard.Text, MdlAuto.StrAccYear, "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Jobcard":
                    txtJobCard.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    txtLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "ItemCode":
                    txtItemCode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }



        public void LoadReport()
        {
            try
            {
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    DataTable dtLoad = new DataTable();
                    dt = BL.SelectSerialNoAllocationRpt(MdlAuto.StrAccYear, txtJobCard.Text, txtItemCode.Text, TxtLocCode.Text, "BtnProcess");
                    //dtL1 = BL.SelectTradeReport(state.Text, "BtnProcess3", TxtFromDate.Text, TxtToDate.Text, "", DtAllocatetmp);
                    //dtLoad = BL.SelectTradeReport("", "SelectARD", "", "", "", DtAllocatetmp);


                    GrdSerial.Cols = 7;
                    GrdSerial.Rows = 1;
                    if (dt.Rows.Count > 0)
                    {
                        GrdSerial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdSerial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdSerial.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdSerial.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdSerial.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdSerial.AllowDragging = AllowDraggingEnum.Columns;
                        GrdSerial.AllowFreezing = AllowFreezingEnum.Both;
                        GrdSerial.AutoSizeCols();
                        GrdSerial[0, 0] = "JobCard No";
                        GrdSerial[0, 1] = "Item Code";
                        GrdSerial[0, 2] = "Item Name";
                        GrdSerial[0, 3] = "Allocation Qty";
                        GrdSerial[0, 4] = "Inspection Qty";
                        GrdSerial[0, 5] = "Serial No";
                        GrdSerial[0, 6] = "Pending Qty";
                     

                       
                        System.Globalization.CultureInfo language = new System.Globalization.CultureInfo("hi-IN");
                        InputLanguage.CurrentInputLanguage = InputLanguage.FromCulture(language);
                        // Set the Format of the respective Column to Currency
                        GrdSerial.AllowDragging = AllowDraggingEnum.Columns;

                        GrdSerial.OutlineCol = 0;
                        GrdSerial.set_ColWidth(0, 250);
                        GrdSerial.set_ColWidth(1, 150);
                        GrdSerial.set_ColWidth(2, 250);
                        GrdSerial.set_ColWidth(3, 100);
                        GrdSerial.set_ColWidth(4, 100);
                        GrdSerial.set_ColWidth(5, 150);
                        GrdSerial.set_ColWidth(6, 100);
                     

                        //*** Level One ***//
                        int j = 0;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            GrdSerial.Rows = GrdSerial.Rows + 1;
                            GrdSerial.set_IsSubtotal(GrdSerial.Rows - 1, true);
                            GrdSerial.set_RowOutlineLevel(GrdSerial.Rows - 1, 0);
                            GrdSerial[GrdSerial.Rows - 1, 0] = dt.Rows[i]["JobCardNo"].ToString();
                            GrdSerial[GrdSerial.Rows - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                            GrdSerial[GrdSerial.Rows - 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            GrdSerial[GrdSerial.Rows - 1, 3] = dt.Rows[i]["AllocationQty"].ToString();
                            GrdSerial[GrdSerial.Rows - 1, 4] = dt.Rows[i]["InspQty"].ToString();
                            GrdSerial[GrdSerial.Rows - 1, 6] = Convert.ToString(Convert.ToDouble(dt.Rows[i]["AllocationQty"].ToString()) - Convert.ToDouble(dt.Rows[i]["InspQty"].ToString()));
                            dtL1 = BL.SelectSerialNoAllocationRpt("",dt.Rows[i]["JobCardNo"].ToString(), dt.Rows[i]["ItemCode"].ToString() , "", "BtnProcess1");
                            GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdSerial.Rows - 1, 0, GrdSerial.Rows - 1, GrdSerial.Cols - 1, true);
                            GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSerial.Rows - 1, 0, GrdSerial.Rows - 1, GrdSerial.Cols - 1, Color.LightCoral);
                            GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdSerial.Rows - 1, 0, GrdSerial.Rows - 1, GrdSerial.Cols - 1, Color.Black);
                            if (dtL1.Rows.Count > 0)
                            {                                
                                for (int k = 0; k < dtL1.Rows.Count; k++)
                                {
                                    if (dt.Rows[i]["JobCardNo"].ToString() == dtL1.Rows[k]["JobCardNo"].ToString() && dt.Rows[i]["ItemCode"].ToString() == dtL1.Rows[k]["ItemCode"].ToString())
                                    {
                                        GrdSerial.Rows = GrdSerial.Rows + 1;
                                        GrdSerial.set_IsSubtotal(GrdSerial.Rows - 1, false);
                                        GrdSerial[GrdSerial.Rows - 1, 5] = dtL1.Rows[k]["SerialNo"].ToString();                                   
                                    }
                                    GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdSerial.Rows - 1, 0, GrdSerial.Rows - 1, GrdSerial.Cols - 1, true);
                                    GrdSerial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdSerial.Rows - 1, 0, GrdSerial.Rows - 1, GrdSerial.Cols - 1, Color.DarkBlue);
                                    //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                                }
                              
                            }
                        }
                        j++;
                    }

                    for (int i = 1; i < GrdSerial.Rows - 1; i++)
                    {
                        if (GrdSerial.get_IsSubtotal(i) != true)
                        {
                            GrdSerial.set_IsCollapsed(i, true);
                        }
                    }

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
            FrmV.ShowDialog(this);
        }

        private void txtItemName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
            FrmV.ShowDialog(this);
        }

        private void txtJobCard_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Jobcard");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
            FrmV.ShowDialog(this);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport();
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtItemName_Enter(object sender, EventArgs e)
        {
            lblitem.Visible = true;
        }

        private void txtItemName_Leave(object sender, EventArgs e)
        {
            lblitem.Visible = false;
        }

        private void txtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtJobCard_Enter(object sender, EventArgs e)
        {
            lbljob.Visible = true;  
        }

        private void txtJobCard_Leave(object sender, EventArgs e)
        {
            lbljob.Visible = false;
        }

        private void txtJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Jobcard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Jobcard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SerialNoAllocation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdSerial.Rows = 1;
            GrdSerial.Rows = 0;
            txtItemCode.Clear();
            txtItemName.Clear();
            txtJobCard.Clear();
            TxtLocCode.Clear();
            txtLocName.Clear();
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, txtLocName);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSerial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdSerial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdSerial.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void SerialNoAllocationRpt_Load(object sender, EventArgs e)
        {
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, txtLocName);
            }
        }









    }
}
