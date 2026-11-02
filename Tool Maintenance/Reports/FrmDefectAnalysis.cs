using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;



namespace SWOT_MFG
{
    public partial class FrmDefectAnalysis : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        public FrmDefectAnalysis()
        {
            InitializeComponent();
        }

        public void CallSearch(String _stropt)
        {
            try
            {
                switch (_stropt)
                {

                    case "Itemcode":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from ViwRejectionItem a,ViwItemAllDetails b where a.ItemCode=b.ItemCode", "Itemcode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                case "Itemcode":
                    TxtItemcode.Text = FrmView.listvar;
                    break;

            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtItemcode.Clear();
            CmpDefect.SelectedIndex = -1;
            FlexProcess.Rows = 1;
            TxtItemcode.Clear();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

               if (TxtLocationName.Text != "")
               {
                dt = BL.DefectAnalysis(TxtItemcode.Text, TxtFrom.Text, TxtTo.Text, CmpDefect.Text, "Detailed", TxtLocationName.Text);
                FlexProcess.Cols = 0;
                FlexProcess.Rows = 1;
                FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                FlexProcess.Cols = 7;
                Random rnd = new Random();
                FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                FlexProcess.AutoSizeCols();

                FlexProcess[0, 0] = "SI.No";
                FlexProcess[0, 1] = "Part Name";
                FlexProcess[0, 2] = "Customer Part No";
                FlexProcess[0, 3] = "Rejection Qty";
                FlexProcess[0, 4] = "Desp Qty";
                FlexProcess[0, 5] = "PPM";
                FlexProcess[0, 6] = "Cost of Rejection";

                FlexProcess.set_ColWidth(0, 100);
                FlexProcess.set_ColWidth(1, 500);
                FlexProcess.set_ColWidth(2, 150);
                FlexProcess.set_ColWidth(3, 100);
                FlexProcess.set_ColWidth(4, 100);
                FlexProcess.set_ColWidth(5, 150);
                FlexProcess.set_ColWidth(6, 200);

                double RejQty = 0;
                Double DespQty = 0;
                Double PPM = 0;
                Double CostofRejc = 0;
                if (dt.Rows.Count > 0)
                {
                    for (int j = 0; j < dt.Rows.Count; j++)
                    {

                        FlexProcess.Rows += 1;
                        FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                        FlexProcess[FlexProcess.Rows - 1, 1] = dt.Rows[j]["ItemName"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 2] = dt.Rows[j]["CustomerPartNo"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = Math.Round(Convert.ToDouble(dt.Rows[j]["RejQty"].ToString()),0);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Convert.ToDouble(dt.Rows[j]["DespQty"].ToString()),0);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Convert.ToDouble(dt.Rows[j]["PPM"].ToString()),0);
                        FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Convert.ToDouble(dt.Rows[j]["CostofRejc"].ToString()),0);

                        RejQty = RejQty + Convert.ToDouble(dt.Rows[j]["RejQty"].ToString());
                        DespQty = DespQty + Convert.ToDouble(dt.Rows[j]["DespQty"].ToString());
                        PPM = PPM + Convert.ToDouble(dt.Rows[j]["PPM"].ToString());
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 1, FlexProcess.Rows - 1, 2, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                        CostofRejc = CostofRejc + Convert.ToDouble(dt.Rows[j]["CostofRejc"].ToString());
                    }
                    FlexProcess.Rows = FlexProcess.Rows + 1;
                    FlexProcess[FlexProcess.Rows - 1, 0] = "line Rejectioc Qty :";
                    FlexProcess[FlexProcess.Rows - 1, 1] = "line Rejectioc Qty :";
                    FlexProcess[FlexProcess.Rows - 1, 2] = "line Rejectioc Qty :";
                    FlexProcess[FlexProcess.Rows - 1, 3] = "line Rejectioc Qty :";
                    FlexProcess[FlexProcess.Rows - 1, 4] = "line Rejectioc Qty :";
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 4, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                    FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(RejQty, 2);
                    FlexProcess[FlexProcess.Rows - 1, 6] = "Nos";
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 6, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                    FlexProcess.Rows = FlexProcess.Rows + 1;
                    FlexProcess[FlexProcess.Rows - 1, 0] = "Total Despatch Quantity :";
                    FlexProcess[FlexProcess.Rows - 1, 1] = "Total Despatch Quantity :";
                    FlexProcess[FlexProcess.Rows - 1, 2] = "Total Despatch Quantity :";
                    FlexProcess[FlexProcess.Rows - 1, 3] = "Total Despatch Quantity :";
                    FlexProcess[FlexProcess.Rows - 1, 4] = "Total Despatch Quantity :";
                    FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 4, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(DespQty, 2);
                    FlexProcess[FlexProcess.Rows - 1, 6] = "Nos";
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 6, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                    FlexProcess.Rows = FlexProcess.Rows + 1;
                    FlexProcess[FlexProcess.Rows - 1, 0] = "Total PPM :";
                    FlexProcess[FlexProcess.Rows - 1, 1] = "Total PPM :";
                    FlexProcess[FlexProcess.Rows - 1, 2] = "Total PPM :";
                    FlexProcess[FlexProcess.Rows - 1, 3] = "Total PPM :";
                    FlexProcess[FlexProcess.Rows - 1, 4] = "Total PPM :";
                    FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 4, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(((RejQty) / (DespQty)) * 1000000, 2);
                    FlexProcess[FlexProcess.Rows - 1, 6] = "PPM";
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 6, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                    FlexProcess.Rows = FlexProcess.Rows + 1;
                    FlexProcess[FlexProcess.Rows - 1, 0] = "Line Cost Of Rejection :";
                    FlexProcess[FlexProcess.Rows - 1, 1] = "Line Cost Of Rejection :";
                    FlexProcess[FlexProcess.Rows - 1, 2] = "Line Cost Of Rejection :";
                    FlexProcess[FlexProcess.Rows - 1, 3] = "Line Cost Of Rejection :";
                    FlexProcess[FlexProcess.Rows - 1, 4] = "Line Cost Of Rejection :";
                    FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 4, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(CostofRejc, 2);
                    FlexProcess[FlexProcess.Rows - 1, 6] = "Rs.";
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 6, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                    
                }
                else
                {
                    MessageBox.Show("No Record Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    
                }
            }
               else
               {
                   MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                   return;
               }


                      

        }

        private void FrmBankStockStatement1_Load(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            TxtFrom.Text = startdate.ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                CallSearch("Itemcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
           
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("Itemcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
                FrmV.Show(this);
                e.Handled = true;
            }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        //if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtFrom.Text), "From Date") == false)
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

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            

           
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtLocationName_Leave(object sender, EventArgs e)
        {
        
        }

        private void TxtLocationName_DoubleClick_1(object sender, EventArgs e)
        {
             CallSearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
            FrmV.Show(this);
        
        }

        private void TxtLocationName_Enter_1(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtLocationName_Leave_1(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void TxtLocationName_KeyDown_1(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DefectAnalysis");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

      
    }
}
