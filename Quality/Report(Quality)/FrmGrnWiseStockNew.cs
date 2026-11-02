using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmGrnWiseStockNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        DataTable dt = new DataTable();
        public FrmGrnWiseStockNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmGRNGateInwardPendRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmGRNGateInwardPendRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGRNGateInwardPendRpt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {

                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location" :
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation c where a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ItemCode":
                    if (cmbType.Text != "" && cmbType.Text != null)
                    {
                        if (cmbType.Text == "SH")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.Itemname from Tbl_ItemStock a, Tbl_ItemHd b where a.itemcode=b.ItemCode and b.SubGroup='SH' ", "ItemCode", "a.ItemCode", "b.Itemname", this, "where", "Item Code", "Item name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (cmbType.Text == "ST")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.Itemname from Tbl_ItemStock a, Tbl_ItemHd b where a.itemcode=b.ItemCode and b.SubGroup='ST'", "ItemCode", "a.ItemCode", "b.Itemname", this, "where", "Item Code", "Item name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (cmbType.Text == "BL")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.Itemname from Tbl_ItemStock a, Tbl_ItemHd b where a.itemcode=b.ItemCode and b.SubGroup='BL' ", "ItemCode", "a.ItemCode", "b.Itemname", this, "where", "Item Code", "Item name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.Itemname from Tbl_ItemStock a, Tbl_ItemHd b where a.itemcode=b.ItemCode ", "ItemCode", "a.ItemCode", "b.Itemname", this, "where", "Item Code", "Item name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select  type");
                        return;
                    }

                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {  
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;

                case "ItemCode":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                            
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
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
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexGRNInward.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexGRNInward.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexGRNInward.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);            
            dt.Rows.Clear();
            FlexGRNInward.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
                if (cmbType.Text != "")
                {
                    LoadGRNGateInwardPending();
                }
                else
                {
                    MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
        }
        private void LoadGRNGateInwardPending()
        {
            try
            {
                if (cmbType.Text != "")
                {
                    if (cmbType.Text == "SH")
                    {
                        FlexGRNInward.Cols = 5;
                        FlexGRNInward.Rows = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtM = BL.SelectGRNPendRpt("", TxtItemCode.Text,cmbType.Text);
                        if (dtM.Rows.Count > 0)
                        {
                            FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexGRNInward.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            FlexGRNInward.AllowMerging = AllowMergingEnum.RestrictCols;
                            FlexGRNInward.AllowDragging = AllowDraggingEnum.Both;
                            FlexGRNInward.AllowFreezing = AllowFreezingEnum.Both;
                            FlexGRNInward[0, 0] = "SL No";
                            FlexGRNInward[0, 1] = "Grn No";
                            FlexGRNInward[0, 2] = "Item Code";
                            FlexGRNInward[0, 3] = "Item Name";
                            FlexGRNInward[0, 4] = "Grn Qty";
                          

                            FlexGRNInward.set_ColWidth(0, 100);
                            FlexGRNInward.set_ColWidth(1, 200);
                            FlexGRNInward.set_ColWidth(2, 200);
                            FlexGRNInward.set_ColWidth(3, 200);
                            FlexGRNInward.set_ColWidth(4, 200);
                                                  

                            int j = 0;
                            for (int i = 0; i < dtM.Rows.Count; i++)
                            {
                                FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                                FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["GrnNo"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["ItemCode"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["ItemName"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 4] = dtM.Rows[i]["Quantity"].ToString();
                               
                                j++;
                            }
                            SW.SWRowHeaderNocomp(FlexGRNInward);
                        }
                    }
                    if (cmbType.Text == "ST")
                    {
                        FlexGRNInward.Cols = 5;
                        FlexGRNInward.Rows = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtM = BL.SelectGRNPendRpt("", TxtItemCode.Text, cmbType.Text);
                        if (dtM.Rows.Count > 0)
                        {
                            FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexGRNInward.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            FlexGRNInward.AllowMerging = AllowMergingEnum.RestrictCols;
                            FlexGRNInward.AllowDragging = AllowDraggingEnum.Both;
                            FlexGRNInward.AllowFreezing = AllowFreezingEnum.Both;
                            FlexGRNInward[0, 0] = "SL No";
                            FlexGRNInward[0, 1] = "Grn No";
                            FlexGRNInward[0, 2] = "Item Code";
                            FlexGRNInward[0, 3] = "Item Name";
                            FlexGRNInward[0, 4] = "Grn Qty";
                           
                            FlexGRNInward.set_ColWidth(0, 100);
                            FlexGRNInward.set_ColWidth(1, 200);
                            FlexGRNInward.set_ColWidth(2, 200);
                            FlexGRNInward.set_ColWidth(3, 200);
                            FlexGRNInward.set_ColWidth(4, 200);
                                                

                            int j = 0;
                            for (int i = 0; i < dtM.Rows.Count; i++)
                            {
                                FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                                FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["GrnNo"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["ConvertItemCode"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["ItemName"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 4] = dtM.Rows[i]["Quantity"].ToString();
                              
                                j++;
                            }
                            SW.SWRowHeaderNocomp(FlexGRNInward);
                        }
                    }
                    if (cmbType.Text == "BL")
                    {
                        FlexGRNInward.Cols = 5;
                        FlexGRNInward.Rows = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        dtM = BL.SelectGRNPendRpt("", TxtItemCode.Text, cmbType.Text);
                        if (dtM.Rows.Count > 0)
                        {
                            FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexGRNInward.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            FlexGRNInward.AllowMerging = AllowMergingEnum.RestrictCols;
                            FlexGRNInward.AllowDragging = AllowDraggingEnum.Both;
                            FlexGRNInward.AllowFreezing = AllowFreezingEnum.Both;
                            FlexGRNInward[0, 0] = "SL No";
                            FlexGRNInward[0, 1] = "Grn No";
                            FlexGRNInward[0, 2] = "Item Code";
                            FlexGRNInward[0, 3] = "Item Name";
                            FlexGRNInward[0, 4] = "Grn Qty";
                           

                            FlexGRNInward.set_ColWidth(0, 100);
                            FlexGRNInward.set_ColWidth(1, 200);
                            FlexGRNInward.set_ColWidth(2, 200);
                            FlexGRNInward.set_ColWidth(3, 200);
                            FlexGRNInward.set_ColWidth(4, 200);
                                                 

                            int j = 0;
                            for (int i = 0; i < dtM.Rows.Count; i++)
                            {
                                FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                                FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["GrnNo"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["BlankConvertItemCode"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["ItemName"].ToString();
                                FlexGRNInward[FlexGRNInward.Rows - 1, 4] = dtM.Rows[i]["Quantity"].ToString();
                                //FlexGRNInward[FlexGRNInward.Rows - 1, 5] = dtM.Rows[i]["Code"].ToString();
                                //FlexGRNInward[FlexGRNInward.Rows - 1, 6] = dtM.Rows[i]["Name"].ToString();
                                //FlexGRNInward[FlexGRNInward.Rows - 1, 7] = dtM.Rows[i]["Qty"].ToString();
                                j++;
                            }
                            SW.SWRowHeaderNocomp(FlexGRNInward);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LblHelp1_Click(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = true;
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
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnWiseStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
