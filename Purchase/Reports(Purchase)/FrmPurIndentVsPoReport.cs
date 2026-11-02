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
    public partial class FrmPurIndentVsPoReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        DataTable dt = new DataTable();
        public FrmPurIndentVsPoReport()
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
                    SW.SWComSearch("select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_PurIndentHd b where a.LocationCode=b.LocationCode ", "Location", "b.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "IndentNo" :
                    string str = "select distinct a.Indent_No,a.Indent_Dt from Tbl_PurIndentHd a inner join Tbl_PurIndentDt b on a.Indent_No=b.Indent_No left join Tbl_POSupplierDt c on a.Indent_No=c.PurIndNo left join Tbl_POSupplierHd g on c.PoNo=g.PoNo left join Tbl_ItemHd d on b.Item_Code=d.ItemCode left join Tbl_VendorHd e on g.SupCode=e.VendorCode left join Tbl_POSupSchedule f on c.PoNo=f.PoNo where 1=1  and a.Indent_Dt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                      
                        if (TxtLocationCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                       if (TxtItemCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "b.Item_Code=" + "'" + TxtItemCode.Text + "'";
                        }

                       SW.SWComSearch(str, "IndentNo", "a.Indent_No", "a.Indent_Dt", this, "where", "Indent No", "Indent Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemCode" :
                    string str1 = "select distinct b.Item_Code,d.ItemName,d.CustomerPartNo from Tbl_PurIndentHd a inner join Tbl_PurIndentDt b on a.Indent_No=b.Indent_No left join Tbl_POSupplierDt c on a.Indent_No=c.PurIndNo left join Tbl_POSupplierHd g on c.PoNo=g.PoNo left join Tbl_ItemHd d on b.Item_Code=d.ItemCode left join Tbl_VendorHd e on g.SupCode=e.VendorCode left join Tbl_POSupSchedule f on c.PoNo=f.PoNo where 1=1 and a.Indent_Dt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtLocationCode.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                    }
                    if (TxtInwardno.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.Indent_No=" + "'" + TxtInwardno.Text + "'";
                    }
                    SW.SWComSearch(str1, "ItemCode", "b.Item_Code", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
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
                case "IndentNo":
                    TxtInwardno.Text = FrmView.listvar;                    
                    break;
                case "ItemCode":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;                
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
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

        private void TxtInwardno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("IndentNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtInwardno, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                    
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("IndentNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            TxtInwardno.Clear();
                        }
                    }                
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {                        
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("IndentNo");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                                FrmV.Show(this);
                            }
                            e.Handled = true;                                                
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtInwardno.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                        FrmV.Show(this);                                        
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtItemCode, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                    
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }                        
                        e.Handled = true;
                        TxtItemCode.Clear();
                    }                
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurIndentVsPoReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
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
            if (TxtLocationCode.Text != "")
            {
                LoadGRNGateInwardPending();
            }
            else
            {
                MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        private void LoadGRNGateInwardPending()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    FlexGRNInward.Cols = 17;
                    FlexGRNInward.Rows = 1;
                    DataTable dtM = new DataTable();

                    //DataTable dtL1 = new DataTable();
                    //DataTable dtL2 = new DataTable();

                    dtM = BL.SelectPurIndentVsPoRpt(TxtLocationCode.Text, TxtInwardno.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtItemCode.Text, "BtnProcess");
                    if (dtM.Rows.Count > 0)
                    {
                        
                        FlexGRNInward[0, 0] = "SI No";
                        FlexGRNInward[0, 1] = "Location Code";                     
                        FlexGRNInward[0, 2] = "Indent No";
                        FlexGRNInward[0, 3] = "Indent Date";
                        FlexGRNInward[0, 4] = "Item Code";
                        FlexGRNInward[0, 5] = "Item Name";
                        FlexGRNInward[0, 6] = "Customer Part No";
                        FlexGRNInward[0, 7] = "Qty";
                        FlexGRNInward[0, 8] = "UOM";
                       // FlexGRNInward[0, 8] = "Requested Date";
                       //FlexGRNInward[0, 8] = "Estimated Arrival Date";
                        //FlexGRNInward[0, 9] = "Indent Approved Date";
                        //FlexGRNInward[0, 10] = "Indent Status";
                        FlexGRNInward[0, 9] = "Po No";
                        FlexGRNInward[0, 10] = "Po Date";
                        FlexGRNInward[0, 11] = "Supplier Code";
                        FlexGRNInward[0, 12] = "Supplier Name";
                     // FlexGRNInward[0, 12] = "Po Approved Date";
                        FlexGRNInward[0, 13] = "Po Status";
                        FlexGRNInward[0, 14] = "GRN No";
                        FlexGRNInward[0, 15] = "GRN Date";
                        FlexGRNInward[0, 16] = "Voucher No";
                       //FlexGRNInward[0, 20] = "Voucher Date";
                        //FlexGRNInward[0, 21] = "PreClosed Date";
                        //FlexGRNInward[0, 22] = "PreClosed Reason";
                        FlexGRNInward.set_ColWidth(0, 50);
                        FlexGRNInward.set_ColWidth(1, 75);
                        FlexGRNInward.set_ColWidth(2, 150);
                        FlexGRNInward.set_ColWidth(3, 100);
                        FlexGRNInward.set_ColWidth(4, 100);
                        FlexGRNInward.set_ColWidth(5, 200);
                        FlexGRNInward.set_ColWidth(6, 100);
                        FlexGRNInward.set_ColWidth(7, 100);
                        FlexGRNInward.set_ColWidth(8, 100);
                        FlexGRNInward.set_ColWidth(9, 100);
                        FlexGRNInward.set_ColWidth(10, 100);
                        FlexGRNInward.set_ColWidth(11, 150);
                        FlexGRNInward.set_ColWidth(12, 100);
                        FlexGRNInward.set_ColWidth(13, 100);
                        FlexGRNInward.set_ColWidth(14, 200);
                        FlexGRNInward.set_ColWidth(15, 100);
                        FlexGRNInward.set_ColWidth(16, 100);
                        //FlexGRNInward.set_ColWidth(16, 150);
                        //FlexGRNInward.set_ColWidth(17, 100);
                        //FlexGRNInward.set_ColWidth(18, 100);
                        //FlexGRNInward.set_ColWidth(19, 100);
                        //FlexGRNInward.set_ColWidth(20, 100);
                        //FlexGRNInward.set_ColWidth(21, 100);
                        //FlexGRNInward.set_ColWidth(22, 200);
                      

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            string PoapprovedDate = "", PoindentAppDate = "";
                            FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                            FlexGRNInward[FlexGRNInward.Rows - 1, 1] = Convert.ToString(dtM.Rows[i]["LocationCode"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 2] = Convert.ToString(dtM.Rows[i]["Indent_No"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["Indent_Dt"]).ToString("dd/MM/yyyy");
                            FlexGRNInward[FlexGRNInward.Rows - 1, 4] = Convert.ToString(dtM.Rows[i]["Item_Code"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 5] = Convert.ToString(dtM.Rows[i]["ItemName"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 6] = Convert.ToString(dtM.Rows[i]["CustomerPartNo"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 7] = Convert.ToString(dtM.Rows[i]["ReceivedQty"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 8] = Convert.ToString(dtM.Rows[i]["UOM"]);
                            //if (Convert.ToString(dtM.Rows[i]["ScheduleDate"]) == "01/01/1900 00:00:00" || Convert.ToString(dtM.Rows[i]["ScheduleDate"]) == "")
                            //{

                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 8] = "";
                            //}
                            //else
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 8] = Convert.ToDateTime(dtM.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            //}
                            ////string PoindentAppDate = SW.SWGet_Name("Max(apprDateTime) apprDateTime", "ApporvalNotifications", "docNo", dtM.Rows[i]["Indent_No"].ToString());
                            //if (Convert.ToString(dtM.Rows[i]["Indent_No"]) != "")
                            //{
                            //    PoindentAppDate = SW.SWGet_NameThree("apprDateTime", "ApporvalNotifications", "docNo", dtM.Rows[i]["Indent_No"].ToString(), "docType", "1101", "apprEmpID", "MD");
                            //}
                            //if (PoindentAppDate != "")
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 9] = Convert.ToDateTime(PoindentAppDate).ToString("dd/MM/yyyy");
                            //}
                            //else
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 9] = "";
                            //}
                            ////FlexGRNInward[FlexGRNInward.Rows - 1, 9] = dtM.Rows[i]["IndentStatus"].ToString();
                            //if (Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "Approved")
                            //{
                            //    FlexGRNInward.Col = 10;
                            //    FlexGRNInward.Row = FlexGRNInward.Rows - 1;
                            //    FlexGRNInward.CellBackColor = Color.LightGreen;
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 10] = Convert.ToString(dtM.Rows[i]["IndentStatus"]); ;
                            //}
                            //else if (Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "Pending" || Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "" || Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "Rejected")
                            //{
                            //    FlexGRNInward.Col = 10;
                            //    FlexGRNInward.Row = FlexGRNInward.Rows - 1;
                            //    if (Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "Pending" || Convert.ToString(dtM.Rows[i]["IndentStatus"]) == "")
                            //    {
                            //        FlexGRNInward.CellBackColor = Color.LightPink;
                            //    }
                            //    else
                            //    {
                            //        FlexGRNInward.CellBackColor = Color.LightBlue;
                            //    }
                            //    string s = SW.SWGet_Name("apprlevel", "Tbl_PurIndentHd", "Indent_No", dtM.Rows[i]["Indent_No"].ToString());
                            //    string N = SW.SWGet_NameTwo("EmployeeName", "ViwApproverName", "levelSequence", s, "DisplayValue", "Purchase Indent");
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 10] = N;
                            //}
                            FlexGRNInward[FlexGRNInward.Rows - 1, 9] =Convert.ToString(dtM.Rows[i]["PoNo"]);
                            if (Convert.ToString(dtM.Rows[i]["PoDate"]) == "01/01/1900 00:00:00" || Convert.ToString(dtM.Rows[i]["PoDate"]) == "")
                            {

                                FlexGRNInward[FlexGRNInward.Rows - 1, 10] = "";
                            }
                            else
                            {
                                FlexGRNInward[FlexGRNInward.Rows - 1, 10] = Convert.ToDateTime(dtM.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                            }
                            FlexGRNInward[FlexGRNInward.Rows - 1, 11] = Convert.ToString(dtM.Rows[i]["SupCode"]);
                            FlexGRNInward[FlexGRNInward.Rows - 1, 12] = Convert.ToString(dtM.Rows[i]["PartyName"]);
                             
                            if (Convert.ToString(dtM.Rows[i]["PoNo"]) != "")
                            {
                                PoapprovedDate = SW.SWGet_NameThree("apprDateTime", "ApporvalNotifications", "docNo", Convert.ToString(dtM.Rows[i]["PoNo"]), "docType", "1102", "apprEmpID", "MD");
                            }
                           // string PoapprovedDate = SW.SWGet_Name("Max(apprDateTime) apprDateTime", "ApporvalNotifications", "docNo", dtM.Rows[i]["PoNo"].ToString());
                            //if (PoapprovedDate != "")
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 12] = Convert.ToDateTime(PoapprovedDate).ToString("dd/MM/yyyy");
                            //}
                            //else
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 12] = "";
                            //}
                            if (Convert.ToString(dtM.Rows[i]["PoStatus"]) == "Approved")
                            {
                                FlexGRNInward.Col = 13;
                                FlexGRNInward.Row = FlexGRNInward.Rows - 1;
                                FlexGRNInward.CellBackColor = Color.LightGreen;
                                FlexGRNInward[FlexGRNInward.Rows - 1, 13] = Convert.ToString(dtM.Rows[i]["PoStatus"]);
                            }
                            else if (Convert.ToString(dtM.Rows[i]["PoStatus"].ToString()) == "Pending" || Convert.ToString(dtM.Rows[i]["PoStatus"].ToString()) == "Rejected" )
                            {
                                FlexGRNInward.Col = 13;
                                FlexGRNInward.Row = FlexGRNInward.Rows - 1;
                                if (Convert.ToString(dtM.Rows[i]["PoStatus"]) == "Pending")
                                {
                                    FlexGRNInward.CellBackColor = Color.LightPink;
                                }
                                else
                                {
                                    FlexGRNInward.CellBackColor = Color.LightBlue;
                                }
                                string s = SW.SWGet_Name("apprlevel", "Tbl_POSupplierHd", "PoNo", Convert.ToString(dtM.Rows[i]["PoNo"]));
                              //  string N = SW.SWGet_NameTwo("EmployeeName", "ViwApproverName", "levelSequence", s, "DisplayValue", "Supplier PO");
                               // FlexGRNInward[FlexGRNInward.Rows - 1, 16] = N;
                            }
                            else if (Convert.ToString(dtM.Rows[i]["PoStatus"]) == "Pre Closed" || Convert.ToString(dtM.Rows[i]["PoStatus"]) == "PreClosed")
                            {
                                FlexGRNInward.Col = 13;
                                FlexGRNInward.Row = FlexGRNInward.Rows - 1;
                                FlexGRNInward.CellBackColor = Color.LightBlue;
                                FlexGRNInward[FlexGRNInward.Rows - 1, 13] = Convert.ToString(dtM.Rows[i]["PoStatus"]);
                            }
                            else
                            {
                                FlexGRNInward[FlexGRNInward.Rows - 1, 13] = "";
                            }
                            FlexGRNInward[FlexGRNInward.Rows - 1, 14] = Convert.ToString(dtM.Rows[i]["GrnNo"]);


                            if (Convert.ToString(dtM.Rows[i]["GrnDate"]) == "01/01/1900 00:00:00" || Convert.ToString(dtM.Rows[i]["GrnDate"]) == "")
                            {

                                FlexGRNInward[FlexGRNInward.Rows - 1, 15] = "";
                            }
                            else
                            {
                                FlexGRNInward[FlexGRNInward.Rows - 1, 15] = Convert.ToDateTime(dtM.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            }


                            FlexGRNInward[FlexGRNInward.Rows - 1, 16] = Convert.ToString(dtM.Rows[i]["Voucherno"]);
                            //if (Convert.ToString(dtM.Rows[i]["ModifiedDate"]) != "")
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 21] = Convert.ToDateTime(dtM.Rows[i]["ModifiedDate"]).ToString("dd/MM/yyyy");
                            //}
                            //else
                            //{
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 21] = "";
                            //}
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 22] = Convert.ToString(dtM.Rows[i]["CloseRemarks"]);
                            //if (Convert.ToString(dtM.Rows[i]["VoucherDate"]) == "01/01/1900 00:00:00" || Convert.ToString(dtM.Rows[i]["VoucherDate"]) == "")
                            //{

                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 20] = "";
                            //}
                            //else
                            //{
                            //j++;
                            //    FlexGRNInward[FlexGRNInward.Rows - 1, 20] = Convert.ToDateTime(dtM.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                            //}
                        }
                        SW.SWRowHeaderNocomp(FlexGRNInward);
                        FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 2, FlexGRNInward.Rows - 1, 9, Color.LightBlue);
                        FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 12, FlexGRNInward.Rows - 1, 15, Color.LightBlue);
                        FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 16, FlexGRNInward.Rows - 1, 16, Color.LightBlue);
                        FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 16, FlexGRNInward.Rows - 1, 16, Color.LightBlue);
                        FlexGRNInward.AutoSizeCols();
                        //FlexGRNInward.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        //FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 8, "ReceivedQty");
                        //FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Amount");
                    }
                }
                else
                {
                    MessageBox.Show("Please Select the LocationCode");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FlexGRNInward_Click(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFrom);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTo);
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
                MessageBox.Show(ex.Message.ToString());
            }

        }
    }
}
