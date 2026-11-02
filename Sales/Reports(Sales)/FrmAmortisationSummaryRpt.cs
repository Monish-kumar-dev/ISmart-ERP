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
    public partial class FrmAmortisationSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        Double s;
        Double Pending;
        public FrmAmortisationSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "WorkorderNo":
                    if (TxtLocCode.Text != "")
                    {
                        string str1 = "SELECT DISTINCT A.WoNo,A.WoDate FROM ViwAmorSummary a where  a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtCustCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "WorkorderNo", "a.WoNo", "a.WoDate", this, "where", "Work Order No", "Work Order Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Location Name");
                        return;
                    }
                    break;

                case "CustName":
                    if (TxtLocCode.Text != "")
                    {
                        if (CmbInvType.Text == "Detailed")
                        {

                            string str1 = "SELECT DISTINCT A.CustomerCode,B.CustomerName FROM ViwAmorSummary a,Tbl_CustomerHt B where a.CustomerCode=b.CustomerCode  and a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                            if (TxtLocCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtWorkorderNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtWorkorderNo.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "CustName", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string str1 = "SELECT DISTINCT A.CustomerCode,B.CustomerName FROM ViwAmorSummary a,Tbl_CustomerHt B,ViwCustSummary c where a.CustomerCode=b.CustomerCode and a.PartNo=c.PartNo  and a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                            if (TxtLocCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtWorkorderNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtWorkorderNo.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "CustName", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select the Location Name");
                        return;
                    }
                    break;

                case "Item":
                    if (TxtLocCode.Text != "")
                    {
                        if (CmbInvType.Text == "Detailed")
                        {
                            string str1 = "SELECT DISTINCT a.PartNo,a.PartName,a.CustomerPartNo FROM ViwAmorSummary a where  a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                            if (TxtLocCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtWorkorderNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtWorkorderNo.Text + "'";
                            }
                            if (TxtCustCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string str1 = "SELECT DISTINCT a.PartNo,a.PartName,a.CustomerPartNo FROM ViwCustSummary b,ViwAmorSummary a where a.PartNo=b.PartNo and  a.WoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                            if (TxtLocCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtWorkorderNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.WoNo=" + "'" + TxtWorkorderNo.Text + "'";
                            }
                            if (TxtCustCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "Item", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }

                    else
                    {
                        MessageBox.Show("Select the Location Name");
                        return;
                    }
                    break;

                case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocCode.Text = FrmView.listvar;
                    TxtLocName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "WorkorderNo":
                    TxtWorkorderNo.Text = FrmView.listvar;
                    TxtWorkorderDate.Text = FrmView.ListSubVar;
                    TxtWorkorderNo.Focus();
                    break;
                case "CustName":
                    TxtCustName.Text = FrmView.ListSubVar;
                    TxtCustCode.Text = FrmView.listvar;
                    TxtItemCode.Focus();
                    break;
                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
            }
        }
        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAmortisationSummaryRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmAmortisationSummaryRpt_Load(object sender, EventArgs e)
        {
            try
            {
               // SW.SWRowHeaderNoComp(GrdGrnSumm);
                //GrdGrnSumm.Rows.Count = 1;
                TxtAccountYear.Text = SW.AccountYear();
                // CmbExport.Text = "Excel"; 
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAmortisationSummaryRpt_Activated(object sender, EventArgs e)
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

        private void FrmAmortisationSummaryRpt_FormClosing_1(object sender, FormClosingEventArgs e)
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

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    }

                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtItemName.Clear();
                    TxtItemCode.Clear();
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {

                    Callsearch("CustName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkorderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {

                    Callsearch("WorkorderNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkorderNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelpSub.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkorderNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpSub.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkorderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WorkorderNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Location Name");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Location Name");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkorderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("WorkorderNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AmortisationSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Location Name");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                LoadReport(TxtItemCode.Text);
            }
            else
            {
                MessageBox.Show("Please Choose Location Name");
            }
        }
        public void LoadReport(string ItemCode)
        {
            try
            {
                if (CmbInvType.Text == "Detailed")
                {
                    GrdGrnSumm.Cols = 19;
                    GrdGrnSumm.Rows = 1;
                    DataTable Dt = new DataTable();
                    DataTable Dtl1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    DataSet DS = new DataSet();
                    DataSet DS1 = new DataSet();
                    DS = BL.SelectWorkorderSummary(TxtLocCode.Text, TxtWorkorderNo.Text, TxtCustCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess", "",CmbInvType.Text);
                    DS1 = BL.SelectWorkorderSummary(TxtLocCode.Text, TxtWorkorderNo.Text, TxtCustCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess1", "",CmbInvType.Text);
                    GrdGrnSumm.Tree.Column = 0;
                    GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdGrnSumm.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdGrnSumm.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                        GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

                        GrdGrnSumm[0, 0] = "SINo";
                        GrdGrnSumm[0, 1] = "WorkOrder No";
                        GrdGrnSumm[0, 2] = "WorkOrder Date";
                        GrdGrnSumm[0, 3] = "Customer Code";
                        GrdGrnSumm[0, 4] = "Customer Name";
                        GrdGrnSumm[0, 5] = "Cust PoNo";
                        GrdGrnSumm[0, 6] = "Cust PoDate";
                        GrdGrnSumm[0, 7] = "Item Code";
                        GrdGrnSumm[0, 8] = "Customer PartNo";
                        GrdGrnSumm[0, 9] = "Item Name";
                        GrdGrnSumm[0, 10] = "WAmor Qty";
                        GrdGrnSumm[0, 11] = "WAmor Rate";
                        GrdGrnSumm[0, 12] = "WAmor Amount";
                        GrdGrnSumm[0, 13] = "Invoice No";
                        GrdGrnSumm[0, 14] = "Invoice Date";
                        GrdGrnSumm[0, 15] = "InvAmor Qty";
                        GrdGrnSumm[0, 16] = "InvAmor Rate";
                        GrdGrnSumm[0, 17] = "InvAmor Amount";
                        GrdGrnSumm[0, 18] = "InvAmor PendingQty";

                        GrdGrnSumm.set_ColWidth(0, 50);
                        GrdGrnSumm.set_ColWidth(1, 150);
                        GrdGrnSumm.set_ColWidth(2, 150);
                        GrdGrnSumm.set_ColWidth(3, 150);
                        GrdGrnSumm.set_ColWidth(4, 200);
                        GrdGrnSumm.set_ColWidth(5, 150);
                        GrdGrnSumm.set_ColWidth(6, 200);
                        GrdGrnSumm.set_ColWidth(7, 150);
                        GrdGrnSumm.set_ColWidth(8, 150);
                        GrdGrnSumm.set_ColWidth(9, 150);
                        GrdGrnSumm.set_ColWidth(10, 150);
                        GrdGrnSumm.set_ColWidth(11, 150);
                        GrdGrnSumm.set_ColWidth(12, 150);
                        GrdGrnSumm.set_ColWidth(13, 150);
                        GrdGrnSumm.set_ColWidth(14, 100);
                        GrdGrnSumm.set_ColWidth(15, 100);
                        GrdGrnSumm.set_ColWidth(16, 100);
                        GrdGrnSumm.set_ColWidth(17, 100);
                        GrdGrnSumm.set_ColWidth(18, 120);

                        Pending = 0;
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            GrdGrnSumm.Rows = GrdGrnSumm.Rows + 1;
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 1] = DS.Tables[0].Rows[i]["WoNo"].ToString();

                            if (!String.IsNullOrEmpty(DS.Tables[0].Rows[i]["WoDate"].ToString()))
                            {
                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"].ToString()).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 2] = "";
                            }
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 8] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 5] = DS.Tables[0].Rows[i]["CustomerPoNo"].ToString();
                            if (!String.IsNullOrEmpty(DS.Tables[0].Rows[i]["CustomerPoDate"].ToString()))
                            {
                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 6] = DS.Tables[0].Rows[i]["CustomerPoDate"].ToString();
                            }
                            else
                            {
                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 6] = "";
                            }
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 7] = DS.Tables[0].Rows[i]["partNo"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 9] = DS.Tables[0].Rows[i]["PartName"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 10] = DS.Tables[0].Rows[i]["AmorQty"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 11] = DS.Tables[0].Rows[i]["AmorRate"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 12] = DS.Tables[0].Rows[i]["AmorAmount"].ToString();
                            if (DS.Tables[0].Rows.Count > 0)
                            {

                                var Results = from row in DS1.Tables[0].AsEnumerable()
                                              where ((row.Field<string>("WoNo") == DS.Tables[0].Rows[i]["WoNo"].ToString()) && (row.Field<string>("CustomerCode") == DS.Tables[0].Rows[i]["CustomerCode"].ToString()) && (row.Field<string>("PartNo") == DS.Tables[0].Rows[i]["PartNo"].ToString()))
                                              select row;
                                DataTable Found = new DataTable();
                                if (Results.Any())
                                {
                                    Found = Results.CopyToDataTable();
                                }
                                if (Found.Rows.Count > 0)
                                {

                                    for (int j = 0; j < Found.Rows.Count; j++)
                                    {

                                        if (j == 0)
                                        {
                                            GrdGrnSumm.Rows = GrdGrnSumm.Rows + 1;
                                            GrdGrnSumm.set_IsSubtotal(GrdGrnSumm.Rows - 1, false);
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 13] = Found.Rows[j]["InvoiceNo"].ToString();
                                            if (!String.IsNullOrEmpty(Found.Rows[j]["InvoiceDate"].ToString()))
                                            {
                                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 14] = Convert.ToDateTime(Found.Rows[j]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            else
                                            {
                                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 14] = "";
                                            }
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 15] = Found.Rows[j]["InvAmorQty"].ToString();
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 16] = Found.Rows[j]["InvAmorRate"].ToString();
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 17] = Found.Rows[j]["InvAmorAmount"].ToString();
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 18] = Convert.ToDouble(DS.Tables[0].Rows[i]["AmorQty"].ToString()) - Convert.ToDouble(Found.Rows[j]["InvAmorQty"].ToString());
                                            GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdGrnSumm.Rows - 1, 0, GrdGrnSumm.Rows - 1, GrdGrnSumm.Cols - 1, true);
                                            GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdGrnSumm.Rows - 1, 0, GrdGrnSumm.Rows - 1, GrdGrnSumm.Cols - 1, Color.DarkBlue);
                                        }
                                        else
                                        {
                                            GrdGrnSumm.Rows = GrdGrnSumm.Rows + 1;
                                            GrdGrnSumm.set_IsSubtotal(GrdGrnSumm.Rows - 1, false);
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 13] = Found.Rows[j]["InvoiceNo"].ToString();
                                            if (!String.IsNullOrEmpty(Found.Rows[j]["InvoiceDate"].ToString()))
                                            {
                                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 14] = Convert.ToDateTime(Found.Rows[j]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            else
                                            {
                                                GrdGrnSumm[GrdGrnSumm.Rows - 1, 14] = "";
                                            }
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 15] = Found.Rows[j]["InvAmorQty"].ToString();
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 16] = Found.Rows[j]["InvAmorRate"].ToString();
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 17] = Found.Rows[j]["InvAmorAmount"].ToString();
                                            s = Convert.ToDouble(s) - Convert.ToDouble(Found.Rows[j]["InvAmorQty"].ToString());
                                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 18] = s;
                                            GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdGrnSumm.Rows - 1, 0, GrdGrnSumm.Rows - 1, GrdGrnSumm.Cols - 1, true);
                                            GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdGrnSumm.Rows - 1, 0, GrdGrnSumm.Rows - 1, GrdGrnSumm.Cols - 1, Color.DarkBlue);
                                        }
                                        s = Convert.ToDouble(GrdGrnSumm[GrdGrnSumm.Rows - 1, 18]);
                                        if (Found.Rows.Count - 1 == j)
                                        {

                                            Pending = Pending + Convert.ToDouble(s);
                                        }



                                    }
                                }
                            }
                        }
                        GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                        for (int c = 9; c < 19; c++)
                        {
                            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                            GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdGrnSumm);
                    GrdGrnSumm.Rows = GrdGrnSumm.Rows;
                    GrdGrnSumm[GrdGrnSumm.Rows - 1, 18] = Pending;
                }
                else
                {

                    GrdGrnSumm.Cols = 6;
                    GrdGrnSumm.Rows = 1;

                    DataSet DS = new DataSet();
                    DS = BL.SelectWorkorderSummary(TxtLocCode.Text, TxtWorkorderNo.Text, TxtCustCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess", "", CmbInvType.Text);
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        GrdGrnSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdGrnSumm.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                        GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

                        GrdGrnSumm[0, 0] = "Item Code";
                        GrdGrnSumm[0, 1] = "Customer PartNo";
                        GrdGrnSumm[0, 2] = "Item Name";
                        GrdGrnSumm[0, 3] = "WO AmorQty";
                        GrdGrnSumm[0, 4] = "Inv AmorQty";
                        GrdGrnSumm[0, 5] = "Balance Qty";

                        GrdGrnSumm.set_ColWidth(0, 200);
                        GrdGrnSumm.set_ColWidth(1, 120);
                        GrdGrnSumm.set_ColWidth(2, 250);
                        GrdGrnSumm.set_ColWidth(3, 120);
                        GrdGrnSumm.set_ColWidth(4, 120);
                        GrdGrnSumm.set_ColWidth(5, 120);
                       
                        int j = 0;
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            GrdGrnSumm.Rows = GrdGrnSumm.Rows + 1;
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 0] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 1] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 2] = DS.Tables[0].Rows[i]["PartName"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 3] = DS.Tables[0].Rows[i]["AmorQty"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 4] = DS.Tables[0].Rows[i]["InvAmorQty"].ToString();
                            GrdGrnSumm[GrdGrnSumm.Rows - 1, 5] = DS.Tables[0].Rows[i]["BalanceQty"].ToString();
                            j++;
                        }
                        GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                        for (int c = 3; c <= 5; c++)
                        {
                            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                            GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                       
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtWorkorderNo.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSuppCode.Clear();
            TxtWorkorderDate.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
          
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdGrnSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdGrnSumm.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdGrnSumm.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
          
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void btnRefresh_Click_1(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdGrnSumm.Cols = 17;
            GrdGrnSumm.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
          
        }

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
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

        private void DTP6_ValueChanged_1(object sender, EventArgs e)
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

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbInvType.Text == "Detailed")
            {
                SW.SWCntrlsClear(this);
                GrdGrnSumm.Cols = 17;
                GrdGrnSumm.Rows = 1;
                LblWoNo.Visible = true;
                TxtWorkorderNo.Visible = true;
                TxtWorkorderDate.Visible = true;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtLocCode.Focus();
            }
            else
            {
                SW.SWCntrlsClear(this);
                GrdGrnSumm.Cols = 6;
                GrdGrnSumm.Rows = 1;
                LblWoNo.Visible = false;
                TxtWorkorderNo.Visible = false;
                TxtWorkorderDate.Visible = false;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtLocCode.Focus();
            }
        }

     
    }
}
