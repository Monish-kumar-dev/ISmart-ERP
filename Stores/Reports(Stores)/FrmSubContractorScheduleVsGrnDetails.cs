using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSubContractorScheduleVsGrnDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();
        public FrmSubContractorScheduleVsGrnDetails()
        {
            InitializeComponent();
        }

        private void FrmSubContractorScheduleVsGrnDetails_Load(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
                TxtLocCode.Focus();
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
                CmbType.SelectedIndex = 0;
                CmbGeneralType.Text = "SubContractor";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                FrmV.Show(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        Callsearch("SummaryItemCode");
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        Callsearch("PendingItemCode");
                    }

                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
                }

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

                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                    if (CmbType.Text == "Summary")
                    {
                        Callsearch("SummaryItemCode");
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        Callsearch("PendingItemCode");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {

                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }
                    else
                    {
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryItemCode");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingItemCode");
                        }

                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                        FrmV.Show(this);
                    }

                }
                else
                {
                    MessageBox.Show("Select The Type", SW.strCompanyName);
                }

                TxtItemName.Clear();
                TxtItemCode.Clear();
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        Callsearch("SummarySupplier");
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        Callsearch("PendingSupplier");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SummarySupplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                    }
                    else if (CmbType.Text == "Pending")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PendingSupplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                        e.Handled = true;
                        TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                    }
                    else
                    {
                        MessageBox.Show("Select The Type", SW.strCompanyName);
                    }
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
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummarySupplier");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingSupplier");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        Callsearch("SummaryPONO");
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        Callsearch("PendingPONO");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SummaryPONO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtPoNo.Clear();
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PendingPONO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtPoNo.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryPONO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingPONO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
                TxtPoNo.Clear();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        Callsearch("SummaryScheduleNO");
                    }

                    else if (CmbType.Text == "Pending")
                    {
                        Callsearch("PendingScheduleNO");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (CmbType.Text == "Summary")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SummaryScheduleNO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                    }
                    else if (CmbType.Text == "Pending")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PendingScheduleNO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryScheduleNO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingScheduleNO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSubContractorScheduleVsGrnDetails");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP6.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtPoNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtScheduleNo.Clear();
            GrdPOFlx.Rows = 1;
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
            CmbType.SelectedIndex = 0;
            CmbGeneralType.SelectedIndex = 0;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void FrmSubContractorScheduleVsGrnDetails_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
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

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "SummaryItemCode":

                    //    string str1 = "select DISTINCT b.ItemCode,c.ItemName,c.CustomerPartNo from ViwSubContractorScheduleQualityVendor b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                    //    if (TxtSuppName.Text != "")
                    //    {
                    //        str1 = str1 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                    //    }
                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str1 = str1 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str1 = str1 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str1, "SummaryItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;

                    //case "SummarySupplier":

                    //    string str2 = "select DISTINCT a.SupplierCode,d.PartyName from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                    //    if (TxtItemName.Text != "")
                    //    {
                    //        str2 = str2 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                    //    }
                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str2 = str2 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str2 = str2 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str2, "SummarySupplier", "a.SupplierCode", "d.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;

                    //case "SummaryPONO":

                    //    string str3 = "select DISTINCT a.PoNo,a.PODate from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode  and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                    //    if (TxtItemName.Text != "")
                    //    {
                    //        str3 = str3 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                    //    }
                    //    if (TxtSuppName.Text != "")
                    //    {
                    //        str3 = str3 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str3 = str3 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str3, "SummaryPONO", "a.PoNo", "a.PODate", this, "where", "Po No", "PO Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;

                    //case "SummaryScheduleNO":

                    //    string str4 = "select DISTINCT a.ScheduleNo,a.ScheduleDate from ViwSupscheduleAmdNew b,Tbl_SupplierScheduleHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SupplierCode=d.PartyCode  and  A.AccountYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                    //    if (TxtItemName.Text != "")
                    //    {
                    //        str4 = str4 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                    //    }
                    //    if (TxtSuppName.Text != "")
                    //    {
                    //        str4 = str4 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                    //    }
                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str4 = str4 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str4, "SummaryScheduleNO", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;

                    //case "PendingItemCode":

                    //    string str5 = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSchVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                    //    if (TxtLocCode.Text != "")
                    //    {
                    //        str5 = str5 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str5 = str5 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }
                    //    if (TxtSuppCode.Text != "")
                    //    {
                    //        str5 = str5 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                    //    }

                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str5 = str5 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str5, "PendingItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;
                    //case "PendingSupplier":
                    //    string str6 = "Select distinct a.SupCode,b.PartyName from ViwSchVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c where a.SupCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                    //    if (TxtLocCode.Text != "")
                    //    {
                    //        str6 = str6 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                    //    }
                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str6 = str6 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }

                    //    if (TxtItemCode.Text != "")
                    //    {
                    //        str6 = str6 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str6 = str6 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str6, "PendingSupplier", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    //case "PendingPONO":
                    //    string str7 = "Select distinct a.PoNo,b.PoDate from ViwSchVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                    //    if (TxtLocCode.Text != "")
                    //    {
                    //        str7 = str7 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                    //    }
                    //    if (TxtSuppCode.Text != "")
                    //    {
                    //        str7 = str7 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                    //    }

                    //    if (TxtItemCode.Text != "")
                    //    {
                    //        str7 = str7 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //    }
                    //    if (TxtScheduleNo.Text != "")
                    //    {
                    //        str7 = str7 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                    //    }

                    //    SW.SWComSearch(str7, "PendingPONO", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    //case "PendingScheduleNO":
                    //    string str8 = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                    //    if (TxtLocCode.Text != "")
                    //    {
                    //        str8 = str8 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                    //    }
                    //    if (TxtPoNo.Text != "")
                    //    {
                    //        str8 = str8 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                    //    }

                    //    if (TxtItemCode.Text != "")
                    //    {
                    //        str8 = str8 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //    }
                    //    if (TxtSuppCode.Text != "")
                    //    {
                    //        str8 = str8 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                    //    }
                    //    SW.SWComSearch(str8, "PendingScheduleNO", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "SummaryItemCode":

                        string str9 = "select DISTINCT b.PartNo AS ItemCode,c.ItemName from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtSuppName.Text != "")
                        {
                            str9 = str9 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str9 = str9 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str9 = str9 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str9, "SummaryItemCode", "b.PartNo", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummarySupplier":

                        string str10 = "select DISTINCT a.SubContractCode,d.PartyName from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and A.PoNo=B.PoNo and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str10 = str10 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str10 = str10 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str10 = str10 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str10, "SummarySupplier", "a.SubContractCode", "d.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryPONO":

                        string str11 = "select DISTINCT a.PoNo,a.PODate from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and  a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str11 = str11 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str11 = str11 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str11 = str11 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str11, "SummaryPONO", "a.PoNo", "a.PODate", this, "where", "Po No", "PO Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryScheduleNO":

                        string str12 = "select DISTINCT a.ScheduleNo,a.ScheduleDate from ViwSubConscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and a.ScheduleNo=b.ScheduleNo and b.PartNo=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "' and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtItemName.Text != "")
                        {
                            str12 = str12 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str12 = str12 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str12 = str12 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        SW.SWComSearch(str12, "SummaryScheduleNO", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "PendingItemCode":

                        string str13 = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSCSchVsGrnPend a,ViwSCPOAMD b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != "")
                        {
                            str13 = str13 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str13 = str13 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str13 = str13 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                        }

                        if (TxtPoNo.Text != "")
                        {
                            str13 = str13 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        SW.SWComSearch(str13, "PendingItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "PendingSupplier":
                        string str14 = "Select distinct a.SubContractCode,b.PartyName from ViwSCSchVsGrnPend a,Tbl_VendorHd b,Tbl_SCPOHd c where a.SubContractCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                        if (TxtLocCode.Text != "")
                        {
                            str14 = str14 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str14 = str14 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        if (TxtItemCode.Text != "")
                        {
                            str14 = str14 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str14 = str14 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str14, "PendingSupplier", "a.SubContractCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PendingPONO":
                        string str15 = "Select distinct a.PoNo,b.PODt from ViwSCSchVsGrnPend a,ViwSCPOAMD b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                        if (TxtLocCode.Text != "")
                        {
                            str15 = str15 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str15 = str15 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                        }

                        if (TxtItemCode.Text != "")
                        {
                            str15 = str15 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str15 = str15 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str15, "SCPendingPONO", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PendingScheduleNO":
                        string str16 = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSCSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                        if (TxtLocCode.Text != "")
                        {
                            str16 = str16 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str16 = str16 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        if (TxtItemCode.Text != "")
                        {
                            str16 = str16 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str16 = str16 + " " + "and" + " " + "a.SubContractCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        SW.SWComSearch(str16, "SCPendingScheduleNO", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "SummaryItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "PendingItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SummaryPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "PendingPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SummarySupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "PendingSupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SummaryScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "PendingScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "SCSummaryItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SCPendingItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SCSummaryPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SCPendingPONO":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "SCSummarySupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "SCPendingSupplier":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;


                    case "SCScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                    case "SCPendingScheduleNO":
                        TxtScheduleNo.Text = FrmView.listvar;
                        break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                DataSet ds = new DataSet();
                GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPOFlx.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
                GrdPOFlx.Tree.Column = 0;
                GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdPOFlx.Cols - 1, true);

                if (TxtLocCode.Text != "")
                {
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                    if (CmbType.Text == "Summary")
                    {

                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        Double OrdValue = 0.00, RecValue = 0.00, PenValue = 0.00;
                        Double PerFormance = 0.00, ReceivedQty = 0.00, Rate = 0.00;
                        ds = BL.SelectScSchVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Summary", TxtFrom.Text, TxtTo.Text);
                        //GrdPOFlx.Rows = 0;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            //for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                            //{
                            GrdPOFlx.Rows = 1;
                            GrdPOFlx.Cols = 19;
                            //GrdPOFlx.FrozenCols = 2;
                            GrdPOFlx[0, 0] = "PO No";
                            GrdPOFlx[0, 1] = "Supplier Code";
                            GrdPOFlx[0, 2] = "Supplier Name";
                            GrdPOFlx[0, 3] = "Schedule No";
                            GrdPOFlx[0, 4] = "Schedule Month";
                            GrdPOFlx[0, 5] = "Schedule Date";
                            GrdPOFlx[0, 6] = "Item Code";
                            GrdPOFlx[0, 7] = "Customer Part No";
                            GrdPOFlx[0, 8] = "Item Name";
                            GrdPOFlx[0, 9] = "Rate";
                            GrdPOFlx[0, 10] = "Order Qty";
                            GrdPOFlx[0, 11] = "Order Value";
                            GrdPOFlx[0, 12] = "Received Qty";
                            GrdPOFlx[0, 13] = "Received Value";
                            GrdPOFlx[0, 14] = "Pending Qty";
                            GrdPOFlx[0, 15] = "Pending Value";
                            GrdPOFlx[0, 16] = "pono";
                            GrdPOFlx[0, 17] = "UOM";
                            GrdPOFlx[0, 18] = "PerFormance";
                            GrdPOFlx.OutlineCol = 0;
                            GrdPOFlx.set_ColWidth(0, 220);
                            int i = 0;
                            //GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);




                            for (int j = 1; j < ds.Tables[1].Rows.Count + 1; j++)
                            {
                                //if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                //{
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[j, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();

                                GrdPOFlx[j, 1] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                                GrdPOFlx[j, 2] = ds.Tables[0].Rows[i]["SupName"].ToString();
                                GrdPOFlx[j, 3] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                GrdPOFlx[j, 4] = ds.Tables[0].Rows[i]["ScheduleMonth"].ToString();
                                GrdPOFlx[j, 5] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");

                                GrdPOFlx[j, 6] = ds.Tables[1].Rows[i]["ItemCode"].ToString();
                                GrdPOFlx[j, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[i]["ItemCode"].ToString());
                                GrdPOFlx[j, 8] = ds.Tables[1].Rows[i]["ItemName"].ToString();
                                GrdPOFlx[j, 9] = ds.Tables[1].Rows[i]["Rate"].ToString();
                                GrdPOFlx[j, 10] = ds.Tables[1].Rows[i]["OrderQty"].ToString();
                                GrdPOFlx[j, 11] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["OrderValue"].ToString()), 2);
                                GrdPOFlx[j, 12] = ds.Tables[1].Rows[i]["ReceivedQty"].ToString();
                                GrdPOFlx[j, 13] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedValue"].ToString()), 2);
                                GrdPOFlx[j, 14] = ds.Tables[1].Rows[i]["PendingQty"].ToString();
                                GrdPOFlx[j, 15] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PendingValue"].ToString()), 2);
                                GrdPOFlx[j, 16] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                GrdPOFlx[j, 17] = ds.Tables[0].Rows[i]["PurchaseUom"].ToString();
                                GrdPOFlx[j, 18] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PerFormance"].ToString()), 0);

                                ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[i]["OrderQty"].ToString());
                                recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedQty"].ToString());
                                PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[i]["PendingQty"].ToString());
                                OrdValue = OrdValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["OrderValue"].ToString()), 2);
                                RecValue = RecValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedValue"].ToString()), 2);
                                PenValue = PenValue + Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["PendingValue"].ToString()), 2);

                                i++;
                            }

                            GrdPOFlx.set_ColHidden(16, true);
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ordQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 11] = OrdValue.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 12] = recQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 13] = RecValue.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 14] = PndQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 15] = PenValue.ToString();
                            PerFormance = Math.Round((recQty / ordQty) * 100, 0);
                            GrdPOFlx[GrdPOFlx.Rows - 1, 18] = PerFormance.ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 14] = TotalReceivable.ToString();
                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[i - 1]["OrderQty"].ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[i - 1]["ReceivedQty"].ToString();
                            ////GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[2].Rows[0]["ConversionQty"].ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[i - 1]["PendingQty"].ToString();
                            //GrdPOFlx.Subtotal(AggregateEnum.Sum, 0, 5, 8);

                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                            GrdPOFlx.AutoSizeCols();
                        }
                    }


                    else
                    {

                        GrdPOFlx.Rows = 1;
                        GrdPOFlx.Cols = 12;
                        //GrdPOFlx.FrozenCols = 2;
                        GrdPOFlx[0, 0] = "PO No";
                        GrdPOFlx[0, 1] = "Supplier Code";
                        GrdPOFlx[0, 2] = "Supplier Name";
                        GrdPOFlx[0, 3] = "Schedule No";
                        GrdPOFlx[0, 4] = "Schedule Date";
                        GrdPOFlx[0, 5] = "Item Code";
                        GrdPOFlx[0, 6] = "Customer Part No";
                        GrdPOFlx[0, 7] = "Item Name";
                        GrdPOFlx[0, 8] = "Order Qty";
                        GrdPOFlx[0, 9] = "Received Qty";
                        GrdPOFlx[0, 10] = "Pending Qty";
                        GrdPOFlx[0, 11] = "pono";


                        //GrdPOFlx.set_ColHidden(12, false);
                        GrdPOFlx.OutlineCol = 0;
                        GrdPOFlx.set_ColWidth(0, 220);
                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        ds = BL.SelectScSchVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Pending", TxtFrom.Text, TxtTo.Text);
                        //GrdPOFlx.Rows = 1;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            int i = 0;
                            //GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);




                            for (int j = 1; j < ds.Tables[1].Rows.Count + 1; j++)
                            {
                                //if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                //{
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                // GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[j, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();

                                GrdPOFlx[j, 1] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                                GrdPOFlx[j, 2] = ds.Tables[0].Rows[i]["SupName"].ToString();
                                GrdPOFlx[j, 3] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                GrdPOFlx[j, 4] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");

                                GrdPOFlx[j, 5] = ds.Tables[1].Rows[i]["ItemCode"].ToString();
                                GrdPOFlx[j, 6] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[i]["ItemCode"].ToString());
                                GrdPOFlx[j, 7] = ds.Tables[1].Rows[i]["ItemName"].ToString();
                                GrdPOFlx[j, 8] = ds.Tables[1].Rows[i]["OrderQty"].ToString();
                                GrdPOFlx[j, 9] = ds.Tables[1].Rows[i]["ReceivedQty"].ToString();

                                GrdPOFlx[j, 10] = ds.Tables[1].Rows[i]["PendingQty"].ToString();
                                GrdPOFlx[j, 11] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[i]["OrderQty"].ToString());
                                recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[i]["ReceivedQty"].ToString());
                                PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[i]["PendingQty"].ToString());
                                i++;
                            }

                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            //GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ordQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 9] = recQty.ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = CONQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 10] = PndQty.ToString();

                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                            GrdPOFlx.AutoSizeCols();
                        }

                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
