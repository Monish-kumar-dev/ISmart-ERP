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
    public partial class FrmJobcardVSGRNStatus : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmJobcardVSGRNStatus()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
                //TxtLocCode.Focus();
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}
                //if (TxtLocCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                //}
                //CmbType.SelectedIndex = 0;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void Callsearch(String _strOpt)
        //{
        //    try
        //    {
        //        switch (_strOpt)
        //        {
        //            case "ItemCode":
        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwJobcardVSGRNStatus a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "PoNo":

        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where   A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.PoNo,b.PoDate from ViwJobcardVSGRNStatus a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "PoNo", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "SupplierCode":
        //                if (CmbType.Text == "Summary")
        //                {

        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.SupCode,b.PartyName from ViwJobcardVSGRNStatus a,Tbl_VendorHd b where a.SupCode=b.PartyCode and a.PendingQty>0 ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "SupplierCode", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
        //                break;

        //            case "Location":
        //                SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                break;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "JobcardNo", "Location", TxtItemCode.Text, TxtSuppName.Text, txtPartCode.Text, "", "", "", "", "", "");
                        break;
                    case "Invoice":
                        if (CmbType.Text == "Invoice WIse")
                        {
                            SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "Invoice", "Invoice", "", TxtSuppName.Text, txtPartCode.Text, "", "", "", "", "", "");
                        }
                        break;
                    case "ItemCode":
                        SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "ItemCode", "ItemCode", txtInvoiceNo.Text, TxtSuppName.Text, txtPartCode.Text, "", "", "", "", "", "");
                        break;
                    case "SupplierCode":
                        //if (txtInvoiceNo.Text == "")
                        //{
                        //    SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "SupplierCode", "SupplierCode", txtInvoiceNo.Text, TxtItemCode.Text, txtPartCode.Text, "", "", "", "", "", "");
                        //}
                        //else
                        //{
                            SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "SupplierCode1", "SupplierCode","","","", "", "", "", "", "", "");
                        //}
                            break;
                    case "PoNo":
                            if (CmbType.Text == "Invoice WIse")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "PoNo", "PoNo", txtInvoiceNo.Text, txtPartCode.Text, "", "", "", "", "", "", "");
                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "PoNo", "PoNoBOM", TxtItemCode.Text, "", "", "", "", "", "", "", "");
                            }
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ItemCode":
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        TxtItemCode.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;

                    case "Invoice":
                    
                        txtInvoiceNo.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;

                    case "PoNo":
                        txtPartCode.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;

                    case "SupplierCode":
                        TxtSuppName.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        //  TxtSuppCode.Text = FrmViewNew.listvar;
                        break;

                    case "Location":
                        txtInvoiceNo.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                      //  TxtLocName.Text = FrmViewNew.ListSubVar;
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

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {

                if (CmbType.Text == "Invoice WIse")
                {
                    dt = BL.SelectInvoiceTracability(txtInvoiceNo.Text, txtPartCode.Text);
                    if (dt.Rows.Count > 0)
                    {

                        GrdPOFlx.DataSource = dt;
                        GrdPOFlx.AutoSizeCols();
                    }
                }
                else
                {
                    //dt = BL.SelectGRNTracability(TxtItemCode.Text, "Btnprocess", MdlAuto.StrAccYear, TxtSuppName.Text);
                    //if (dt.Rows.Count > 0)
                    //{

                    //    GrdPOFlx.DataSource = dt;
                    //    GrdPOFlx.AutoSizeCols();
                    //}

                  
                        //C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                        //cc2.BackColor = Color.Yellow;

                        //C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                        //cc3.BackColor = Color.LightGreen;

                        //C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                        //cc4.BackColor = Color.LightBlue;


                        GrdSummary.DataSource = null;
                        GrdSummary.Rows.Count = 2;
                        GrdSummary.Rows.Fixed = 2;
                        GrdSummary.Cols.Count = 50;
                        GrdSummary[0, 0] = "Material Inward";
                        GrdSummary[1, 0] = "SL NO";
                        GrdSummary[0, 1] = "Material Inward";
                        GrdSummary[1, 1] = "GrnNo";
                        GrdSummary[0, 2] = "Material Inward";
                        GrdSummary[1, 2] = "GrnDate";
                        GrdSummary[0, 3] = "Material Inward";
                        GrdSummary[1, 3] = "ItemCode";
                        GrdSummary[0, 4] = "Material Inward";
                        GrdSummary[1, 4] = "ItemName";
                        GrdSummary[0, 5] = "Material Inwar";
                        GrdSummary[1, 5] = "Quantity";

                        GrdSummary[0, 6] = "RM Conversion Issue1";
                        GrdSummary[1, 6] = "Issue No";
                        GrdSummary[0, 7] = "RM Conversion Issue1";
                        GrdSummary[1, 7] = "Issue Date";
                        GrdSummary[0, 8] ="RM Conversion Issue1";
                        GrdSummary[1, 8] = "ItemCode";
                        GrdSummary[0, 9] ="RM Conversion Issue1";
                        GrdSummary[1, 9] = "ItemName";
                        GrdSummary[0, 10] = "RM Conversion Issue1";
                        GrdSummary[1, 10] = "Quantity";

                        GrdSummary[0, 11] = "RM Conversion Entry1";
                        GrdSummary[1, 11] = "Entry No";
                        GrdSummary[0, 12] = "RM Conversion Entry1";
                        GrdSummary[1, 12] = "Entry Date";
                        GrdSummary[0, 13] ="RM Conversion Entry1";
                        GrdSummary[1, 13] = "ItemCode";
                        GrdSummary[0, 14] ="RM Conversion Entry1";
                        GrdSummary[1, 14] = "ItemName";
                        GrdSummary[0, 15] = "RM Conversion Entry1";
                        GrdSummary[1, 15] = "Quantity";


                        GrdSummary[0, 16] = "RM Conversion Issue2";
                        GrdSummary[1, 16] = "Issue No";
                        GrdSummary[0, 17] = "RM Conversion Issue2";
                        GrdSummary[1, 17] = "Issue Date";
                        GrdSummary[0, 18] = "RM Conversion Issue2";
                        GrdSummary[1, 18] = "ItemCode";
                        GrdSummary[0, 19] = "RM Conversion Issue2";
                        GrdSummary[1, 19] = "ItemName";
                        GrdSummary[0, 20] = "RM Conversion Issue2";
                        GrdSummary[1, 20] = "Quantity";

                        GrdSummary[0, 21] = "RM Conversion Entry2";
                        GrdSummary[1, 21] = "Entry No";
                        GrdSummary[0, 22] = "RM Conversion Entry2";
                        GrdSummary[1, 22] = "Entry Date";
                        GrdSummary[0, 23] = "RM Conversion Entry2";
                        GrdSummary[1, 23] = "ItemCode";
                        GrdSummary[0, 24] = "RM Conversion Entry2";
                        GrdSummary[1, 24] = "ItemName";
                        GrdSummary[0, 25] = "RM Conversion Entry2";
                        GrdSummary[1, 25] = "Quantity";
                 
                        GrdSummary[0, 26] = "Material Issue";
                        GrdSummary[1, 26] = "IssueNo";
                        GrdSummary[0, 27] = "Material Issue";
                        GrdSummary[1, 27] = "IssueDate";
                        GrdSummary[0, 28] = "Material Issue";
                        GrdSummary[1, 28] = "ItemCode";
                        GrdSummary[0, 29] = "Material Issue";
                        GrdSummary[1, 29] = "ItemName";
                        GrdSummary[0, 30] = "Material Issue";
                        GrdSummary[1, 30] = "Quantity";
                        GrdSummary[0, 31] = "Material Issue";
                        GrdSummary[1, 31] = "Part NO";
                        GrdSummary[0, 32] = "Material Issue";
                        GrdSummary[1, 32] = "Jobcard No";

                
                        GrdSummary[0, 33] = "Production Entry";
                        GrdSummary[1, 33] = "Production Entry No";
                        GrdSummary[0, 34] = "Production Entry";
                        GrdSummary[1, 34] = "Date";
                        GrdSummary[0, 35] = "Production Entry";
                        GrdSummary[1, 35] = "Inspection No";
                        GrdSummary[0, 36] = "Production Entry";
                        GrdSummary[1, 36] = "Inspection Date";
                        GrdSummary[0, 37] = "Production Entry";
                        GrdSummary[1, 37] = "Jobcard No";
                        GrdSummary[0, 38] ="Production Entry";
                        GrdSummary[1, 38] = "Ret.Item Code";
                        GrdSummary[0, 39] = "Material Issue";
                        GrdSummary[1, 39] = "Qty";
                        GrdSummary[0, 40] = "Material Issue";
                        GrdSummary[1, 40] = "OpNo";
                   

                        GrdSummary[0, 41] = "Final Inspection";
                        GrdSummary[1, 41] = "Inspection No";
                        GrdSummary[0, 42] = "Final Inspection";
                        GrdSummary[1, 42] = "Date";
                        GrdSummary[0, 43] = "Final Inspection";
                        GrdSummary[1, 43] = "Jobcard No";
                        GrdSummary[0, 44] = "Final Inspection";
                        GrdSummary[1, 44] = "Qty";

                        GrdSummary[0, 45] = "Invoice Details";
                        GrdSummary[1, 45] = "Invoice No";
                        GrdSummary[0, 46] = "Invoice Details";
                        GrdSummary[1, 46] = "Invoice Date";
                        GrdSummary[0, 47] = "Invoice Details";
                        GrdSummary[1, 47] = "Jobcard No";
                        GrdSummary[0, 48] = "Invoice Details";
                        GrdSummary[1, 48] = "Qty";
                    


                        dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Inward", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++) 
                        {


                            GrdSummary.Rows.Add();
                            GrdSummary[i + 2, 1] = dt.Rows[i]["GrnNo"];
                            GrdSummary[i + 2, 2] = dt.Rows[i]["GrnDate"];
                            GrdSummary[i + 2, 3] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 4] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 5] = dt.Rows[i]["Quantity"];

                            //if (Convert.ToDouble(GrdSummary[i + 2, 8]) == 0)
                            //{
                            //    this.GrdSummary.Rows[i+2].Style = this.GrdSummary.Styles["ColumnColor"];
                            //}

                        }
                        }
                       dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue1", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            
                            GrdSummary[i + 2, 6] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 7] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 8] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 9] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 10] = dt.Rows[i]["Quantity"];
                           if (dt.Rows.Count> GrdSummary.Rows.Count-2 )
                            GrdSummary.Rows.Add();
                          

                        }
                        }
                       dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry1", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            
                            GrdSummary[i + 2, 11] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 12] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 13] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 14] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 15] = dt.Rows[i]["Qty"];
                           if (dt.Rows.Count> GrdSummary.Rows.Count-2)
                            GrdSummary.Rows.Add();
                          

                        }
                        }
                       dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue2", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                             
                            GrdSummary[i + 2, 16] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 17] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 18] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 19] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 20] = dt.Rows[i]["Quantity"];
                           if (dt.Rows.Count> GrdSummary.Rows.Count-2 )
                            GrdSummary.Rows.Add();
                          

                        }
                        }
                       dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry2", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                          
                            GrdSummary[i + 2, 21] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 22] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 23] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 24] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 25] = dt.Rows[i]["Qty"];
                           if (dt.Rows.Count> GrdSummary.Rows.Count-2 )
                            GrdSummary.Rows.Add();
                          

                        }
                        }
                       dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Issue", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {                
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                              
                          
                            GrdSummary[i + 2, 26] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 27] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 28] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 29] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 30] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 31] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 32] = dt.Rows[i]["JobCardNo"];
                            
                            
                           if (dt.Rows.Count> GrdSummary.Rows.Count-2 )
                            GrdSummary.Rows.Add();
                          

                        }
                        }
                        dt = BL.SelectGRNTracability(TxtItemCode.Text, "InprocessInspection", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {

                            
                                GrdSummary[i + 2, 33] = dt.Rows[i]["ProdNo"];
                                GrdSummary[i + 2, 34] = dt.Rows[i]["ProdDate"];
                                GrdSummary[i + 2, 35] = dt.Rows[i]["InspectionNo"];
                                GrdSummary[i + 2, 36] = dt.Rows[i]["InspectDate"];
                                GrdSummary[i + 2, 37] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 38] = dt.Rows[i]["OperationCode"];
                                GrdSummary[i + 2, 39] = dt.Rows[i]["QTY"];
                                GrdSummary[i + 2, 40] = dt.Rows[i]["OpNo"];

                                if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                    GrdSummary.Rows.Add();


                            }
                        }

                        dt = BL.SelectGRNTracability(TxtItemCode.Text, "FinalInspection", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                               

                                GrdSummary[i + 2, 41] = dt.Rows[i]["InspNo"];
                                GrdSummary[i + 2, 42] = dt.Rows[i]["InspDt"];
                                GrdSummary[i + 2, 43] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 44] = dt.Rows[i]["QTY"];
                                

                                if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                    GrdSummary.Rows.Add();


                            }
                        }
                        dt = BL.SelectGRNTracability(TxtItemCode.Text, "Invoice", MdlAuto.StrAccYear, TxtSuppName.Text);
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                

                                GrdSummary[i + 2, 45] = dt.Rows[i]["invoiceno"];
                                GrdSummary[i + 2, 46] = dt.Rows[i]["InvoiceDate"];
                                GrdSummary[i + 2, 47] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 48] = dt.Rows[i]["QTY"];


                                if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                    GrdSummary.Rows.Add();


                            }
                        }
                        //this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                        //this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                        //this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor5"];
                        //this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor5"];
                        //this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor6"];
                        //this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor6"];

                        GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                        GrdSummary.Rows[0].AllowMerging = true;
                        GrdSummary.Rows[1].AllowMerging = true;
                        GrdSummary.Rows[2].AllowMerging = true;
                        GrdSummary.Cols[0].AllowMerging = true;
                        GrdSummary.Cols[1].AllowMerging = true;
                        GrdSummary.Cols[2].AllowMerging = true;
                        GrdSummary.Cols[3].AllowMerging = true;
                        GrdSummary.Cols[4].AllowMerging = true;
                        GrdSummary.Cols[5].AllowMerging = true;
                        GrdSummary.Cols[6].AllowMerging = true;
                        GrdSummary.Cols[7].AllowMerging = true;
                        GrdSummary.Cols[8].AllowMerging = true;
                        GrdSummary.Cols[9].AllowMerging = true;
                        GrdSummary.Cols[10].AllowMerging = true;
                        GrdSummary.Cols[13].AllowMerging = true;
                        GrdSummary.Cols[14].AllowMerging = true;
                        GrdSummary.Cols[11].AllowMerging = true;
                        GrdSummary.Cols[12].AllowMerging = true;
                        GrdSummary.Cols[13].AllowMerging = true;
                        GrdSummary.Cols[14].AllowMerging = true;
                        GrdSummary.Cols[15].AllowMerging = true;
                        GrdSummary.Cols[16].AllowMerging = true;
                        GrdSummary.Cols[17].AllowMerging = true;
                        GrdSummary.Cols[18].AllowMerging = true;
                        GrdSummary.Cols[19].AllowMerging = true;
                        GrdSummary.Cols[20].AllowMerging = true;
                        GrdSummary.Cols[21].AllowMerging = true;

                        GrdSummary.Cols[22].AllowMerging = true;
                        GrdSummary.Cols[23].AllowMerging = true;
                        GrdSummary.Cols[24].AllowMerging = true;
                        GrdSummary.Cols[25].AllowMerging = true;
                        GrdSummary.Cols[26].AllowMerging = true;
                        GrdSummary.Cols[27].AllowMerging = true;
                        GrdSummary.Cols[28].AllowMerging = true;
                        GrdSummary.Cols[29].AllowMerging = true;
                        GrdSummary.Cols[30].AllowMerging = true;

                        GrdSummary.Cols[31].AllowMerging = true;
                        GrdSummary.Cols[32].AllowMerging = true;
                        GrdSummary.Cols[33].AllowMerging = true;
                        GrdSummary.Cols[34].AllowMerging = true;
                        GrdSummary.Cols[35].AllowMerging = true;
                        GrdSummary.Cols[36].AllowMerging = true;
                        GrdSummary.Cols[37].AllowMerging = true;
                        GrdSummary.Cols[38].AllowMerging = true;
                        GrdSummary.Cols[39].AllowMerging = true;

                        GrdSummary.Cols[40].AllowMerging = true;
                        GrdSummary.Cols[41].AllowMerging = true;
                        GrdSummary.Cols[42].AllowMerging = true;
                        GrdSummary.Cols[43].AllowMerging = true;
                        GrdSummary.Cols[44].AllowMerging = true;
                        GrdSummary.Cols[45].AllowMerging = true;
                        GrdSummary.Cols[46].AllowMerging = true;
                        GrdSummary.Cols[47].AllowMerging = true;
                        GrdSummary.Cols[48].AllowMerging = true;


                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                        cc1.BackColor = Color.Chocolate ;
                        cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                        SW.SWRowHeaderNoComp(GrdSummary);
                        GrdSummary.AutoSizeCols();
                    }

                }
                        
           
        

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        


    }


        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                    FrmV.Show(this);


              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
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

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
               
                   
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                  

                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                        
                    
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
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

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtInspNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtInspNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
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
              

                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                    FrmV.Show(this);

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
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

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                    
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SupplierCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        //TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                   
               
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
                   
                        
                            Callsearch("SupplierCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                      
                   
                }
                TxtSuppName.Clear();
                //  TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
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

        private void button1_Click(object sender, EventArgs e)
        {

            txtPartCode.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            //TxtSuppCode.Clear();
            txtInvoiceNo.Clear();
            //TxtLocName.Clear();
            dt.Clear();
            GrdPOFlx.Clear();
            GrdPOFlx.DataSource = null;
            dt.Rows.Clear();
          //  GrdPOFlx.Rows = 1;
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            //if (TxtLocCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            //}
            //CmbType.SelectedIndex = 0;

        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Invoice");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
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

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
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
                    Callsearch("Invoice");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                    FrmV.Show(this);
                    e.Handled = true;
                }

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

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }


        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            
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



        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               

                    Callsearch("PoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                    FrmV.Show(this);


               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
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
               
                   
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PoNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        txtPartCode.Clear();
                    
               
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
                    
                        
                            Callsearch("PoNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                        
                   
                }
                txtPartCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            txtPartCode.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            //TxtSuppCode.Clear();
            txtInvoiceNo.Clear();
           // TxtLocName.Clear();
            GrdPOFlx.Rows = 1;
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {

            //if (GrdPOFlx.RowSel > 0)
            //{
            //    DataTable DS = new DataTable();

            //    int Row = GrdPOFlx.RowSel;
            //    int Col = GrdPOFlx.ColSel;
            //    if (GrdPOFlx.ColSel == 8)
            //    {
            //        if (Convert.ToString(GrdPOFlx[Row, 8]) != "0.00")
            //        {
            //            if ((int)e.KeyCode == (int)Keys.Enter)
            //            {
            //                DS = BL.SupGrnSelect("FillPopup", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 10]), Convert.ToString(GrdPOFlx[Row, 4]), "", "", "", "");

            //                //GrdPopup.Rows = 1;
            //                if (DS.Rows.Count > 0)
            //                {
            //                    GrdPopup.Rows = 1;
            //                    GrdPopup.Cols = 4;
            //                    //GrdPOFlx.FrozenCols = 2;
            //                    GrdPopup[0, 0] = "Sl No";
            //                    GrdPopup[0, 1] = "GRN No";
            //                    GrdPopup[0, 2] = "GRN Date";
            //                    GrdPopup[0, 3] = "Quantity";

            //                    for (int i = 0; i < DS.Rows.Count; i++)
            //                    {
            //                        GrdPopup.Rows = GrdPopup.Rows + 1;
            //                        GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
            //                        GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["ReceivedQty"].ToString();

            //                    }
            //                    SW.SWRowHeaderNocomp(GrdPopup);
            //                }
            //            }
            //            PnlPopup.BringToFront();
            //        }
            //    }
            //}
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

    }
}



            
      