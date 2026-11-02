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
    public partial class FrmSubContractorScheduleVsDCDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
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

        public FrmSubContractorScheduleVsDCDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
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
                    CmbGeneralType.Text = "Supplier";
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

                    case "SummaryItemCode":

                         string str1 = "select DISTINCT b.ItemCode,c.ItemName from ViwDCscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "'";

                       if (TxtSuppName.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                       if (TxtPoNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                       if (TxtScheduleNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                       SW.SWComSearch(str1, "SummaryItemCode", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummarySupplier":

                        string str2 = "select DISTINCT a.SubContractCode,d.PartyName from ViwDCscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "'";

                        if (TxtItemName.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SummarySupplier", "a.SubContractCode", "d.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryPONO":

                        string str3 = "select DISTINCT a.PoNo,a.PODate from ViwDCscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SubContractCode=d.PartyCode  and  A.AccYear = '" + MdlAuto.StrAccYear + "'";

                        if (TxtItemName.Text != "")
                        {
                            str3 = str3 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str3 = str3 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtScheduleNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "A.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SummaryPONO", "a.PoNo", "a.PODate", this, "where", "Po No", "PO Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SummaryScheduleNO":

                        string str4 = "select DISTINCT a.ScheduleNo,a.ScheduleDate from ViwDCscheduleAmdNew b,Tbl_SubConPoSchHd a,Tbl_ItemHd c,Tbl_VendorHd d where a.LocationCode=b.LocationCode and  a.ScheduleNo=b.ScheduleNo and b.ItemCode=c.ItemCode and A.SubContractCode=d.PartyCode and  A.AccYear = '" + MdlAuto.StrAccYear + "'";

                        if (TxtItemName.Text != "")
                        {
                            str4 = str4 + "and" + " " + "c.ItemName=" + "'" + TxtItemName.Text + "'";
                        }
                        if (TxtSuppName.Text != "")
                        {
                            str4 = str4 + "and" + " " + "d.PartyName=" + "'" + TxtSuppName.Text + "'";
                        }
                        if (TxtPoNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "SummaryScheduleNO", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "PendingItemCode":

                         string str5 = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwSchVsGrnPend a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                         if (TxtLocCode.Text != "")
                            {
                            str5 = str5 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                           if (TxtScheduleNo.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                            }
                            if (TxtSuppCode.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                            }

                            if (TxtPoNo.Text != "")
                            {
                                str5 = str5 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                            }

                            SW.SWComSearch(str5, "PendingItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "PendingSupplier":
                        string str6 = "Select distinct a.SupCode,b.PartyName from ViwSchVsGrnPend a,Tbl_VendorHd b,Tbl_POSupplierHd c where a.SupCode=b.PartyCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                          if (TxtLocCode.Text != "")
                          {
                              str6 = str6 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                          }
                         if (TxtPoNo.Text != "")
                         {
                             str6 = str6 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                          }

                         if (TxtItemCode.Text != "")
                           {
                               str6 = str6 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                         if (TxtScheduleNo.Text != "")
                         {
                             str6 = str6 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                         }

                         SW.SWComSearch(str6, "PendingSupplier", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                     break;

                    case "PendingPONO":
                     string str7 = "Select distinct a.PoNo,b.PoDate from ViwSchVsGrnPend a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                    if (TxtLocCode.Text != "")
                     {
                         str7 = str7 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                     }
                    if (TxtSuppCode.Text != "")
                     {
                        str7 = str7 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                     }

                     if (TxtItemCode.Text != "")
                      {
                         str7 = str7 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                      }
                      if (TxtScheduleNo.Text != "")
                       {
                          str7 = str7 + " " + "and" + " " + "a.ScheduleNo=" + "'" + TxtScheduleNo.Text + "'";
                       }

                      SW.SWComSearch(str7, "PendingPONO", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      break;

                    case "PendingScheduleNO":
                      string str8 = "Select distinct a.ScheduleNo,A.ScheduleDate from ViwSchVsGrnPend a where a.PendingQty>0 and a.ScheduleDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  ";

                    if (TxtLocCode.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                         }
                    if (TxtPoNo.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
                         }

                     if (TxtItemCode.Text != "")
                         {
                             str8 = str8 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                         }
                     if (TxtSuppCode.Text != "")
                     {
                         str8 = str8 + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
                     }
                     SW.SWComSearch(str8, "PendingScheduleNO", "a.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                    //if (CmbType.Text == "Summary")
                    //{

                        GrdPOFlx.Rows = 1;
                        GrdPOFlx.Cols = 14;
                        //GrdPOFlx.FrozenCols = 2;
                        GrdPOFlx[0, 0] = "PO No";
                        GrdPOFlx[0, 1] = "SubContractor Code";
                        GrdPOFlx[0, 2] = "Schedule No";
                        GrdPOFlx[0, 3] = "Schedule Date";
                        GrdPOFlx[0, 4] = "Item Code";
                        GrdPOFlx[0, 5] = "Item Name";
                        GrdPOFlx[0, 6] = "Customer Part No";
                        GrdPOFlx[0, 7] = "Operation Name";
                        GrdPOFlx[0, 8] = "Schedule Qty";
                        GrdPOFlx[0, 9] = "DC No";
                        GrdPOFlx[0, 10] = "DC Date";
                        GrdPOFlx[0, 11] = "DC Qty";
                        GrdPOFlx[0, 12] = "Pending Qty";
                        GrdPOFlx[0, 13] = "PO No";

                        GrdPOFlx.OutlineCol = 0;
                        GrdPOFlx.set_ColWidth(0, 220);
                        Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        ds = BL.SelectSCSchVsDC(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Summary", TxtFrom.Text, TxtTo.Text);
                        GrdPOFlx.Rows = 1;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                            {
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                                GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();

                                GrdPOFlx[GrdPOFlx.Rows - 1, 1] = ds.Tables[0].Rows[i]["SubContractCode"].ToString();

                                //for (int j = 0; j < ds.Tables[1].Rows.Count; j++)
                                //{
                                //if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                //{
                                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 2] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");

                                    GrdPOFlx[GrdPOFlx.Rows - 1, 4] = ds.Tables[1].Rows[i]["ItemCode"].ToString();
                                    //GrdPOFlx[GrdPOFlx.Rows - 1, 6] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[j]["ItemCode"].ToString());
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 5] = ds.Tables[1].Rows[i]["ItemName"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 6] = ds.Tables[1].Rows[i]["CustomerPartNo"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[i]["OpName"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[i]["ScheduleQty"].ToString();
                                    //String DesmemoNo = SW.SWGet_NameTwo("DesMemoNo", "Tbl_SCDcHd", "SubContCode", ds.Tables[0].Rows[i]["SubContractCode"].ToString(), "SubContPoNo", ds.Tables[0].Rows[i]["PoNo"].ToString());
                                   // GrdPOFlx[GrdPOFlx.Rows - 1, 9] = SW.SWGet_NameTwo("DesMemoNo", "Tbl_SCDcDt","DesMemoNo",DesmemoNo, "ItemCode", ds.Tables[1].Rows[i]["ItemCode"].ToString());
                                   //////// GrdPOFlx[GrdPOFlx.Rows - 1, 9] = SW.SWGet_NameTwo("DesMemoNo", "Tbl_SCDcHd", "SubContCode", ds.Tables[0].Rows[i]["SubContractCode"].ToString(), "SubContPoNo", ds.Tables[0].Rows[i]["PoNo"].ToString());
                                   ////////if (!string.IsNullOrEmpty(Convert.ToString(GrdPOFlx[GrdPOFlx.Rows - 1, 10])))
                                   //////// {
                                   ////////     GrdPOFlx[GrdPOFlx.Rows - 1, 10] = Convert.ToDateTime(SW.SWGet_NameThree("DesMemoDate", "Tbl_SCDcHd", "SubContCode", ds.Tables[0].Rows[i]["SubContractCode"].ToString(), "SubContPoNo", ds.Tables[0].Rows[i]["PoNo"].ToString(),"ScheduleNo", ds.Tables[0].Rows[i]["ScheduleNo"].ToString())).ToString("dd/MM/yyyy");
                                   //////// }
                                   //////// else
                                   //////// {
                                   ////////     GrdPOFlx[GrdPOFlx.Rows - 1, 10] = SW.SWGet_NameThree("DesMemoDate", "Tbl_SCDcHd", "SubContCode", ds.Tables[0].Rows[i]["SubContractCode"].ToString(), "SubContPoNo", ds.Tables[0].Rows[i]["PoNo"].ToString(), "ScheduleNo", ds.Tables[0].Rows[i]["ScheduleNo"].ToString());
                                   //////// }

                                    if (ds.Tables[1].Rows[i]["DesMemoNo"].ToString() == "" || ds.Tables[1].Rows[i]["DesMemoNo"].ToString() == null)
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = "";
                                    }
                                    else
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[i]["DesMemoNo"].ToString();
                                    }

                                    if (ds.Tables[1].Rows[i]["DesMemoDate"].ToString() == "" || ds.Tables[1].Rows[i]["DesMemoDate"].ToString() == null)
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = "";
                                    }
                                    else
                                    {
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[i]["DesMemoDate"].ToString();
                                    }
                                    //GrdPOFlx[GrdPOFlx.Rows - 1, 8] = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "Tbl_SCDcHd", "SubContCode", ds.Tables[0].Rows[i]["SubContractCode"].ToString())).ToString("dd/MM/yyyy");
                                        //SW.SWGet_Name("DesMemoDate", "Tbl_SCDcHd", "ScheduleNo", ds.Tables[0].Rows[i]["ScheduleNo"].ToString());
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[1].Rows[i]["RetQuantity"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = ds.Tables[1].Rows[i]["PendingQty"].ToString();
                                    GrdPOFlx[GrdPOFlx.Rows - 1, 13] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                    ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[i]["ScheduleQty"].ToString());
                                    recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[i]["RetQuantity"].ToString());
                                    CONQty = CONQty + Convert.ToDouble(ds.Tables[1].Rows[i]["PendingQty"].ToString());
                                //}
                                //}

                            }
                            GrdPOFlx.set_ColHidden(13, true);
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                            GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                            GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ordQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 11] = recQty.ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 12] = CONQty.ToString();
                            //GrdPOFlx[GrdPOFlx.Rows - 1, 10] = PndQty.ToString();

                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                            GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                            GrdPOFlx.AutoSizeCols();
                        }

                    //}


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
                        //Double ordQty = 0.00, recQty = 0.00, PndQty = 0.00, CONQty = 0.00;
                        ds = BL.SelectSchVsGrnPend(TxtLocCode.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtPoNo.Text, TxtScheduleNo.Text, "Pending", TxtFrom.Text, TxtTo.Text);
                        GrdPOFlx.Rows = 1;
                        if (ds.Tables[0].Rows.Count > 0)
                        {
                            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                            {
                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                                GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                //GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(ds.Tables[0].Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                                GrdPOFlx[GrdPOFlx.Rows - 1, 1] = ds.Tables[0].Rows[i]["SupCode"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 2] = ds.Tables[0].Rows[i]["SupName"].ToString();




                                for (int j = 0; j < ds.Tables[1].Rows.Count; j++)
                                {
                                    if (ds.Tables[0].Rows[i]["PoNo"].ToString() == ds.Tables[1].Rows[j]["PoNo"].ToString())
                                    {
                                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 3] = ds.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 4] = Convert.ToDateTime(ds.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 5] = ds.Tables[1].Rows[j]["ItemCode"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[j]["ItemName"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[j]["OrderQty"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["ReceivedQty"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 11] = ds.Tables[0].Rows[i]["PoNo"].ToString();
                                        //GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["ConversionQty"].ToString();
                                        //if (ds.Tables[0].Rows[i]["ChkOpen"].ToString() == "0")
                                        //{
                                        //    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[j]["PendingQty"].ToString();
                                        //}
                                        //else
                                        //{
                                        //    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = "";
                                        //}

                                        GrdPOFlx[GrdPOFlx.Rows - 1, 6] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", ds.Tables[1].Rows[j]["ItemCode"].ToString());
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 7] = ds.Tables[1].Rows[j]["ItemName"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 8] = ds.Tables[1].Rows[j]["OrderQty"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 9] = ds.Tables[1].Rows[j]["ReceivedQty"].ToString();
                                        GrdPOFlx[GrdPOFlx.Rows - 1, 10] = ds.Tables[1].Rows[j]["PendingQty"].ToString();
                                        ordQty = ordQty + Convert.ToDouble(ds.Tables[1].Rows[j]["OrderQty"].ToString());
                                        recQty = recQty + Convert.ToDouble(ds.Tables[1].Rows[j]["ReceivedQty"].ToString());
                                        PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[j]["PendingQty"].ToString());
                                        //CONQty = CONQty + Convert.ToDouble(ds.Tables[1].Rows[j]["ConversionQty"].ToString());
                                        //if (ds.Tables[0].Rows[i]["ChkOpen"].ToString() == "0")
                                        //{
                                        //    PndQty = PndQty + Convert.ToDouble(ds.Tables[1].Rows[j]["PendingQty"].ToString());
                                        //}

                                    }
                                }

                            }
                        }
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                        GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                        GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                        GrdPOFlx[GrdPOFlx.Rows - 1, 6] = ordQty.ToString();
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




            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

                
        }


        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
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
                           
                       //}
                       //else
                       //{
                           
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummaryItemCode");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingItemCode");
                       //    }
                       //}

                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                       FrmV.Show(this);
                   }
            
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
                        
                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCSummaryItemCode");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingItemCode");
                    //    }
                    //}

                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                    FrmV.Show(this);
                }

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
                       //}
                       //else
                       //{
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummaryItemCode");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingItemCode");
                       //    }
                       //}

                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                       //}
                       //else
                       //{
                       //    if (CmbType.Text == "Summary")
                       //    {
                       //        Callsearch("SCSummarySupplier");
                       //    }

                       //    else if (CmbType.Text == "Pending")
                       //    {
                       //        Callsearch("SCPendingSupplier");
                       //    }
                       //}
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                       FrmV.Show(this);
                   }
            
           
                    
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
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummarySupplier");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                    //    else
                    //    {
                    //        if (CmbType.Text == "Summary")
                    //        {
                    //            Callsearch("SCSummarySupplier");
                    //        }

                    //        else if (CmbType.Text == "Pending")
                    //        {
                    //            Callsearch("SCPendingSupplier");
                    //        }
                    //    }
                    //}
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

                      //  }
                       
                      //else
                      //{
                      //     if (CmbType.Text == "Summary")
                      //     {
                      //         Callsearch("SCSummarySupplier");
                      //     }

                      //     else if (CmbType.Text == "Pending")
                      //     {
                      //         Callsearch("SCPendingSupplier");
                      //     }
                      // }

                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
            
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
            try
            {
                 GrdPOFlx.Rows = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
            try
            {
                GrdPOFlx.Rows = 1;
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 GrdPOFlx.Rows = 1;
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
                            Callsearch("SummaryPONO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingPONO");
                        }
                    //}
                    //else
                    //{
                    //     if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCSummaryPONO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingPONO");
                    //    }
                    //}
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                        FrmV.Show(this);
                    }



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
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryPONO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                      
                        
                    //}
                    //else
                    //{
                    //     if (CmbType.Text == "Summary")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SCSummaryPONO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);

                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtPoNo.Clear();
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SCPendingPONO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);

                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtPoNo.Clear();
                    //    }
                      
                    //}
                   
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
                        //if (CmbGeneralType.Text == "Supplier")
                        //{
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryPONO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingPONO");
                            }
                        //}

                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SCSummaryPONO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("SCPendingPONO");
                        //    }
                        //}

                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 GrdPOFlx.Rows = 1;
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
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
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {
            
            if (GrdPOFlx.RowSel > 0)
            {
                DataTable DS = new DataTable();

                int Row = GrdPOFlx.RowSel;
                int Col = GrdPOFlx.ColSel;
                if (GrdPOFlx.ColSel == 9)
                {
                    if (Convert.ToString(GrdPOFlx[Row, 9]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            DS = BL.SupGrnSelect("FillPopup1", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 11]), Convert.ToString(GrdPOFlx[Row, 5]), Convert.ToString(GrdPOFlx[Row, 3]), "", "", "");

                            //GrdPopup.Rows = 1;
                            if (DS.Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 6;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "GRN No";
                                GrdPopup[0, 2] = "GRN Date";
                                GrdPopup[0, 3] = "Schedule No";
                                GrdPopup[0, 4] = "Schedule Date";
                                GrdPopup[0, 5] = "Quantity";
                               

                                for (int i = 0; i < DS.Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1; 
                                    GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["SchlNo"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 4] = Convert.ToDateTime(DS.Rows[i]["SchDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPopup[GrdPopup.Rows - 1, 5] = DS.Rows[i]["ReceivedQty"].ToString();
                                    GrdPopup.AutoSizeCols();
                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                            }
                        }
                        PnlPopup.BringToFront();
                    }
                }
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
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

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {

            try
            {
                SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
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

        private void DTP6_Validated(object sender, EventArgs e)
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
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            Callsearch("SummaryScheduleNO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingScheduleNO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                        FrmV.Show(this);

                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCScheduleNO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingScheduleNO");
                    //    }
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //    FrmV.Show(this);
                    //}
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
                    //if (CmbGeneralType.Text == "Supplier")
                    //{
                        if (CmbType.Text == "Summary")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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

                    //}
                    //else
                    //{
                    //      if (CmbType.Text == "Summary")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("SummaryScheduleNO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);
                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtSuppCode.Clear();
                    //        TxtSuppName.Clear();
                    //    }
                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        int keyCode = (int)Keys.F1;
                    //        if ((int)e.KeyCode == keyCode)
                    //        {
                    //            Callsearch("PendingScheduleNO");
                    //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //            FrmV.Show(this);
                    //        }
                    //        else
                    //        {
                    //            e.SuppressKeyPress = false;
                    //            e.Handled = true;
                    //        }

                    //        e.Handled = true;
                    //        TxtSuppCode.Clear();
                    //        TxtSuppName.Clear();
                    //    }

                   
                    //}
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
                    //    if (CmbGeneralType.Text == "Supplier")
                    //    {
                            if (CmbType.Text == "Summary")
                            {
                                Callsearch("SummaryScheduleNO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingScheduleNO");
                            }
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    //    else
                    //    {
                    //        if (CmbType.Text == "Summary")
                    //        {
                    //            Callsearch("SummaryScheduleNO");
                    //        }

                    //        else if (CmbType.Text == "Pending")
                    //        {
                    //            Callsearch("PendingScheduleNO");
                    //        }
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //        FrmV.Show(this);
                    //        e.Handled = true;
                    //    }

                    //}
                }
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress_1(object sender, KeyPressEventArgs e)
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
                                Callsearch("SummaryPONO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingPONO");
                            }

                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SCSummaryPONO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("SCPendingPONO");
                        //    }

                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        //    FrmV.Show(this);
                        //    e.Handled = true;
                        //}


                    }
                    TxtPoNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGeneralType.Text == "")
                //{
                //    MessageBox.Show("Select The Type", SW.strCompanyName);
                //    TxtLocCode.Focus();
                //    return;
                //}
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter_1(object sender, EventArgs e)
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

        private void TxtLocCode_KeyDown_1(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    //if (CmbGeneralType.Text == "")
                    //{
                    //    MessageBox.Show("Select The Type", SW.strCompanyName);
                    //    TxtLocCode.Focus();
                    //    return;
                    //}
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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

        private void TxtLocCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (CmbGeneralType.Text == "")
                    //{
                    //    MessageBox.Show("Select The Type", SW.strCompanyName);
                    //    TxtLocCode.Focus();
                    //    return;
                    //}
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave_1(object sender, EventArgs e)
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

        private void TxtLocCode_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_DoubleClick_1(object sender, EventArgs e)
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
                            Callsearch("SummaryScheduleNO");
                        }

                        else if (CmbType.Text == "Pending")
                        {
                            Callsearch("PendingScheduleNO");
                        }
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                        FrmV.Show(this);

                    //}
                    //else
                    //{
                    //    if (CmbType.Text == "Summary")
                    //    {
                    //        Callsearch("SCScheduleNO");
                    //    }

                    //    else if (CmbType.Text == "Pending")
                    //    {
                    //        Callsearch("SCPendingScheduleNO");
                    //    }
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                    //    FrmV.Show(this);
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyDown_1(object sender, KeyEventArgs e)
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
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SummaryScheduleNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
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

                //    }
                //    else
                //    {
                //        if (CmbType.Text == "Summary")
                //        {
                //            int keyCode = (int)Keys.F1;
                //            if ((int)e.KeyCode == keyCode)
                //            {
                //                Callsearch("SummaryScheduleNO");
                //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                //                FrmV.Show(this);
                //            }
                //            else
                //            {
                //                e.SuppressKeyPress = false;
                //                e.Handled = true;
                //            }

                //            e.Handled = true;
                //            TxtSuppCode.Clear();
                //            TxtSuppName.Clear();
                //        }
                //        else if (CmbType.Text == "Pending")
                //        {
                //            int keyCode = (int)Keys.F1;
                //            if ((int)e.KeyCode == keyCode)
                //            {
                //                Callsearch("PendingScheduleNO");
                //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                //                FrmV.Show(this);
                //            }
                //            else
                //            {
                //                e.SuppressKeyPress = false;
                //                e.Handled = true;
                //            }

                //            e.Handled = true;
                //            TxtSuppCode.Clear();
                //            TxtSuppName.Clear();
                //        }


                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyPress_1(object sender, KeyPressEventArgs e)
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
                                Callsearch("SummaryScheduleNO");
                            }

                            else if (CmbType.Text == "Pending")
                            {
                                Callsearch("PendingScheduleNO");
                            }
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCScheduleVsDCRep");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    if (CmbType.Text == "Summary")
                        //    {
                        //        Callsearch("SummaryScheduleNO");
                        //    }

                        //    else if (CmbType.Text == "Pending")
                        //    {
                        //        Callsearch("PendingScheduleNO");
                        //    }
                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScheduleVsGrnRep");
                        //    FrmV.Show(this);
                        //    e.Handled = true;
                        //}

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

        private void TxtLocCode_DockChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click_1(object sender, EventArgs e)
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

        private void button2_Click_1(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void GrdPOFlx_KeyDown_1(object sender, KeyEventArgs e)
        {
            ////if (CmbGeneralType.Text == "Supplier")
            ////{
            //    if (GrdPOFlx.RowSel > 0)
            //    {
            //        DataTable DS = new DataTable();

            //        int Row = GrdPOFlx.RowSel;
            //        int Col = GrdPOFlx.ColSel;
            //        if (GrdPOFlx.ColSel == 9)
            //        {
            //            if (Convert.ToString(GrdPOFlx[Row, 9]) != "0.00")
            //            {
            //                if ((int)e.KeyCode == (int)Keys.Enter)
            //                {
            //                    DS = BL.SupGrnSelect("FillPopup1", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 11]), Convert.ToString(GrdPOFlx[Row, 5]), Convert.ToString(GrdPOFlx[Row, 3]), "", "", "");

            //                    //GrdPopup.Rows = 1;
            //                    if (DS.Rows.Count > 0)
            //                    {
            //                        GrdPopup.Rows = 1;
            //                        GrdPopup.Cols = 6;
            //                        //GrdPOFlx.FrozenCols = 2;
            //                        GrdPopup[0, 0] = "Sl No";
            //                        GrdPopup[0, 1] = "GRN No";
            //                        GrdPopup[0, 2] = "GRN Date";
            //                        GrdPopup[0, 3] = "Schedule No";
            //                        GrdPopup[0, 4] = "Schedule Date";
            //                        GrdPopup[0, 5] = "Quantity";


            //                        for (int i = 0; i < DS.Rows.Count; i++)
            //                        {
            //                            GrdPopup.Rows = GrdPopup.Rows + 1;
            //                            GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
            //                            GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
            //                            GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["SchlNo"].ToString();
            //                            GrdPopup[GrdPopup.Rows - 1, 4] = Convert.ToDateTime(DS.Rows[i]["SchDate"].ToString()).ToString("dd/MM/yyyy");
            //                            GrdPopup[GrdPopup.Rows - 1, 5] = DS.Rows[i]["ReceivedQty"].ToString();
            //                            GrdPopup.AutoSizeCols();
            //                        }
            //                        SW.SWRowHeaderNocomp(GrdPopup);
            //                    }
            //                }
            //                PnlPopup.BringToFront();
            //            }
            //        //}
            //    }
            //}
        }

        private void BtnClose_Click_1(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtPoNo_Enter_1(object sender, EventArgs e)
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

        private void TxtFrom_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtTo_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void DTP6_ValueChanged_1(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP6.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }
     
    }
}



            
      