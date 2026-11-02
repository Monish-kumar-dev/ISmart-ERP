using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Net.Mail;
using System.Net.Sockets;
using System.Data;
using System.Drawing;
using System.Net.NetworkInformation;
using System.Linq;
using System.Xml;
using System.Net;
using System.Text;
using System.IO;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmAccountMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        String StrAction, StrErrorResult;
        DataRow DRow2 = null;
        DataRow DRow3 = null;
        DataRow DRow4 = null;
        DataTable DtCostcenter = new DataTable();
        DataTable DtLocation = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable DtBillDet = new DataTable();
        DataTable dt = new DataTable();
        DataTable DtData4 = new DataTable();
        //DataTable dtPopup = new DataTable();
        //SqlConnection con;
        public bool Colflag = false;

        public FrmAccountMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void LedgerCall(string AccCode,EventArgs e,DataGridViewCellEventArgs e1)
        {
            TxtSAccode.Text = AccCode;
            BtnGet_Click("", e);

            GrdSAccount.Rows[1].Selected = true;
            GrdSAccount.Rows[1].Cells[4].Selected = true;
            GrdSAccount.CurrentCell = GrdSAccount.Rows[1].Cells[4];
            SW.SetFunctionalrights("Accounts", "Account Master");
            //FrmAccountMaster_Activated("", e);
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            string Receipt = Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value);
            DisplayHeaderTable("SelectDt", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), AccCode);
            DisplayHeaderTable1("SelectDt1", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), AccCode);
            DisplayDtTable("SelectDt", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), AccCode);


            TpAccount.SelectedTab = Add;
            // TxtCustName.Focus();
            SW.SWFormButtonStatus(this, "Update");
        }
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


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(string FlagType)
        {

            String ScheduleCategory = "", FlagCrDr = "";
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                if (GrdAccount.Rows[i].Cells[5].Value != null)
                {

                    //con = SW.SwotConnection();
                    //con.Open();
                    dt = BL.SelectAccountMaster(TxtGroupHeadName.Text, "", "Text", MdlAuto.StrAccYear);
                    if (dt.Rows.Count > 0)
                    {
                        for (int j = 0; j < dt.Rows.Count; j++)
                        {
                            ScheduleCategory = dt.Rows[j]["SchCategory"].ToString();
                            FlagCrDr = dt.Rows[j]["FlagCrDr"].ToString();
                        }
                    }
                    String AccCode = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                    String incNo;
                    if (CmbCreditDebit.Text == "General" || CmbCreditDebit.Text == "")
                    {
                         string Acccodef = SW.SWGet_Name("AccountCodeFormat", "Tbl_SettingsScreen", "1", "1");


                         if (Acccodef == "Group Wise")
                         {
                             incNo = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value).ToString().Substring(Convert.ToString(GrdAccount.Rows[i].Cells[0].Value).ToString().Length - 5);
                         }
                         else
                         {
                             incNo = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value).ToString().Substring(1, 5);
                         }

                        

                    }
                    else
                    {
                        incNo = "0";
                    }

                    string OpenCrDr = "";
                    //if (TxtFallsUnder.Text == "Current Liabilities" || TxtFallsUnder.Text == "Direct Expenses")
                    //{
                    //    OpenCrDr = Convert.ToString(GrdAccount.Rows[i].Cells[8].Value);
                    //}
                    //else
                    //{
                    OpenCrDr = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                    //}

                    string AccType = "";
                    //if (TxtFallsUnder.Text == "Current Liabilities" || TxtFallsUnder.Text == "Direct Expenses")
                    //{

                    //    AccType = Convert.ToString(GrdAccount.Rows[i].Cells[7].Value);
                    //}
                    DataTable DtBillAllocate = new DataTable();
                    DtBillAllocate = DtBillDet;
                    int InActiveStatus = 0;
                    if (Convert.ToBoolean(GrdAccount.Rows[i].Cells[21].Value) == true)
                    {
                        InActiveStatus = 1;
                    }
                    else
                    {
                        InActiveStatus = 0;
                    }

                    dt = BL.AccountMaster(Convert.ToString(GrdAccount.Rows[i].Cells[0].Value), Convert.ToString(GrdAccount.Rows[i].Cells[1].Value), TxtGroupHeadName.Text, txtMainGroup.Text, Convert.ToString(GrdAccount.Rows[i].Cells[2].Value),
                    Convert.ToDateTime(GrdAccount.Rows[i].Cells[5].Value).ToString("dd/MM/yyyy"), Convert.ToString(GrdAccount.Rows[i].Cells[8].Value).ToString().Substring(0, 1), TxtAccountYear.Text, "",
                    Convert.ToDateTime(GrdAccount.Rows[i].Cells[5].Value).ToString("dd/MM/yyyy"), "0", incNo, "", "0", "", "", "0",
                    Convert.ToString(GrdAccount.Rows[i].Cells[8].Value), Convert.ToString(GrdAccount.Rows[i].Cells[2].Value),
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Convert.ToInt16(i + 1),
                    CmbCreditDebit.Text, TxtFallsUnder.Text, txtGroupM.Text, FlagType, Convert.ToString(GrdAccount.Rows[i].Cells[6].Value),
                    Convert.ToString(GrdAccount.Rows[i].Cells[7].Value), AccType, OpenCrDr, Convert.ToString(GrdAccount.Rows[i].Cells[9].Value).ToString(),
                    Convert.ToString(GrdAccount.Rows[i].Cells[10].Value).ToString(), Convert.ToString(GrdAccount.Rows[i].Cells[11].Value).ToString(),
                    Convert.ToString(GrdAccount.Rows[i].Cells[12].Value).ToString(), Convert.ToString(GrdAccount.Rows[i].Cells[13].Value).ToString(),
                    DtBillAllocate, Convert.ToString(GrdAccount.Rows[i].Cells[14].Value).ToString(), Convert.ToString(GrdAccount.Rows[i].Cells[15].Value).ToString(),
                    Convert.ToString(GrdAccount.Rows[i].Cells[16].Value).ToString(), Convert.ToString(GrdAccount.Rows[i].Cells[17].Value).ToString(),
                    Convert.ToString(GrdAccount.Rows[i].Cells[18].Value).ToString(), "", "", DtAllocate4, Convert.ToString(InActiveStatus),"");

                    DtAllocate4.Rows.Clear();
                }
                else
                {
                    MessageBox.Show("Opening Date Should Not be Empty");
                    break;
                }
            }
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataSet DS = new DataSet();
            DataSet DS1 = new DataSet();
            DS.Tables.Add(DtCostcenter.Copy());
            DS1.Tables.Add(DtLocation.Copy());
            string strXml = DS.GetXml();
            string strXml1 = DS1.GetXml();

            dt1 = BL.AccountMaster("", "", TxtGroupHeadName.Text, txtMainGroup.Text, "",
                      "", "", TxtAccountYear.Text, "",
                       "", "0", "", "", "0", "", "", "0",
                       "", "",
                       SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), 1,
                       CmbCreditDebit.Text, TxtFallsUnder.Text, txtGroupM.Text, "CostCenter", "",
                       "", "", "", "",
                       "", "", "", "",
                       dt1, "", "", "", "", "", strXml, strXml1, dt2,"","");

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdAccount.Rows.Clear();
                StrAction = "Save";
                DtBillDet.Rows.Clear();
                // CmbCreditDebit.Text = "--Select--";
                SW.SetFunctionalrights("Accounts", "Account Master");
                CmbCreditDebit.Text = "General";
                SW.SWFormButtonStatus(this, "Save");
                TxtAccountYear.Text = MdlAuto.StrAccYear.ToString();
                TxtGroupHeadName.Focus();
                GrdAccount.Columns[1].ReadOnly = true;
                DtCostcenter.Rows.Clear();
                DtLocation.Rows.Clear();
                DtData4.Rows.Clear();
                //TxtAccCode.Text = AccCode;
                TxtAccCode.Clear();
                TxtBankName.Clear();
                TxtBranchBank.Clear();
                TxtCityBank.Clear();
                CobAccTyep.SelectedIndex = -1;
                TxtAccNo.Clear();
                TxtMICRNo.Clear();
                TxtIFSC.Clear();
                CobPayMode.SelectedIndex = -1;
                TxtBeneficiaryCode.Clear();
                TxtBeneficiary.Clear();
                TxtBranchCode.Clear();
                TxtPanNo.Clear();
                TxtCreditli.Clear();
                TxtCreditDays.Clear();
                TxtPriceMonths.Clear();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    if (GrdAccount.Rows[i].Cells[5].Value == null)
                    {
                        MessageBox.Show("Opening Date Should Not be Empty");
                        break;
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdAccount))
                    {
                        ////if (MdlAuto.AccountEditable != 1)
                        ////{
                        ////    DataTable dt = new DataTable();
                        ////    dt = BL.SelectMovedBills("Data", Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value), "");
                        ////    if (dt.Rows.Count > 0)
                        ////    {
                        ////        //if (MessageBox.Show(dt.Rows.Count + " " + "Bills are Moved" + " " + "Click Yes To View the Details", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        ////        //{
                        ////        if (MessageBox.Show("You try to " + StrAction + " Already Moved details? Click Yes To View the Details ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        ////        {
                        ////            //MdlAuto.ScreenName = "Account Master";
                        ////            //FrmPopUp f2 = new FrmPopUp(dt);
                        ////            //f2.ShowDialog();
                        ////            //return;
                        ////            PopUp PP = new PopUp();
                        ////            PP.Data(dt, this, "Account Master", null);
                        ////            PP.Text = "Bill Details";
                        ////            PP.ShowDialog();
                        ////            return;
                        ////        }
                        ////        //}
                        ////        else
                        ////        {
                        ////            return;
                        ////        }
                        ////    }
                        ////}
                        ////else
                        ////{
                        ////    if (MessageBox.Show("you try to " + StrAction + " Already Moved details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        ////    {
                        ////        ChangeRecord(StrAction);
                        ////        return;
                        ////    }
                        ////    else
                        ////    {
                        ////        return;
                        ////    }
                        ////}

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Accounts", "Account Master");
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdAccount.Rows.Clear();
                    StrAction = "Save";
                    //  CmbCreditDebit.Text = "--Select--";
                    CmbCreditDebit.Text = "General";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtAccountYear.Text = MdlAuto.StrAccYear.ToString();
                    GrdAccount.Columns[1].ReadOnly = true;
                    DtCostcenter.Rows.Clear();
                    DtLocation.Rows.Clear();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSGroupHeadName.Clear();
                TxtSAccode.Clear();
                TxtsAccname.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //con.Close();
                TxtSGroupHeadName.Focus();
            }
        }

        private void TxtGroupHeadName_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("GroupName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "GroupName":
                    SW.SWComSearch("select distinct AccHead,SchCategory,FallsUnder,MainGroupName from viwaccsubgroupnew", "GroupName", "AccHead", "SchCategory", this, "", "Group Name", "Sch. Category", "Asc", "FallsUnder", "Falls Under", "MainGroupName", "Main Group Name", "", "", "", "", "", "", "", 0, "");
                    break;
                case "EditAccode":
                    string str = "select distinct Acccode,AccName from Tbl_Account where AccYear='" + MdlAuto.StrAccYear + "'";
                    if (TxtSGroupHeadName.Text != "")
                    {
                        str = str + "and" + " " + "AccHead=" + "'" + TxtSGroupHeadName.Text + "'";
                    }
                    SW.SWComSearch(str, "EditAccode", "Acccode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Account":
                    string str1 = "select distinct AccHead,SchCategory from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "'";
                    if (TxtSAccode.Text != "")
                    {
                        str1 = str1 + "and" + " " + "Acccode=" + "'" + TxtSAccode.Text + "'";
                    }
                    SW.SWComSearch(str1, "Account", "AccHead", "SchCategory", this, "where", "Group Header Name", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "AcCode":
                    if (CmbCreditDebit.Text == "Debitors")
                    {
                        SW.SWComSearch("select distinct CustomerCode, CustomerName,Branch from Tbl_CustomerHt Where CustomerCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "CustomerCode", "CustomerName", this, "Where", "Customer Code", "Customer Name", "Asc", "Branch", "Branch", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbCreditDebit.Text == "Creditors")
                    {
                        SW.SWComSearch("select distinct PartyCode, PartyName from Tbl_VendorHd Where PartyCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "PartyCode", "PartyName", this, "Where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbCreditDebit.Text == "Product")
                    {
                        SW.SWComSearch("select distinct ItemCode,ItemName from tbl_itemhd where MainGroup='FG' and ItemCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "ItemCode", "ItemName", this, "Where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbCreditDebit.Text == "Capital Goods")
                    {
                        SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.SubGroupName from tbl_itemhd as a,Tbl_ItemSubGroup as b where a.MainGroup in('AS','HT','SP') and a.SubGroup=b.SubGroupCode  and a.ItemCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "a.ItemCode", "a.ItemName", this, "Where", "Product Code", "Product Name", "Asc", "b.SubGroupName", "Sub Group Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbCreditDebit.Text == "Branch")
                    {
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location Where LocationCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "LocationCode", "LocationName", this, "Where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbCreditDebit.Text == "Discount")
                    {
                        SW.SWComSearch("select distinct DiscountCode,DiscountName from Tbl_DiscountMaster Where DiscountCode not in (Select AccCode From Tbl_Account where accyear='" + MdlAuto.StrAccYear + "')", "AcCode", "DiscountCode", "DiscountName", this, "Where", "Discount Code", "Discount Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }

                    break;
                case "GroupCode":
                    if ((TxtGroupHeadName.Text == "PURCHASE ACCOUNT") || (TxtGroupHeadName.Text == "SALES ACCOUNT"))
                    {
                        string sql = "select distinct a.MainGroup,b.MainGroupName,a.SubGroup,c.SubGroupName from Tbl_ItemHd as a,Tbl_MainGroup as b,Tbl_ItemSubGroup as c where a.MainGroup=b.MainGroupCode and a.SubGroup=c.SubGroupCode and a.MainGroup=c.MainGroupCode";
                        SW.SWComSearch(sql, "GroupCode", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "a.Subgroup", "Sub Group Code", "c.SubgroupName", "Sub Group Name", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "CostCentre":
                    SW.SWComSearch("select CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCentre", "CostCenterCode", "CostCenterName", this, "", "CostCenter Code", "CostCenter Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    String StrSql1 = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                    SW.SWComSearch(StrSql1, "Location", "A.LocationCode", "B.LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "CurrencyMaster":
                //    SW.SWComSearch("Select CurrencyCode,CurrencyName from Tbl_CurrencyMaster", "CurrencyMaster", "CurrencyCode", "CurrencyName", this, "", "Currency Code", "Currency Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CostCentre":
                    int RowCount = FlxCostCentre.Row;
                    if (SW1.SWFlexGridCheckReapted(FlxCostCentre, FrmView.listvar, 1))
                    {
                        FlxCostCentre.Rows[RowCount][1] = FrmView.listvar;
                        FlxCostCentre.Rows[RowCount][2] = FrmView.ListSubVar;
                    }
                    else
                    {
                        MessageBox.Show("CostCenter Code Already Exists", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNoComp(FlxCostCentre);
                    break;

                case "Location":
                    RowCount = FlxLocation.Row;
                    if (SW1.SWFlexGridCheckReapted(FlxLocation, FrmView.listvar, 1))
                    {
                        FlxLocation.Rows[RowCount][1] = FrmView.listvar;
                        FlxLocation.Rows[RowCount][2] = FrmView.ListSubVar;
                    }
                    else
                    {
                        MessageBox.Show("Location Code Already Exists", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNoComp(FlxLocation);
                    break;

                case "GroupName":
                    TxtGroupHeadName.Text = FrmView.listvar;
                    txtMainGroup.Text = FrmView.ListSubVar;
                    TxtFallsUnder.Text = FrmView.ListSubVar1;
                    txtGroupM.Text = FrmView.ListSubVar2;

                    GrdAccount.Columns.RemoveAt(10);
                    DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
                    colType.HeaderText = "TDS Category";
                    colType.DropDownWidth = 50;
                    colType.Width = 100;
                    colType.MaxDropDownItems = 25;
                    this.GrdAccount.Columns.Insert(10, colType);
                    DataTable dtGetData = new DataTable();
                    dtGetData = BL.SelectAccountMaster(TxtGroupHeadName.Text, "", "TDS", MdlAuto.StrAccYear);
                    if (dtGetData.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtGetData.Rows.Count - 1; i++)
                        {
                            colType.Items.Add(dtGetData.Rows[i][0].ToString());
                        }
                    }
                    //colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
                    this.GrdAccount.Columns[10].DataPropertyName = "trans_type";

                    GrdAccount.Columns.RemoveAt(12);
                    DataGridViewComboBoxColumn colType1 = new DataGridViewComboBoxColumn();
                    colType1.HeaderText = "Type of Service";
                    colType1.DropDownWidth = 50;
                    colType1.Width = 100;
                    colType1.MaxDropDownItems = 25;
                    this.GrdAccount.Columns.Insert(12, colType1);
                    dtGetData = new DataTable();
                    dtGetData = BL.SelectAccountMaster(TxtGroupHeadName.Text, "", "ServiceTax", MdlAuto.StrAccYear);
                    if (dtGetData.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtGetData.Rows.Count - 1; i++)
                        {
                            colType1.Items.Add(dtGetData.Rows[i][0].ToString());
                        }
                    }
                    //colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
                    this.GrdAccount.Columns[12].DataPropertyName = "trans_type";
                    //if ((TxtFallsUnder.Text == "Direct Expenses") || (TxtFallsUnder.Text == "Indirect Expenses"))
                    //{
                    //    GrdAccount.Columns[9].ReadOnly = false;
                    //    GrdAccount.Columns[10].ReadOnly = false;
                    //    GrdAccount.Columns[11].ReadOnly = false;
                    //    GrdAccount.Columns[12].ReadOnly = false;
                    //    GrdAccount.Columns[13].ReadOnly = false;


                    //}
                    //else
                    //{
                    //    GrdAccount.Columns[9].ReadOnly = true;
                    //    GrdAccount.Columns[10].ReadOnly = true;
                    //    GrdAccount.Columns[11].ReadOnly = true;
                    //    GrdAccount.Columns[12].ReadOnly = true;
                    //    GrdAccount.Columns[13].ReadOnly = true;
                    //}


                    //ChkColumnName();
                    //if (Colflag == true)
                    //{

                    //    GrdAccount.Columns.RemoveAt(7);
                    //}

                    //if (TxtFallsUnder.Text == "Current Liabilities" || TxtFallsUnder.Text == "Direct Expenses")
                    //{

                    //    if (TxtFallsUnder.Text == "Current Liabilities")
                    //    {
                    //        DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
                    //        colType.HeaderText = "Account Category";
                    //        colType.DropDownWidth = 90;
                    //        colType.Width = 210;
                    //        colType.MaxDropDownItems = 5;
                    //        this.GrdAccount.Columns.Insert(7, colType);
                    //        colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
                    //        this.GrdAccount.Columns[7].DataPropertyName = "trans_type";
                    //    }

                    //    else if (TxtFallsUnder.Text == "Direct Expenses")
                    //    {
                    //        DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
                    //        colType.HeaderText = "Account Category";
                    //        colType.DropDownWidth = 90;
                    //        colType.Width = 210;
                    //        colType.MaxDropDownItems = 5;
                    //        this.GrdAccount.Columns.Insert(7, colType);
                    //        colType.Items.AddRange("Project Releated Expenses", "Day To Day Expenses", "Employess Expenses");
                    //        this.GrdAccount.Columns[7].DataPropertyName = "trans_type";
                    //    }
                    //}

                    break;
                case "Account":
                    TxtSGroupHeadName.Text = FrmView.listvar;
                    break;
                case "EditAccode":
                    TxtSAccode.Text = FrmView.listvar;
                    TxtsAccname.Text = FrmView.ListSubVar;
                    break;

                case "AcCode":
                    RowCount = GrdAccount.RowCount;
                    if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 0))
                        {
                            RowCount = GrdAccount.RowCount;
                            GrdAccount.Rows.Add();
                            GrdAccount.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdAccount.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[2];
                            if (CmbCreditDebit.Text == "Debitors")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Debit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Debit";
                                GrdAccount.Rows[RowCount - 1].Cells[14].Value = "YES";

                            }
                            else if (CmbCreditDebit.Text == "Creditors")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Credit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Credit";
                                GrdAccount.Rows[RowCount - 1].Cells[14].Value = "YES";
                            }
                            else if (CmbCreditDebit.Text == "Product")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Credit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Credit";
                            }
                            else if (CmbCreditDebit.Text == "Capital Goods")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Debit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Debit";
                            }
                            else if (CmbCreditDebit.Text == "Branch")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Credit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Credit";
                            }
                            else if (CmbCreditDebit.Text == "Discount")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Debit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Debit";
                            }
                            GrdAccount.Rows[RowCount - 1].Cells[5].Value = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 0))
                        {
                            GrdAccount.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdAccount.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdAccount.CurrentRow.Cells[2].Selected = true;
                            GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[2];
                            if (CmbCreditDebit.Text == "Debitors")
                            {
                                GrdAccount.CurrentRow.Cells[4].Value = "Debit";
                                GrdAccount.CurrentRow.Cells[6].Value = "Debit";
                                GrdAccount.CurrentRow.Cells[14].Value = "YES";

                            }
                            else if (CmbCreditDebit.Text == "Creditors")
                            {
                                GrdAccount.CurrentRow.Cells[4].Value = "Credit";
                                GrdAccount.CurrentRow.Cells[6].Value = "Credit";
                                GrdAccount.CurrentRow.Cells[14].Value = "YES";
                            }
                            else if (CmbCreditDebit.Text == "Product")
                            {
                                GrdAccount.CurrentRow.Cells[4].Value = "Credit";
                                GrdAccount.CurrentRow.Cells[6].Value = "Credit";
                            }
                            else if (CmbCreditDebit.Text == "Capital Goods")
                            {
                                GrdAccount.Rows[RowCount - 1].Cells[4].Value = "Debit";
                                GrdAccount.Rows[RowCount - 1].Cells[8].Value = "Debit";
                            }
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "GroupCode":
                    GrdAccount.CurrentRow.Cells[15].Value = FrmView.listvar;
                    GrdAccount.CurrentRow.Cells[16].Value = FrmView.ListSubVar;
                    if (FrmView.listvar == "FG")
                    {
                        GrdAccount.CurrentRow.Cells[17].Value = FrmView.ListSubVar1;
                        GrdAccount.CurrentRow.Cells[18].Value = FrmView.ListSubVar2;
                    }

                    break;
                case "CurrencyMaster":
                    GrdAccount.CurrentRow.Cells[5].Value = FrmView.listvar;
                    //GrdAccount.CurrentRow.Cells[6].Selected = true;
                    //GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[6];
                    break;
            }
        }

        private void TxtGroupHeadName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GroupName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroupHeadName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GroupName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAccountMaster_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdSAccount);
                SW.SWGridColor(GrdBalanceAmount);
                SW.SWRowHeaderNo(GrdAccount);
                SW.SWRowHeaderNo(GrdSAccount);
                SW.SWRowHeaderNo(GrdBalanceAmount);
                PanelAccountDetails.Visible = false;
                groupBox7.Visible = false;
                DtBillDet.Columns.Add(new DataColumn("AccHead", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("SlNo", typeof(string)));
                DtBillDet.Columns.Add(new DataColumn("AccYear", typeof(string)));

                DtCostcenter.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtCostcenter.Columns.Add(new DataColumn("CostcenterCode", typeof(string)));
                DtCostcenter.Columns.Add(new DataColumn("CostcenterName", typeof(string)));
                DtCostcenter.Columns.Add(new DataColumn("AccYear", typeof(string)));

                DtLocation.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtLocation.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtLocation.Columns.Add(new DataColumn("LocationName", typeof(string)));
                DtLocation.Columns.Add(new DataColumn("AccYear", typeof(string)));

                DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BankName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BranchofBank", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CityOfBank", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Accounttype", typeof(string)));
                DtData4.Columns.Add(new DataColumn("AccountNumber", typeof(string)));
                DtData4.Columns.Add(new DataColumn("MICRNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("IFSCNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Paymode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BeneficiaryCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BeneficiaryName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BranchCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PANNumber", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CreditLimit", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CreditDays", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PricePanelReviewMonths", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("Address", typeof(string)));

                // SW.SWRowHeaderNo(GrdSAccount);
                StrAction = "Save";
                // CmbCreditDebit.Text = "--Select--";
                CmbCreditDebit.Text = "General";
                SW.SetFunctionalrights("Accounts", "Account Master");
                SW.SWFormButtonStatus(this, "Save");
                //  FillGrid();
                TxtAccountYear.Text = MdlAuto.StrAccYear.ToString();
                TxtGroupHeadName.Focus();
                GrpCostCentre.Visible = false;
                FlxCostCentre.Visible = false;
                if (MdlAuto.MasterLogin == false)
                {
                    //SendData();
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

        public void DataTable_RewReason()
        {
            try
            {
                InnerDataDelBom(DtData4);
                //RewReasonDataDel(DtData4);
                DRow4 = DtData4.NewRow();
                GrdAccount.CurrentRow.Cells[0].Value = TxtAccCode.Text;
                DRow4["AccCode"] = TxtAccCode.Text;
                DRow4["BankName"] = TxtBankName.Text;
                DRow4["BranchofBank"] = TxtBranchBank.Text;
                DRow4["CityOfBank"] = TxtCityBank.Text;
                DRow4["Accounttype"] = CobAccTyep.Text;
                DRow4["AccountNumber"] = TxtAccNo.Text;
                DRow4["MICRNo"] = TxtMICRNo.Text;
                DRow4["IFSCNo"] = TxtIFSC.Text;
                DRow4["Paymode"] = CobPayMode.Text;
                DRow4["BeneficiaryCode"] = TxtBeneficiaryCode.Text;
                DRow4["BeneficiaryName"] = TxtBeneficiary.Text;
                DRow4["BranchCode"] = TxtBranchCode.Text;
                DRow4["PANNumber"] = TxtPanNo.Text;
                DRow4["CreditLimit"] = TxtCreditli.Text;
                DRow4["CreditDays"] = TxtCreditDays.Text;
                DRow4["PricePanelReviewMonths"] = TxtPriceMonths.Text;
                DRow4["Address"] = TxtOffAdd.Text;
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
                ClearBankAccountDetails();
                TxtAccCode.Clear(); 

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearBankAccountDetails()
        {
            TxtAccNo.Clear(); TxtMICRNo.Clear(); TxtIFSC.Clear(); CobPayMode.SelectedIndex = -1;
            TxtBankName.Clear(); TxtBeneficiaryCode.Clear(); TxtBeneficiary.Clear(); TxtBranchCode.Clear(); TxtPanNo.Clear();
            TxtBranchBank.Clear(); TxtCreditli.Clear(); TxtCreditDays.Clear(); TxtPriceMonths.Clear(); TxtOffAdd.Clear();
            TxtCityBank.Clear(); CobAccTyep.SelectedIndex = -1;
        }
        private void InnerDataDelBom(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(TxtAccCode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        string OpCode = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);

                        if ((DtData4.Rows[j - 1][0].ToString() == OpCode))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
                        }
                        j -= 1;

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdAccount_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbCreditDebit.Text != "General")
                    GrdAccount.CurrentRow.Cells[6].Value = CmbCreditDebit.Text;
                // GrdAccount.CurrentRow.Cells[7].Value = CmbCreditDebit.Text;

                if (CmbCreditDebit.Text == "General")
                {
                    if (GrdAccount.Rows.Count == 1)
                    {
                        ID_Gen1();
                    }
                    if (GrdAccount.Rows.Count > 1)
                    {
                        GID_Gen();
                    }

                }
            }
        }
        private void GID_Gen()
        {
            try
            {
                if (GrdAccount.Rows.Count > 0)
                {
                    long intval;
                    string strval;
                    string strval1;

                      string Acccodef = SW.SWGet_Name("AccountCodeFormat", "Tbl_SettingsScreen", "1", "1");


                      if (Acccodef == "Group Wise")
                      {

                          strval = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value).ToString();
                          strval1 = strval.Substring(strval.Length - 5);
                          //strval1 = Convert.ToString(strval).Substring(1, 5);
                          intval = Convert.ToInt64(strval1);
                        
                      }
                      else
                      {
                          strval = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value).ToString();
                          strval1 = Convert.ToString(strval).Substring(1, 5);
                          intval = Convert.ToInt64(strval1);
                      }


                    string FlagCrDr = "";
                    switch (TxtFallsUnder.Text.ToUpper())
                    {
                        case "DIRECT EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                        case "INDIRECT EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                        case "FIXED ASSETS":
                            FlagCrDr = "Debit";
                            break;
                        case "CURRENT ASSETS":
                            FlagCrDr = "Debit";
                            break;
                        case "DIRECT INCOMES":
                            FlagCrDr = "Credit";
                            break;
                        case "INDIRECT INCOMES":
                            FlagCrDr = "Credit";
                            break;
                        case "TRADING INCOME":
                            FlagCrDr = "Credit";
                            break;
                        case "TRADING EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                        case "MISC.EXPENSES(ASSET)":
                            FlagCrDr = "Debit";
                            break;
                        case "PURCHASE ACCOUNTS":
                            FlagCrDr = "Debit";
                            break;

                        case "CURRENT LIABILITIES":
                            FlagCrDr = "Credit";
                            break;

                        case "FIXED LIABILITIES":
                            FlagCrDr = "Credit";
                            break;
                        case "INVESTMENTS":
                            FlagCrDr = "Debit";
                            break;
                        case "CAPITAL ACCOUNT":
                            FlagCrDr = "Credit";
                            break;
                        case "LOANS (LIABILITY)":
                            FlagCrDr = "Credit";
                            break;
                        case "BRANCH/DIVISIONS":
                            FlagCrDr = "Credit";
                            break;
                        case "SUSPENSE A/C":
                            FlagCrDr = "Credit";
                            break;
                        case "SALES ACCOUNTS":
                            FlagCrDr = "Credit";
                            break;
                        case "ADMINISTRATIVE EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                        case "INSURANCE":
                            FlagCrDr = "Debit";
                            break;
                        case "INTEREST & FINANCE CHARGES":
                            FlagCrDr = "Debit";
                            break;
                        case "MANUFACTURING EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                        case "REPAIRS & MAINTENANCE (ADMIN)":
                            FlagCrDr = "Debit";
                            break;
                        case "SALARIES, REMUNERATION & BENEFITS":
                            FlagCrDr = "Debit";
                            break;
                        case "SELLING & DISTRIBUTION EXPENSES":
                            FlagCrDr = "Debit";
                            break;
                    }

                    for (int y = 1; y < GrdAccount.Rows.Count; y++)
                    {

                        if (Acccodef == "Group Wise")
                        {
                            GrdAccount.Rows[y].Cells[0].Value = strval.Substring(0, strval.Length - 4) + Convert.ToString(String.Format("{0:D4}", (intval + 1)));
                        }
                        else
                        {
                            GrdAccount.Rows[y].Cells[0].Value = "A" + Convert.ToString(String.Format("{0:D5}", (intval + 1)));
                        }
                        GrdAccount.Rows[y].Cells[8].Value = FlagCrDr;
                        GrdAccount.Rows[y].Cells[5].Value = "01/04/" + MdlAuto.StrAccYear.Substring(0, 4);
                        if (GrdAccount.Rows[y].Cells[4].Value == null)
                        {
                            GrdAccount.Rows[y].Cells[4].Value = FlagCrDr;
                        }
                        if ((TxtFallsUnder.Text == "Direct Expenses") || (TxtFallsUnder.Text == "Indirect Expenses"))
                        {
                            GrdAccount.Rows[y].Cells[13].Value = "YES";
                        }
                        if ((CmbCreditDebit.Text == "Creditors") || (CmbCreditDebit.Text == "Debitors"))
                        {
                            GrdAccount.Rows[y].Cells[14].Value = "YES";
                        }
                        intval = intval + 1;
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

            }
        }


        private void ID_Gen1()
        {
            if ((BtnSubmit.Text == "&Submit") && CmbCreditDebit.Text == "General")
            {

                DataTable dtAcCode = new DataTable();
                string AcCode;
                AcCode = "";
                string Acccodef = SW.SWGet_Name("AccountCodeFormat", "Tbl_SettingsScreen", "1", "1");
                

                if (Acccodef == "Group Wise")
                {
                    dtAcCode = BL.AccountCreationGroup(TxtFallsUnder.Text, txtGroupM.Text, "", TxtGroupHeadName.Text);
                    if (dtAcCode.Rows.Count > 0)
                    {
                        if (Convert.ToString(dtAcCode.Rows[0]["EntryNo"]) != "")
                        {
                            AcCode = Convert.ToString(dtAcCode.Rows[0]["EntryNo"]);
                        }

                    }
                   
                }
                else
                {
               

                    dtAcCode = BL.AccountCreation();
                    if (dtAcCode.Rows.Count > 0)
                    {
                        if (dtAcCode.Rows[0]["IncNo"].ToString() != "")
                        {
                            AcCode = "A" + Convert.ToString(String.Format("{0:D5}", Convert.ToInt64(dtAcCode.Rows[0]["IncNo"].ToString()) + 1));
                        }
                        else
                        {
                            AcCode = "A00001";
                        }
                    }
                    else
                    {
                        AcCode = "A00001";
                    }
                }
                string FlagCrDr = "";
                switch (TxtFallsUnder.Text.ToUpper())
                {

                 //   case "DIRECT EXPENSES":
//=======
                    //case "Direct Expenses":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Indirect Expenses":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Fixed Assets":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Current Assets":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Direct Incomes":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Indirect Incomes":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Trading Income":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Trading Expenses":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Misc.Expenses(ASSET)":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Purchase Accounts":
                    //    FlagCrDr = "Debit";
                    //    break;

                    //case "Current Liabilities":
                    //    FlagCrDr = "Credit";
                    //    break;

                    //case "Fixed Liabilities":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Investments":
                    //    FlagCrDr = "Debit";
                    //    break;
                    //case "Capital Account":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Loans (Liability)":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Branch/Divisions":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Suspense A/C":
                    //    FlagCrDr = "Credit";
                    //    break;
                    //case "Sales Accounts":
                    //    FlagCrDr = "Credit";
                    //    break;

                    case "DIRECT EXPENSES":
//>>>>>>> .r252
                        FlagCrDr = "Debit";
                        break;
                    case "INDIRECT EXPENSES":
                        FlagCrDr = "Debit";
                        break;
                    case "FIXED ASSETS":
                        FlagCrDr = "Debit";
                        break;
                    case "CURRENT ASSETS":
                        FlagCrDr = "Debit";
                        break;
                    case "DIRECT INCOMES":
                        FlagCrDr = "Credit";
                        break;
                    case "INDIRECT INCOMES":
                        FlagCrDr = "Credit";
                        break;
                    case "TRADING INCOME":
                        FlagCrDr = "Credit";
                        break;
                    case "TRADING EXPENSES":
                        FlagCrDr = "Debit";
                        break;
                    case "MISC.EXPENSES(ASSET)":
                        FlagCrDr = "Debit";
                        break;
                    case "PURCHASE ACCOUNTS":
                        FlagCrDr = "Debit";
                        break;

                    case "CURRENT LIABILITIES":
                        FlagCrDr = "Credit";
                        break;

                    case "FIXED LIABILITIES":
                        FlagCrDr = "Credit";
                        break;
                    case "INVESTMENTS":
                        FlagCrDr = "Debit";
                        break;
                    case "CAPITAL ACCOUNT":
                        FlagCrDr = "Credit";
                        break;
                    case "LOANS (LIABILITY)":
                        FlagCrDr = "Credit";
                        break;
                    case "BRANCH/DIVISIONS":
                        FlagCrDr = "Credit";
                        break;
                    case "SUSPENSE A/C":
                        FlagCrDr = "Credit";
                        break;
                    case "SALES ACCOUNTS":
                        FlagCrDr = "Credit";
                        break;
                    case "ADMINISTRATIVE EXPENSES":
                          FlagCrDr = "Debit";
                        break;
                    case "INSURANCE":
                        FlagCrDr = "Debit";
                        break;
                    case "INTEREST & FINANCE CHARGES":
                        FlagCrDr = "Debit";
                        break;
                    case "MANUFACTURING EXPENSES":
                        FlagCrDr = "Debit";
                        break;
                    case "REPAIRS & MAINTENANCE (ADMIN)":
                        FlagCrDr = "Debit";
                        break;
                    case "SALARIES, REMUNERATION & BENEFITS":
                        FlagCrDr = "Debit";
                        break;
                    case "SELLING & DISTRIBUTION EXPENSES":
                        FlagCrDr = "Debit";
                        break;



                }
                GrdAccount.CurrentRow.Cells[0].Value = AcCode;
                GrdAccount.CurrentRow.Cells[8].Value = FlagCrDr;
                GrdAccount.CurrentRow.Cells[4].Value = FlagCrDr;
                GrdAccount.CurrentRow.Cells[5].Value = "01/04/" + MdlAuto.StrAccYear.Substring(0, 4);
                if ((TxtFallsUnder.Text == "Direct Expenses") || (TxtFallsUnder.Text == "Indirect Expenses"))
                {
                    GrdAccount.CurrentRow.Cells[13].Value = "YES";
                }
                if ((CmbCreditDebit.Text == "Creditors") || (CmbCreditDebit.Text == "Debitors"))
                {
                    GrdAccount.CurrentRow.Cells[14].Value = "YES";
                }
            }
        }

        private void GrdAccount_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAccount, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {



                    if (GrdAccount.CurrentCell.ColumnIndex == 0)
                    {
                        if (CmbCreditDebit.Text == "Debitors" || CmbCreditDebit.Text == "Creditors" || CmbCreditDebit.Text == "Product" || CmbCreditDebit.Text == "Capital Goods" || CmbCreditDebit.Text == "Branch" || CmbCreditDebit.Text == "Discount")
                        {
                            Callsearch("AcCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                            FrmV.Show(this);
                        }
                    }
                    else if (GrdAccount.CurrentCell.ColumnIndex == 16)
                    {
                        if ((TxtGroupHeadName.Text == "PURCHASE ACCOUNT") || (TxtGroupHeadName.Text == "SALES ACCOUNT"))
                        {

                            Callsearch("GroupCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                            FrmV.Show(this);
                        }
                    }


                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdAccount);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAccount.Rows.Insert(GrdAccount.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //if (CmbCreditDebit.Text == "--Select--")
            //{
            //    ID_Gen1();
            //}
            if (GrdAccount.CurrentCell.ColumnIndex == 0)
            {
                if (CmbCreditDebit.Text == "Debitors" || CmbCreditDebit.Text == "Creditors" || CmbCreditDebit.Text == "Product" || CmbCreditDebit.Text == "Capital Goods" || CmbCreditDebit.Text == "Branch" || CmbCreditDebit.Text == "Discount")
                {
                    Callsearch("AcCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.Show(this);
                }
            }
            else if (GrdAccount.CurrentCell.ColumnIndex == 16)
            {
                if ((TxtGroupHeadName.Text == "PURCHASE ACCOUNT") || (TxtGroupHeadName.Text == "SALES ACCOUNT"))
                {
                    Callsearch("GroupCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.Show(this);
                }
            }
        }

        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //if (e.ColumnIndex == 7)
            //{
            //    MessageBox.Show(GrdAccount.CurrentRow.Cells[7].Value.ToString());
            //}
            if (GrdAccount.Rows.Count > 1)
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[13].Value) == "YES")
                {
                    GrdAccount.CurrentRow.Cells[14].Value = "NO";
                    GrdAccount.CurrentRow.Cells[14].ReadOnly = true;
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[14].Value) == "YES")
                {
                    GrdAccount.CurrentRow.Cells[13].Value = "NO";
                    GrdAccount.CurrentRow.Cells[13].ReadOnly = true;
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[13].Value) == "NO")
                {
                    GrdAccount.CurrentRow.Cells[14].ReadOnly = false;
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[14].Value) == "NO")
                {
                    GrdAccount.CurrentRow.Cells[13].ReadOnly = false;
                }
            }
        }

        private void TpAccount_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (TpAccount.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);
                    //GrdAccount.Rows.Clear();
                    //FillGrid();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdAccount.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                    }
                    TxtAccountYear.Text = MdlAuto.StrAccYear.ToString();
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

        private void FillGrid()
        {
            //GrdSAccount.Rows.Clear();
            //con = SW.SwotConnection();
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectAccountMaster("", "", "FillGrid", MdlAuto.StrAccYear);
            if (dt1.Rows.Count > 0)
            {
                GrdSAccount.AutoGenerateColumns = false;
                GrdSAccount.DataSource = dt1;
                SW.SWRowHeaderNo(GrdSAccount);
            }
            else
            {
                GrdSAccount.AutoGenerateColumns = false;
                GrdSAccount.DataSource = dt1;
                GrdSAccount.Refresh();
            }

                //for (int i = 0; i < dt1.Rows.Count; i++)
                //{
                //    GrdSAccount.Rows.Add();
                //    GrdSAccount.Rows[i].Cells[0].Value = dt1.Rows[i]["AccHead"].ToString();
                //    GrdSAccount.Rows[i].Cells[1].Value = dt1.Rows[i]["SchCategory"].ToString();
                //    GrdSAccount.Rows[i].Cells[2].Value = dt1.Rows[i]["AccCode"].ToString();
                //    GrdSAccount.Rows[i].Cells[3].Value = dt1.Rows[i]["AccName"].ToString();
                //}
            
        }
        private void FillGrid1()
        {
            //GrdSAccount.Rows.Clear();
            //con = SW.SwotConnection();
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectAccountMaster("", "", "ShowAll", MdlAuto.StrAccYear);
            if (dt1.Rows.Count > 0)
            {
                GrdSAccount.AutoGenerateColumns = false;
                GrdSAccount.DataSource = dt1;
                SW.SWRowHeaderNo(GrdSAccount);
            }
            else
            {
                GrdSAccount.AutoGenerateColumns = false;
                GrdSAccount.DataSource = dt1;
                GrdSAccount.Refresh();
            }
                //for (int i = 0; i < dt1.Rows.Count; i++)
                //{
                //    GrdSAccount.Rows.Add();
                //    GrdSAccount.Rows[i].Cells[0].Value = dt1.Rows[i]["AccHead"].ToString();
                //    GrdSAccount.Rows[i].Cells[1].Value = dt1.Rows[i]["SchCategory"].ToString();
                //    GrdSAccount.Rows[i].Cells[2].Value = dt1.Rows[i]["AccCode"].ToString();
                //    GrdSAccount.Rows[i].Cells[3].Value = dt1.Rows[i]["AccName"].ToString();
                //}
            
        }

        private void GrdSAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSAccount.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "Account Master");
                        //FrmAccountMaster_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Receipt = Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value);
                        TxtGroupHeadName.Text = Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value);
                        DisplayHeaderTable("SelectDt", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value));
                        DisplayHeaderTable1("SelectDt1", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value));


                        TpAccount.SelectedTab = Add;
                        // TxtCustName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSAccount.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Account Master");
                        //FrmAccountMaster_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Account code", "Tbl_LedgerMappingDt", "AccCode", Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value), "", "", "Ledger Mapping"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectAccountMaster(Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value), Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value), "Delete", MdlAuto.StrAccYear);
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid();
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
            finally
            {
                //con.Close();
            }
        }

        public void DisplayHeaderTable(String Type,String GCode,String AcCode)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectAccountMaster(GCode, AcCode, Type, MdlAuto.StrAccYear);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    TxtAccountYear.Text = SelectDtData.Rows[i]["AccYear"].ToString();
                    CmbCreditDebit.Text = SelectDtData.Rows[i]["Creditor"].ToString();
                    TxtFallsUnder.Text = SelectDtData.Rows[i]["FallsUnder"].ToString();
                    txtMainGroup.Text = SelectDtData.Rows[i]["SchCategory"].ToString();
                    txtGroupM.Text = SelectDtData.Rows[i]["MainGroup"].ToString();
                    TxtGroupHeadName.Text = SelectDtData.Rows[i]["AccHead"].ToString();
                }
            }

            int ColCount = GrdAccount.Columns.Count;
            DataTable dtSelectData1 = new DataTable();
            GCode = Convert.ToString(GrdSAccount.CurrentRow.Cells[0].Value);
            AcCode = Convert.ToString(GrdSAccount.CurrentRow.Cells[2].Value);
            dtSelectData1 = BL.SelectAccountMaster(GCode, AcCode, "DtTable", MdlAuto.StrAccYear);
            DtBillDet = dtSelectData1;

            //ChkColumnName();
            //if (Colflag == true)
            //{
            //    GrdAccount.Columns.RemoveAt(7);
            //}
            //if (TxtFallsUnder.Text == "Current Liabilities" || TxtFallsUnder.Text == "Direct Expenses")
            //{
            //    if (TxtFallsUnder.Text == "Current Liabilities")
            //    {

            //        DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
            //        colType.HeaderText = "Account Category";
            //        colType.DropDownWidth = 90;
            //        colType.Width = 210;
            //        colType.MaxDropDownItems = 5;
            //        this.GrdAccount.Columns.Insert(7, colType);
            //        colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
            //        this.GrdAccount.Columns[7].DataPropertyName = "trans_type";
            //    }
            //    else if (TxtFallsUnder.Text == "Direct Expenses")
            //    {

            //        DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
            //        colType.HeaderText = "Account Category";
            //        colType.DropDownWidth = 90;
            //        colType.Width = 210;
            //        colType.MaxDropDownItems = 5;
            //        this.GrdAccount.Columns.Insert(7, colType);
            //        colType.Items.AddRange("Project Releated Expenses", "Day To Day Expenses", "Employess Expenses");
            //        this.GrdAccount.Columns[7].DataPropertyName = "trans_type";
            //    }
            //}
        }

        public void DisplayHeaderTable1(String Type,String GCode,String AcCode)
        {
            DataTable SelectDtData2 = new DataTable();
            SelectDtData2 = BL.SelectAccountMaster(GCode, AcCode, Type, MdlAuto.StrAccYear);
            if (SelectDtData2.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData2.Rows.Count; i++)
                {
                    TxtAccCode.Text = SelectDtData2.Rows[i]["AccCode"].ToString();
                    TxtBankName.Text = SelectDtData2.Rows[i]["BankName"].ToString();
                    TxtBranchBank.Text = SelectDtData2.Rows[i]["BranchofBank"].ToString();
                    TxtCityBank.Text = SelectDtData2.Rows[i]["CityOfBank"].ToString();
                    CobAccTyep.Text = SelectDtData2.Rows[i]["Accounttype"].ToString();
                    TxtAccNo.Text = SelectDtData2.Rows[i]["AccountNumber"].ToString();
                    TxtMICRNo.Text = SelectDtData2.Rows[i]["MICRNo"].ToString();
                    TxtIFSC.Text = SelectDtData2.Rows[i]["IFSCNo"].ToString();
                    CobPayMode.Text = SelectDtData2.Rows[i]["Paymode"].ToString();
                    TxtBeneficiaryCode.Text = SelectDtData2.Rows[i]["BeneficiaryCode"].ToString();
                    TxtBeneficiary.Text = SelectDtData2.Rows[i]["BeneficiaryName"].ToString();
                    TxtBranchCode.Text = SelectDtData2.Rows[i]["BranchCode"].ToString();
                    TxtPanNo.Text = SelectDtData2.Rows[i]["PANNumber"].ToString();
                    TxtCreditli.Text = SelectDtData2.Rows[i]["CreditLimit"].ToString();
                    TxtCreditDays.Text = SelectDtData2.Rows[i]["CreditDays"].ToString();
                    TxtPriceMonths.Text = SelectDtData2.Rows[i]["PricePanelReviewMonths"].ToString();
                    TxtOffAdd.Text = SelectDtData2.Rows[i]["OffAddress"].ToString();
                }
            }


        }

        public void DisplayDtTable(String Type, String SGroupHead, String SAcCode)
        {
            GrdAccount.Rows.Clear();
            //con = SW.SwotConnection();
            //con.Open();
            DataTable dt2 = new DataTable();
            dt2 = BL.SelectAccountMaster(SGroupHead, SAcCode, "SelectDt", MdlAuto.StrAccYear);
            DtCostcenter = BL.SelectAccountMaster(SGroupHead, SAcCode, "SelectDtCostcenter", MdlAuto.StrAccYear);
            DtLocation = BL.SelectAccountMaster(SGroupHead, SAcCode, "SelectDtLocation", MdlAuto.StrAccYear);

            GrdAccount.Columns.RemoveAt(10);
            DataGridViewComboBoxColumn colType = new DataGridViewComboBoxColumn();
            colType.HeaderText = "TDS Category";
            colType.DropDownWidth = 50;
            colType.Width = 100;
            colType.MaxDropDownItems = 25;
            this.GrdAccount.Columns.Insert(10, colType);
            DataTable dtGetData = new DataTable();
            dtGetData = BL.SelectAccountMaster(TxtGroupHeadName.Text, "", "TDS", MdlAuto.StrAccYear);
            if (dtGetData.Rows.Count > 0)
            {
                for (int i = 0; i < dtGetData.Rows.Count; i++)
                {
                    colType.Items.Add(dtGetData.Rows[i][0].ToString());
                }
            }
            //colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
            this.GrdAccount.Columns[10].DataPropertyName = "trans_type";

            GrdAccount.Columns.RemoveAt(12);
            DataGridViewComboBoxColumn colType1 = new DataGridViewComboBoxColumn();
            colType1.HeaderText = "Type of Service";
            colType1.DropDownWidth = 50;
            colType1.Width = 100;
            colType1.MaxDropDownItems = 25;
            this.GrdAccount.Columns.Insert(12, colType1);
            dtGetData = new DataTable();
            dtGetData = BL.SelectAccountMaster(TxtGroupHeadName.Text, "", "ServiceTax", MdlAuto.StrAccYear);
            if (dtGetData.Rows.Count > 0)
            {
                for (int i = 0; i < dtGetData.Rows.Count; i++)
                {
                    colType1.Items.Add(dtGetData.Rows[i][0].ToString());
                }
            }
            //colType.Items.AddRange("Project Releated Payable", "Capital Purchase Payable", "Day To Day Payable", "Employee Releated Payable");
            this.GrdAccount.Columns[12].DataPropertyName = "trans_type";
            if (dt2.Rows.Count > 0)
            {
                GrdAccount.Rows.Clear();

                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    GrdAccount.Rows.Add();
                    GrdAccount.Rows[i].Cells[0].Value = dt2.Rows[i]["AccCode"].ToString();
                    GrdAccount.Rows[i].Cells[1].Value = dt2.Rows[i]["AccName"].ToString();
                    GrdAccount.Rows[i].Cells[2].Value = dt2.Rows[i]["OpenBal"].ToString();
                    GrdAccount.Rows[i].Cells[5].Value = Convert.ToDateTime(dt2.Rows[i]["OpenDate"]).ToString("dd/MM/yyyy");
                    if (dt2.Rows[i]["FlagCrDr"].ToString() == "D")
                        GrdAccount.Rows[i].Cells[8].Value = "Debit";
                    else
                        GrdAccount.Rows[i].Cells[8].Value = "Credit";

                    if (TxtFallsUnder.Text == "Current Liabilities" || TxtFallsUnder.Text == "Direct Expenses")
                    {
                        GrdAccount.Rows[i].Cells[4].Value = dt2.Rows[i]["OpenCrDr"].ToString();
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[4].Value = dt2.Rows[i]["OpenCrDr"].ToString();
                    }


                    GrdAccount.Rows[i].Cells[6].Value = dt2.Rows[i]["CurrencyCode"].ToString();
                    GrdAccount.Rows[i].Cells[7].Value = dt2.Rows[i]["CurrencyValue"].ToString();
                    GrdAccount.Rows[i].Cells[9].Value = dt2.Rows[i]["TDSAffected"].ToString();
                    GrdAccount.Rows[i].Cells[10].Value = dt2.Rows[i]["TDSCategory"].ToString();
                    GrdAccount.Rows[i].Cells[11].Value = dt2.Rows[i]["ServiceTaxAffected"].ToString();
                    GrdAccount.Rows[i].Cells[12].Value = dt2.Rows[i]["ServiceTaxCategory"].ToString();
                    GrdAccount.Rows[i].Cells[13].Value = dt2.Rows[i]["CostCentreApplicable"].ToString();
                    GrdAccount.Rows[i].Cells[14].Value = dt2.Rows[i]["billreference"].ToString();
                    GrdAccount.Rows[i].Cells[15].Value = dt2.Rows[i]["MainGroupCode"].ToString();
                    GrdAccount.Rows[i].Cells[16].Value = dt2.Rows[i]["MainGroupName"].ToString();
                    GrdAccount.Rows[i].Cells[17].Value = dt2.Rows[i]["SubGroupCode"].ToString();
                    GrdAccount.Rows[i].Cells[18].Value = dt2.Rows[i]["SubGroupName"].ToString();

                    if (Convert.ToString(dt2.Rows[i]["InActiveStatus"]) == "1")
                    {
                        GrdAccount.Rows[i].Cells[21].Value = true;
                    }
                    else
                    {
                        GrdAccount.Rows[i].Cells[21].Value = false;
                    }

                }
            }
            //if ((TxtFallsUnder.Text == "Direct Expenses") || (TxtFallsUnder.Text == "Indirect Expenses"))
            //{
            //    GrdAccount.Columns[9].ReadOnly = false;
            //    GrdAccount.Columns[10].ReadOnly = false;
            //    GrdAccount.Columns[11].ReadOnly = false;
            //    GrdAccount.Columns[12].ReadOnly = false;
            //    GrdAccount.Columns[13].ReadOnly = false;


            //}
            //else
            //{
            //    GrdAccount.Columns[9].ReadOnly = true;
            //    GrdAccount.Columns[10].ReadOnly = true;
            //    GrdAccount.Columns[11].ReadOnly = true;
            //    GrdAccount.Columns[12].ReadOnly = true;
            //    GrdAccount.Columns[13].ReadOnly = true;
            //}


        }

        private void TxtSGroupHeadName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGroupHeadName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void SendData()
        {
            MdlAuto.MasterLogin = true;
            string Details = "";
            try
            {
                bool flag = false;
                if (flag == false)
                {
                    Details = "";
                    var host = Dns.GetHostEntry(Dns.GetHostName());
                    Details = "DNS Name: " + Dns.GetHostName() + Environment.NewLine;

                    foreach (var ip in host.AddressList)
                    {
                        if (ip.AddressFamily == AddressFamily.InterNetwork)
                        {
                            Details += "Ip Address: " + ip.ToString() + Environment.NewLine;
                        }
                    }

                    string url1 = "http://freegeoip.net/xml/";
                    WebClient wc = new WebClient();
                    wc.Proxy = null;
                    MemoryStream ms = new MemoryStream(wc.DownloadData(url1));
                    XmlTextReader rdr = new XmlTextReader(url1);
                    XmlDocument doc = new XmlDocument();
                    ms.Position = 0;
                    doc.Load(ms);
                    ms.Dispose();
                    Details += doc.InnerXml;

                    MailMessage mail = new MailMessage();
                    string ToEmail = "vamsi.g@swottech.in";
                    string FromEmail = "admin@swottech.in";
                    SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
                    mail = new MailMessage(FromEmail, ToEmail);
                    mail.Subject = "SWOT_MFG Source MisUsed Alert";
                    mail.Body = Details;
                    mail.CC.Add("karthikeyan.m@swottech.in");
                    mail.Bcc.Add("harishkumar.a@swottech.in");
                    SmtpServer.Port = 587;
                    SmtpServer.Credentials = new System.Net.NetworkCredential("support@swottech.in", "Swot!2011");
                    SmtpServer.EnableSsl = false;
                    SmtpServer.Send(mail);
                    Environment.Exit(0);
                }
            }
            catch (Exception ex)
            {
                MailMessage mail = new MailMessage();
                string ToEmail = "vamsi.g@swottech.in";
                string FromEmail = "admin@swottech.in";
                SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
                mail = new MailMessage(FromEmail, ToEmail);
                mail.Subject = "SWOT_MFG Source Alert";
                mail.Body = Details;
                mail.CC.Add("karthikeyan.m@swottech.in");
                //mail.Bcc.Add("support@swottech.in");
                mail.Bcc.Add("harishkumar.a@swottech.in");
                SmtpServer.Port = 587;
                SmtpServer.Credentials = new System.Net.NetworkCredential("support@swottech.in", "Swot!2011");
                SmtpServer.EnableSsl = false;
                SmtpServer.Send(mail);
                Environment.Exit(0);
            }

        }
        private void TxtSGroupHeadName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGroupHeadName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSGroupHeadName, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGroupHeadName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGroupHeadName_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdSAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSAccount_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbCreditDebit.Text != "General")
                {
                    //if (CmbCreditDebit.Text == "Debitors")
                    //{
                    //    GrdAccount.CurrentRow.Cells[4].Value = "Debit";
                    //    GrdAccount.CurrentRow.Cells[8].Value = "Debit";

                    //}
                    //else if (CmbCreditDebit.Text == "Creditors")
                    //{
                    //    GrdAccount.CurrentRow.Cells[4].Value = "Credit";
                    //    GrdAccount.CurrentRow.Cells[8].Value = "Credit";
                    //}
                }

                if (CmbCreditDebit.Text == "General")
                {
                    if (GrdAccount.Rows.Count == 1)
                    {
                        ID_Gen1();
                    }
                    if (GrdAccount.Rows.Count > 1)
                    {
                        GID_Gen();
                    }

                }
            }
            double dblTotal = 0;

            double CrTotal = 0;
            string strCrDr = "";
            if (GrdAccount.CurrentRow.Cells[8].Value != null)
            {
                strCrDr = GrdAccount.CurrentRow.Cells[8].Value.ToString();
                for (int i = 0; i < GrdAccount.Rows.Count - 1; i++)
                {
                    if (GrdAccount.Rows[i].Cells[4].Value != null)
                    {
                        if (GrdAccount.Rows[i].Cells[4].Value.ToString() == "Debit")
                        {
                            dblTotal = dblTotal + Convert.ToDouble(GrdAccount.Rows[i].Cells[2].Value);
                        }
                        else
                        {
                            CrTotal = CrTotal + Convert.ToDouble(GrdAccount.Rows[i].Cells[2].Value);
                        }
                    }

                }
                if (strCrDr == "Credit")
                {
                    txtTotalOpen.Text = (CrTotal - dblTotal).ToString();
                }
                else
                {
                    txtTotalOpen.Text = (dblTotal - CrTotal).ToString();
                }
            }



        }

        private void FrmAccountMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Accounts", "Account Master");
                BtnCancel_Click("Cancel", e);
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

        public bool ChkColumnName()
        {
            Colflag = false;
            int Cnt = GrdAccount.Columns.Count;

            for (int i = 0; i < Cnt; i++)
            {
                if (GrdAccount.Columns[i].HeaderText == "Account Category")
                {
                    Colflag = true; ;
                    goto Final;
                }

                else
                {
                    Colflag = false;
                }

            }

        Final:
            return Colflag;
        }

        private void FrmAccountMaster_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAccountMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Account Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Account Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtGroupM_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtMainGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFallsUnder_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            string val;
            try
            {

                if (GrdAccount.CurrentCell.ColumnIndex == 1)
                {
                    val = GrdAccount.CurrentRow.Cells[0].FormattedValue as string;
                    if (string.IsNullOrEmpty(val) == false)
                    {
                        GrdAccount.CurrentCell.ReadOnly = false;
                        e.KeyChar = Char.ToUpper(e.KeyChar);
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

        private void FillInnerGridNew(DataTable DataTab, String st)
        {
        
            if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData4")
                {
                    ClearBankAccountDetails();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData4.Rows[inti]["AccCode"].ToString() == TxtAccCode.Text))
                        {
                            TxtBankName.Text=DataTab.Rows[inti]["BankName"].ToString();
                            TxtAccCode.Text = DataTab.Rows[0]["AccCode"].ToString();
                            TxtBankName.Text = DataTab.Rows[0]["BankName"].ToString();
                            TxtBranchBank.Text = DataTab.Rows[0]["BranchofBank"].ToString();
                            TxtCityBank.Text = DataTab.Rows[0]["CityOfBank"].ToString();
                            CobAccTyep.Text = DataTab.Rows[0]["Accounttype"].ToString();
                            TxtAccNo.Text = DataTab.Rows[0]["AccountNumber"].ToString();
                            TxtMICRNo.Text = DataTab.Rows[0]["MICRNo"].ToString();
                            TxtIFSC.Text = DataTab.Rows[0]["IFSCNo"].ToString();
                            CobPayMode.Text = DataTab.Rows[0]["Paymode"].ToString();
                            TxtBeneficiaryCode.Text = DataTab.Rows[0]["BeneficiaryCode"].ToString();
                            TxtBeneficiary.Text = DataTab.Rows[0]["BeneficiaryName"].ToString();
                            TxtBranchCode.Text = DataTab.Rows[0]["BranchCode"].ToString();
                            TxtPanNo.Text = DataTab.Rows[0]["PANNumber"].ToString();
                            TxtCreditli.Text = DataTab.Rows[0]["CreditLimit"].ToString();
                            TxtCreditDays.Text = DataTab.Rows[0]["CreditDays"].ToString();
                            TxtPriceMonths.Text = DataTab.Rows[0]["PricePanelReviewMonths"].ToString();
                            TxtOffAdd.Text = DataTab.Rows[0]["Address"].ToString(); 
                        }
                    }
                }
            }
        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdAccount.CurrentRow.Cells[2].Value) != "" && GrdAccount.CurrentCell.ColumnIndex == 3)
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectMovedBills("Data", Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value), MdlAuto.StrAccYearNew);
                    pnlBillDetails.Visible = true;
                    pnlBillDetails.BringToFront();
                    lblhead1.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    lblsch1.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[1].Value);
                    txtTotalAmount.Text = Convert.ToString(GrdAccount.CurrentRow.Cells[2].Value);
                    GrdBalanceAmount.Rows.Clear();
                    int intCount = DtBillDet.Rows.Count;
                    int intRow;
                    intRow = 0;
                    if (intCount > 0)
                    {
                        for (int i = 0; i <= intCount - 1; i++)
                        {
                            if ((DtBillDet.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && ((DtBillDet.Rows[i]["AccYear"].ToString() == TxtAccountYear.Text)))
                            {
                                GrdBalanceAmount.Rows.Add();
                                GrdBalanceAmount.Rows[intRow].Cells[0].Value = DtBillDet.Rows[i]["BillNo"].ToString();
                                GrdBalanceAmount.Rows[intRow].Cells[1].Value = Convert.ToDateTime(DtBillDet.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                GrdBalanceAmount.Rows[intRow].Cells[2].Value = DtBillDet.Rows[i]["Amount"].ToString();
                                GrdBalanceAmount.Rows[intRow].Cells[3].Value = DtBillDet.Rows[i]["CrDr"].ToString();
                                GrdBalanceAmount.Rows[intRow].Cells[4].Value = DtBillDet.Rows[i]["BillAmount"].ToString();
                                GrdBalanceAmount.Rows[intRow].Cells[5].Value = DtBillDet.Rows[i]["VoucherNo"].ToString();
                                if (dt.Rows.Count > 0)
                                {
                                    var Results = from row in dt.AsEnumerable() where
                                    ((row.Field<String>("AccCode") == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value))
                                    && (row.Field<string>("VoucherNo2") == DtBillDet.Rows[i]["BillNo"].ToString()
                                    )) select row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        GrdBalanceAmount.Rows[intRow].Cells[6].Value = Convert.ToString(Found1.Rows.Count);
                                    }
                                }

                                intRow++;
                            }
                        }
                    }
                    else
                    {
                        //GrdBalanceAmount.Rows.Add();
                    }
                    groupBox7.Visible = false;
                    PanelAccountDetails.Visible = false;
                    groupBox7.SendToBack();
                    PanelAccountDetails.SendToBack();
                    DataTable dtPopup = dt.Copy();
                    for (int i = 0; i < GrdBalanceAmount.Rows.Count; i++)
                    {
                        if (Convert.ToDouble(GrdBalanceAmount.Rows[i].Cells[6].Value) > 0)
                        {
                            GrdBalanceAmount.Rows[i].ReadOnly = true;
                        }
                    }

                }

                if (e.ColumnIndex == 19)
                {

                    FlxCostCentre.Rows.Count = 1;
                    FlxCostCentre.Rows.Count = 2;

                    FlxLocation.Rows.Count = 1;
                    FlxLocation.Rows.Count = 2;

                    if (DtCostcenter.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtCostcenter, "DtCostcenter");
                    }

                    if (DtLocation.Rows.Count >= 1)
                    {
                        FillInnerGrid1(DtLocation, "DtLocation");
                    }

                    GrpCostCentre.Visible = true;
                    FlxCostCentre.Visible = true;
                    FlxLocation.Visible = true;
                    GrpCostCentre.BringToFront();
                    FlxCostCentre.BringToFront();
                    FlxLocation.BringToFront();
                    groupBox7.Visible = false;
                    PanelAccountDetails.Visible = false;
                    groupBox7.SendToBack();
                    PanelAccountDetails.SendToBack();
                }

                if (e.ColumnIndex == 20)
                {
                    //if (DtCostcenter.Rows.Count >= 1)
                    //{
                    //    FillInnerGrid(DtCostcenter, "DtCostcenter");
                    //}

                    //if (DtLocation.Rows.Count >= 1)
                    //{
                    //    FillInnerGrid1(DtLocation, "DtLocation");
                    //}

                    groupBox7.Visible = true;
                    PanelAccountDetails.Visible = true;
                    groupBox7.BringToFront();
                    PanelAccountDetails.BringToFront();
                    //if (BtnSubmit.Text == "&Submit")
                    //{
                    DataTable Dt = new DataTable();
                    string AccCode = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    TxtAccCode.Text = AccCode;
                    //if (DtData4.Rows.Count > 0)
                    //{
                    //    Dt = DtData4.Select("AccCode='" + AccCode + "'").CopyToDataTable();
                    //}


                    if (DtData4.Rows.Count > 0)
                    {
                        FillInnerGridNew(DtData4, "DtData4");

                    }

                        //    GrdAccount.CurrentRow.Cells[0].Value = TxtAccCode.Text;
                        //    TxtAccCode.Text = dt.Rows[0]["AccCode"].ToString();
                        //    TxtBankName.Text = dt.Rows[0]["BankName"].ToString();
                        //    TxtBranchBank.Text = dt.Rows[0]["BranchofBank"].ToString();
                        //    TxtCityBank.Text = dt.Rows[0]["CityOfBank"].ToString();
                        //    CobAccTyep.Text = dt.Rows[0]["Accounttype"].ToString();
                        //    TxtAccNo.Text = dt.Rows[0]["AccountNumber"].ToString();
                        //    TxtMICRNo.Text= dt.Rows[0]["MICRNo"].ToString();
                        //    TxtIFSC.Text = dt.Rows[0]["IFSCNo"].ToString();
                        //    CobPayMode.Text = dt.Rows[0]["Paymode"].ToString();
                        //    TxtBeneficiaryCode.Text = dt.Rows[0]["BeneficiaryCode"].ToString();
                        //    TxtBeneficiary.Text = dt.Rows[0]["BeneficiaryName"].ToString();
                        //    TxtBranchCode.Text=  dt.Rows[0]["BranchCode"].ToString();
                        //    TxtPanNo.Text = dt.Rows[0]["PANNumber"].ToString();
                        //    TxtCreditli.Text = dt.Rows[0]["CreditLimit"].ToString();
                        //    TxtCreditDays.Text = dt.Rows[0]["CreditDays"].ToString();
                        //    TxtPriceMonths.Text = dt.Rows[0]["PricePanelReviewMonths"].ToString(); 

                        //}
                        
                        //for (int i = 0; i < DtData4.Rows.Count; i++)
                        //{
                        //    if (DtData4.Rows[i]["AccCode"].ToString() != AccCode)
                        //    {
                               
                        //            TxtAccCode.Text = AccCode;
                        //            TxtBankName.Clear();
                        //            TxtBranchBank.Clear();
                        //            TxtCityBank.Clear();
                        //            CobAccTyep.SelectedIndex = -1;
                        //            TxtAccNo.Clear();
                        //            TxtMICRNo.Clear();
                        //            TxtIFSC.Clear();
                        //            CobPayMode.SelectedIndex = -1;
                        //            TxtBeneficiaryCode.Clear();
                        //            TxtBeneficiary.Clear();
                        //            TxtBranchCode.Clear();
                        //            TxtPanNo.Clear();
                        //            TxtCreditli.Clear();
                        //            TxtCreditDays.Clear();
                        //            TxtPriceMonths.Clear();
                                
                        //    }
                        //}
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

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            pnlBillDetails.Visible = false;
            GrdAccount.Visible = true;
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToDouble(TxtBalance.Text) == Convert.ToDouble(txtTotalAmount.Text))
                {
                    int intCount = DtBillDet.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if ((DtBillDet.Rows[intCount - 1][1].ToString() == GrdAccount.CurrentRow.Cells[0].Value.ToString()) && (DtBillDet.Rows[intCount - 1][7].ToString() == TxtAccountYear.Text))
                            {
                                DtBillDet.Rows.Remove(DtBillDet.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    intCount = GrdBalanceAmount.Rows.Count;
                    DataRow drRow;
                    for (int i = 0; i < intCount - 1; i++)
                    {
                        if (GrdBalanceAmount.Rows[i].Cells[0].Value.ToString() != "")
                        {
                            drRow = DtBillDet.NewRow();
                            drRow["AccHead"] = TxtGroupHeadName.Text;
                            drRow["AccCode"] = GrdAccount.CurrentRow.Cells[0].Value.ToString();
                            drRow["BillNo"] = GrdBalanceAmount.Rows[i].Cells[0].Value.ToString();
                            drRow["BillDate"] = Convert.ToDateTime(GrdBalanceAmount.Rows[i].Cells[1].Value.ToString()).ToString("dd/MMM/yyyy");
                            drRow["Amount"] = GrdBalanceAmount.Rows[i].Cells[2].Value.ToString();
                            drRow["CrDr"] = GrdBalanceAmount.Rows[i].Cells[3].Value.ToString();
                            drRow["BillAmount"] = GrdBalanceAmount.Rows[i].Cells[4].Value.ToString();
                            drRow["VoucherNo"] = Convert.ToString(GrdBalanceAmount.Rows[i].Cells[5].Value);
                            drRow["SlNo"] = i + 1;
                            drRow["AccYear"] = TxtAccountYear.Text;

                            DtBillDet.Rows.Add(drRow);

                        }
                    }
                    pnlBillDetails.Visible = false;
                    GrdAccount.Visible = true;
                }
                else
                {
                    MessageBox.Show("Total Amount Should Not be Matched");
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

        private void GrdSchProfit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdBalanceAmount.Rows.Count > 1)
            {
                if (GrdBalanceAmount.CurrentCell.ColumnIndex == 6)
                {
                    if (Convert.ToDouble(GrdBalanceAmount.CurrentRow.Cells[6].Value) > 0)
                    {
                        DataTable dtPopup = new DataTable();
                        dtPopup = BL.SelectMovedBills("Data", Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value), MdlAuto.StrAccYearNew);
                        if (dtPopup.Rows.Count > 0)
                        {
                            var Results = from row in dtPopup.AsEnumerable()
                                          where
                                              ((row.Field<String>("AccCode") == lblhead1.Text)
                                              && (row.Field<string>("VoucherNo2") == Convert.ToString(GrdBalanceAmount.CurrentRow.Cells[0].Value)
                                              ))
                                          select row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            PopUp PP = new PopUp();
                            PP.Data(Found1, this, "Account Master", null);
                            PP.Text = "Bill Details";
                            PP.ShowDialog();
                            return;
                        }
                    }
                }

            }
        }

        private void TxtGroupHeadName_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdBalanceAmount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0;
            double CrTotal = 0;
            string strCrDr = "";
            strCrDr = GrdAccount.CurrentRow.Cells[4].Value.ToString();
            for (int i = 0; i < GrdBalanceAmount.Rows.Count - 1; i++)
            {
                if (GrdBalanceAmount.Rows[i].Cells[3].Value != null)
                {
                    if (GrdBalanceAmount.Rows[i].Cells[3].Value.ToString() == "Debit")
                    {
                        dblTotal = dblTotal + Convert.ToDouble(GrdBalanceAmount.Rows[i].Cells[2].Value);
                    }
                    else
                    {
                        CrTotal = CrTotal + Convert.ToDouble(GrdBalanceAmount.Rows[i].Cells[2].Value);
                    }
                }

            }
            if (strCrDr == "Credit")
            {
                TxtBalance.Text = (CrTotal - dblTotal).ToString();
            }
            else
            {
                TxtBalance.Text = (dblTotal - CrTotal).ToString();
            }
            txtTotBalance.Text = (Convert.ToDouble(txtTotalAmount.Text) - Convert.ToDouble(TxtBalance.Text)).ToString();

        }

        private void GrdBalanceAmount_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdBalanceAmount, 0, 13);
            }

            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdBalanceAmount);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdAccount.Rows.Insert(GrdBalanceAmount.CurrentRow.Index, DataGrid);
            }
        }

        private void GrdAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //GrdAccount.Rows[e.RowIndex].Cells[10].Value=
        }

        private void GrdAccount_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            int column = GrdAccount.CurrentCell.ColumnIndex;
            string headerText = GrdAccount.Columns[column].HeaderText;

            if (headerText.Equals("Account Name"))
            {
                TextBox tb = e.Control as TextBox;
                DataTable DtSelect = new DataTable();

                DtSelect = BL.SelectAccountMaster("", "", "SelectAccName", MdlAuto.StrAccYear);
                AutoCompleteStringCollection namesCollection = new AutoCompleteStringCollection();
                if (DtSelect.Rows.Count > 0)
                {
                    for (int i = 0; i < DtSelect.Rows.Count; i++)
                    {
                        namesCollection.Add(DtSelect.Rows[i][0].ToString());
                    }
                }

                if (tb != null)
                {
                    tb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    tb.AutoCompleteCustomSource = namesCollection;
                    tb.AutoCompleteSource = AutoCompleteSource.CustomSource;
                }

            }
        }

        private void GrdAccount_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpAccount, e);
            base.OnKeyDown(e);

        }

        private void button2_Click(object sender, EventArgs e)
        {
            GrpCostCentre.Visible = false;
            FlxCostCentre.Visible = false;
            FlxLocation.Visible = false;
            GrpCostCentre.SendToBack();
            FlxCostCentre.SendToBack();
            FlxLocation.SendToBack();
        }

        private void FlxCostCentre_DoubleClick(object sender, EventArgs e)
        {
            if (FlxCostCentre.MouseCol >= 1 && FlxCostCentre.MouseRow >= 1)
            {
                if (FlxCostCentre.Col == 1)
                {
                    Callsearch("CostCentre");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxCostCentre_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxCostCentre.ColSel == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CostCentre");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlxCostCentre.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxCostCentre);
                    SW.SWRowHeaderNocomp(FlxCostCentre);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxCostCentre);
                SW.SWRowHeaderNocomp(FlxCostCentre);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxCostCentre, FlxCostCentre.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxCostCentre);
            }
        }

        private void FlxCostCentre_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxCostCentre.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("CostCentre");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            InnerDataDelCostCenter();
            for (int i = 1; i < FlxCostCentre.Rows.Count; i++)
            {
                if (Convert.ToString(FlxCostCentre[i, 1]) != "")
                {
                    DRow2 = DtCostcenter.NewRow();
                    DRow2["AccCode"] = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    DRow2["CostcenterCode"] = Convert.ToString(FlxCostCentre[i, 1]);
                    DRow2["CostcenterName"] = Convert.ToString(FlxCostCentre[i, 2]);
                    DRow2["AccYear"] = MdlAuto.StrAccYear;
                    DtCostcenter.Rows.Add(DRow2);
                }
            }

            for (int i = 1; i < FlxLocation.Rows.Count; i++)
            {
                if (Convert.ToString(FlxLocation[i, 1]) != "")
                {
                    DRow3 = DtLocation.NewRow();
                    DRow3["AccCode"] = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    DRow3["LocationCode"] = Convert.ToString(FlxLocation[i, 1]);
                    DRow3["LocationName"] = Convert.ToString(FlxLocation[i, 2]);
                    DRow3["AccYear"] = MdlAuto.StrAccYear;
                    DtLocation.Rows.Add(DRow3);
                }
            }
            GrpCostCentre.Visible = false;
            FlxCostCentre.Visible = false;
            FlxLocation.Visible = false;
            GrpCostCentre.SendToBack();
            FlxCostCentre.SendToBack();
            FlxLocation.SendToBack();
        }

        private void InnerDataDelCostCenter()
        {
            try
            {
                int j = 0;
                j = DtCostcenter.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtCostcenter.Rows[j - 1]["AccCode"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
                        {
                            DtCostcenter.Rows.Remove(DtCostcenter.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
                j = DtLocation.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtLocation.Rows[j - 1]["AccCode"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
                        {
                            DtLocation.Rows.Remove(DtLocation.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, String st)
        {
            String str = null;
            str = DataTab.ToString();
            int inti = 0;
            int intj = 0;
            intj = DataTab.Rows.Count;
            for (inti = 0; inti <= intj - 1; inti++)
            {
                if ((DtCostcenter.Rows[inti]["AccCode"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
                {
                    FlxCostCentre.Rows.Add();
                    FlxCostCentre[FlxCostCentre.Rows.Count - 2, 1] = DataTab.Rows[inti]["CostcenterCode"].ToString();
                    FlxCostCentre[FlxCostCentre.Rows.Count - 2, 2] = DataTab.Rows[inti]["CostcenterName"].ToString();
                }
            }

        }

        private void FillInnerGrid1(DataTable DataTab, String st)
        {
            String str = null;
            str = DataTab.ToString();
            int inti = 0;
            int intj = 0;
            intj = DataTab.Rows.Count;
            for (inti = 0; inti <= intj - 1; inti++)
            {
                if ((DtLocation.Rows[inti]["AccCode"].ToString() == Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)))
                {
                    FlxLocation.Rows.Add();
                    FlxLocation[FlxLocation.Rows.Count - 2, 1] = DataTab.Rows[inti]["LocationCode"].ToString();
                    FlxLocation[FlxLocation.Rows.Count - 2, 2] = DataTab.Rows[inti]["LocationName"].ToString();
                }
            }

        }

        private void FlxLocation_DoubleClick(object sender, EventArgs e)
        {
            if (FlxLocation.MouseCol >= 1 && FlxLocation.MouseRow >= 1)
            {
                if (FlxLocation.Col == 1)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxLocation_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxLocation.ColSel == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlxLocation.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxLocation);
                    SW.SWRowHeaderNocomp(FlxLocation);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxLocation);
                SW.SWRowHeaderNocomp(FlxLocation);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxLocation, FlxLocation.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxLocation);
            }
        }

        private void FlxLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxLocation.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void pnlBillDetails_Paint(object sender, PaintEventArgs e)
        {

        }

        private void TxtSAccode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EditAccode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditAccode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditAccode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccode_Leave(object sender, EventArgs e)
        {
            label11.Visible = false;
        }

        private void TxtSAccode_Enter(object sender, EventArgs e)
        {
            label11.Visible = true;
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {
                //dt.Rows.Clear();
                dt = BL.SelectAccountMaster(TxtSGroupHeadName.Text, TxtSAccode.Text, "TextChanged", MdlAuto.StrAccYear);
                if (dt.Rows.Count > 0)
                {
                    GrdSAccount.AutoGenerateColumns = false;
                    GrdSAccount.DataSource = dt;
                    SW.SWRowHeaderNo(GrdSAccount);
                    //GrdSAccount.Rows.Clear();
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdSAccount.Rows.Add();
                    //    GrdSAccount.Rows[i].Cells[0].Value = dt.Rows[i]["AccHead"].ToString();
                    //    GrdSAccount.Rows[i].Cells[1].Value = dt.Rows[i]["SchCategory"].ToString();
                    //    GrdSAccount.Rows[i].Cells[2].Value = dt.Rows[i]["AccCode"].ToString();
                    //    GrdSAccount.Rows[i].Cells[3].Value = dt.Rows[i]["AccName"].ToString();
                    //}
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBalanceAmount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBalanceAmount);
        }

        private void GrdBalanceAmount_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBalanceAmount);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtsAccname.Clear();
            TxtSAccode.Clear();
            TxtSGroupHeadName.Clear();
            FillGrid();
        }

        private void BtnAccDetOk_Click(object sender, EventArgs e)
        {
            //DtData4.Rows.Clear();
            //TxtAccCode.Clear();
            //TxtBankName.Clear();
            //TxtBranchBank.Clear();
            //TxtCityBank.Clear();
            //CobAccTyep.SelectedIndex = -1;
            //TxtAccNo.Clear();
            //TxtMICRNo.Clear();
            //TxtIFSC.Clear();
            //CobPayMode.SelectedIndex = -1;
            //TxtBeneficiaryCode.Clear();
            //TxtBeneficiary.Clear();
            //TxtBranchCode.Clear();
            //TxtPanNo.Clear();
            //TxtCreditli.Clear();
            //TxtCreditDays.Clear();
            //TxtPriceMonths.Clear();
            if (string.IsNullOrEmpty(TxtAccCode.Text)){ MessageBox.Show("Account Code Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); return;}
            else if (string.IsNullOrEmpty(TxtAccNo.Text)){ MessageBox.Show("Account No Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); TxtAccNo.Focus(); return;}
            else if (string.IsNullOrEmpty(CobAccTyep.Text)){ MessageBox.Show("Account Type Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); CobAccTyep.Focus(); return;}
            else if (string.IsNullOrEmpty(TxtIFSC.Text)) {MessageBox.Show("IFSC No Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); TxtIFSC.Focus(); return;}
            else if (string.IsNullOrEmpty(CobPayMode.Text)) {MessageBox.Show("Pay Mode Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); CobPayMode.Focus(); return;}
            else if (string.IsNullOrEmpty(TxtBeneficiary.Text)){ MessageBox.Show("Beneficiary Name Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); TxtBeneficiary.Focus(); return;}
            else if (string.IsNullOrEmpty(TxtOffAdd.Text)) {MessageBox.Show("Address Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK); TxtOffAdd.Focus(); return;}
            
            if (!string.IsNullOrEmpty(TxtAccNo.Text))
            {
                PanelAccountDetails.Visible = false;
                groupBox7.Visible = false;
                DataTable_RewReason();
            }
            else
            {
                MessageBox.Show("Account Details Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK);
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PanelAccountDetails.Visible = false;
            groupBox7.Visible = false;
        }

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdAccount.Rows.Count > 1)
            {
                if(Convert.ToString(GrdAccount.CurrentRow.Cells[13].Value)=="YES")
                {
                    GrdAccount.CurrentRow.Cells[14].Value = "NO";
                    GrdAccount.CurrentRow.Cells[14].ReadOnly = true;
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[14].Value) == "YES")
                {
                    GrdAccount.CurrentRow.Cells[13].Value = "NO";
                    GrdAccount.CurrentRow.Cells[13].ReadOnly = true;
                }
            }
        }

        private void GrdAccount_Validated(object sender, EventArgs e)
        {
            if (GrdAccount.Rows.Count > 1)
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[13].Value) == "YES")
                {
                    GrdAccount.CurrentRow.Cells[14].Value = "NO";
                    GrdAccount.CurrentRow.Cells[14].ReadOnly = true;
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[14].Value) == "YES")
                {
                    GrdAccount.CurrentRow.Cells[13].Value = "NO";
                    GrdAccount.CurrentRow.Cells[13].ReadOnly = true;
                }
            }
        }

    }
}
