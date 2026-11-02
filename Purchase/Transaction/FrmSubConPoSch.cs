using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmSubConPoSch : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        int _intIncNo;
        private int CurrentPageIndex = 1;
        int Month;
        String Data = "0";
        private int TotalPage = 0;
        String StrAction, ErrorResult;
        DataTable PageDt = new DataTable();
        DataTable DT = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt = new DataTable();
        int app = 0;
        public FrmSubConPoSch()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int CurrentRow = FlexGrdPoSch.Row;
            FlexGrdPoSch[CurrentRow, 7] = "Click";
             filter();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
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

        public FrmSubConPoSch(string ScheduleNo = "")
         {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            CmbStatus.Text = "Pending";
            DtData1.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("Operation", typeof(string)));
            if (!String.IsNullOrEmpty(ScheduleNo))
            {
                TbCtrlSubConPOSch.SelectedTab.Text = "Add";
                TbCtrlSubConPOSch.TabPages.Remove(Edit);
                //label49.Visible = true;
                //CmbStatus.Visible = true;
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                FlexGrdPoSch.Cols[9].AllowEditing = false;
                DisplayHeaderTable(Convert.ToString(ScheduleNo), "SelectHd");
                string sp = Convert.ToString(ScheduleNo);
                string[] no = sp.Split('/');
                TxtSchNo.Text = no[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
               
                //TxtSchDt.Text = SW.SWGet_Name("ScheduleDate", "Tbl_SubConPoSchHd", "ScheduleNo", sp);
                DisplayDtTable(Convert.ToString(ScheduleNo), "SelectDt");
                DisplayInner(Convert.ToString(ScheduleNo), "SelectDtInner");
                
                TxtLocationCode.ReadOnly = true;
                TxtScCode.ReadOnly = true;
                TxtPoNo.ReadOnly = true;
                TxtRemark.ReadOnly = true;
                FlexGrdPoSch.Enabled = false;
                CboMonth.Enabled = false;
                TxtYear.Enabled = false;
                app = 1;
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
               Data = "1";
               lblApprovalStatus.Visible = true;
               cmbApprovalStatus.Visible = true;

            }
         }
        private void FrmSubConPoSch_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            
            label24.Visible = false;
            TxtUnit.Visible = false;
         //   FillGrid("Fill");
            SW.SWGridColor(GrdSchDt);
            SW.SWRowHeaderNo(GrdSchDt);
            SW.SWFormColor(this);
            SW.SWRowHeaderNocomp(FlexGrdPoSch);
            SW.SWFormButtonStatus(this, "");

            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            if (Data != "1")
            {
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData1.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("Operation", typeof(string)));
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                filter();
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                //CboMonth.SelectedIndex = -1;
                FlexGrdPoSch.Cols[6].Editor = this.textBox1;
                TxtLocationCode.Focus();
                TxtItemName.Clear();
                TxtSubConName.Clear();
                TxtItemCode.Clear();
                TxtSubConCode.Clear();
            }
        }
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        private void FrmSubConPoSch_KeyPress(object sender, KeyPressEventArgs e)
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

        public void ChangeRecord(String StrAction)
        {

            String Type = "";
            if (StrAction == "Save")
            {
                Type = "Insert";
                InsertTable(Type);
            }
            else if (StrAction == "Update")
            {
                Type = "Update";
                InsertTable(Type);
            }
            else if (StrAction == "Approve")
            {
                Type = "Approve";
                InsertTable1(Type);
            }

        }

        protected void CodeGen()
        {

            _intIncNo = SW.SWGetMaxCode("Tbl_SubConPoSchHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtSchNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));


        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1118");
              if (Approval != "")
              {
                  if (StrAction == "Save")
                  {
                      CodeGen();
                  }


                  DataTable DtInsert1 = new DataTable();
                  DataTable DtData1 = new DataTable();
                  DataTable DtAllocate1 = new DataTable();
                  string com1 = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtAccYear.Text;

                  DataRow DRow1 = null;
                  DtData1.Columns.Add(new DataColumn("docType", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("docNo", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("docValue", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("reqDateTime", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("remarks", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("isApproved", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("apprDateTime", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("ID", typeof(int)));
                  DtData1.Columns.Add(new DataColumn("CC", typeof(string)));
                  DtData1.Columns.Add(new DataColumn("C011_ID", typeof(int)));
                  // FlexGridPurIndNote.Rows.Count = 1;
                  //for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                  //{
                  String ChkApproved;
                  if (cmbApprovalStatus.SelectedValue.ToString() == "1202")
                  {
                      ChkApproved = "Y";
                  }
                  else
                  {
                      ChkApproved = "N";
                  }
                  if (cmbApprovalStatus.SelectedValue.ToString() == "1203")
                  {
                      ChkApproved = "R";
                  }
                  DRow1 = DtData1.NewRow();
                  DRow1["docType"] = "1118";
                  DRow1["docNo"] = com1.ToString();
                  DRow1["docValue"] = SchQty.Text;
                  DRow1["reqDateTime"] = "";
                  DRow1["remarks"] = "";
                  DRow1["isApproved"] = ChkApproved;
                  DRow1["apprDateTime"] = "";
                  DRow1["markAsNextLevelApproval"] = "";
                  string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1118");
                  DRow1["ID"] = apprNotificationIDVal;
                  DRow1["CC"] = "";
                  // 1108 - as Supplier PO in C011 Param Details Table
                  DRow1["C011_ID"] = "1118";
                  DtData1.Rows.Add(DRow1);
                  DtAllocate1 = DtData1;

                  //}
                  DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                  ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                  if (ErrorResult == "No Error" || ErrorResult == "No Records")
                  {

                      MessageBox.Show("Schedule No" + " " + com1.ToString() + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                      this.Close();
                      DataSet DS = new DataSet();
                      string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                      DS = BL.SelectDOC(s);
                      int row = DS.Tables[0].Rows.Count;
                      if (row > 0)
                      {
                          FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                          PurchaseNew1.Show();
                          PurchaseNew1.BringToFront();
                          //frmMain_Load("", new EventArgs());
                      }



                      DtData.Rows.Clear();
                      DtData1.Rows.Clear();
                      FlexGrdPoSch.Rows.Count = 1;
                      GrdSchDt.Rows.Clear();
                      SW.SWCntrlsClear(this);
                      SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
                      SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                      StrAction = "Save";
                      SW.SWFormButtonStatus(this, "Save");
                      TxtSchNo.ReadOnly = true;
                      FillGrid("Fill");
                      TxtLocationCode.Focus();
                      FlexGrdPoSch.Rows.Count = 2;
                      int CurrentRow = FlexGrdPoSch.Row;
                      FlexGrdPoSch[CurrentRow, 7] = "Click";
                      textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");
                      CboMonth.SelectedIndex = 0;
                      SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                      filter();
                      DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                      if (app == 1)
                      {
                          this.Close();
                      }


                  }
                  else
                  {
                      MessageBox.Show("Error Result :" + ErrorResult.ToString());
                  }
              }
              else
              {
                  StrAction = "Update";
                  CmbStatus.Text = "Approved";
                  InsertTable(StrAction);
              }
        }
        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpName", typeof(String)));
            DtData.Columns.Add(new DataColumn("OrderQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("SchQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("DeliveryDt", typeof(String)));
            DtData.Columns.Add(new DataColumn("NextSch", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                if (Convert.ToDouble(FlexGrdPoSch[i + 1, 6]) > 0)
                {
                    DRow["ScheduleNo"] = Convert.ToString(com);
                    DRow["PartNo"] = Convert.ToString(FlexGrdPoSch[i + 1, 1]);
                    DRow["PartName"] = Convert.ToString(FlexGrdPoSch[i + 1, 2]);
                    DRow["OpCode"] = Convert.ToString(FlexGrdPoSch[i + 1, 3]);
                    DRow["OpName"] = Convert.ToString(FlexGrdPoSch[i + 1, 4]);
                    DRow["OrderQty"] = Convert.ToDouble(FlexGrdPoSch[i + 1, 5]);
                    DRow["SchQty"] = Convert.ToDouble(FlexGrdPoSch[i + 1, 6]);
                    DRow["UOM"] = Convert.ToString(FlexGrdPoSch[i + 1, 8]);
                    DRow["Remarks"] = Convert.ToString(FlexGrdPoSch[i + 1, 9]);
                    DRow["NextSch"] = Convert.ToString(FlexGrdPoSch[i + 1, 10]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            //DtAllocate1 = DtData1;
           
            DtInsert = BL.SubConPoSch(com.ToString(), TxtSchDt.Text, TxtSchNo.Text, TxtAccYear.Text, TxtScCode.Text, TxtScName.Text,
            TxtPoNo.Text, TxtPoDt.Text,SW.Combobox( CboMonth.Text), TxtYear.Text, TxtRemark.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, TxtLocationCode.Text, CmbStatus.Text, SchQty.Text, DTPFrom.Text, DTPTo.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Schedule No" + " " + com.ToString() + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                FlexGrdPoSch.Rows.Count = 1;
                GrdSchDt.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtSchNo.ReadOnly = true;
                FillGrid("Fill");
                TxtLocationCode.Focus();
                FlexGrdPoSch.Rows.Count = 2;
               int CurrentRow = FlexGrdPoSch.Row;
                FlexGrdPoSch[CurrentRow, 7] = "Click";
                textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");
                CboMonth.SelectedIndex = 0;
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                filter();
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                if (app == 1)
                {
                    this.Close();
                }

               
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private string checkdate()
        {

            string sMonth = CboMonth.Text;
            string MonthNo = "";
            switch (sMonth)
            {
                case "Jan":
                    MonthNo = "01";
                    break;
                case "Feb":
                    MonthNo = "02";
                    break;
                case "Mar":
                    MonthNo = "03";
                    break;
                case "Apr":
                    MonthNo = "04";
                    break;
                case "May":
                    MonthNo = "05";
                    break;
                case "Jun":
                    MonthNo = "06";
                    break;
                case "Jul":
                    MonthNo = "07";
                    break;
                case "Aug":
                    MonthNo = "08";
                    break;
                case "Sep":
                    MonthNo = "09";
                    break;
                case "Oct":
                    MonthNo = "10";
                    break;
                case "Nov":
                    MonthNo = "11";
                    break;
                case "Dec":
                    MonthNo = "12";
                    break;
            }
            return MonthNo;

        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "PoSch":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHPOSCH", "PoSch", MdlAuto.StrAccYear, txtLoc.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                    break;

                case "Subcontract":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHSUBCONTRACTOR", "Subcontract", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;

                case "Po":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHPO", "Po", TxtScCode.Text, "", "", "", "", "", "", "", "");
                    break;

                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "PONOItem":
                    SW.SWComSearch("PurchaseCallSearch", "ScPoItem", "PONOItem", TxtScCode.Text, TxtLocationCode.Text, TxtPoNo.Text, "", "", "", "", "", "");
                    break;
                case "SLocation":

                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPOLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                    break;

                case "SubItem":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPOITEM", "SubItem", MdlAuto.StrAccYear, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, txtLoc.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                    break;

                case "SubConName":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONPONAME", "SubConName", MdlAuto.StrAccYear, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, txtLoc.Text, TxtItemCode.Text, TxtScheduleMonth.Text, "", "");
                    break;
                case "ScheduleMonthEdit":
                    SW.SWComSearch("PurchaseCallSearch", "ScheduleMonthName", "ScheduleMonthEdit", MdlAuto.StrAccYear, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, txtLoc.Text, TxtItemCode.Text, "", "", "");
                    break;


            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtScCode.Focus();
                    break;

                case "PoSch":
                    TxtSPoNo.Text = Convert.ToString(FrmViewNew.listvar);
                     TxtSPoNo.ForeColor = Color.Black;
                    break;
                case "ScheduleMonthEdit":
                    TxtScheduleMonth.Text = Convert.ToString(FrmViewNew.listvar);
                    break;
                case "SLocation":
                    txtLoc.Text = FrmViewNew.listvar;
                    TxtSLocation.Text = FrmViewNew.ListSubVar;
                    TxtSLocation.ForeColor = Color.Black;

                    TxtSPoNo.ForeColor = Color.Black;
                    break;
                case "Subcontract":
                    TxtScCode.Text = FrmViewNew.listvar;
                    TxtScName.Text = FrmViewNew.ListSubVar;
                    TxtPoNo.Focus();
                    break;

                case "Po":
                    TxtPoNo.Text = FrmViewNew.listvar;
                    TxtPoDt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                      DataSet dt = new DataSet();
                      dt = BL.Purchasesettingscreenselectdt("SelectSCAuto", "");
                int row1 = dt.Tables[0].Rows.Count;
                if (row1 > 0)
                {
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemAuto"]) == 1)
                    {

                        DT = BL.SelectSubConSch("PoViw", "", FrmViewNew.listvar, "", "", "", "", "", "", "", "", "");
                        FlexGrdPoSch.Rows.Count = 1;
                        int row = DT.Rows.Count;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlexGrdPoSch.Rows.Add();
                                FlexGrdPoSch[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                                FlexGrdPoSch[i + 1, 2] = DT.Rows[i]["CustomerPartNo"].ToString() + "  /  " + SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                                FlexGrdPoSch[i + 1, 3] = DT.Rows[i]["OperationCode"].ToString();
                                FlexGrdPoSch[i + 1, 4] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", DT.Rows[i]["OperationCode"].ToString(), "", "", "", "");
                                FlexGrdPoSch[i + 1, 5] = DT.Rows[i]["Qty"].ToString();
                                FlexGrdPoSch[i + 1, 7] = "Click";
                                FlexGrdPoSch[i + 1, 8] = DT.Rows[i]["UOM"].ToString();
                            }
                        }
                        SW.SWRowHeaderNoComp(FlexGrdPoSch);
                    }
                }
                    CboMonth.Focus();
                    FlexGrdPoSch.Col = 6;
                    break;
                case "PONOItem":
                    int RowCount = FlexGrdPoSch.Rows.Count;
                    if ((FlexGrdPoSch.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdPoSch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {
                            RowCount = FlexGrdPoSch.Rows.Count;
                            FlexGrdPoSch[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlexGrdPoSch[RowCount - 1, 2] = FrmViewNew.ListSubVar + " / " + SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar, "", "", "", "");
                            FlexGrdPoSch[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                            FlexGrdPoSch[RowCount - 1, 4] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", FrmViewNew.ListSubVar1, "", "", "", "");
                            FlexGrdPoSch[RowCount - 1, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdPoSch[RowCount - 1, 7] = "Click";
                            FlexGrdPoSch[RowCount - 1, 8] = FrmViewNew.ListSubVar3;

                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdPoSch);
                    }
                    else
                    {
                        int selectedRow = FlexGrdPoSch.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdPoSch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {

                            FlexGrdPoSch[selectedRow, 1] = FrmViewNew.listvar;
                            FlexGrdPoSch[selectedRow, 2] = FrmViewNew.ListSubVar + " / " + SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar, "", "", "", "");
                            FlexGrdPoSch[selectedRow, 3] = FrmViewNew.ListSubVar1;
                            FlexGrdPoSch[selectedRow, 4] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", FrmViewNew.ListSubVar1, "", "", "", "");
                            FlexGrdPoSch[selectedRow, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdPoSch[selectedRow, 7] = "Click";
                            FlexGrdPoSch[selectedRow, 8] = FrmViewNew.ListSubVar3;
                        }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdPoSch);
                    }

                    break;



                case "SubItem":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "SubConName":
                    TxtSubConCode.Text = FrmViewNew.listvar;
                    TxtSubConName.Text = FrmViewNew.ListSubVar;
                    break;


            }

        }

        public void DisplayDtTable(String ScheduleNo, String Type)
        {

            DT = BL.SelectSubConSch("SelectDt", ScheduleNo, "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");
            FlexGrdPoSch.Rows.Count = 1;
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexGrdPoSch.Rows.Add();
                    FlexGrdPoSch[i + 1, 1] = DT.Rows[i]["PartNo"].ToString();
                    FlexGrdPoSch[i + 1, 2] = DT.Rows[i]["CustomerPartNo"].ToString() + "  /  " + SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["PartNo"].ToString(), "", "", "", "");
                    FlexGrdPoSch[i + 1, 3] = DT.Rows[i]["OpCode"].ToString();
                    FlexGrdPoSch[i + 1, 4] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", DT.Rows[i]["OpCode"].ToString(), "", "", "", "");
                    FlexGrdPoSch[i + 1, 5] = DT.Rows[i]["OrderQty"].ToString();
                    FlexGrdPoSch[i + 1, 6] = DT.Rows[i]["SchQty"].ToString();
                    FlexGrdPoSch[i + 1, 7] = "Click";
                    FlexGrdPoSch[i + 1, 8] = DT.Rows[i]["UOM"].ToString();
                    FlexGrdPoSch[i + 1, 9] = DT.Rows[i]["Remarks"].ToString();
                    FlexGrdPoSch[i + 1, 10] = DT.Rows[i]["NextSch"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlexGrdPoSch);


        }

        public void DisplayInner(String ScheduleNo, string Type)
        {

            DataTable Dt = new DataTable();
            DataRow DRow = null;
            DtData1.Rows.Clear();
            string com = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text;
            Dt = BL.SelectSubConSchInner("SelectDtInner", ScheduleNo, "", "", "", "", "", "", "", "");

            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow = DtData1.NewRow();

                DRow["PartNo"] = Dt.Rows[i]["PartNo"].ToString();
                DRow["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                DRow["Qty"] = Dt.Rows[i]["Qty"].ToString();
                DRow["ScheduleNo"] = Dt.Rows[i]["ScheduleNo"].ToString();
                DRow["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                DRow["SlNo"] = Dt.Rows[i]["SlNo"].ToString();
                DRow["Operation"] = Dt.Rows[i]["Operation"].ToString();
                DtData1.Rows.Add(DRow);

            }
        }

        public void DisplayHeaderTable(String ScheduleNo, String Type)
        {


            SqlConnection con;
            con = SW.SwotConnection();
            int Currentrow = FlexGrdSubconPOSch.Row;
            string po = Convert.ToString(FlexGrdSubconPOSch[Currentrow, 1]);
            DT = BL.SelectSubConSch("SelectHd", ScheduleNo, "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");
            if (DT.Rows.Count > 0)
            {
                string[] no = po.Split('/');

                TxtSchNo.Text = no[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));

                TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                if (Convert.ToString(DT.Rows[0]["ScheduleDate"]) == "")
                {
                    TxtSchDt.Text = "";
                }
                else
                {
                    TxtSchDt.Text = (Convert.ToDateTime(DT.Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                }
                TxtScCode.Text = DT.Rows[0]["SubContractCode"].ToString();
                TxtScName.Text = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SubContractCode"].ToString(), "", "", "", "");
                TxtPoNo.Text = DT.Rows[0]["PoNo"].ToString();
                TxtPoDt.Text = (Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", DT.Rows[0]["PoNo"].ToString())).ToString("dd/MM/yyyy"));
                CboMonth.Text = SW.ComboboxEdit(DT.Rows[0]["SchMonth"].ToString()); 
                TxtYear.Text = DT.Rows[0]["SchYear"].ToString();
                TxtRemark.Text = DT.Rows[0]["Remarks"].ToString();
                TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", DT.Rows[0]["LocationCode"].ToString(), "",
                    "", "", "");
                SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();

                if (Convert.ToString(DT.Rows[0]["EffictivefromDate"]) == "")
                {
                    DTPFrom.Text = "";
                }
                else
                {
                    DTPFrom.Text = Convert.ToDateTime(DT.Rows[0]["EffictivefromDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DT.Rows[0]["EffictiveToDate"]) == "")
                {
                    DTPTo.Text = "";
                }
                else
                {
                    DTPTo.Text = Convert.ToDateTime(DT.Rows[0]["EffictiveToDate"]).ToString("dd/MM/yyyy");
                }

            }
            con.Close();

        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtSchDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtSchDt);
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

        private void TxtSchDate_Leave(object sender, EventArgs e)
        {

            if (TxtSchDt.Text != "")
            {
                if (TxtSchDt.Text.Length < 10)
                {
                    SW.IsDate(TxtSchDt.Text);
                    TxtSchDt.Clear();
                    TxtSchDt.Focus();
                }
            }

        }

        private void TxtScCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Subcontract");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
             FrmV.ShowDialog(this);

        }

        private void TxtScCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;


        }

        private void TxtScCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Subcontract");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

        }

        private void TxtScCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Subcontract");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtScCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtScName_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Po");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
             FrmV.ShowDialog(this);

        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
        {

            label1.Visible = true;

        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Po");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Po");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {

            label1.Visible = false;

        }

        private void TxtPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtPoDt);
                }
                else
                {
                    e.Handled = true;
                }
            }

        }

        private void TxtPoDate_Leave(object sender, EventArgs e)
        {

            if (TxtPoDt.Text != "")
            {
                if (TxtPoDt.Text.Length < 10)
                {
                    SW.IsDate(TxtPoDt.Text);
                    TxtPoDt.Clear();
                    TxtPoDt.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPoDt.Text), "Schedule Date") == false)
                    {
                        TxtPoDt.Text = "";
                        TxtPoDt.Focus();
                    }
                }
            }

        }


        private void CboMonth_KeyDown(object sender, KeyEventArgs e)
        {

            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }

        }

        private void CboMonth_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtScname_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }



        private void DTP2_Validated(object sender, EventArgs e)
        {

            if (TxtPoDt.Text != "")
            {
                if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPoDt.Text), "Schedule Date") == false)
                {
                    TxtPoDt.Text = "";
                    TxtPoDt.Focus();
                }
            }

        }

        private void FrmSubConPoSch_FormClosing(object sender, FormClosingEventArgs e)
        {

            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
            //SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            FillGrid("Show");
            TxtSPoNo.Focus();
            filter();
            TxtSPoNo.Clear();
            txtLoc.Clear();
            TxtItemName.Clear();
            TxtSubConName.Clear();
            TxtItemCode.Clear();
            TxtSubConCode.Clear();
           
        }

        private void FillGrid(string Event)
        {
            //FlexGrdSubconPOSch.Rows.Count = 1;
            if (Event == "Fill")
            {
                DT = BL.SelectSubConSch("FillGrid", "", "", "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text,"","");
            }
            else if (Event == "Textchanged")
            {
                DT = BL.SelectSubConSch("SelectHd", TxtSPoNo.Text, "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");

            }
            else if (Event == "Show")
            {
                DT = BL.SelectSubConSch("Fill", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");

            }
            FillData(DT);
            //SW.SWRowHeaderNocomp(FlexGrdSubconPOSch);
        }

        private void FillData(DataTable FillDt)
        {
            //FlexGrdSubconPOSch.Rows.Count = 1;
            int row = FillDt.Rows.Count;
            if (row > 0)
            {
                FlexGrdSubconPOSch.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexGrdSubconPOSch);
            }
            else
            {
                FlexGrdSubconPOSch.DataSource = FillDt;
                FlexGrdSubconPOSch.Refresh();
            }
                /*for (int i = 0; i < row; i++)
                {

                    FlexGrdSubconPOSch.Rows.Add();
                    FlexGrdSubconPOSch[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    FlexGrdSubconPOSch[i + 1, 1] = FillDt.Rows[i]["ScheduleNo"].ToString();
                    FlexGrdSubconPOSch[i + 1, 2] = Convert.ToDateTime(FillDt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    FlexGrdSubconPOSch[i + 1, 3] = FillDt.Rows[i]["SubContractCode"].ToString();
                    FlexGrdSubconPOSch[i + 1, 4] = SW.SWGetTblFld("PartNo", "Tbl_SubConPoSchDt ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    string Part = SW.SWGetTblFld("PartNo", "Tbl_SubConPoSchDt ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    FlexGrdSubconPOSch[i + 1, 5] = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Part, "", "", "", "");
                    FlexGrdSubconPOSch[i + 1, 6] = FillDt.Rows[i]["LocationCode"].ToString();
                    FlexGrdSubconPOSch[i + 1, 7] = FillDt.Rows[i]["Approval"].ToString();
                }*/




            
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
               
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData1.Rows.Clear();
                DtData.Rows.Clear();
                GrdSchDt.Rows.Clear();
                FlexGrdPoSch.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid("Fill");
                CboMonth.SelectedIndex = 0;
                TxtSchNo.Focus();
                FlexGrdPoSch.Rows.Count = 2;
                int CurrentRow = FlexGrdPoSch.Row;
                FlexGrdPoSch[CurrentRow, 7] = "Click";
                textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                if (app == 1)
                {
                    this.Close();
                }

            }

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                //  CodeGen();
                if (SW.ChkRepeatData("Tbl_SubConPoSchHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text))
                {
                    StrAction = "Save";
                    CmbStatus.Text = "Pending";
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                StrAction = "Update";
            }
            else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }
            if ((SW.ValidateForm(this)) && (SW.SWFlxGridValidate(FlexGrdPoSch)))
            {
                if (DtData1.Rows.Count > 0)
                {
                    DtAllocate1 = DtData1;
                }
                else
                {
                    Stringcheck();
                    if (StrAction == "Save")
                    {
                        CodeGen();
                    }


                    //int CurrentRow = FlexGrdPoSch.Row;
                    InnerDataDel(DtData1);
                    for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["ScheduleNo"] = Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text) + "/" + (TxtAccYear.Text);
                        DRow1["PartNo"] = Convert.ToString(FlexGrdPoSch[i + 1, 1]);
                        if (CboMonth.Text != "")
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYear.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            DRow1["ScheduleDate"] = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                            // DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                            // DRow1["ScheduleDate"] = (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value)).Substring(0, 10);
                        }

                        DRow1["Qty"] = Convert.ToDouble(FlexGrdPoSch[i + 1, 6]);
                        DRow1["SlNo"] = Convert.ToInt16(i + 1);
                        DRow1["RowNo"] = Convert.ToInt16(i);
                        DRow1["Operation"] = Convert.ToString(FlexGrdPoSch[i + 1, 3]);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }

                }
                if (ChkInnerGridQty(DtData1) == false)
                {
                    return;
                }
                if (ChkInnerQty() == false)
                {
                    return;
                }
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataThree("Tbl_SubConPoSchHd", "PONO", TxtPoNo.Text, "SchMonth", CboMonth.Text, "SchYear", TxtYear.Text) == true)
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else { MessageBox.Show("PO already grenerated for this Month "); }
                }

                if (StrAction == "Update")
                {
                    if (SW.ChkRepeatDataThree("Tbl_SubConPoSchHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtAccYear.Text, "SchMonth", CboMonth.Text, "Approval", "Approved") == true)
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else { MessageBox.Show("This ScheduleNo is Already Approved "); }
                }
                if (StrAction == "Approve")
                {
                    if (SW.ChkRepeatDataThree("Tbl_SubConPoSchHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtAccYear.Text, "SchMonth", CboMonth.Text, "Approval", "Approved") == true)
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else { MessageBox.Show("This ScheduleNo is Already Approved"); }
                }
            }

        }

        private void FrmSubConPoSch_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("PoSch");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
             FrmV.ShowDialog(this);

        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PoSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PoSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {
            if (TxtPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
                TxtSPoNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPoNo.Text.Length == 0)
            {
                TxtSPoNo.Text = "Press F1 For Choose";
                TxtSPoNo.ForeColor = Color.Gray;
            }
        }

        private void TbCtrlSubConPOSch_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (app == 1)
            {
                if (TbCtrlSubConPOSch.SelectedTab.Text == "Edit")
                {
                    TbCtrlSubConPOSch.SelectedTab = Add;
                }
            }


            if (TbCtrlSubConPOSch.SelectedTab.Text == "Edit")
            {
                if (Convert.ToDouble(FlexGrdSubconPOSch.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid("Fill");
                    //TxtPageNo.Text = "1";
                    txtLoc.Clear();
                    filter();
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("Fill");
                }
                else
                {
                    FillGrid("Fill");
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    txtLoc.Clear();
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                    TxtItemName.Clear();
                    TxtSubConName.Clear();
                    TxtItemCode.Clear();
                    TxtSubConCode.Clear();
                }
               
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {

                        textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");

                    }


                    int CurrentRow = FlexGrdPoSch.Row;
                    if (CurrentRow >= 1)
                    {
                        FlexGrdPoSch[CurrentRow, 7] = "Click";
                    }
                }
            }

        }

        private void textreadonly(TextBox textvalue1, TextBox textvalue2, TextBox textvalue3, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    textvalue3.Enabled = false;
                    textvalue3.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                    textvalue3.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                textvalue3.Enabled = true;
                textvalue3.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;
                textvalue3.Font = font;

            }

        }

        private void TxtSPoNo_TextChanged(object sender, EventArgs e)
        {

         
        }





        private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

            SW.SWRowHeaderNo(GrdSchDt);

        }

        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);

        }

        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                TotalSchQty();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule Date") == false)
                    {
                        GrdSchDt.CurrentRow.Cells[0].Value = "";
                        GrdSchDt.Focus();

                    }
                }
            }
            if (GrdSchDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }
            if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchDt.CurrentRow.Cells[0].ReadOnly = false;
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = true;
            }

        }

        private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                TotalSchQty();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule Date") == false)
                    {
                        GrdSchDt.CurrentRow.Cells[0].Value = "";
                        GrdSchDt.Focus();

                    }
                }

            }
            if (GrdSchDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }

        }

        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F2;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSchDt.Rows.Count > 0)
                {
                    SW.STRowDelete(GrdSchDt);
                    InnerDataDelF2(DtData1, TxtInnMatCode.Text);
                }
            }
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            Stringcheck();
            int CurrentRow = FlexGrdPoSch.Row;
            string PartNo, Operation;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdPoSch[CurrentRow, 6]) > 0)
                    {
                        PartNo = Convert.ToString(FlexGrdPoSch[CurrentRow, 1]);
                        Schqty = Convert.ToDouble(FlexGrdPoSch[CurrentRow, 6]);
                        Operation = Convert.ToString(FlexGrdPoSch[CurrentRow, 3]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text.Trim()) &
                                (DtData1.Rows[inti]["PartNo"].ToString() == PartNo) & (DtData1.Rows[inti]["Operation"].ToString() == Operation))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Schedule Quantity and InnerGrid Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void Txttotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void Txttotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int CurrentRow = FlexGrdPoSch.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdPoSch[CurrentRow, 1])))
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdSchDt.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text.Trim()) &
                            (DtData1.Rows[inti]["PartNo"].ToString() == Convert.ToString(FlexGrdPoSch[CurrentRow, 1])) & 
                            (DtData1.Rows[inti]["Operation"].ToString() == Convert.ToString(FlexGrdPoSch[CurrentRow, 3])))
                        {
                            GrdSchDt.Rows.Add();
                            GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Qty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            Stringcheck();
            int CurrentRow = FlexGrdPoSch.Row;
            TotalSchQty();
            double qty = Convert.ToDouble(FlexGrdPoSch[CurrentRow, 6]);
            double count = 0.0;
            double a = 0.0;
            for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                {
                    MessageBox.Show("Schedule Date should not be empty", SW.strCompanyName);
                    GrdSchDt.Rows[i].Cells[1].Value = 0.00;
                    GrdSchDt.Rows.Clear();
                    goto Skip;
                }
                else
                {
                    count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                    a = a + count;
                }
            }
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                String Month1;
                Month1 = CboMonth.Text;
                String Month2;
                Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                if (Month2 != Month1)
                {
                    MessageBox.Show("Schedule Date shoud be for Schedule Month:" + Month1, SW.strCompanyName);
                    return;
                }
            }

            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                String Year1;
                Year1 = TxtYear.Text;
                String year2;
                year2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("yyyy");
                if (year2 != Year1)
                {
                    MessageBox.Show("Schedule Date shoud be for Schedule Year:" + Year1, SW.strCompanyName);
                    return;
                }
            }
            if (qty == a)
            {
                DataTable_Read();
                Visibletrue();
                grp.Visible = false;
                GrpInnSchedule.Visible = false;
                
                FlexGrdPoSch.Visible = true;
                GrdSchDt.Visible = false;
                LblHelp1.Visible = false;
                LblHelp.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                LblRemark.Visible = true;
                TxtRemark.Visible = true;
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                FlexGrdPoSch.Focus();
                FlexGrdPoSch.Col = 8;
            }
            else
            {
                MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        Skip:
            return;


        }

        private void btnCancle_Click(object sender, EventArgs e)
        {

            FlexGrdPoSch.Visible = true;
            grp.Visible = false;
            GrpInnSchedule.Visible = false;
            GrdSchDt.Visible = false;
            Visibletrue();
            LblHelp1.Visible = false;
            LblHelp.Visible = false;

            groupBox1.Visible = true;
            groupBox2.Visible = true;
            LblRemark.Visible = true;
            TxtRemark.Visible = true;
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            FlexGrdPoSch.Focus();
            FlexGrdPoSch.Col = 8;

        }



        private void TotalSchQty()
        {
            Stringcheck();
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                Txttotal.Text = _TotAmt.ToString();
            }
        }

        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }
            LblHelp.Visible = false;

        }

        private void Visiblefalse()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = false;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = false;
            }
        }

        public void DataTable_Read()
        {
            //CodeGen();
            Stringcheck();
            if (StrAction == "Save")
            {
                CodeGen();
            }


            int CurrentRow = FlexGrdPoSch.Row;
            InnerDataDel(DtData1);
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["ScheduleNo"] = Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text) + "/" + (TxtAccYear.Text);
                DRow1["PartNo"] = Convert.ToString(FlexGrdPoSch[CurrentRow, 1]);
                if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) != "")
                {
                    DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                    // DRow1["ScheduleDate"] = (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value)).Substring(0, 10);
                }
                else
                {
                    DRow1["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                }
                DRow1["Qty"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                DRow1["SlNo"] = Convert.ToInt16(i + 1);
                DRow1["RowNo"] = Convert.ToInt16(i);
                DRow1["Operation"] = Convert.ToString(FlexGrdPoSch[CurrentRow, 3]);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

        }

        private void InnerDataDel(DataTable DT1)
        {
            Stringcheck();
            int Currentrow = FlexGrdPoSch.Row;
            string VntSchNo;
            VntSchNo = Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string PartNo = Convert.ToString(FlexGrdPoSch[Currentrow, 1]);
                    string Operation = Convert.ToString(FlexGrdPoSch[Currentrow, 3]);
                    if ((DtData1.Rows[j - 1][0].ToString() == VntSchNo & DtData1.Rows[j - 1][1].ToString() == PartNo) &&
                        (DtData1.Rows[j - 1][0].ToString() == VntSchNo & DtData1.Rows[j - 1]["Operation"].ToString() == Operation))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }

        private void InnerDataDelF2(DataTable DT1, String PartNo)
        {
            Stringcheck();
            string VntSchNo = Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData1.Rows[j - 1][0].ToString() == VntSchNo & (DtData1.Rows[j - 1][1].ToString() == PartNo)))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                 FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {

            LblHp.Visible = true;


        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {

            LblHp.Visible = false;

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                     FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCSch");
                     FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }

        }





        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexGrdPoSch_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void GrdPSch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void FlexGrdPoSch_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdPoSch.Row;
            int keyCode = (int)Keys.F1;
            //if (Convert.ToString(FlexGrdPoSch[FlexGrdPoSch.Row, FlexGrdPoSch.ColSel]) != "")
            //{
                if (e.KeyCode == Keys.F2)
                {
                    if (FlexGrdPoSch.Rows.Count > 1)
                    {

                        SW.C1RowDelete(FlexGrdPoSch);
                        SW.SWRowHeaderNoComp(FlexGrdPoSch);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                   
                    SW.C1RowInsert(FlexGrdPoSch);
                    SW.SWRowHeaderNoComp(FlexGrdPoSch);
                   
                }
           // }
            
           
            
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGrdPoSch.ColSel == 1)
                {
                    DataSet dt = new DataSet();
                    dt = BL.Purchasesettingscreenselectdt("SelectSCF1", "");
                    int row1 = dt.Tables[0].Rows.Count;
                    if (row1 > 0)
                    {
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemF1"]) == 1)
                        {

                            Callsearch("PONOItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
           
        }

        private void FlexGrdSubconPOSch_Click(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdSubconPOSch.MouseRow > 0)
                {

                    int CurrentRow = FlexGrdSubconPOSch.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]) != "" || Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]) != null)
                        {
                            if (FlexGrdSubconPOSch.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                                TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", DT.Rows[0]["LocationCode"].ToString(), "", "", "", "");
                                string sp = Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]);
                                string[] no = sp.Split('/');
                                TxtSchNo.Text = no[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                //TxtSchNo.Text = Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]);
                                TxtSchDt.Text = SW.SWGet_Name("ScheduleDate", "Tbl_SubConPoSchHd", "ScheduleNo", sp);
                                DisplayHeaderTable(Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "SelectHd");
                                DisplayDtTable(Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "SelectDt");
                                DisplayInner(Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "SelectDtInner");
                                TbCtrlSubConPOSch.SelectedTab = Add;
                                TxtSchNo.Focus();
                                textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "update");
                                FlexGrdSubconPOSch.Col = 1;
                            }
                            else if (FlexGrdSubconPOSch.ColSel == 9)
                            {
                                if ((SW.ChkReverseData("This SC Purchase Order Schedule", "Tbl_SubConPoSchHd", "ScheduleNo", Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "Status", "Approved", " SC Purchase Order Schedule Approval")) == false)
                                {
                                    return;
                                }
                                SW.SetFunctionalrights("Purchase", "SubContractor PO Schedule");
                                StrAction = "Delete";
                                // TxtSchNo.Text = Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                //if (SW.ChkReverseData("This Subcontractor Schedule No", "Tbl_SCDcHd", "ScheduleNo", Convert.ToString(GrdSubconPOSch.CurrentRow.Cells[0].Value), "", "", "Subcontractor DC"))
                                //{
                                FlexGrdSubconPOSch.Col = 1;
                                if (SW.ChkReverseData("This Subcontractor Schedule No", "Tbl_SubConPoSchAmdHd", "ScheduleNo", Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "", "", "Subcontractor Schedule Amendment"))
                                {

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {

                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectSubConSch("Delete", Convert.ToString(FlexGrdSubconPOSch[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "", "", "");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSPoNo.Clear();
                                            FlexGrdSubconPOSch.Col = 1;
                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            FlexGrdPoSch.Rows.Count = 1;
                                            GrdSchDt.Rows.Clear();
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            TxtSchNo.ReadOnly = true;
                                            FillGrid("Fill");
                                            filter();
                                            TxtSchNo.Focus();
                                            FlexGrdPoSch.Rows.Count = 2;
                                            int Row = FlexGrdPoSch.Row;
                                            FlexGrdPoSch[Row, 7] = "Click";
                                            textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");
                                            CboMonth.SelectedIndex = 0;
                                            textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "update");
                                            FillGrid("Fill");
                                            if (FlexGrdSubconPOSch.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;

                                            }
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                         
                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    FlexGrdSubconPOSch.Col = 1;
                                }

                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlexGrdPoSch_Click(object sender, EventArgs e)
        {
            try
            {

                int Currentrow = FlexGrdPoSch.Row;
                if (Currentrow >= 1)
                {
                    if (TxtPoNo.Text != "")
                    {
                        if (FlexGrdPoSch.ColSel == 7)
                        {
                            if (CboMonth.Text == "Select")
                            {
                                FlexGrdPoSch.Col = 8;
                                MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                                CboMonth.Focus();
                            }
                            else
                            {
                                Monthcheck();
                             
                            }

                            if ((FlexGrdPoSch.ColSel == 7) &&  (CboMonth.Text != "Select"))
                            {
                               
                                    if (Convert.ToDouble(FlexGrdPoSch[Currentrow, 6]) > 0.00)
                                    {

                                        TxtInnMatCode.Text = Convert.ToString(FlexGrdPoSch[Currentrow, 1]);
                                        TxtInnMatName.Text = Convert.ToString(FlexGrdPoSch[Currentrow, 2]);
                                        txtschqty.Text = Convert.ToString(FlexGrdPoSch[Currentrow, 6]);
                                        TxtOperation.Text = Convert.ToString(FlexGrdPoSch[Currentrow, 3]);
                                        GrdSchDt.Visible = true;
                                        grp.Visible = true;
                                        grp.BringToFront();
                                        GrpInnSchedule.Visible = true;

                                        GrpInnSchedule.BringToFront();
                                        if (DtData1.Rows.Count >= 1)
                                        {
                                            FillInnerGrid(DtData1, "DtData1");
                                        }
                                        TotalSchQty();
                                        Visiblefalse();

                                    }

                                    else
                                    {
                                        FlexGrdPoSch.Col = 8;
                                        MessageBox.Show("Enter Schedule Qty", SW.strCompanyName);
                                    }
                                }
                            
                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void FlexGrdPoSch_Enter(object sender, EventArgs e)
        {

            TotalSchQty();
        }

        #region

        private void CalculateTotalPages(int PageSize)
        {
            PageDt = BL.SelectSubConSch("Fill", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }
        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdSubconPOSch.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSubconPOSch.Rows.Count) > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }



        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSubconPOSch.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
          
            SW.PageNoNumeric(TxtPageNo, e);
        }





        #endregion

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSPoNo.Focus();
            txtLoc.Clear();
            TxtSPoNo.Clear();
            filter();
        }
        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGrdPoSch[i + 1, 6]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
        }
        private void FlexGrdPoSch_LeaveCell(object sender, EventArgs e)
        {
            Stringcheck();
            if (FlexGrdPoSch.ColSel == 6)
            {
                for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
                {
                    Double ordqty = Convert.ToDouble(FlexGrdPoSch[i + 1, 5]);
                    Double schqty = Convert.ToDouble(FlexGrdPoSch[i + 1, 6]);
                    if (ordqty != 0)
                    {

                        //if (schqty > ordqty)
                        //{
                        //    MessageBox.Show("Schedule Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        //    FlexGrdPoSch[i + 1, 6] = 0.00;
                        //    return;
                        //}
                    }
                    SubTotal();
                }
            }
      }

        private void Monthcheck()
        {
            DataTable dt = new DataTable();
            if (CboMonth.Text != "Select")
            {

                //if (CboMonth.Text == "Jan")
                //{
                //    Month = 01;
                //}
                //if (CboMonth.Text == "Feb")
                //{
                //    Month = 02;
                //}
                //if (CboMonth.Text == "Mar")
                //{
                //    Month = 03;
                //}
                //if (CboMonth.Text == "Apr")
                //{
                //    Month = 04;
                //}
                //if (CboMonth.Text == "May")
                //{
                //    Month = 05;
                //}
                //if (CboMonth.Text == "Jun")
                //{
                //    Month = 06;
                //}
                //if (CboMonth.Text == "Jul")
                //{
                //    Month = 07;
                //}
                //if (CboMonth.Text == "Aug")
                //{
                //    Month = 08;
                //}
                //if (CboMonth.Text == "Sep")
                //{
                //    Month = 09;
                //}
                //if (CboMonth.Text == "Oct")
                //{
                //    Month = 10;
                //}
                //if (CboMonth.Text == "Nov")
                //{
                //    Month = 11;
                //}
                //if (CboMonth.Text == "Dec")
                //{
                //    Month = 12;
                //}

                string PoDate = TxtSchDt.Text.Substring(0, 2);
                int PoDateCon = Convert.ToInt32(PoDate);
                string date = DateTime.Now.AddDays(1).ToString();
           //= Convert.ToInt32(PoDateCon + 1);

                //string date = PoDateInt + "/" + Month + "/" + TxtYear.Text;

                DateTime D1 = Convert.ToDateTime(TxtSchDt.Text);
                DateTime D2 = Convert.ToDateTime(date);

                if (D1 > D2)
                {
                    MessageBox.Show("Month Should not lessthan Sch Month");
                    CboMonth.SelectedIndex = 0;
                    CboMonth.Focus();
                    return;
                }
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            if (TxtSLocation.Text == "Press F1 For Choose")
            {
                TxtSLocation.Text = "";
                TxtSLocation.ForeColor = Color.Gray;
            }
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            if (TxtSLocation.Text.Length == 0)
            {
                TxtSLocation.Text = "Press F1 For Choose";
                TxtSLocation.ForeColor = Color.Gray;

            }
        }

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
            FrmV.ShowDialog(this);
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSLocation_TextChanged(object sender, EventArgs e)
        {
            //if (TxtSLocation.Text != "")
            //{
            //    FlexGrdSubconPOSch.Rows.Count = 1;
            //    FillGrid("Textchanged");

            //}
        }
        private void filter()
        {
            TxtSPoNo.ForeColor = Color.Gray;
            TxtSPoNo.Text = "Press F1 For Choose";
            this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
            this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            TxtSLocation.ForeColor = Color.Gray;
            TxtSLocation.Text = "Press F1 For Choose";
            this.TxtSLocation.Leave += new System.EventHandler(this.TxtSLocation_Leave);
            this.TxtSLocation.Enter += new System.EventHandler(this.TxtSLocation_Enter);
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emt();
            SFill();
            sShow();
        }

        private void SFill()
        {
              //FlexGrdSubconPOSch.Rows.Count = 1;
            DataTable FillDt = BL.SelectSubConSch("Get", TxtSPoNo.Text, "", TxtSubConCode.Text, TxtScheduleMonth.Text,"", txtLoc.Text, MdlAuto.StrAccYear, "", "", TxtFrom.Text, TxtTo.Text);
            int row = FillDt.Rows.Count;
            if (row > 0)
            {
                FlexGrdSubconPOSch.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexGrdSubconPOSch);
               /* for (int i = 0; i < row; i++)
                {

                    FlexGrdSubconPOSch.Rows.Add();
                    FlexGrdSubconPOSch[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    FlexGrdSubconPOSch[i + 1, "ScheduleNo"] = FillDt.Rows[i]["ScheduleNo"].ToString();
                    FlexGrdSubconPOSch[i + 1, "ScheduleDate"] = Convert.ToDateTime(FillDt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    FlexGrdSubconPOSch[i + 1, "SubContractCode"] = FillDt.Rows[i]["SubContractCode"].ToString();
                    //FlexGrdSubconPOSch[i + 1, "LocationCode"] = SW.SWGetTblFld("PartNo", "Tbl_SubConPoSchDt ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    string Part = SW.SWGetTblFld("PartNo", "Tbl_SubConPoSchDt ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    FlexGrdSubconPOSch[i + 1, 4] = Part;
                    FlexGrdSubconPOSch[i + 1, 5] = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Part, "", "", "", "");
                    FlexGrdSubconPOSch[i + 1, 6] = FillDt.Rows[i]["LocationCode"].ToString();
                  
                   
                }*/
               
            }
            
        }

        private void Emt()
        {
            if (TxtSPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
            }
            if (TxtSLocation.Text == "Press F1 For Choose")
            {
                TxtSLocation.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSPoNo.Text == "")
            {
                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            }
            if (TxtSLocation.Text == "")
            {
                TxtSLocation.ForeColor = Color.Gray;
                TxtSLocation.Text = "Press F1 For Choose";
                this.TxtSLocation.Leave += new System.EventHandler(this.TxtSLocation_Leave);
                this.TxtSLocation.Enter += new System.EventHandler(this.TxtSLocation_Enter);
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }


        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("ScheduleNo1", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DTMain.Columns.Add(new DataColumn("Operation", typeof(string)));

                for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    if (Convert.ToDouble(FlexGrdPoSch[i + 1, 6]) > 0)
                    {
                        DRow1["ScheduleNo1"] = Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text.Trim());
                        DRow1["PartNo"] = Convert.ToString(FlexGrdPoSch[i + 1, 1]);
                        DRow1["ScheduleQty"] = Convert.ToDouble(FlexGrdPoSch[i + 1, 6]);
                        DRow1["Operation"] = Convert.ToString(FlexGrdPoSch[i + 1, 3]);
                    }
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["ScheduleNo1"].ToString() != "" && DTMain.Rows[i]["PartNo"].ToString() != "")
                        {
                            var Results = from row in DtData1.AsEnumerable()
                                          where ((row.Field<string>("ScheduleNo") == DTMain.Rows[i]["ScheduleNo1"].ToString()) &&
                                          (row.Field<string>("PartNo") == DTMain.Rows[i]["PartNo"].ToString()) && (row.Field<string>("Operation") == DTMain.Rows[i]["Operation"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DtData1.AsEnumerable()
                                              where ((row.Field<string>("ScheduleNo") == DTMain.Rows[i]["ScheduleNo1"].ToString())
                                              && (row.Field<string>("PartNo") == DTMain.Rows[i]["PartNo"].ToString()) && (row.Field<string>("Operation") == DTMain.Rows[i]["Operation"].ToString()))
                                              group row by new { ScheduleNo = row.Field<string>("ScheduleNo"), PartNo = row.Field<string>("PartNo"), Operation = row.Field<string>("Operation") } into grp
                                              select new
                                              {
                                                  ScheduleNo1 = grp.Key.ScheduleNo,
                                                  PartNo = grp.Key.PartNo,
                                                  ScheduleQty = grp.Sum(r => r.Field<double>("Qty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("ScheduleNo1", typeof(string));
                                dt.Columns.Add("PartNo", typeof(string));
                                dt.Columns.Add("Qty", typeof(double));

                                foreach (var item in newSort)
                                {
                                    dt.Rows.Add(item.ScheduleNo1, item.PartNo, item.ScheduleQty);
                                }

                                if (DTMain.Rows[i]["ScheduleQty"].ToString() != dt.Rows[0]["Qty"].ToString())
                                {
                                    int k = i + 1;
                                    MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }

                            }
                            else
                            {
                                int k = i + 1;
                                MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }
                        }

                    }
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }

        private void GrdSchDt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
         
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void FlexGrdPoSch_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGrdPoSch.Cols[6].Editor = this.textBox1;
        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdPoSch.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdPoSch[i + 1, 6]) == "")
                {
                    FlexGrdPoSch[i + 1, 6] = "0.00";
                }

            }
        }

        private void FlexGrdSubconPOSch_AfterFilter(object sender, EventArgs e)
        {
            //SW.SWRowHeaderNocomp(FlexGrdSubconPOSch);
        }

        private void FlexGrdSubconPOSch_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdSubconPOSch);
            FlexGrdSubconPOSch.Select(1, 1);
        }

        private void FlexGrdPoSch_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlexGrdPoSch.Row;
            if (FlexGrdPoSch.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    DataSet dt = new DataSet();
                    dt = BL.Purchasesettingscreenselectdt("SelectSCF1", "");
                    int row1 = dt.Tables[0].Rows.Count;
                    if (row1 > 0)
                    {
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemF1"]) == 1)
                        {

                            Callsearch("PONOItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubItem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
            FrmV.ShowDialog(this);
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            if (TxtItemName.Text == "Press F1 For Choose")
            {
                TxtItemName.Text = "";
                //TxtItemName.ForeColor = Color.Gray;
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyCode = (int)Keys.F1;
            if ((int)e.KeyCode == KeyCode)
            {
                Callsearch("SubItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                e.Handled = true;
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            if (TxtItemName.Text.Length == 0)
            {
                TxtItemName.Text = "Press F1 For Choose";
                //TxtItemName.ForeColor = Color.Gray;

            }
        }

        private void TxtSubConName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubConName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
            FrmV.ShowDialog(this);
        }

        private void TxtSubConName_Enter(object sender, EventArgs e)
        {
            if (TxtSubConName.Text == "Press F1 For Choose") ;
            {
                TxtSubConName.Text = "Press F1 For Choose";
                //TxtSubConName.ForeColor = Color.Gray;
            }

        }

        private void TxtSubConName_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyCode = (int)Keys.F1;
            if ((int)e.KeyCode == KeyCode)
            {
                Callsearch("SubConName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtSubConName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubConName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                e.Handled = true;
            }
        }

        private void TxtSubConName_Leave(object sender, EventArgs e)
        {
            if (TxtSubConName.Text.Length == 0)
            {
                TxtSubConName.Text = "Press F1 For Choose";
                //TxtSubConName.ForeColor = Color.Gray;

            }
        }

        private void FlexGrdPoSch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdPoSch.RowSel >= 1)
                {
                    //if (FlexGrdPoSch.MouseRow > 0)
                    //{
                        if (FlexGrdPoSch.ColSel == 1)
                        {
                            DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSCF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemF1"]) == 1)
                                {
                                    Callsearch("PONOItem");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                                    FrmV.Show(this);
                                }
                            }
                        }
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_BackColorChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CboMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                string AccYear = MdlAuto.StrAccYear;
                string[] sps;
                sps = AccYear.Split("-".ToCharArray());
                string StartYear = sps[0];
                string EndYear = sps[1];
                if (TxtYear.Text != "" && CboMonth.Text != "")
                {
                    if (TxtYear.Text == StartYear)
                    {
                        if (CboMonth.Text != "Apr" && CboMonth.Text != "May" && CboMonth.Text != "Jun" && CboMonth.Text != "Jul" && CboMonth.Text != "Aug" && CboMonth.Text != "Sep" && CboMonth.Text != "Oct" && CboMonth.Text != "Nov" && CboMonth.Text != "Dec")
                        {
                            MessageBox.Show("Choose Valid Month");
                            CboMonth.SelectedIndex = -1;
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYear.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            DTPFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            DTPTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                    if (TxtYear.Text == EndYear)
                    {
                        if (CboMonth.Text != "Jan" && CboMonth.Text != "Feb" && CboMonth.Text != "Mar")
                        {
                            MessageBox.Show("Choose Valid Month");
                            CboMonth.Text = "";
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYear.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            DTPFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            DTPTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                }
            }
        }

     
        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScheduleMonthEdit");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
            FrmV.ShowDialog(this);
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ScheduleMonthEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void TxtScheduleMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScheduleMonthEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSch");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

    }
}