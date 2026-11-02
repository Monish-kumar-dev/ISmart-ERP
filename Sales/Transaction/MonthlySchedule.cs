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
using System.IO;
using C1.Win.C1FlexGrid;
using System.Configuration;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class MonthlySchedule : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, TmpInc, StrErrorResult;
        String ErrorResult;
        int _intInc_No;
        String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DT = new DataTable();
        int Month;
        public MonthlySchedule(string MonthSchNo="")
        {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            TxtPreparedBy.Text = MdlAuto.StrUserName;
            MonthlySchedule_Load("", new EventArgs());

            DtData1.Columns.Add(new DataColumn("MonthSchNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SchQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            new FormBorderizer(this.Controls);
            int CurrentRow = FlexGrdMonthSch.Row;
            FlexGrdMonthSch[CurrentRow, 10] = "Click";
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            groupBox2.Visible = false;
            //groupBox4.Enabled = true;
            //groupBox5.Visible = false;
            label9.Visible = false;
            //CmbStatus.Visible = false;
            label44.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            CmbStatus.Text = "Pending";
            CmbStatus.Visible = false;
            if (!String.IsNullOrEmpty(MonthSchNo))
            {
                CmbStatus.Visible = true;
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                //groupBox4.Enabled = false;
                groupBox2.Visible = true;
                //groupBox5.Visible = true;
                label9.Visible = false;
                CmbStatus.Visible = false;
                label44.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmpName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmpCode);
                TxtApprovedBy.Text = EmpName;
                //lblAppHelp.Visible = true;
                string sp = (Convert.ToString(MonthSchNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtSchNo.Text = Convert.ToString(MonthSchNo).Substring(sps[0].Length - 5, 5);
                DisplayDtTable(MonthSchNo);
                DisplayHeaderTable(MonthSchNo);
                DisplayInner("",MonthSchNo);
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
                lblApprovalStatus.Visible = true;
                cmbApprovalStatus.Visible = true;
            }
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

            String FlagType = "";
            if (StrAction == "Save")
            {
                FlagType = "Insert";
                InsertTable(FlagType);
            }
            else if (StrAction == "Update")
            {
                FlagType = "Update";
                InsertTable(FlagType);
            }
            else if (StrAction == "Approve")
            {
                FlagType = "Approve";
                InsertTable1(FlagType);
            }


        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1108");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }


                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text;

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
                DRow1["docType"] = "1108";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = SchQty.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1108");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                // 1108 - as Supplier PO in C011 Param Details Table
                DRow1["C011_ID"] = "1108";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                //}
                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Schedule No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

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

                    FlexGrdMonthSch.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    //  SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    this.Close(); DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FlexGrdMonthSch.Rows.Count = 1;
                    //GrdSchDt.Rows.Clear();
                    Cmbmonth.SelectedIndex = 0;
                    CmbSchType.SelectedIndex = 0;
                    SW.SetFunctionalrights("Marketing", "Customer Schedule");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("FillGrid");
                    FlexGrdMonthSch.Rows.Count = 2;
                    int CurrentRow = FlexGrdMonthSch.Row;
                    FlexGrdMonthSch[CurrentRow, 10] = "Click";
                    //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    //TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                    TxtCustCode.Clear();
                    TxtCustName.Clear();
                    TxtSchRefNo.Clear();
                    TxtSchRefDate.Clear();
                    TxtSchRecFrom.Clear();
                    TxtSchBy.Clear();
                    txtRemarks.Clear();
                    TxtSchNo.Clear();
                    TxtSchAcc.Clear();
                    TxtSchDt.Clear();
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtLocationCode.Clear();
                    TxtLocationName.Clear();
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
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTOMERCODE", "Customer", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                    break;                    
                case "WoNo":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTWONO", "WoNo", TxtCustCode.Text, TxtLocationCode.Text, Cmbmonth.Text, TxtYr.Text, "", "", "", "", "");
                    break;
                case "ScheduleReceive":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTScheduleReceive", "ScheduleReceive", "", "", "", "", "", "", "", "", "");
                    break;
                case "ScheduleBy":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTScheduleBy", "ScheduleBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "SSupSch":
                    SW.SWComSearch("MarketingCallSearch", "SUPSCHCUSTSch", "SSupSch", MdlAuto.StrAccYear, TxtSCustName.Text, TxtSPartCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "CustomerName":
                    SW.SWComSearch("MarketingCallSearch", "SUPSCHCUSTOMERNAME", "CustomerName", MdlAuto.StrAccYear, TxtSSchNo.Text, TxtSPartCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "PartName":
                    SW.SWComSearch("MarketingCallSearch", "SUPSCHPARTNAME", "PartName", MdlAuto.StrAccYear, TxtSSchNo.Text, TxtSCustName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "PrePare":
                    SW.SWComSearch("MarketingCallsearch", "PREPAREENQUIRY", "PrePare", "", "", "", "", "", "", "", "", "");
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
                    TxtCustCode.Focus();
                    break;
                case "PartName":
                    TxtSPartCode.Text = FrmViewNew.listvar;
                    TxtSPartCode.ForeColor = Color.Black;
                    break;
                case "CustomerName":
                    TxtSCustName.Text = FrmViewNew.listvar;
                    TxtSCustName.ForeColor = Color.Black;
                    break;
                case "SSupSch":
                    TxtSSchNo.Text = FrmViewNew.listvar;
                    TxtSSchNo.ForeColor = Color.Black;
                    break;
                case "ScheduleBy":
                    TxtSchBy.Text = FrmViewNew.ListSubVar;
                    break;
                case "ScheduleReceive":
                    TxtSchRecFrom.Text = FrmViewNew.listvar;
                    break;
                case "Customer":
                    TxtCustCode.Text = FrmViewNew.listvar;
                    TxtCustName.Text = FrmViewNew.ListSubVar;
                    TxtSchRefNo.Focus();
                    break;
                case "WoNo":
                    String WoType = SW.SWGet_Name("TypeofMode", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                    int CurRow = FlexGrdMonthSch.RowSel;
                    if (WoType == "Export")
                    {
                        if (SW.SWFlexGridCheckReaptedThree(FlexGrdMonthSch, FrmViewNew.listvar, 1, FrmViewNew.ListSubVar1, 5, FrmViewNew.ListSubVar5,13))
                        {
                            int Count = 0;
                            DataTable dt = new DataTable();
                            dt = BL.CustomerSchMonth("Selectcount", "", TxtCustCode.Text, "", "", "", "", "", FrmViewNew.ListSubVar1, "", FrmViewNew.listvar, Cmbmonth.Text, TxtYr.Text);
                            Count = Convert.ToInt16(dt.Rows[0]["Count"].ToString());
                            if (Count > 0)
                            {
                                MessageBox.Show("This Part already schedule for this month", SW.strCompanyName);
                                FlexGrdMonthSch[CurRow, 9] = "0.00";
                                return;
                            }
                            FlexGrdMonthSch[CurRow, 1] = FrmViewNew.listvar;
                            FlexGrdMonthSch[CurRow, 2] = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                            FlexGrdMonthSch[CurRow, 3] = FrmViewNew.ListSubVar;
                            if (Convert.ToString(FrmViewNew.ListSubVar) == "")
                            {
                                FlexGrdMonthSch[CurRow, 4] = "";
                            }
                            else
                            {
                                FlexGrdMonthSch[CurRow, 4] = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", FrmViewNew.ListSubVar)).ToString("dd/MM/yyyy");
                            }
                            FlexGrdMonthSch[CurRow, 5] = FrmViewNew.ListSubVar1;
                            FlexGrdMonthSch[CurRow, 6] = FrmViewNew.ListSubVar4;
                            FlexGrdMonthSch[CurRow, 7] = FrmViewNew.ListSubVar2;
                            FlexGrdMonthSch[CurRow, 8] = FrmViewNew.ListSubVar3;
                            FlexGrdMonthSch[CurRow, 13] = FrmViewNew.ListSubVar5;
                            FlexGrdMonthSch[CurRow, 11] = SW.SWGet_Name("UOM", "Tbl_CustPo1Dt", "WoNo", FrmViewNew.listvar);
                            FlexGrdMonthSch.Col = 3;
                        }
                        else
                        {
                            MessageBox.Show("This Wo.No and Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {

                        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdMonthSch, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 5))
                        {
                            int Count = 0;
                            DataTable dt = new DataTable();
                            dt = BL.CustomerSchMonth("Selectcount", "", TxtCustCode.Text, "", "", "", "", "", FrmViewNew.ListSubVar1, "", FrmViewNew.listvar, Cmbmonth.Text, TxtYr.Text);
                            Count = Convert.ToInt16(dt.Rows[0]["Count"].ToString());
                            if (Count > 0)
                            {
                                MessageBox.Show("This Part already schedule for this month", SW.strCompanyName);
                                FlexGrdMonthSch[CurRow, 9] = "0.00";
                                return;
                            }
                            FlexGrdMonthSch[CurRow, 1] = FrmViewNew.listvar;
                            FlexGrdMonthSch[CurRow, 2] = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                            FlexGrdMonthSch[CurRow, 3] = FrmViewNew.ListSubVar;
                            if (Convert.ToString(FrmViewNew.ListSubVar) == "")
                            {
                                FlexGrdMonthSch[CurRow, 4] = "";
                            }
                            else
                            {
                                FlexGrdMonthSch[CurRow, 4] = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", FrmViewNew.ListSubVar)).ToString("dd/MM/yyyy");
                            }
                            FlexGrdMonthSch[CurRow, 5] = FrmViewNew.ListSubVar1;
                            FlexGrdMonthSch[CurRow, 6] = FrmViewNew.ListSubVar4;
                            FlexGrdMonthSch[CurRow, 7] = FrmViewNew.ListSubVar2;
                            FlexGrdMonthSch[CurRow, 8] = FrmViewNew.ListSubVar3;
                            FlexGrdMonthSch[CurRow, 13] = FrmViewNew.ListSubVar5;
                            FlexGrdMonthSch[CurRow, 11] = SW.SWGet_Name("UOM", "Tbl_CustPo1Dt", "WoNo", FrmViewNew.listvar);
                            FlexGrdMonthSch.Col = 3;
                        }
                        else
                        {
                            MessageBox.Show("This Wo.No and Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    SW.SWRowHeaderNocomp(FlexGrdMonthSch);
                    break;
                case "PrePare":
                    TxtApprovedBy.Text = FrmViewNew.ListSubVar;
                    TxtApprovedBy.ForeColor = Color.Black;
                    break;
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_SchMonthHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtSchDt.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intInc_No));
                TxtSchNo.Text = TmpInc;
                TxtSchAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }

        }
        private void InsertTable(string FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MonthSchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustOrderNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RevisedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));

            for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["MonthSchNo"] = Convert.ToString(com);
                DRow["WoNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 1]);
                DRow["CustOrderNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 3]);
                DRow["PartCode"] = Convert.ToString(FlexGrdMonthSch[i + 1, 5]);
                DRow["RevisedQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 8]);
                DRow["ScheduleQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                DRow["UOM"] = Convert.ToString(FlexGrdMonthSch[i + 1, 11]);
                DRow["Remarks"] = Convert.ToString(FlexGrdMonthSch[i + 1, 12]);
                DRow["PartName"] = Convert.ToString(FlexGrdMonthSch[i + 1, 7]);

                DRow["PoLineNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 13]);

                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDatetime"] = SW.SWDateNow();
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                DtAllocate1 = DtData1;
            }
            DtAllocate1 = DtData1;

            DtInsert = BL.MonthlySchedule(com.ToString(), TxtSchAcc.Text, TxtSchDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtSchRefNo.Text, TxtSchRefDate.Text,
            SW.Combobox(Cmbmonth.Text), TxtYr.Text, CmbSchType.Text, TxtSchRecFrom.Text, TxtSchBy.Text, txtRemarks.Text,
            TxtSchNo.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1,CmbStatus.Text, 
            TxtLocationCode.Text, TxtApprovedBy.Text, TxtPreparedBy.Text,TxteffFrom.Text,TxteffTo.Text,SchQty.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Schedule No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if ((BtnSubmit.Text == "&Update"))
                {
                    if (CmbStatus.Text != "Pending")
                    {
                        this.Refresh();
                        this.Close();
                        ScheduleAmendmentApproval WorkOrderAmdApp = new ScheduleAmendmentApproval();
                        WorkOrderAmdApp.Dock = DockStyle.None;
                        WorkOrderAmdApp.Location = new Point(1, 0);
                        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                        WorkOrderAmdApp.BringToFront();
                        WorkOrderAmdApp.Show();
                    }
                }
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWCntrlsClear(this);
                FlexGrdMonthSch.Rows.Count = 1;
                //GrdSchDt.Rows.Clear();
                Cmbmonth.SelectedIndex = 0;
                CmbSchType.SelectedIndex = 0;
                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                FlexGrdMonthSch.Rows.Count = 2;
                int CurrentRow = FlexGrdMonthSch.Row;
                FlexGrdMonthSch[CurrentRow, 10] = "Click";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                filter();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                TxtSchRefNo.Clear();
                TxtSchRefDate.Clear();
                TxtSchRecFrom.Clear();
                TxtSchBy.Clear();
                txtRemarks.Clear();
                TxtSchNo.Clear();
                TxtSchAcc.Clear();
                TxtSchDt.Clear();
                TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //private void FillGrid()
        //{
        //    DataTable Filldt = new DataTable();
        //    FlexEditFeasible.Rows.Count = 1;
        //    sShow();
        //    DT = BL.CustomerScheduleAmendmentselect("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
        //    if (Filldt.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < Filldt.Rows.Count; i++)
        //        {
        //            FlexEditFeasible.Rows.Add();
        //            FlexEditFeasible[i + 1, 1] = Filldt.Rows[i]["MonthSchNo"].ToString();
        //            FlexEditFeasible[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
        //            FlexEditFeasible[i + 1, 3] = Filldt.Rows[i]["CustomerName"].ToString();
        //            FlexEditFeasible[i + 1, 4] = Filldt.Rows[i]["PartCode"].ToString();
        //        }

        //        SW.SWRowHeaderNocomp(FlexEditFeasible);

        //    }
        //}


        private void FillGrid(string Event)
        {
            //FlexEditFeasible.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid1")
            {
               // dt = BL.CustomerSchMonth("FillGrid", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
                dt = BL.CustomerSchMonth("FillGrid1", "", "", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text, "", MdlAuto.StrAccYear, "", "", "");
            }
            if (Event == "Process")
            {
                dt = BL.CustomerSchMonth("Get", TxtSSchNo.Text, TxtSCustName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", TxtSPartCode.Text, MdlAuto.StrAccYear, "", "", "");
            }
            else if (Event == "FillGrid")
            {
                dt = BL.CustomerSchMonth("FillGrid", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");

            }
            FillData(dt, Event);
        }

        private void FillData(DataTable FillDt, String Type)
        {
            //FlexEditFeasible.Rows.Count = 1;
            int row = FillDt.Rows.Count;
            if (row > 0)
            {
                FlexEditFeasible.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexEditFeasible);
            }
            else
            {
                FlexEditFeasible.DataSource = FillDt;
                FlexEditFeasible.Refresh();
            }

                /*for (int i = 0; i < row; i++)
                {

                    FlexEditFeasible.Rows.Add();
                    if (Type == "FillGrid1")
                    {
                        FlexEditFeasible[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexEditFeasible[i + 1, 1] = FillDt.Rows[i]["MonthSchNo"].ToString();
                    FlexEditFeasible[i + 1, 2] = Convert.ToDateTime(FillDt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    FlexEditFeasible[i + 1, 3] = FillDt.Rows[i]["CustomerName"].ToString();
                    FlexEditFeasible[i + 1, 4] = FillDt.Rows[i]["PartCode"].ToString();
                }
                if (Type != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(FlexEditFeasible);
                }*/
            

        }
        private void Emt()
        {
            if (TxtSSchNo.Text == "Press F1 For Choose")
            {
                TxtSSchNo.Text = "";
            }
            if (TxtSCustName.Text == "Press F1 For Choose")
            {
                TxtSCustName.Text = "";
            }
            if (TxtSPartCode.Text == "Press F1 For Choose")
            {
                TxtSPartCode.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSSchNo.Text == "")
            {
                TxtSSchNo.ForeColor = Color.Gray;
                TxtSSchNo.Text = "Press F1 For Choose";
                this.TxtSSchNo.Leave += new System.EventHandler(this.TxtSSchNo_Leave);
                this.TxtSSchNo.Enter += new System.EventHandler(this.TxtSSchNo_Enter);
            }
            if (TxtSCustName.Text == "")
            {
                TxtSCustName.ForeColor = Color.Gray;
                TxtSCustName.Text = "Press F1 For Choose";
                this.TxtSCustName.Leave += new System.EventHandler(this.TxtSCustName_Leave);
                this.TxtSCustName.Enter += new System.EventHandler(this.TxtSCustName_Enter);
            }
            if (TxtSPartCode.Text == "")
            {
                TxtSPartCode.ForeColor = Color.Gray;
                TxtSPartCode.Text = "Press F1 For Choose";
                this.TxtSPartCode.Leave += new System.EventHandler(this.TxtSPartName_Leave);
                this.TxtSPartCode.Enter += new System.EventHandler(this.TxtSPartName_Enter);
            }
        }
       
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    CmbStatus.Text = "Pending";
                }

                else if (BtnSubmit.Text == "&Update")
                {
                    StrAction = "Update";
                }
                else if (BtnSubmit.Text == "&Approve")
                {
                    StrAction = "Approve";
                }
                else
                {
                    StrAction = "Update";
                    if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text), "", "", "Schedule Amendment"))
                    {
                        string Status = SW.SWGet_Name("status", "Tbl_SchMonthHd", "MonthSchNo", Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text));
                        if (Status == "Approved")
                        {
                            if (SW.ChkReverseData("This Schedule", "Tbl_SchMonthHd", "MonthSchNo", Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text), "", "", "Customer Schedule Approval"))
                            {
                                StrAction = "Update";
                            }
                            else
                            {
                                return;
                            }
                        }
                    }
                   
                    else
                    {
                        return;
                    }
                }
                //if (TxtCustCode.Text == "")
                //{
                //    MessageBox.Show("Select The Customer");
                //    TxtCustCode.Focus();
                //    return;
                //}
                //if (TxtSchRefNo.Text == "")
                //{
                //    MessageBox.Show("Select The RefNo");
                //    TxtSchRefNo.Focus();
                //    return;
                //}
                //if (TxtSchRefDate.Text == "")
                //{
                //    MessageBox.Show("Select The RefDate");
                //    TxtSchRefDate.Focus();
                //    return;
                //}
                //if (Cmbmonth.Text == "")
                //{
                //    MessageBox.Show("Select The Month");
                //    Cmbmonth.Focus();
                //    return;
                //}
                //if (CmbSchType.Text == "")
                //{
                //    MessageBox.Show("Select The ScheduleType");
                //    CmbSchType.Focus();
                //    return;
                //}
                //if (TxtSchRecFrom.Text == "")
                //{
                //    MessageBox.Show("Select The Schedule Received From");
                //    TxtSchRecFrom.Focus();
                //    return;
                //}
                //if (TxtSchBy.Text == "")
                //{
                //    MessageBox.Show("Select The Schedule Received By");
                //    TxtSchBy.Focus();
                //    return;
                //}
                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(FlexGrdMonthSch)))
                    {
                        if (ChkInnerGridQty(DtData1) == false)
                        {
                            return;
                        }
                        string Status = SW.SWGet_Name("status", "Tbl_SchMonthHd", "MonthSchNo", Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text));
                        if (Status == "Approved")
                        {
                            if (SW.ChkReverseData("This Schedule", "Tbl_SchMonthHd", "MonthSchNo", Convert.ToString(TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text), "", "", "Customer Schedule Approval"))
                            {
                                StrAction = "Update";
                            }
                            else
                            {
                                return;
                            }
                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string WoNo, ItemCode, PolineNo;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]) > 0)
                    {
                        WoNo = Convert.ToString(FlexGrdMonthSch[i + 1, 1]);
                        ItemCode = Convert.ToString(FlexGrdMonthSch[i + 1, 5]);
                        Schqty = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                        PolineNo = Convert.ToString(FlexGrdMonthSch[i + 1, 13]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["MonthSchNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text.Trim()) &
                                (DtData1.Rows[inti]["WoNo"].ToString() == WoNo) &
                                (DtData1.Rows[inti]["PartCode"].ToString() == ItemCode) &
                                (DtData1.Rows[inti]["PoLineNo"].ToString() == PolineNo))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["SchQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Schedule Qty and Inner Qty Mismatched in Row No::" + (i + 1), SW.strCompanyName);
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
        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
        }

        private void MonthlySchedule_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void MonthlySchedule_FormClosing(object sender, FormClosingEventArgs e)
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
            SW.SetFunctionalrights("Marketing", "Customer Schedule");
            e.Cancel = true;
           // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void MonthlySchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);

        }

        private void MonthlySchedule_Load(object sender, EventArgs e)
        {
           
            SW.SetFunctionalrights("Marketing", "Customer Schedule");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWDatePicker(this);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWGridColor(GrdSchDt);
            SW.SWRowHeaderNo(GrdSchDt);
            SW.SWRowHeaderNocomp(FlexGrdMonthSch);
            FlexGrdMonthSch.Visible = true;
            groupBox2.Visible = true;
            SW.SWFormButtonStatus(this, "");
            TxtPreparedBy.Text = MdlAuto.StrUserName;
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
          //  DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
          //  CmbPageSize.SelectedIndex = 0;
            TxtYr.Text = Convert.ToString(DateTime.Now.Year);
            FlexGrdMonthSch.Cols[9].Editor = this.textBox1;
            //FlexGridSupSch.Cols[4].Editor = this.textBox2;
            //Cmbmonth.SelectedIndex = 0;
            TxtLocationCode.Focus();
           // FillGrid("FillGrid");
          //  CmbPageSize.SelectedIndex = 0;
           // this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
          //  Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
           // FillGrid("FillGrid1");
            //TxtPageNo.Text = "1";
            CmbSchType.Text = "NONE";
            TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status

            //if (ClassFile.ValidationFlag() == 0) return;

            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            if (MdlAuto.CompanyName == "Sri Ganeshraam Enterprises")
            {
                BtnAutoGen.Visible = true;
                TxtFilePath.Visible = true;
                label57.Visible=true ;
            }
            else
            {
                BtnAutoGen.Visible = false;
                TxtFilePath.Visible = false;
                label57.Visible = false;
            }
           
        }
        private void InnerTotal()
        {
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
        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                InnerTotal();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule  Date") == false)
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
                InnerTotal();
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule Date") == false)
                    {
                        GrdSchDt.CurrentRow.Cells[0].Value = "";
                        GrdSchDt.Focus();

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
        }
        private void InnerDataDel(DataTable DT1)
        {
            int CurrentRow = FlexGrdMonthSch.Row;
            string VntSchNo;
            VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string WoNo = Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]);
                    string PartCode = Convert.ToString(FlexGrdMonthSch[CurrentRow, 5]);
                    string PoLineNo = Convert.ToString(FlexGrdMonthSch[CurrentRow, 13]);
                    if (DtData1.Rows[j - 1]["MonthSchNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["WoNo"].ToString() ==
                        WoNo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode & DtData1.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo)
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }

        private void InnerDataDelF2(DataTable DT1, String WoNo, String PartCode)
        {

            string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData1.Rows[j - 1]["MonthSchNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["WoNo"].ToString() == WoNo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }
        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {
            int CurrentRow = FlexGrdMonthSch.Row;
            int keyCode = (int)Keys.F2;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSchDt.Rows.Count > 0)
                {
                    String WoNo, PartCode;
                    WoNo = Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]);
                    PartCode = Convert.ToString(FlexGrdMonthSch[CurrentRow, 5]);
                    InnerDataDelF2(DtData1, WoNo, PartCode);
                    SW.STRowDelete(GrdSchDt);
                }
            }
            SW.SWRowHeaderNo(GrdSchDt);
        }
        public void DataTable_Read()
        {
           
            int CurrentRow = FlexGrdMonthSch.Row;
            InnerDataDel(DtData1);
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["MonthSchNo"] = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
                DRow1["WoNo"] = Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]);
                DRow1["PartCode"] = Convert.ToString(FlexGrdMonthSch[CurrentRow, 5]);
                if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) != "")
                {
                    DRow1["ScheduleDate"] = (Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow1["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                }
                DRow1["SchQty"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                DRow1["PoLineNo"] = Convert.ToString(FlexGrdMonthSch[CurrentRow, 13]);
                DRow1["SINO"] = Convert.ToInt16(i + 1);
                DRow1["RowNo"] = Convert.ToInt16(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

        }
        private void btnOk_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlexGrdMonthSch.Row;
            if (SW.SWGridValidate(GrdSchDt))
            {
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
                double qty = Convert.ToDouble(txtschqty.Text);
                double count = 0.0;
                double a = 0.0;
                for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Schedule Date should not be empty Row No::" + (i + 1), SW.strCompanyName);
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }
                //for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                //{
                //    String Month1;
                //    Month1 = Cmbmonth.Text;
                //    String Month2;
                //    Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                //    if (Month2 != Month1)
                //    {
                //        MessageBox.Show(" Schedule date should be for Schedule Month:" + Month1, SW.strCompanyName);
                //        return;
                //    }
                //}
                //for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                //{
                //    String year;
                //    year = TxtYr.Text;
                //    String year1;
                //    year1 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("yyyy");
                //    if (year1 != year)
                //    {
                //        MessageBox.Show("Schedule date should be for Schedule year:" + year, SW.strCompanyName);
                //        return;
                //    }
                //}



                if (qty == a)
                {
                    DataTable_Read();
                    Visibletrue();
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    GrpInnSchedule.Visible = false;
                    //groupBox4.Visible = true;
                    FlexGrdMonthSch.Visible = true;
                    GrdSchDt.Visible = false;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    FlexGrdMonthSch.Col = 11;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        Skip:
            return;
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

        private void btnCancle_Click(object sender, EventArgs e)
        {
            FlexGrdMonthSch.Visible = true;
            GrpInnSchedule.Visible = false;
            //groupBox4.Visible = true;
            GrdSchDt.Visible = false;
            Visibletrue();
            groupBox1.Visible = true;
            groupBox2.Visible = true;
            groupBox3.Visible = true;
            LblHelp.Visible = false;
            LblDate.Visible = false;
            FlexGrdMonthSch.Col =11;
        }
        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdMonthSch[i + 1, 8]) == "")
                {
                    FlexGrdMonthSch[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(FlexGrdMonthSch[i + 1, 9]) == "")
                {
                    FlexGrdMonthSch[i + 1, 9] = "0.00";
                }

            }
        }

        private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private void FlexGrdMonthSch_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }
        private void Monthcheck()
        {
            DataTable dt = new DataTable();
            string MonthNo = "01";
            if (Cmbmonth.Text != "Select")
            {

                if (Cmbmonth.Text == "Jan")
                {
                    MonthNo = "01";
                }
                if (Cmbmonth.Text == "Feb")
                {
                    MonthNo = "02";
                }
                if (Cmbmonth.Text == "Mar")
                {
                    MonthNo = "03";
                }
                if (Cmbmonth.Text == "Apr")
                {
                    MonthNo = "04";
                }
                if (Cmbmonth.Text == "May")
                {
                    MonthNo = "05";
                }
                if (Cmbmonth.Text == "Jun")
                {
                    MonthNo = "06";
                }
                if (Cmbmonth.Text == "Jul")
                {
                    MonthNo = "07";
                }
                if (Cmbmonth.Text == "Aug")
                {
                    MonthNo = "08";
                }
                if (Cmbmonth.Text == "Sep")
                {
                    MonthNo = "09";
                }
                if (Cmbmonth.Text == "Oct")
                {
                    MonthNo = "10";
                }
                if (Cmbmonth.Text == "Nov")
                {
                    MonthNo = "11";
                }
                if (Cmbmonth.Text == "Dec")
                {
                    MonthNo = "12";
                }

                string PoDate = TxtSchDt.Text.Substring(0, 2);
                int PoDateCon = Convert.ToInt32(PoDate);
                int PoDateInt = Convert.ToInt32(PoDateCon + 1);

               // string date = PoDateCon + "/" + MonthNo + "/" + TxtYr.Text;
                string date = "01" + "/" + MonthNo + "/" + TxtYr.Text;

                DateTime D1 = Convert.ToDateTime(TxtSchDt.Text);
                DateTime D2 = Convert.ToDateTime(date);

                if (D1 > D2)
                {
                    MessageBox.Show("Month Should not lessthan Sch Month");
                    Cmbmonth.SelectedIndex = 0;
                    Cmbmonth.Focus();
                    return;
                }
            }
        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int CurrentRow = FlexGrdMonthSch.Row;

            if (Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]) != string.Empty)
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
                        if ((DtData1.Rows[inti]["MonthSchNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text) &
                            (DtData1.Rows[inti]["WoNo"].ToString() == Convert.ToString(FlexGrdMonthSch[CurrentRow, 1])) &
                            (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(FlexGrdMonthSch[CurrentRow, 5])) 
                            & (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(FlexGrdMonthSch[CurrentRow, 13])))
                        {
                            GrdSchDt.Rows.Add();
                            GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["SchQty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void FlexGrdMonthSch_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                int Currentrow = FlexGrdMonthSch.Row;
                if (Currentrow != -2)
                {
                        if (FlexGrdMonthSch.ColSel == 10)
                        {
                            if (Cmbmonth.Text == "Select")
                            {
                                FlexGrdMonthSch.Col = 10;
                                MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                                FlexGrdMonthSch.Col = 9;
                                Cmbmonth.Focus();
                            }
                            //else
                            //{
                            //    Monthcheck();
                            //}
                            if ((FlexGrdMonthSch.ColSel == 10) && (Cmbmonth.Text != "Select"))
                            {
                                if (Convert.ToDouble(FlexGrdMonthSch[Currentrow, 9]) > 0.00)
                                {
                                    TxtPartNo.Text = Convert.ToString(FlexGrdMonthSch[Currentrow, 5]);
                                    txtPartname.Text = Convert.ToString(FlexGrdMonthSch[Currentrow, 7]);
                                    txtschqty.Text = Convert.ToString(FlexGrdMonthSch[Currentrow, 9]);
                                    TxtOperation.Text = Convert.ToString(FlexGrdMonthSch[Currentrow, 13]);
                                    FlexGrdMonthSch.Visible = false;
                              
                                    GrdSchDt.Visible = true;
                                    //groupBox4.Visible = false;
                                    GrpInnSchedule.Visible = true;
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                    InnerTotal();
                                    Visiblefalse();
                                    groupBox1.Visible = false;
                                    groupBox2.Visible = false;
                                    groupBox3.Visible = false;
                                }
                                else
                                {
                                    FlexGrdMonthSch.Col = 9;
                                    MessageBox.Show("Enter Schedule Qty", SW.strCompanyName);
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
        private void ChkQty()
        {
            int CurrentRow = FlexGrdMonthSch.Row;
            if (CurrentRow >= 1)
            {
                if (FlexGrdMonthSch.ColSel == 10)
                {
                    Double _Po, _Qty;
                    _Po = Convert.ToDouble(FlexGrdMonthSch[CurrentRow, 8]);
                    _Qty = Convert.ToDouble(FlexGrdMonthSch[CurrentRow, 9]);
                    if (_Po != 0)
                    {
                        if (_Po < _Qty)
                        {
                            MessageBox.Show("Schedule Qty should not be greater than PO Qty", SW.strCompanyName);
                            FlexGrdMonthSch[CurrentRow, 9] = 0.00;
                        }
                    }
                }
            }
        }

        private void FlexGrdMonthSch_Enter(object sender, EventArgs e)
        {
            int CurrentRow = FlexGrdMonthSch.Row;
            if (CurrentRow >= 1)
            {
                if (Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]) != "" || Convert.ToString(FlexGrdMonthSch[CurrentRow, 1]) != null)
                {
                    if (FlexGrdMonthSch.ColSel == 9)
                    {
                        ChkQty();
                    }
                }
            }
            if (FlexGrdMonthSch.ColSel == 1)
            {
                label5.Visible = true;
            }
            LblInsRow.Visible = true;
            if (FlexGrdMonthSch.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;

            }
            if (StrAction == "Save")
            {
                for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]) > 0)
                    {
                        int Count = 0;
                        DataTable dt = new DataTable();
                        dt = BL.CustomerSchMonth("Selectcount", CmbSchType.Text , TxtCustCode.Text,"", "", "", "", "", Convert.ToString(FlexGrdMonthSch[i + 1, 5]),"", Convert.ToString(FlexGrdMonthSch[i + 1, 1]), Cmbmonth.Text, TxtYr.Text);
                        Count = Convert.ToInt16(dt.Rows[0]["Count"].ToString());
                        if (Count > 0)
                        {
                            MessageBox.Show("This Part already schedule for this month", SW.strCompanyName);
                            FlexGrdMonthSch[i + 1, 9] = "0.00";
                        }
                    }
                }
            }
        }

        private void FlexGrdMonthSch_Leave(object sender, EventArgs e)
        {
            ChkQty();
        }

        private void FlexGrdMonthSch_LeaveCell(object sender, EventArgs e)
        {
            Stringcheck();
            if (FlexGrdMonthSch.ColSel == 9)
            {
                for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString((FlexGrdMonthSch[i + 1, 9]))))
                    {
                        Double schqty = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);

                        Double ordqty = Convert.ToDouble(FlexGrdMonthSch[i + 1, 8]);

                        if (ordqty != 0)
                        {
                            if (schqty > ordqty)
                            {
                                MessageBox.Show("Schedule Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                FlexGrdMonthSch[i + 1, 9] = "";
                                return;
                            }
                        }
                        SubTotal();
                    }
                }
            }
            if (StrAction == "Save")
            {
                for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]) > 0)
                    {
                        int Count = 0;
                        DataTable dt = new DataTable();
                        dt = BL.CustomerSchMonth("Selectcount", "", TxtCustCode.Text, "", "", "", "", "", Convert.ToString(FlexGrdMonthSch[i + 1, 5]), "", Convert.ToString(FlexGrdMonthSch[i + 1, 1]), Cmbmonth.Text, TxtYr.Text);
                        Count = Convert.ToInt16(dt.Rows[0]["Count"].ToString());
                        if (Count > 0)
                        {
                            MessageBox.Show("This Part already schedule for this month", SW.strCompanyName);
                            FlexGrdMonthSch[i + 1, 9] = "0.00";
                        }
                    }
                }
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void FlexGrdMonthSch_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlexGrdMonthSch.ColSel == 1)
            {
                if (Cmbmonth.Text != "" && TxtYr.Text != "")
                {

                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
        }

        private void FlexGrdMonthSch_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdMonthSch.Row;
            try
            {
                if (FlexGrdMonthSch.ColSel == 1)
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (Cmbmonth.Text != "" && TxtYr.Text != "")
                            {
                                Callsearch("WoNo");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                                FrmV.ShowDialog(this);
                            }
                            else
                            {
                                MessageBox.Show("Month and Year should not be empty");
                            }
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            //  e.Handled = true;
                        }
                    }
                    //  e.Handled = true;
                }

                if (e.KeyCode == Keys.F2)
                {
                    if (FlexGrdMonthSch.Rows.Count > 1)
                    {
                        SW.C1RowDelete(FlexGrdMonthSch);
                        SW.SWRowHeaderNocomp(FlexGrdMonthSch);
                    }
                }
                if (FlexGrdMonthSch.ColSel == 4)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlexGrdMonthSch.RowSel;
                        int Col = FlexGrdMonthSch.ColSel;
                    }
                }

                if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlexGrdMonthSch);
                    ClickData();
                    SW.SWRowHeaderNocomp(FlexGrdMonthSch);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlexGrdMonthSch, FlexGrdMonthSch.Cols.Count, 13);
                    ClickData();
                    SW.SWRowHeaderNocomp(FlexGrdMonthSch);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClickData()
        {
            for (int i = 1; i < FlexGrdMonthSch.Rows.Count; i++)
            {
                FlexGrdMonthSch[i, 10] = "Click";
            }
        }

        private void FlexGrdMonthSch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (FlexGrdMonthSch.ColSel == 1)
                {
                    if (Cmbmonth.Text != "" && TxtYr.Text != "")
                    {

                        Callsearch("WoNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
                    }
                }

            }

        }
        

        private void TxtYr_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtYr.Text), e);
            //e.Handled = true;
        }

        private void TxtSchRecFrom_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("ScheduleReceive");
            //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            //FrmV.ShowDialog(this);
        }

        private void TxtSchRecFrom_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("ScheduleReceive");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            //        FrmV.ShowDialog(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}     
        }

        private void TxtSchRecFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("ScheduleReceive");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchRecFrom_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp2.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtSchRecFrom_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp2.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtSchBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ScheduleBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchBy_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScheduleBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ScheduleBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchBy_Leave(object sender, EventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSchDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSchRefDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Cmbmonth_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }

        private void Cmbmonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Customer Schedule");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    TxtCustCode.Clear();
                    TxtCustName.Clear();
                    TxtSchRefNo.Clear();
                    TxtSchRefDate.Clear();
                    TxtSchRecFrom.Clear();
                    TxtSchBy.Clear();
                    txtRemarks.Clear();
                    FlexGrdMonthSch.Rows.Count = 1;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FlexGrdMonthSch.Rows.Count = 2;
                    GrdSchDt.Rows.Clear();
                    TxtCustCode.Focus();
                    FillGrid("FillGrid");
                    TxtLocationCode.Clear();
                    TxtLocationName.Clear();                  
                    int CurrentRow = FlexGrdMonthSch.Row;
                    FlexGrdMonthSch[CurrentRow, 10] = "Click";
                    TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    CmbStatus.Visible = false;
                    CmbStatus.Text = "Pending";
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }     
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable PageDt = new DataTable();
            PageDt = BL.CustomerSchMonth("FillGrid", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void TbCtrlCustSchedule_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlCustSchedule.SelectedTab.Text == "Edit")
            {
                if (Convert.ToDouble(FlexEditFeasible.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid("FillGrid1");
                    //TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("FillGrid1");
                    sShow();
                     int CurrentRow = FlexGrdMonthSch.Row;
                    //FlexGrdMonthSch[CurrentRow, 9] = "Click";
                    CmbStatus.Visible = false;
                    TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    CmbStatus.Text = "Pending";
                    TxtCustCode.Clear();
                    TxtCustName.Clear();
                    TxtSchRefNo.Clear();
                    TxtSchRefDate.Clear();
                    TxtSchRecFrom.Clear();
                    TxtSchBy.Clear();
                    txtRemarks.Clear();
                    FlexGrdMonthSch.Rows.Count = 1;
                    FlexGrdMonthSch.Rows.Count = 2;
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                }
                else
                {
                    TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid("FillGrid1");
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    int CurrentRow = FlexGrdMonthSch.Row;
                    FlexGrdMonthSch[CurrentRow, 10] = "Click";
                    CmbStatus.Visible = false;
                    TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    TxtCustCode.Clear();
                    TxtCustName.Clear();
                    TxtSchRefNo.Clear();
                    TxtSchRefDate.Clear();
                    TxtSchRecFrom.Clear();
                    TxtSchBy.Clear();
                    FlexGrdMonthSch.Rows.Count = 1;
                    FlexGrdMonthSch.Rows.Count = 2;
                    txtRemarks.Clear();
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                    }

                    int CurrentRow = FlexEditFeasible.Row;
                    if (CurrentRow >= 1)
                    {
                        FlexEditFeasible[CurrentRow, 9] = "Click";
                    }

                }
            }
        }

        private void TxtSSchNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SSupSch");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            FrmV.ShowDialog(this);
        }

        private void TxtSSchNo_Enter(object sender, EventArgs e)
        {
            if (TxtSSchNo.Text == "Press F1 For Choose")
            {
                TxtSSchNo.Text = "";
                TxtSSchNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSSchNo_Leave(object sender, EventArgs e)
        {
            if (TxtSSchNo.Text.Length == 0)
            {
                TxtSSchNo.Text = "Press F1 For Choose";
                TxtSSchNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SSupSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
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

        private void TxtSSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSCustName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CustomerName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustName_Enter(object sender, EventArgs e)
        {
            if (TxtSCustName.Text == "Press F1 For Choose")
            {
                TxtSCustName.Text = "";
                TxtSCustName.ForeColor = Color.Gray;
            }
        }

        private void TxtSCustName_Leave(object sender, EventArgs e)
        {
            if (TxtSCustName.Text.Length == 0)
            {
                TxtSCustName.Text = "Press F1 For Choose";
                TxtSCustName.ForeColor = Color.Gray;
            }
        }

        private void TxtSCustName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustomerName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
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

        private void TxtSCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CustomerName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSPartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PartName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
            FrmV.ShowDialog(this);
        }

        private void TxtSPartName_Enter(object sender, EventArgs e)
        {
            if (TxtSPartCode.Text == "Press F1 For Choose")
            {
                TxtSPartCode.Text = "";
                TxtSPartCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSPartName_Leave(object sender, EventArgs e)
        {
            if (TxtSPartCode.Text.Length == 0)
            {
                TxtSPartCode.Text = "Press F1 For Choose";
                TxtSPartCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSPartName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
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

        private void TxtSPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PartName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            filter();
        }
        private void filter()
        {
            TxtSSchNo.ForeColor = Color.Gray;
            TxtSSchNo.Text = "Press F1 For Choose";
            this.TxtSSchNo.Leave += new System.EventHandler(this.TxtSSchNo_Leave);
            this.TxtSSchNo.Enter += new System.EventHandler(this.TxtSSchNo_Enter);
            TxtSPartCode.ForeColor = Color.Gray;
            TxtSPartCode.Text = "Press F1 For Choose";
            this.TxtSPartCode.Leave += new System.EventHandler(this.TxtSPartName_Leave);
            this.TxtSPartCode.Enter += new System.EventHandler(this.TxtSPartName_Enter);
            TxtSCustName.ForeColor = Color.Gray;
            TxtSCustName.Text = "Press F1 For Choose";
            this.TxtSCustName.Leave += new System.EventHandler(this.TxtSCustName_Leave);
            this.TxtSCustName.Enter += new System.EventHandler(this.TxtSCustName_Enter);

        }
        public void DisplayHeaderTable(string MonthSchNo)
        {
            try
            {
                DataTable DT = BL.CustomerSchMonth("SelectHd", MonthSchNo, "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");
                if (DT.Rows.Count > 0)
                {
                    //string sp = MonthSchNo;
                    //string[] sps;
                    //sps = sp.Split("/".ToCharArray());
                    //TxtSchNo.Text = sps[0].Substring(Convert.ToInt32(TxtSchNo.Text.Length));
                    TxtSchAcc.Text = DT.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DT.Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDt.Text = "";
                    }
                    else
                    {
                        TxtSchDt.Text = Convert.ToDateTime(DT.Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtCustCode.Text = DT.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DT.Rows[0]["CustomerName"].ToString();
                    if (Convert.ToString(DT.Rows[0]["CustSchRefDate"]) == "")
                    {
                        TxtSchRefDate.Text = "";
                    }
                    else
                    {
                        TxtSchRefDate.Text = Convert.ToDateTime(DT.Rows[0]["CustSchRefDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtSchRefNo.Text = DT.Rows[0]["CustSchRefNo"].ToString();
                    Cmbmonth.Text = SW.ComboboxEdit(DT.Rows[0]["ScheduleMonth"].ToString());
                    TxtYr.Text = DT.Rows[0]["ScheduleYear"].ToString();
                    txtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    CmbSchType.Text = DT.Rows[0]["ScheduleType"].ToString();
                    TxtSchRecFrom.Text = DT.Rows[0]["SchRevisedFrom"].ToString();
                    TxtSchBy.Text = DT.Rows[0]["SchRevisedBy"].ToString();
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);                    
                    TxtApprovedBy.Text = DT.Rows[0]["ApprovedBy"].ToString();
                    TxtPreparedBy.Text = DT.Rows[0]["PreparedBy"].ToString();
                    if (Convert.ToString(DT.Rows[0]["EffectiveFrom"]) == "")
                    {
                        TxteffFrom.Text = "";
                    }
                    else
                    {
                        TxteffFrom.Text = Convert.ToDateTime(DT.Rows[0]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(DT.Rows[0]["EffectiveTo"]) == "")
                    {
                        TxteffTo.Text = "";
                    }
                    else
                    {
                        TxteffTo.Text = Convert.ToDateTime(DT.Rows[0]["EffectiveTo"]).ToString("dd/MM/yyyy");
                    }
                    SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(string MonthSchNo)
        {

            DataTable DT = BL.CustomerSchMonth("SelectDt", MonthSchNo, "", "", "", "", "", "", "", "", "", "", "");
            FlexGrdMonthSch.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlexGrdMonthSch.Rows.Add();
                    FlexGrdMonthSch[i + 1, 1] = DT.Rows[i]["WoNo"].ToString();
                    FlexGrdMonthSch[i + 1, 2] = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy");
                    FlexGrdMonthSch[i + 1, 3] = DT.Rows[i]["CustOrderNo"].ToString();
                    if (DT.Rows[i]["CustOrderNo"] == "")
                    {
                        FlexGrdMonthSch[i + 1, 4] = "";
                    }
                    else
                    {
                        FlexGrdMonthSch[i + 1, 4] = (Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DT.Rows[0]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy"));
                    }
                    FlexGrdMonthSch[i + 1, 5] = DT.Rows[i]["PartCode"].ToString();
                    FlexGrdMonthSch[i + 1, 6] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DT.Rows[i]["PartCode"].ToString());
                    FlexGrdMonthSch[i + 1, 7] = DT.Rows[i]["PartName"].ToString();
                    FlexGrdMonthSch[i + 1, 8] = DT.Rows[i]["RevisedQty"].ToString();
                    FlexGrdMonthSch[i + 1, 9] = DT.Rows[i]["ScheduleQty"].ToString();
                    FlexGrdMonthSch[i + 1, 11] = DT.Rows[i]["UOM"].ToString();
                    FlexGrdMonthSch[i + 1, 12] = DT.Rows[i]["Remarks"].ToString();
                    FlexGrdMonthSch[i + 1, 13] = DT.Rows[i]["PoLineNo"].ToString();
                    FlexGrdMonthSch[i + 1, 10] = "Click";
                }
            }
            SW.SWRowHeaderNoComp(FlexGrdMonthSch);

        }
        public void DisplayInner(string FlagType, String MonthSchNo)
        {
            //DataTable Dt = new DataTable();
            //DataRow DRow = null;
            DtData1 = BL.CustomerSchMonth("SelectInner", MonthSchNo, "", "", "", "", "", "", "", "", "", "", "");
            //if (Dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Dt.Rows.Count; i++)
            //    {
            //        DRow = DtData1.NewRow();
            //        txtschqty.Text = Dt.Rows[i]["SchQty"].ToString();
            //        Txttotal.Text = Dt.Rows[i]["SchQty"].ToString();
            //        GrdSchDt.Rows[i].Cells[0].Value = Dt.Rows[i]["ScheduleDate"].ToString();
            //        GrdSchDt.Rows[i].Cells[1].Value = Dt.Rows[i]["SchQty"].ToString();
            //    }
            //}
        }

        private void FlexEditFeasible_Click(object sender, EventArgs e)
        {
           
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
            FillGrid("Process");
            sShow();
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexEditFeasible.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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
            if (Convert.ToDouble(FlexEditFeasible.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid1");
                    }
                }
                else
                {
                    MessageBox.Show("PageNumber Should Not be Empty");
                }
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexEditFeasible.Rows.Count) > 1)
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

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            TxtSSchNo.Clear();
            TxtSCustName.Clear();
            TxtSPartCode.Focus();
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void groupBox4_Enter(object sender, EventArgs e)
        {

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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                    FrmV.Show(this);
                }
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    label41.Visible = true;
                }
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
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
                        FrmV.Show(this);
                    }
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SchMonth");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtLocationCode.ReadOnly = true;
                    label41.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchRefDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtSchRefDate);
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

        private void TxtSchRefDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSchRefDate.Text != "")
                {
                    if (TxtSchRefDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSchRefDate.Text);
                        TxtSchRefDate.Clear();
                        TxtSchRefDate.Focus();
                    }
                    else if (TxtSchRefDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Customer Schedule Reference Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtSchRefDate.Text), "Schedule Date") == false)
                        {
                            TxtSchRefDate.Text = "";
                            TxtSchRefDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchRefDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label7, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
        //public void call()
        //{
        //    StrAction = "Update";
        //    BtnSubmit.Text = "&Update";
        //}

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void DtpEffFrom_ValueChanged(object sender, EventArgs e)
        {
            TxteffFrom.Text = Convert.ToDateTime(DtpEffFrom.Text).ToString("dd/MM/yyyy");
        }

        private void DtpEffTo_ValueChanged(object sender, EventArgs e)
        {
            TxteffTo.Text = Convert.ToDateTime(DtpEffTo.Text).ToString("dd/MM/yyyy");
        }

        private void TxteffFrom_Enter(object sender, EventArgs e)
        {
        }

        private void TxteffFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxteffFrom);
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

        private void TxteffFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxteffFrom.Text != "")
                {
                    if (TxteffFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxteffFrom.Text);
                        TxteffFrom.Clear();
                        TxteffFrom.Focus();
                    }
                    else if (TxteffFrom.Text != "")
                    {
                        if (TxteffTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Effective From", Convert.ToDateTime(TxteffTo.Text), Convert.ToDateTime(TxteffFrom.Text), "Effective To") == false)
                            {
                                TxteffFrom.Text = "";
                                TxteffFrom.Focus();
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

        private void TxteffTo_Enter(object sender, EventArgs e)
        {
          
        }

        private void TxteffTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxteffTo);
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

        private void TxteffTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxteffTo.Text != "")
                {
                    if (TxteffTo.Text.Length < 10)
                    {
                        SW.IsDate(TxteffTo.Text);
                        TxteffTo.Clear();
                        TxteffTo.Focus();
                    }
                    else if (TxteffTo.Text != "")
                    {
                        if (SW.EntryDtChk("Effective To", Convert.ToDateTime(TxteffFrom.Text), Convert.ToDateTime(TxteffTo.Text), "Effective From") == false)
                        {
                            TxteffTo.Text = "";
                            TxteffTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DtpEffFrom_Validated(object sender, EventArgs e)
        {
            if (TxteffFrom.Text != "")
            {
                if (TxteffTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("Effective From", Convert.ToDateTime(TxteffTo.Text), Convert.ToDateTime(TxteffFrom.Text), "Effective To") == false)
                    {
                        TxteffFrom.Text = "";
                        TxteffFrom.Focus();
                    }
                }
            }
        }

        private void DtpEffTo_Validated(object sender, EventArgs e)
        {
            if (TxteffTo.Text != "")
            {
                if (TxteffFrom.Text != "")
                {
                    if (SW.EntryDtChk("Effective To", Convert.ToDateTime(TxteffFrom.Text), Convert.ToDateTime(TxteffTo.Text), "Effective From") == false)
                    {
                        TxteffTo.Text = "";
                        TxteffTo.Focus();
                    }
                }
            }
        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                string AccYear = MdlAuto.StrAccYear;
                string[] sps;
                sps = AccYear.Split("-".ToCharArray());
                string StartYear = sps[0];
                string EndYear = sps[1];
                if (TxtYr.Text != "" && Cmbmonth.Text != "")
                {
                    if (TxtYr.Text == StartYear)
                    {
                        if (Cmbmonth.Text != "Apr" && Cmbmonth.Text != "May" && Cmbmonth.Text != "Jun" && Cmbmonth.Text != "Jul" && Cmbmonth.Text != "Aug" && Cmbmonth.Text != "Sep" && Cmbmonth.Text != "Oct" && Cmbmonth.Text != "Nov" && Cmbmonth.Text != "Dec")
                        {
                            MessageBox.Show("Choose Valid Month");
                            Cmbmonth.SelectedIndex = -1;
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYr.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            TxteffFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            TxteffTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                    if (TxtYr.Text == EndYear)
                    {
                        if (Cmbmonth.Text != "Jan" && Cmbmonth.Text != "Feb" && Cmbmonth.Text != "Mar")
                        {
                            MessageBox.Show("Choose Valid Month");
                            Cmbmonth.Text = "";
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYr.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            TxteffFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            TxteffTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                }
            }
        }

        private string  checkdate()
        {
           
            string sMonth = Cmbmonth.Text;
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

        private void TxtYr_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (Cmbmonth.Text != "")
                {
                    string AccYear = MdlAuto.StrAccYear;
                    string[] sps;
                    sps = AccYear.Split("-".ToCharArray());
                    string StartYear = sps[0];
                    string EndYear = sps[1];
                    if (TxtYr.Text != sps[0] && TxtYr.Text != sps[1])
                    {
                        MessageBox.Show("Type Valid Year");
                        TxtYr.Text = "";
                    }
                    else
                    {
                        DateTime Dt = DateTime.Now;
                        int Year = Convert.ToInt16(TxtYr.Text.ToString());
                        DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                        TxteffFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                        DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                        TxteffTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void FlexEditFeasible_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditFeasible.MouseRow > 0)
                {
                    int CurrentRow = FlexEditFeasible.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexEditFeasible[CurrentRow, 1]) != "" || Convert.ToString(FlexEditFeasible[CurrentRow, 1]) != null)
                        {
                            if (FlexEditFeasible.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                              //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FlexEditFeasible[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtSchNo.Text = Convert.ToString(FlexEditFeasible[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayInner("SelectInner", sp);
                                TbCtrlCustSchedule.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlCustSchedule.Focus();
                                FlexEditFeasible.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FlexEditFeasible.ColSel == 6)
                            {
                                if ((SW.ChkReverseData("This Customer Work Order Schedule ", "Tbl_SchMonthHd", "MonthSchNo", Convert.ToString(FlexEditFeasible[CurrentRow, 1]), "Status", "Approved", "Customer Work Order Schedule  Approval")) == false)
                                {
                                    return;
                                }
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }

                                StrAction = "Delete";
                                FlexEditFeasible.Col = 1;
                                string SchNo = Convert.ToString(FlexEditFeasible[CurrentRow, 1]);
                                string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                if (SchNo == TblSchNo)
                                {
                                    if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FlexEditFeasible[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                    {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.CustomerSchMonth("Delete", Convert.ToString(FlexEditFeasible[CurrentRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "", "", "", "", "");

                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSSchNo.Clear();
                                                FillGrid("FillGrid1");
                                                DtData.Rows.Clear();
                                                DtData1.Rows.Clear();
                                                FlexEditFeasible.Rows.Count = 1;
                                                GrdSchDt.Rows.Clear();
                                                SW.SWCntrlsClear(this);
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                FlexGrdMonthSch.Rows.Count = 2;
                                                int Row = FlexGrdMonthSch.Row;
                                                FlexGrdMonthSch[Row, 10] = "Click";
                                                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                                                filter();
                                                if (FlexEditFeasible.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                        //  }
                                        //}

                                    }
                                }
                            }
                            //else
                            //{
                            //    // MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //    //TxtSSchNo.Clear();
                            //    FillGrid("FillGrid1");
                            //    DtData.Rows.Clear();
                            //    DtData1.Rows.Clear();
                            //    GrdSchDt.Rows.Clear();
                            //    SW.SWCntrlsClear(this);
                            //    StrAction = "Save";
                            //    SW.SWFormButtonStatus(this, "Save");
                            //    FlexGrdMonthSch.Rows.Count = 2;
                            //    int Row = FlexGrdMonthSch.Row;
                            //    FlexGrdMonthSch[Row, 10] = "Click";
                            //    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                            //    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                            //    filter();
                            //    if (FlexEditFeasible.Rows.Count > 1)
                            //    {
                            //        TxtPageNo.Text = "1";
                            //        TxtPageNo.ReadOnly = false;
                            //    }
                            //    else
                            //    {
                            //        TxtPageNo.Text = "1";
                            //        TxtPageNo.ReadOnly = true;
                            //    }
                               
                            //}
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexEditFeasible_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexEditFeasible);
            FlexEditFeasible.Select(1, 1);
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
           
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }


        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP3_Validated_1(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void MonthlySchedule_Leave(object sender, EventArgs e)
        {

        }

        private void BtnAutoGen_Click(object sender, EventArgs e)
        {
            try
            {

                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code Is Empty");
                    return;
                }
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("Customer Code Is Empty");
                    return;
                }
                if (Cmbmonth.Text == "")
                {
                    MessageBox.Show("Month Is Empty");
                    return;
                }
                if (TxtYr.Text == "")
                {
                    MessageBox.Show("Year Is Empty");
                    return;
                }
                if (CmbSchType.Text == "")
                {
                    MessageBox.Show("Schedule Type Is Empty");
                    return;
                }
                

                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFilePath.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                    ImportExcelDatas(TxtFilePath.Text);
                

                DataTable DS = new DataTable();
                FlexGrdMonthSch.Rows.Count = 1;
                DS = BL.CustomerSchMonth("AutoShNo", CmbSchType.Text , TxtCustCode.Text, "", "", "", "", "", "", MdlAuto.StrAccYear, "", Cmbmonth.Text, TxtYr.Text);
                 //DS = BL.SelectWorkOrder("", "", TxtCustCode.Text, "", "AutoShNo", "", "", "", "", "", "");
                int row = DS.Rows.Count;
                if (row > 0)
                {


                   // for (int i = 0; i < row; i++)
                    //{
                        CodeGen();
                        FillAuto(TxtCustCode.Text, DS.Rows[0]["PONO"].ToString(), "", "");                        
                        StrAction = "Save";
                       // CmbStatus.Text = "Approved";
                        CmbStatus.Text = "Pending";
                       // AutoInsertTable("Insert");


                   // }
                    MessageBox.Show("Excel Sheet Uploaded Successfully");
                    TxtFilePath.Text = "";
                }
               }
            }



            catch (Exception ex)
            {
                if (ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                    MessageBox.Show(ex.Message);
                }
            }
        }
        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_SheduleUpload";

            myexceldataquery = "select CUSTCODE, PONO, CUSTPARTNO, SHQTY from [Sheet1$]";

            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);
                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillAuto(String Custcode, string wono, string PartNo, String PlanNo)
        {
            int RowCount = FlexGrdMonthSch.RowSel;
            RowCount = FlexGrdMonthSch.Rows.Count;

            DataTable DS2 = new DataTable();
              DS2 = BL.CustomerSchMonth("Autowono", "", TxtCustCode.Text, "", "", "", "", "", "", "", "", "", "");
            // DS2 = BL.SelectWorkOrder(wono, "", TxtCustCode.Text, "", "Autowono", "", "", "", "", "", "");
            // DS2 = BL.Invoiceselect1GST(wono, "Autoplanno", PartNo, wono, Custcode, "", "", PlanNo, "", "", "", "", "");
              DtData1.Clear();
            if (DS2.Rows.Count > 0)
            {
                for (int i = 0; i < DS2.Rows.Count; i++)
                {
                    FlexGrdMonthSch.Rows.Add();
                    DRow1 = DtData1.NewRow();        
                    FlexGrdMonthSch[i + 1, 1] = DS2.Rows[i]["WoNo"].ToString();// FrmViewNew.listvar;
                    FlexGrdMonthSch[i + 1, 2] = Convert.ToDateTime(DS2.Rows[i]["WoDate"].ToString()).ToString("dd/MM/yyyy");
                    FlexGrdMonthSch[i + 1, 3] = DS2.Rows[i]["CustOrderNo"].ToString();//FrmViewNew.ListSubVar;
                    FlexGrdMonthSch[i + 1, 4] = Convert.ToDateTime(DS2.Rows[i]["CustPoDate"].ToString()).ToString("dd/MM/yyyy");
                    FlexGrdMonthSch[i + 1, 5] = DS2.Rows[i]["PartNo"].ToString();//FrmViewNew.ListSubVar1;
                    FlexGrdMonthSch[i + 1, 6] = DS2.Rows[i]["CustomerPartNo"].ToString(); //FrmViewNew.ListSubVar4;
                    FlexGrdMonthSch[i + 1, 7] = DS2.Rows[i]["ItemName"].ToString(); //FrmViewNew.ListSubVar2;
                    FlexGrdMonthSch[i + 1, 8] = DS2.Rows[i]["Qty"].ToString(); //FrmViewNew.ListSubVar3;
                    FlexGrdMonthSch[i + 1, 9] = DS2.Rows[i]["SchQty"].ToString(); //FrmViewNew.ListSubVar3;
                    FlexGrdMonthSch[i + 1, 11] = SW.SWGet_Name("UOM", "tbl_itemhd", "itemcode", DS2.Rows[i]["PartNo"].ToString());
                    FlexGrdMonthSch[i + 1, 13] = DS2.Rows[i]["PoLineNo"].ToString(); //FrmViewNew.ListSubVar3;
                    //------------------insert innertable -----------------
                    DRow1["MonthSchNo"] = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
                    DRow1["WoNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 1]);
                    DRow1["PartCode"] = Convert.ToString(FlexGrdMonthSch[i + 1, 5]);
                    if (TxteffTo.Text != "")
                    {
                        DRow1["ScheduleDate"] = (Convert.ToDateTime(TxteffTo.Text).ToString("dd/MM/yyyy"));
                    }
                    else
                    {
                        DRow1["ScheduleDate"] = "";
                    }
                    DRow1["SchQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                    DRow1["SINO"] = Convert.ToInt16(1);
                    DRow1["PoLineNo"] = DS2.Rows[i]["PoLineNo"].ToString();
                    DRow1["RowNo"] = Convert.ToInt16(i + 1);
                    DtData1.Rows.Add(DRow1);                 
                }
                DtAllocate1 = DtData1;

            }
            SW.SWRowHeaderNocomp(FlexGrdMonthSch);

        }
        private void AutoInsertTable(string FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MonthSchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustOrderNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RevisedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
            DtData1.Clear();
            for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow1 = DtData1.NewRow();
                DRow["MonthSchNo"] = Convert.ToString(com);
                DRow["WoNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 1]);
                DRow["CustOrderNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 3]);
                DRow["PartCode"] = Convert.ToString(FlexGrdMonthSch[i + 1, 5]);
                DRow["RevisedQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 8]);
                DRow["ScheduleQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                DRow["UOM"] = Convert.ToString(FlexGrdMonthSch[i + 1, 11]);
                DRow["Remarks"] = Convert.ToString(FlexGrdMonthSch[i + 1, 12]);
                DRow["PartName"] = Convert.ToString(FlexGrdMonthSch[i + 1, 7]);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDatetime"] = SW.SWDateNow();
                DRow["PoLineNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 13]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
              //------------------insert innertable -----------------
                DRow1["MonthSchNo"] = Convert.ToString(com);
                DRow1["WoNo"] = Convert.ToString(FlexGrdMonthSch[i + 1, 1]);
                DRow1["PartCode"] = Convert.ToString(FlexGrdMonthSch[i + 1, 5]);
                if (TxteffTo.Text != "")
                {
                    DRow1["ScheduleDate"] = (Convert.ToDateTime(TxteffTo.Text ).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow1["ScheduleDate"] = "";
                }
                DRow1["SchQty"] = Convert.ToDouble(FlexGrdMonthSch[i + 1, 9]);
                DRow1["SINO"] = Convert.ToInt16(1);
                DRow1["RowNo"] = Convert.ToInt16(i + 1);
                DtData1.Rows.Add(DRow1);

                
            }
          
           
            DtAllocate = DtData;
            DtAllocate1 = DtData1;
            if (FlexGrdMonthSch.Rows.Count - 1 > 0 && DtData.Rows.Count >0)
            {
                DtInsert = BL.MonthlySchedule(com.ToString(), TxtSchAcc.Text, TxtSchDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtSchRefNo.Text, TxtSchRefDate.Text,
                SW.Combobox(Cmbmonth.Text), TxtYr.Text, CmbSchType.Text, TxtSchRecFrom.Text, TxtSchBy.Text, txtRemarks.Text,
                TxtSchNo.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1, CmbStatus.Text,
                TxtLocationCode.Text, TxtApprovedBy.Text, TxtPreparedBy.Text, TxteffFrom.Text, TxteffTo.Text, SchQty.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    FlexGrdMonthSch.Rows.Count = 1;
                    FlexGrdMonthSch.Rows.Count = 2;
                    StrAction = "Save";
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            else
            {
                MessageBox.Show("Excel  Data Mismatch " );
            }
        }

        private void TxtFilePath_TextChanged(object sender, EventArgs e)
        {

        }

        private void label57_Click(object sender, EventArgs e)
        {

        }

        private void TxtPreparedBy_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrpInnSchedule_Enter(object sender, EventArgs e)
        {

        }

        private void TxtFindPartNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = FlexGrdMonthSch.Styles["Highlight"];
                if (cs == null)
                {
                    cs = FlexGrdMonthSch.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = FlexGrdMonthSch.Rows.Fixed; row < FlexGrdMonthSch.Rows.Count; row++)
                {
                    for (int col = FlexGrdMonthSch.Cols.Fixed; col < FlexGrdMonthSch.Cols.Count; col++)
                    {
                        FlexGrdMonthSch.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = FlexGrdMonthSch.Rows.Fixed; row < FlexGrdMonthSch.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(FlexGrdMonthSch[row, 5]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(FlexGrdMonthSch[row, 6]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(FlexGrdMonthSch[row, 3]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = FlexGrdMonthSch.Cols.Fixed; col < FlexGrdMonthSch.Cols.Count; col++)
                        {
                            FlexGrdMonthSch.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    FlexGrdMonthSch.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void TxtFindPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = FlexGrdMonthSch.Styles["Highlight"];
                if (cs == null)
                {
                    cs = FlexGrdMonthSch.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = FlexGrdMonthSch.Rows.Fixed; row < FlexGrdMonthSch.Rows.Count; row++)
                {
                    for (int col = FlexGrdMonthSch.Cols.Fixed; col < FlexGrdMonthSch.Cols.Count; col++)
                    {
                        FlexGrdMonthSch.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = FlexGrdMonthSch.Rows.Fixed; row < FlexGrdMonthSch.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(FlexGrdMonthSch[row, 5]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(FlexGrdMonthSch[row, 6]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(FlexGrdMonthSch[row, 3]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = FlexGrdMonthSch.Cols.Fixed; col < FlexGrdMonthSch.Cols.Count; col++)
                        {
                            FlexGrdMonthSch.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    FlexGrdMonthSch.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

      
    }
}
