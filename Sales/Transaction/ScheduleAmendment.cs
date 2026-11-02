using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class ScheduleAmendment : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, TmpInc, ErrorResult;
        int _intInc_No;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DT = new DataTable();
        int Month;


        public ScheduleAmendment(string SchAmendmentNo = "")
        {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            ScheduleAmendment_Load("",new EventArgs());
            DtData1.Columns.Add(new DataColumn("SchAmendmentNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("WorkOrderNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("Slno", typeof(int)));
            int CurrentRow = FlexGrdSchAmendment.Row;
            FlexGrdSchAmendment[CurrentRow, 6] = "Click";
            BtnSubmit.Visible = true;
            //groupBox7.Visible = false;
            label12.Visible = false;
            CmbStatus.Text = "Pending";
            CmbStatus.Visible = false;
            label44.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            BtnCancel.Visible = true;

            //groupBox2.Visible = false;
            if (!String.IsNullOrEmpty(SchAmendmentNo))
            {
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                groupBox2.Visible = true;
                //groupBox7.Visible = true;
                label12.Visible = true;
                CmbStatus.Visible = true;
                label44.Visible = true;
                TxtApprovedBy.Visible = true;
                //lblAppHelp.Visible = true;
                string sp = (Convert.ToString(SchAmendmentNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtAmendNo.Text = Convert.ToString(SchAmendmentNo).Substring(sps[0].Length - 5, 5);
                DisplayDtTable(SchAmendmentNo);
                DisplayHeaderTable(SchAmendmentNo);
                DisplayInner("", SchAmendmentNo);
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

        private void ScheduleAmendment_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void ScheduleAmendment_FormClosing(object sender, FormClosingEventArgs e)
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
            SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
            e.Cancel = true;
           // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }
        private void ScheduleAmendment_KeyPress(object sender, KeyPressEventArgs e)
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "CustSch":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTWONOAMD", "CustSch", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                    break;
                case "AmendmentNo":
                    SW.SWComSearch("MarketingCallSearch", "SCHAMDNO", "AmendmentNo", MdlAuto.StrAccYear, TxtSMonthSchNo.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "PartName":
                    SW.SWComSearch("MarketingCallSearch", "SCHAMDPARTNO", "PartName", MdlAuto.StrAccYear, TxtSAmndNo.Text, TxtSMonthSchNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "NewPart":
                    SW.SWComSearch("MarketingCallSearch", "SCHAMDNEWPART", "NewPart", TxtCustCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                    break;
                case "ScheduleNo":
                    SW.SWComSearch("MarketingCallSearch", "SCHAMDSCHNO", "ScheduleNo", MdlAuto.StrAccYear, TxtSAmndNo.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;
                case "ScheduleReceive":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTScheduleReceive", "ScheduleReceive", "", "", "", "", "", "", "", "", "");
                    break;
                case "Schedulefrom":
                    SW.SWComSearch("MarketingCallSearch", "SCHCUSTScheduleBy", "Schedulefrom", "", "", "", "", "", "", "", "", "");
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
                    TxtSchNo.Focus();
                    break;
                case "PartName":
                    TxtSPartNo.Text = FrmViewNew.ListSubVar;
                    TxtSPartNo.ForeColor = Color.Black;
                    break;
                case "NewPart":
                    int RowCount = FlexGrdSchAmendment.Rows.Count;
                    if (SW.SWFlexGridCheckReaptedTwo(FlexGrdSchAmendment,FrmViewNew.listvar,  FrmViewNew.ListSubVar1,1, 5))
                    {
                        //FlexGrdSchAmendment.Rows.Add();
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 1] = FrmViewNew.listvar;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 2] =Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 3] = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 4] =Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 5] = FrmViewNew.ListSubVar1;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 6] = FrmViewNew.ListSubVar2;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 7] = FrmViewNew.ListSubVar3;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 11] = "Click";
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 12] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1); ;
                       // DataTable DT1 = BL.CustomerScheduleAmendmentselect("NewWoNoADD", FrmViewNew.ListSubVar1, TxtSchNo.Text, FrmViewNew.listvar, "", "", "", "", "");

                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 8] = FrmViewNew.ListSubVar4;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 9] = FrmViewNew.ListSubVar4;
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 10] = 0.00;
                         FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 14] = "";
                        FlexGrdSchAmendment[FlexGrdSchAmendment.RowSel, 15] = "1";
                    }
                    else
                    {
                        MessageBox.Show("This Wo No and Part No is Already Exist", SW.strCompanyName);
                    }
                    break;
                case "AmendmentNo":
                    TxtSAmndNo.Text = FrmViewNew.listvar;
                    TxtSAmndNo.ForeColor = Color.Black;
                    break;
                case "ScheduleNo":
                    TxtSMonthSchNo.Text = FrmViewNew.listvar;
                    TxtSMonthSchNo.ForeColor = Color.Black;
                    break;
                case "ScheduleReceive":
                    TxtSchReciverFrom.Text = FrmViewNew.listvar;
                    TxtSchReciverFrom.ForeColor = Color.Black;
                    TxtSchReceivedBy.Focus();
                    break;
                case "Schedulefrom":
                    TxtSchReceivedBy.Text = FrmViewNew.ListSubVar;
                    TxtSchReceivedBy.ForeColor = Color.Black;
                    TxtReason.Focus();
                    break;
                case "CustSch":
                    TxtSchNo.Text = FrmViewNew.listvar;
                    TxtSchDt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtCustCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar);
                    TxtCustName.Text =FrmViewNew.ListSubVar1;

                    TxtSchRefNo.Text = SW.SWGet_Name("CustSchRefNo", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar);
                    string CustSchRefDate = (SW.SWGetTblFld("CustSchRefDate", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar, "CustSchRefNo", TxtSchRefNo.Text, "", ""));
                    if (CustSchRefDate == "")
                    {
                        TxtSchRefDate.Text = "";
                    }
                    else
                    {
                        TxtSchRefDate.Text = Convert.ToDateTime(CustSchRefDate).ToString("dd/MM/yyyy");
                    }
                    CboMonth.Text = SW.SWGet_Name("ScheduleMonth", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar);
                    TxtYr.Text = SW.SWGet_Name("ScheduleYear", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar);
                    string EffFromDate = (SW.SWGetTblFld("EffectiveFrom", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar, "", "", "", ""));
                    string EffToDate = (SW.SWGetTblFld("EffectiveTo", "Tbl_SchMonthHd", "MonthSchNo", FrmViewNew.listvar, "", "", "", ""));
                    if (EffFromDate == "")
                    {
                        TxteffFrom.Text = "";
                    }
                    else
                    {
                        TxteffFrom.Text = Convert.ToDateTime(EffFromDate).ToString("dd/MM/yyyy");
                    }
                    if (EffToDate == "")
                    {
                        TxteffTo.Text = "";
                    }
                    else
                    {
                        TxteffTo.Text = Convert.ToDateTime(EffToDate).ToString("dd/MM/yyyy");
                    }

                    int count = 0;
                    SqlConnection con = new SqlConnection();
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select count(*) as 'Ret' from Tbl_SchAmdHd where MonthSchNo='" + TxtSchNo.Text + "'", con);
                    SDA.Fill(DS, "Tbl_SchAmdHd");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Ret"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(DS.Tables[0].Rows[0]["Ret"].ToString());
                            count += 1;
                        }
                    }

                    TxtRevNo.Text = count.ToString();
                    DataTable DT = BL.CustomerScheduleAmendmentselect("ViwSCPOSchAmd", FrmViewNew.listvar, "", "", "", "", "", "", "");
                    FlexGrdSchAmendment.Rows.Count = 1;

                    if (DT.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            FlexGrdSchAmendment.Rows.Add();
                            FlexGrdSchAmendment[i + 1, 1] = DT.Rows[i]["WoNo"].ToString();
                            FlexGrdSchAmendment[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                            FlexGrdSchAmendment[i + 1, 3] = DT.Rows[i]["CustPoNo"].ToString();
                            FlexGrdSchAmendment[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                            FlexGrdSchAmendment[i + 1, 5] = DT.Rows[i]["PartCode"].ToString();
                            FlexGrdSchAmendment[i + 1, 6] = DT.Rows[i]["CustomerPartNo"].ToString();
                            FlexGrdSchAmendment[i + 1, 7] = DT.Rows[i]["ItemName"].ToString();
                            FlexGrdSchAmendment[i + 1, 8] = DT.Rows[i]["RevisedQty"].ToString();
                            FlexGrdSchAmendment[i + 1, 9] = DT.Rows[i]["ScheduleQty"].ToString();
                            FlexGrdSchAmendment[i + 1, 10] = DT.Rows[i]["ScheduleQty"].ToString();
                            FlexGrdSchAmendment[i + 1, 12] = DT.Rows[i]["UOM"].ToString();
                            FlexGrdSchAmendment[i + 1, 14] = DT.Rows[i]["PoLineNo"].ToString();
                            FlexGrdSchAmendment[i + 1, 11] = "Click";
                            FlexGrdSchAmendment[i + 1, 15] = "0";
                        }
                    }
                    DataTable DT2 = BL.CustomerScheduleAmendmentselect("InnerFill", FrmViewNew.listvar, TxtLocationCode.Text + "/" + TxtAccYear.Text, "", "", "", "", "", "");
                    if (DT2.Rows.Count > 0)
                    {
                        DataRow DRow = null;
                        for (int i = 0; i < DT2.Rows.Count; i++)
                        {
                            DRow = DtData1.NewRow();
                            DRow["SchAmendmentNo"] = DT2.Rows[i]["SchAmendmentNo"].ToString();
                            DRow["PartCode"] = DT2.Rows[i]["PartCode"].ToString();
                            DRow["ScheduleDate"] = Convert.ToDateTime(DT2.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                            DRow["ScheduleQty"] = Convert.ToDouble(DT2.Rows[i]["ScheduleQty"].ToString());
                            DRow["PoLineNo"] = Convert.ToString(DT2.Rows[i]["PoLineNo"].ToString());
                            DRow["RowNo"] = Convert.ToInt16(DT2.Rows[i]["RowNo"].ToString());
                            DRow["Slno"] = Convert.ToInt16(DT2.Rows[i]["Slno"].ToString());
                            DRow["WorkOrderNo"] = DT2.Rows[i]["WorkOrderNo"].ToString();
                            DtData1.Rows.Add(DRow);
                        }
                    }
                   

                    SW.SWRowHeaderNoComp(FlexGrdSchAmendment);
                    TxtSchReciverFrom.Focus();
                    break;
                case "PrePare":
                    TxtApprovedBy.Text = FrmViewNew.ListSubVar;
                    TxtApprovedBy.ForeColor = Color.Black;
                    break;
            }
        }

        private void ScheduleAmendment_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWGridColor(GrdSchAmdDt);
            SW.SWRowHeaderNo(GrdSchAmdDt);
            SW.SWFormColor(this);
            SW.SWRowHeaderNocomp(FlexGrdSchAmendment);
            CmbPage.SelectedIndex = 0;
            //FlexGrdSchAmendment
            FlexGrdSchAmendment.Visible = true;
            groupBox2.Visible = true;
          //  FillGrid("FillGrid");
            CmbPage.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPage.Text));
            label7.Text = "Of " + TotalPage.ToString() + " " + "Pages";
         //   FillGrid("FillGrid1");
            //TxtPageNo1.Text = "1";

            //FillGrid("Fill");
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
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            WaterMark();
            SW.SWFormButtonStatus(this, "");
           
            TxtAmndDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtYr.Text = Convert.ToString(DateTime.Now.Year);
            //CboMonth.SelectedIndex = 0;
            CmbSchType.SelectedIndex = 0;
            CmbAmendentBy.SelectedIndex = 0;
            FlexGrdSchAmendment.Cols[4].Editor = this.textBox1;
            FlexGrdSchAmendment.Cols[5].Editor = this.textBox2;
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
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1109");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;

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
                //for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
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
                DRow1["docType"] = "1109";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = SchQty.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1109");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                // 1102 - as Supplier PO in C011 Param Details Table
                DRow1["C011_ID"] = "1109";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                // }
                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Customer Work Order No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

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
                    FlexGrdSchAmendment.Rows.Count = 1;
                    GrdSchAmdDt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    FlexGrdSchAmendment.Rows.Count = 2;
                    int CurrentRow = FlexGrdSchAmendment.Row;
                    FlexGrdSchAmendment[CurrentRow, 11] = "Click";
                    TxtAmndDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                    //CboMonth.SelectedIndex = 0;
                    CmbSchType.SelectedIndex = 0;
                    CmbAmendentBy.SelectedIndex = 0;
                    TxtSchNo.Focus();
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
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_SchAmdHd", "IncNo", "AccYear", "", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtAmndDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intInc_No));
                TxtAmendNo.Text = TmpInc;
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }

        }
        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 10]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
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
            String com = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SchAmendmentNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WorkOrderNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WorkOrderDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("AdvisedQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmendmentQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
            {
                //if (Convert.ToDouble(FlexGrdSchAmendment[i + 1, 10]) > 0)
                //{
                    DRow = DtData.NewRow();
                    DRow["SchAmendmentNo"] = Convert.ToString(com);
                    DRow["WorkOrderNo"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 1]);
                    DRow["WorkOrderDate"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 2]);
                    DRow["PartCode"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 5]);
                    DRow["AdvisedQty"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 8]);
                    DRow["ScheduleQty"] = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 9]);
                    DRow["AmendmentQty"] = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 10]);
                    DRow["UOM"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 12]);
                    DRow["Remarks"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 13]);
                    DRow["PoLineNo"] = Convert.ToString(FlexGrdSchAmendment[i + 1, 14]);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDatetime"] ="";
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                //}
            }
            String sChkOpenFlag;
            if (ChkOrder.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }

            DtAllocate1 = DtData1;

            DtInsert = BL.CustomerScheduleAmendment(com.ToString(), TxtAmndDate.Text, TxtSchNo.Text, TxtCustCode.Text, TxtSchRefNo.Text, CboMonth.Text, TxtYr.Text,
            CmbSchType.Text, TxtSchReciverFrom.Text, TxtSchReceivedBy.Text, CmbAmendentBy.Text, TxtRevNo.Text, TxtReason.Text,
            sChkOpenFlag.ToString(), TxtRemarks.Text, TxtAmendNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            "", "", FlagType, DtAllocate, DtAllocate1, CmbStatus.Text, TxtLocationCode.Text, TxtApprovedBy.Text, TxteffFrom.Text,
            TxteffTo.Text, SchQty.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Amendment" + " " + com.ToString() + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                FlexGrdSchAmendment.Rows.Count = 1;
                GrdSchAmdDt.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                FlexGrdSchAmendment.Rows.Count = 2;
                int CurrentRow = FlexGrdSchAmendment.Row;
                FlexGrdSchAmendment[CurrentRow, 11] = "Click";
                TxtAmndDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                //CboMonth.SelectedIndex = 0;
                CmbSchType.SelectedIndex = 0;
                CmbAmendentBy.SelectedIndex = 0;
                TxtSchNo.Focus();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
           // FlexEditScheAmendent.Rows.Count = 1;
            Emp1();
            DT = BL.CustomerScheduleAmendmentselect("Fill", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            if (Filldt.Rows.Count > 0)
            {
                FlexEditScheAmendent.DataSource = DT;
                SW.SWRowHeaderNocomp(FlexEditScheAmendent);
            }
            else
            {
                FlexEditScheAmendent.DataSource = DT;
                FlexEditScheAmendent.Refresh();
            }

               /* for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexEditScheAmendent.Rows.Add();
                    FlexEditScheAmendent[i + 1, 1] = Filldt.Rows[i]["SchAmendmentNo"].ToString();
                    FlexEditScheAmendent[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["AmendmentDate"]).ToString("dd/MM/yyyy");
                    FlexEditScheAmendent[i + 1, 3] = Filldt.Rows[i]["MonthSchNo"].ToString();
                    FlexEditScheAmendent[i + 1, 4] = Filldt.Rows[i]["PartCode"].ToString();
                    FlexEditScheAmendent[i + 1, 5] = SW.SWGetTblFld("PartName", "Tbl_SchMonthDt ", "MonthSchNo", Filldt.Rows[i]["MonthSchNo"].ToString(), "", "", "", "");
                }*/

               

            
        }

        private void FillGrid(string Event)
        {
            //FlexEditScheAmendent.Rows.Count = 1;
            if (Event == "FillGrid")
            {
                DT = BL.CustomerScheduleAmendmentselect("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            }
            else if (Event == "Textchanged")
            {
                DT = BL.CustomerScheduleAmendmentselect("TextChanged", TxtSAmndNo.Text, TxtSMonthSchNo.Text, TxtFrom.Text, TxtTo.Text, "", MdlAuto.StrAccYear, "", "");

            }
            else
            {
                DT = BL.CustomerScheduleAmendmentselect("FillGrid1", TxtSAmndNo.Text, "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPage.Text);
            }

            FillData(DT, Event);
        }

        private void FillData(DataTable FillDt, String Type)
        {
            //FlexEditScheAmendent.Rows.Count = 1;
            int row = FillDt.Rows.Count;
            if (row > 0)
            {

                FlexEditScheAmendent.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexEditScheAmendent);
            }
            else
            {
                FlexEditScheAmendent.DataSource = DT;
                FlexEditScheAmendent.Refresh();
            }
               /* for (int i = 0; i < row; i++)
                {

                   FlexEditScheAmendent.Rows.Add();
                    if (Type == "FillGrid1")
                    {
                        FlexEditScheAmendent[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexEditScheAmendent[i + 1, 1] = FillDt.Rows[i]["SchAmendmentNo"].ToString();
                    FlexEditScheAmendent[i + 1, 2] = Convert.ToDateTime(FillDt.Rows[i]["AmendmentDate"]).ToString("dd/MM/yyyy");
                    FlexEditScheAmendent[i + 1, 3] = FillDt.Rows[i]["MonthSchNo"].ToString();
                    FlexEditScheAmendent[i + 1, 4] = FillDt.Rows[i]["PartCode"].ToString();
                    FlexEditScheAmendent[i + 1, 5] = SW.SWGetTblFld("PartName", "Tbl_SchMonthDt ", "MonthSchNo", FillDt.Rows[i]["MonthSchNo"].ToString(), "", "", "", "");


                if (Type != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(FlexEditScheAmendent);
                }*/
            

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    CmbStatus.Text = "Pending";
                    StrAction = "Save";
                    //CodeGen();
                }
                else
                {
                    StrAction = "Update";
                    string Status = SW.SWGet_Name("status", "Tbl_SchAmdHd", "SchAmendmentNo", Convert.ToString(TxtLocationCode.Text + TxtAmendNo.Text + '/' + TxtAccYear.Text));
                    if (Status == "Approved")
                    {
                        if (SW.ChkReverseData("This Schedule", "Tbl_SchAmdHd", "SchAmendmentNo", Convert.ToString(TxtLocationCode.Text + TxtAmendNo.Text + '/' + TxtAccYear.Text), "", "", "Customer Schedule Approval"))
                        {
                            StrAction = "Update";
                        }
                        else
                        {
                            return;
                        }
                    }

                }
                if (BtnSubmit.Text == "&Approve")
                {
                    StrAction = "Approve";
                    
                    /*if (StrAction == "Approve")
                    {
                        string apprlevel = SW.SWGet_Name("apprlevel", "Tbl_SchAmdHd", "SchAmendmentNo",Convert.ToString(TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text));
                        if (apprlevel != "1")
                        {
                            MessageBox.Show("This Schedule Purchase Order Amendment No  '" + TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text + "' Moved to Approval", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                    } */

                }
                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(FlexGrdSchAmendment)))
                    {
                        double sum = 0.00;
                        for (int i = 1; i < FlexGrdSchAmendment.Rows.Count; i++)
                        {
                            if (Convert.ToString(FlexGrdSchAmendment[i, 10]) == "")
                            {
                                FlexGrdSchAmendment[i, 10] = "0.00";
                            }
                            sum += Convert.ToDouble(FlexGrdSchAmendment[i, 10]);
                        }

                        if (sum == 0)
                        {
                            MessageBox.Show("Amendment Quantity should not be empty", SW.strCompanyName);
                            return;
                        }

                        if (ChkInnerGridShearingQty(DtData1) == false)
                        {
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData1.Rows.Clear();
                DtData.Rows.Clear();
                GrdSchAmdDt.Rows.Clear();
                FlexGrdSchAmendment.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid("Fill");
                //CboMonth.SelectedIndex = 0;
                CmbSchType.SelectedIndex = 0;
                CmbAmendentBy.SelectedIndex = 0;
                TxtSchNo.Focus();
                FlexGrdSchAmendment.Rows.Count = 2;
                int CurrentRow = FlexGrdSchAmendment.Row;
                if (CurrentRow >= 1)
                {
                    FlexGrdSchAmendment[CurrentRow, 11] = "Click";
                }
                TxtAmndDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtYr.Text = Convert.ToString(DateTime.Now.Year);
                CmbStatus.Visible = false;
                CmbStatus.Text = "Pending";
            }
        }
        public void DisplayHeaderTable(string SchAmendmentNo)
        {
            try
            {
                DataTable DT = BL.CustomerScheduleAmendmentselect("SelectHd", SchAmendmentNo, "", "", "", "", MdlAuto.StrAccYear, "", "");
                if (DT.Rows.Count > 0)
                {
                    //string sp = SchAmendmentNo;
                    //string[] sps;
                    //sps = sp.Split("/".ToCharArray());
                    //TxtAmendNo.Text = sps[0];
                    TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                    TxtSchNo.Text = DT.Rows[0]["MonthSchNo"].ToString();
                    TxtSchDt.Text = (Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "Tbl_SchMonthHd", "MonthSchNo", DT.Rows[0]["MonthSchNo"].ToString())).ToString("dd/MM/yyyy"));
                    //if (Convert.ToString(DT.Rows[0]["ScheduleDate"]) == "")
                    //{
                    //    TxtSchDt.Text = "";
                    //}
                    //else
                    //{
                    //    TxtSchDt.Text = Convert.ToDateTime(DT.Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    //}
                    TxtCustCode.Text = DT.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGetTblFld("CustomerName", "Tbl_SchMonthHd ", "CustomerCode", DT.Rows[0]["CustomerCode"].ToString(), "", "", "", "");

                    TxtSchRefNo.Text = DT.Rows[0]["SchRefNo"].ToString();
                    String SchRefDate = SW.SWGetTblFld("CustSchRefDate", "Tbl_SchMonthHd", "MonthSchNo", TxtSchNo.Text, "CustSchRefNo", TxtSchRefNo.Text, "", ""); ;
                    if (SchRefDate == "")
                    {
                        TxtSchRefDate.Text = "";
                    }
                    else
                    {
                        TxtSchRefDate.Text = Convert.ToDateTime(SchRefDate).ToString("dd/MM/yyyy");
                    }

                    CboMonth.Text = SW.ComboboxEdit(DT.Rows[0]["SchMonth"].ToString());
                    TxtYr.Text = DT.Rows[0]["SchYear"].ToString();
                    CmbSchType.Text = DT.Rows[0]["SchduleType"].ToString();
                    TxtSchReciverFrom.Text = DT.Rows[0]["SchRevisedFrom"].ToString();
                    TxtSchReceivedBy.Text = DT.Rows[0]["SchRevisedBy"].ToString();
                    CmbAmendentBy.Text = DT.Rows[0]["AmendmentBy"].ToString();
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    TxtReason.Text = DT.Rows[0]["Reason"].ToString();
                    TxtRevNo.Text = DT.Rows[0]["RevisionNo"].ToString();
                    if (Convert.ToString(DT.Rows[0]["CloseSchedule"]).ToString() == "1")
                    {
                        ChkOrder.Checked = true;
                    }
                    else
                    {
                        ChkOrder.Checked = false;
                    }
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtApprovedBy.Text = DT.Rows[0]["ApprovedBy"].ToString();
                    String EffFromDate = SW.SWGetTblFld("EffectiveFrom", "Tbl_SchAmdHd", "SchAmendmentNo", SchAmendmentNo, "", "", "", "");
                    if (EffFromDate == "")
                    {
                        TxteffFrom.Text = "";
                    }
                    else
                    {
                        TxteffFrom.Text = Convert.ToDateTime(EffFromDate).ToString("dd/MM/yyyy");
                    }
                    String EffToDate = SW.SWGetTblFld("EffectiveTo", "Tbl_SchAmdHd", "SchAmendmentNo", SchAmendmentNo, "", "", "", "");
                    if (EffToDate == "")
                    {
                        TxteffTo.Text = "";
                    }
                    else
                    {
                        TxteffTo.Text = Convert.ToDateTime(EffToDate).ToString("dd/MM/yyyy");
                    }
                    SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(string SchAmendmentNo)
        {

            DataTable DT = BL.CustomerScheduleAmendmentselect("SelectDt", SchAmendmentNo, "", "", "", "", MdlAuto.StrAccYear, "", "");
            DataTable DS1 = BL.CustomerScheduleAmendmentselect("SelectDifference", "", TxtSchNo.Text, "", "", "", "", "", "");
            FlexGrdSchAmendment.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlexGrdSchAmendment.Rows.Add();
                    FlexGrdSchAmendment[i + 1, 1] = DT.Rows[i]["WoNo"].ToString();
                    FlexGrdSchAmendment[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    FlexGrdSchAmendment[i + 1, 3] = DT.Rows[i]["CustPoNo"].ToString();
                    FlexGrdSchAmendment[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                   
                    if (DS1.Rows.Count > 0)
                    {
                        for (int j = 0; j < DS1.Rows.Count; j++)
                        {
                            if (Convert.ToString(DS1.Rows[j]["PartCode"]) == Convert.ToString(DT.Rows[i]["PartCode"]))
                            {
                                CellStyle cs = FlexGrdSchAmendment.Styles.Add("First");
                                cs.BackColor = Color.Violet;
                                FlexGrdSchAmendment.Rows[i + 1].Style = cs;
                            }

                        }
                    }
                    FlexGrdSchAmendment[i + 1, 5] = DT.Rows[i]["PartCode"].ToString();
                    FlexGrdSchAmendment[i + 1, 6] = DT.Rows[i]["CustomerPartNo"].ToString();
                    FlexGrdSchAmendment[i + 1, 7] = DT.Rows[i]["ItemName"].ToString();
                    FlexGrdSchAmendment[i + 1, 8] = DT.Rows[i]["AdvisedQty"].ToString();
                    FlexGrdSchAmendment[i + 1, 9] = DT.Rows[i]["ScheduleQty"].ToString();
                    FlexGrdSchAmendment[i + 1, 10] = DT.Rows[i]["AmendmentQty"].ToString();
                    FlexGrdSchAmendment[i + 1, 12] = DT.Rows[i]["UOM"].ToString();
                    FlexGrdSchAmendment[i + 1, 13] = DT.Rows[i]["Remarks"].ToString();
                    FlexGrdSchAmendment[i + 1, 14] = DT.Rows[i]["PoLineNo"].ToString();
                    FlexGrdSchAmendment[i + 1, 11] = "Click";
                }
            }
            SW.SWRowHeaderNoComp(FlexGrdSchAmendment);

        }
        public void DisplayInner(string FlagType, String SchAmendmentNo)
        {
            DataTable Dt = new DataTable();
            DataRow DRow = null;
            Dt = BL.CustomerScheduleAmendmentselect("SelectDtInner", SchAmendmentNo, "", "", "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    DRow = DtData1.NewRow();
                    DRow["SchAmendmentNo"] = Dt.Rows[i]["SchAmendmentNo"].ToString();
                    DRow["PartCode"] = Dt.Rows[i]["PartCode"].ToString();
                    DRow["ScheduleDate"] =Convert.ToDateTime(Dt.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                    DRow["ScheduleQty"] =Convert.ToDouble(Dt.Rows[i]["ScheduleQty"].ToString());
                    DRow["RowNo"] =Convert.ToInt16( Dt.Rows[i]["RowNo"].ToString());
                    DRow["Slno"] =Convert.ToInt16(Dt.Rows[i]["Slno"].ToString());
                    DRow["WorkOrderNo"] =Dt.Rows[i]["WorkOrderNo"].ToString();
                    DtData1.Rows.Add(DRow);
                }
            }
        }

        private void FlexEditScheAmendent_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditScheAmendent.MouseRow > 0)
                {
                    int currentrow = FlexEditScheAmendent.Row;
                    if (currentrow >= 1)
                    {

                        if (Convert.ToString(FlexEditScheAmendent[currentrow, 1]) != "" || Convert.ToString(FlexEditScheAmendent[currentrow, 1]) != null)
                        {
                            if (FlexEditScheAmendent.ColSel == 6)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
                                //ScheduleAmendment_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlexEditScheAmendent[currentrow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAmendNo.Text = Convert.ToString(FlexEditScheAmendent[currentrow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtAccYear.Text = sps[1];
                                DisplayHeaderTable((Convert.ToString(FlexEditScheAmendent[currentrow, 1])));
                                DisplayDtTable((Convert.ToString(FlexEditScheAmendent[currentrow, 1])));
                                DisplayInner("SelectDtInner", sp);
                                TbCtrlCustSchAmnd.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlCustSchAmnd.Focus();
                                FlexEditScheAmendent.Col = 1;
                            }
                            else if (FlexEditScheAmendent.ColSel == 7)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule Amendment");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }

                                StrAction = "Delete";
                                if ((SW.ChkReverseData("This Customer Work Order Schedule Amendment", "Tbl_SchAmdHd", "SchAmendmentNo", Convert.ToString(FlexEditScheAmendent[currentrow, 1]), "Status", "Approved", "Customer Work Order Schedule Amendment Approval")) == false)
                                {
                                    return;
                                }
                                    if (SW.ChkReverseData("This Schedule", "Tbl_SchAmdHd", "SchAmendmentNo", Convert.ToString(FlexEditScheAmendent[currentrow, 1]), "Status", "Approved", "Customer Schedule Approval"))
                                    {

                                        FlexEditScheAmendent.Col = 1;
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            //CboMonth.SelectedIndex = 0;
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.CustomerScheduleAmendmentselect("Delete", Convert.ToString(FlexEditScheAmendent[currentrow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            FlexEditScheAmendent.Col = 1;
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSAmndNo.Clear();
                                                FillGrid("Fill");
                                                DtData.Rows.Clear();
                                                DtData1.Rows.Clear();
                                                FlexEditScheAmendent.Rows.Count = 1;
                                                GrdSchAmdDt.Rows.Clear();
                                                SW.SWCntrlsClear(this);
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                TxtSchNo.ReadOnly = true;
                                                FillGrid("Fill");
                                                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                                WaterMark();
                                                TxtSchNo.Focus();
                                                FlexEditScheAmendent.Rows.Count = 2;
                                                int Row = FlexGrdSchAmendment.Row;
                                                FlexGrdSchAmendment[Row, 7] = "Click";
                                                if (FlexGrdSchAmendment.Rows.Count > 1)
                                                {
                                                    TxtPageNo1.Text = "1";
                                                    TxtPageNo1.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo1.Text = "1";
                                                    TxtPageNo1.ReadOnly = true;

                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                        FlexEditScheAmendent.Col = 1;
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

        private void TbCtrlCustSchAmnd_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlCustSchAmnd.SelectedTab.Text == "Edit")
            {
                if (Convert.ToDouble(FlexEditScheAmendent.Rows.Count) > 1)
                {
                    FillGrid("Fill");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    WaterMark();
                    CmbPage.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPage.Text));
                    label7.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo1.Text = "1";
                    FillGrid("FillGrid1");
                    CmbStatus.Visible = false;
                    CmbStatus.Text = "Pending";
                }
                else
                {
                    FillGrid("FillGrid1");
                    TxtPageNo1.ReadOnly = true;
                    CmbPage.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPage.Text));
                    label7.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    WaterMark();
                    CmbStatus.Visible = false;
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    int CurrentRow = FlexGrdSchAmendment.Row;
                    if (CurrentRow >= 1)
                    {
                        FlexGrdSchAmendment[CurrentRow, 6] = "Click";
                    }
                }
            }
        }

        private void TxtSchNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CustSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                    FrmV.Show(this);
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

        private void TxtSchNo_Enter(object sender, EventArgs e)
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

        private void TxtSchNo_Leave(object sender, EventArgs e)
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
        private void Monthcheck()
        {
            DataTable dt = new DataTable();
            if (CboMonth.Text != "Select")
            {

                if (CboMonth.Text == "Jan")
                {
                    Month = 01;
                }
                if (CboMonth.Text == "Feb")
                {
                    Month = 02;
                }
                if (CboMonth.Text == "Mar")
                {
                    Month = 03;
                }
                if (CboMonth.Text == "Apr")
                {
                    Month = 04;
                }
                if (CboMonth.Text == "May")
                {
                    Month = 05;
                }
                if (CboMonth.Text == "Jun")
                {
                    Month = 06;
                }
                if (CboMonth.Text == "Jul")
                {
                    Month = 07;
                }
                if (CboMonth.Text == "Aug")
                {
                    Month = 08;
                }
                if (CboMonth.Text == "Sep")
                {
                    Month = 09;
                }
                if (CboMonth.Text == "Oct")
                {
                    Month = 10;
                }
                if (CboMonth.Text == "Nov")
                {
                    Month = 11;
                }
                if (CboMonth.Text == "Dec")
                {
                    Month = 12;
                }

                //string PoDate = TxtAmndDate.Text.Substring(0, 2);
                //int PoDateCon = Convert.ToInt32(PoDate);
                //int PoDateInt = Convert.ToInt32(PoDateCon + 1);

                //string date = PoDateInt + "/" + Month + "/" + TxtYr.Text;
                string date = TxtSchDt.Text;

                DateTime D1 = Convert.ToDateTime(TxtAmndDate.Text);
                DateTime D2 = Convert.ToDateTime(date);

                if (D1 < D2)
                {
                    MessageBox.Show("Schedule Amendment Month Should not less than Schedule Month");
                    //CboMonth.SelectedIndex = 0;
                    CboMonth.Focus();
                    FlexGrdSchAmendment.Col = 8;
                    return;
                }
            }
        }
        private void checkqty()
        {

            Stringcheck();
            if (FlexGrdSchAmendment.ColSel == 7)
            {
                for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
                {
                    Double ordqty = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 8]);
                    Double schqty = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 10]);
                    if (ordqty != 0)
                    {
                        if (schqty > ordqty)
                        {
                            MessageBox.Show("Amentment Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            FlexGrdSchAmendment[i + 1, 10] = 0.00;
                            return;
                        }
                    }
                }
            }
        }
        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdSchAmendment[i + 1, 10]) == "")
                {
                    FlexGrdSchAmendment[i + 1, 10] = "0.00";
                }


            }
        }
        private void TotalSchQty()
        {
            Stringcheck();
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                GrdSchAmdDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal.Text = _TotAmt.ToString();
            }
        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            Stringcheck();
            int CurrentRow = FlexGrdSchAmendment.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdSchAmendment[CurrentRow, 1])))
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdSchAmdDt.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["SchAmendmentNo"].ToString() == TxtLocationCode.Text+ TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & 
                            (DtData1.Rows[inti]["WorkOrderNo"].ToString() == Convert.ToString(FlexGrdSchAmendment[CurrentRow, 1])) & 
                            (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(FlexGrdSchAmendment[CurrentRow, 5]))&
                            (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(FlexGrdSchAmendment[CurrentRow, 14])))
                        {
                            GrdSchAmdDt.Rows.Add();
                            GrdSchAmdDt.Rows[intr].Cells["ScheduleDate"].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            //string date = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchAmdDt.Rows[intr].Cells["Qty"].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void FlexGrdSchAmendment_Click(object sender, EventArgs e)
        {
            try
            {
                int currentrow = FlexGrdSchAmendment.Row;
                if (Convert.ToString(FlexGrdSchAmendment[currentrow, 1]) != string.Empty)
                {
                    if (FlexGrdSchAmendment.ColSel == 11)
                    {
                        if (CboMonth.Text == "Select")
                        {
                            FlexGrdSchAmendment.Col = 11;
                            MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                            CboMonth.Focus();
                        }
                        else
                        {
                            Monthcheck();

                        }
                        if ((FlexGrdSchAmendment.ColSel == 11) && (CboMonth.Text != "Select"))
                        {
                            //checkqty();
                            if (Convert.ToDouble(FlexGrdSchAmendment[currentrow, 10]) != 0.00)
                            {
                                TxtPartName.Text = Convert.ToString(FlexGrdSchAmendment[currentrow, 6]);
                                TxtPartNo.Text = Convert.ToString(FlexGrdSchAmendment[currentrow, 5]);
                                TxtSchQty.Text = Convert.ToString(FlexGrdSchAmendment[currentrow, 10]);
                                Txtpolineno.Text = Convert.ToString(FlexGrdSchAmendment[currentrow, 14]);
                                GrpInnSchedule.Width = 571;
                                GrpInnSchedule.Height = 320;
                                GrpInnSchedule.Left = (this.Width / 2) - (GrpInnSchedule.Width / 2);
                                FlexGrdSchAmendment.Visible = false;
                                GrdSchAmdDt.Visible = true;
                                groupBox5.Visible = false;
                                GrpInnSchedule.Visible = true;
                                {
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                    TotalSchQty();
                                }

                                Visiblefalse();
                                //groupBox1.Visible = false;
                                groupBox2.Visible = false;
                                groupBox3.Visible = false;
                            }
                            else
                            {
                                FlexGrdSchAmendment.Col = 10;
                                MessageBox.Show("Enter Schedule Amendment Qty", SW.strCompanyName);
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

        private void FlexGrdSchAmendment_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }
        private void InnerDataDel(DataTable DT1)
        {
            int Currentrow = FlexGrdSchAmendment.Row;
            string VntSchNo;
            VntSchNo = TxtLocationCode.Text+ Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string PartNo = Convert.ToString(FlexGrdSchAmendment[Currentrow, 5]);
                    string PoLineNo = Convert.ToString(FlexGrdSchAmendment[Currentrow, 14]);
                    if ((DtData1.Rows[j - 1]["SchAmendmentNo"].ToString() == VntSchNo & 
                        DtData1.Rows[j - 1]["WorkOrderNo"].ToString() == Convert.ToString(FlexGrdSchAmendment[Currentrow, 1])
                        & DtData1.Rows[j - 1]["PartCode"].ToString() == PartNo) && DtData1.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo)
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void InnerDataDelF2(DataTable DT1, String PartNo)
        {

            string VntSchNo = Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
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
        public void DataTable_Read()
        {
            int CurrentRow = FlexGrdSchAmendment.Row;
            InnerDataDel(DtData1);
            for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["SchAmendmentNo"] = TxtLocationCode.Text+ Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                DRow1["WorkOrderNo"] = Convert.ToString(FlexGrdSchAmendment[CurrentRow, 1]);
                DRow1["PartCode"] = Convert.ToString(FlexGrdSchAmendment[CurrentRow, 5]);
                if (Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value) != "")
                {
                    DRow1["ScheduleDate"] = (Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow1["ScheduleDate"] = Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value);
                }
                DRow1["ScheduleQty"] = Convert.ToString(GrdSchAmdDt.Rows[i].Cells[1].Value);
                DRow1["Slno"] = Convert.ToInt16(i + 1);
                DRow1["PoLineNo"] = Convert.ToString(FlexGrdSchAmendment[CurrentRow, 14]);
                DRow1["RowNo"] = Convert.ToInt16(FlexGrdSchAmendment.Rows.Count.ToString());
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

        }

        private void btnOK_Click(object sender, EventArgs e)
        {
            Stringcheck();
            int CurrentRow = FlexGrdSchAmendment.Row;
            TotalSchQty();
            double qty = Convert.ToDouble(FlexGrdSchAmendment[CurrentRow, 10]);
            double count = 0.0;
            double a = 0.0;
            for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value) == null)
                {
                    MessageBox.Show("Schedule Date should not be empty", SW.strCompanyName);
                    GrdSchAmdDt.Rows[i].Cells[1].Value = 0.00;
                    GrdSchAmdDt.Rows.Clear();
                    goto Skip;
                }
                else
                {
                    count = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                    a = a + count;
                }
            }
            //for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
            //{
            //    String Month1;
            //    Month1 = CboMonth.Text;
            //    String Year1;
            //    Year1 = TxtYr.Text;
            //    String Month2;
            //    string Year;
            //    Month2 = Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("MMM");
            //    Year = Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("yyyy");
            //    if (Month2 != Month1)
            //    {
            //        MessageBox.Show("Schedule date Should be for schedule month:" + Month1, SW.strCompanyName);
            //        return;
            //    }
            //    if (Year != Year1)
            //    {
            //        MessageBox.Show("Schedule date Should be for schedule Year:" + Year1, SW.strCompanyName);
            //        return;
            //    }
            //}
            if (qty == a)
            {
                DataTable_Read();
                Visibletrue();
                groupBox5.Visible = true;
                GrpInnSchedule.Visible = false;

                FlexGrdSchAmendment.Visible = true;
                GrdSchAmdDt.Visible = false;
                // groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                LblRemark.Visible = true;
                TxtRemarks.Visible = true;
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                FlexGrdSchAmendment.Focus();
                FlexGrdSchAmendment.Col = 13;
            }
            else
            {
                MessageBox.Show("Total Quantity mismatch with Amendment Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        Skip:
            return;
        }

        private void GrdSchAmdDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSchAmdDt.CurrentCell.ColumnIndex == 0 || GrdSchAmdDt.CurrentCell.ColumnIndex == 1)
            {
                TotalSchQty();
                if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
                {
                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtAmndDate.Text), Convert.ToDateTime(GrdSchAmdDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
                    {
                        GrdSchAmdDt.CurrentRow.Cells[0].Value = "";
                        GrdSchAmdDt.Focus();

                    }
                }
            }
            if (GrdSchAmdDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }
            if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchAmdDt.CurrentRow.Cells[0].ReadOnly = false;
                GrdSchAmdDt.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchAmdDt.CurrentRow.Cells[1].ReadOnly = true;
            }
        }

        private void GrdSchAmdDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSchAmdDt.CurrentCell.ColumnIndex == 0 || GrdSchAmdDt.CurrentCell.ColumnIndex == 1)
            {
                TotalSchQty();
                if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
                {

                    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtAmndDate.Text), Convert.ToDateTime(GrdSchAmdDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
                    {
                        GrdSchAmdDt.CurrentRow.Cells[0].Value = "";
                        GrdSchAmdDt.Focus();

                    }
                }
            }
            if (GrdSchAmdDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }
        }

        private void GrdSchAmdDt_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F2;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSchAmdDt.Rows.Count > 0)
                {
                    SW.STRowDelete(GrdSchAmdDt);
                    InnerDataDelF2(DtData1, TxtPartNo.Text);
                }
            }
            SW.SWRowHeaderNo(GrdSchAmdDt);
        }

        private void GrdSchAmdDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchAmdDt);
        }

        private void GrdSchAmdDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchAmdDt);
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.CustomerScheduleAmendmentselect("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void BtnPreviou_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo1.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst1_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo1.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext1_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo1.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");

            }
        }

        private void BtnLast1_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo1.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo1_TextChanged(object sender, EventArgs e)
        {
            if (FlexEditScheAmendent.Rows.Count > 1)
            {

                if (TxtPageNo1.Text != "" && TxtPageNo1.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo1, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo1.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo1.Text = CurrentPageIndex.ToString();
                        }

                    }
                }
                else
                {
                    TxtPageNo1.Clear();
                    TxtPageNo1.Focus();
                }
            }
        }

        private void BtnGo1_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexEditScheAmendent.Rows.Count) > 1)
            {
                if (TxtPageNo1.Text != "" && TxtPageNo1.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo1.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo1.Text);
                        FillGrid("");
                    }
                }
                else
                {
                    MessageBox.Show("PageNumber Should Not be Empty");
                }
            }
        }

        private void TxtPageNo1_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexEditScheAmendent.Rows.Count) > 1)
            {

                if (TxtPageNo1.Text != "" && TxtPageNo1.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo1, TotalPage, BtnPreviou, BtnFirst1, BtnNext1, BtnLast1);
                }
            }
        }

        private void TxtPageNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo1, e);
        }

        private void TxtSAmndNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("AmendmentNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
            FrmV.ShowDialog(this);
        }

        private void TxtSAmndNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("AmendmentNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSAmndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("AmendmentNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtSAmndNo_Enter(object sender, EventArgs e)
        {
            if (TxtSAmndNo.Text == "Press F1 For Choose")
            {
                TxtSAmndNo.Text = "";
                TxtSAmndNo.ForeColor = Color.Black;
            }
        }

        private void TxtSAmndNo_Leave(object sender, EventArgs e)
        {
            if (TxtSMonthSchNo.Text.Length == 0)
            {
                TxtSAmndNo.Text = "Press F1 For Choose";
                TxtSAmndNo.ForeColor = Color.Black;
            }
        }

        private void TxtSMonthSchNo_Leave(object sender, EventArgs e)
        {
            if (TxtSMonthSchNo.Text.Length == 0)
            {
                TxtSMonthSchNo.Text = "Press F1 For Choose";
                TxtSMonthSchNo.ForeColor = Color.Black;
            }
        }

        private void TxtSPartNo_Enter(object sender, EventArgs e)
        {

            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
                TxtSPartNo.ForeColor = Color.Black;
            }
        }

        private void TxtSPartNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text.Length == 0)
            {
                TxtSPartNo.Text = "Press F1 For Choose";
                TxtSPartNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSMonthSchNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScheduleNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
            FrmV.ShowDialog(this);
        }

        private void TxtSMonthSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ScheduleNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSMonthSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScheduleNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSMonthSchNo_Enter(object sender, EventArgs e)
        {
            if (TxtSMonthSchNo.Text == "Press F1 For Choose")
            {
                TxtSMonthSchNo.Text = "";
                TxtSMonthSchNo.ForeColor = Color.Black;
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PartName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PartName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PartName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
            FrmV.ShowDialog(this);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSAmndNo.Clear();
            TxtSPartNo.Clear();
            TxtSMonthSchNo.Clear();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            WaterMark();
            FillGrid("FillGrid");
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Textchanged");
            Emp1();
        }
        private void Emp()
        {
            if (TxtSAmndNo.Text == "Press F1 For Choose")
            {
                TxtSAmndNo.Text = "";
            }
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
            if (TxtSMonthSchNo.Text == "Press F1 For Choose")
            {
                TxtSMonthSchNo.Text = "";
            }
        }
        private void Emp1()
        {
            if (TxtSAmndNo.Text == "")
            {
                TxtSAmndNo.ForeColor = Color.Gray;
                TxtSAmndNo.Text = "Press F1 For Choose";
                this.TxtSAmndNo.Leave += new System.EventHandler(this.TxtSAmndNo_Leave);
                this.TxtSAmndNo.Enter += new System.EventHandler(this.TxtSAmndNo_Enter);
            }
            if (TxtSPartNo.Text == "")
            {
                TxtSPartNo.ForeColor = Color.Gray;
                TxtSPartNo.Text = "Press F1 For Choose";
                this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
                this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);

            }
            if (TxtSMonthSchNo.Text == "")
            {
                TxtSMonthSchNo.ForeColor = Color.Gray;
                TxtSMonthSchNo.Text = "Press F1 For Choose";
                this.TxtSMonthSchNo.Leave += new System.EventHandler(this.TxtSMonthSchNo_Leave);
                this.TxtSMonthSchNo.Enter += new System.EventHandler(this.TxtSMonthSchNo_Enter);
            }

        }
        private void WaterMark()
        {
            TxtSAmndNo.ForeColor = Color.Gray;
            TxtSAmndNo.Text = "Press F1 For Choose";
            this.TxtSAmndNo.Leave += new System.EventHandler(this.TxtSAmndNo_Leave);
            this.TxtSAmndNo.Enter += new System.EventHandler(this.TxtSAmndNo_Enter);
            TxtSPartNo.ForeColor = Color.Gray;
            TxtSPartNo.Text = "Press F1 For Choose";
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            TxtSMonthSchNo.ForeColor = Color.Gray;
            TxtSMonthSchNo.Text = "Press F1 For Choose";
            this.TxtSMonthSchNo.Leave += new System.EventHandler(this.TxtSMonthSchNo_Leave);
            this.TxtSMonthSchNo.Enter += new System.EventHandler(this.TxtSMonthSchNo_Enter);
        }

        private void LblReason_Click(object sender, EventArgs e)
        {

        }

        private void TxtReason_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSchRefDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void lblmantory_Click(object sender, EventArgs e)
        {

        }

        private void TxtSchReciverFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ScheduleReceive");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchReciverFrom_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScheduleReceive");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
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

        private void TxtSchReciverFrom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScheduleReceive");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
            FrmV.ShowDialog(this);
        }

        private void TxtSchReciverFrom_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label10.Visible = true;
            }
        }

        private void TxtSchReciverFrom_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label10.Visible = false;
            }
        }

        private void TxtSchReceivedBy_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Schedulefrom");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
            FrmV.ShowDialog(this);
        }

        private void TxtSchReceivedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Schedulefrom");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchReceivedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Schedulefrom");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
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

        private void TxtSchReceivedBy_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label11.Visible = false;
            }
        }

        private void TxtSchReceivedBy_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label11.Visible = true;
            }
        }

        private void CmbPage_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPage.Text));
            this.CurrentPageIndex = 1;
            label7.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo1.Text = "1";
            }
            FillGrid("FillGrid");
            TxtPageNo1_Validated("", e);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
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

        private void btnCancle_Click(object sender, EventArgs e)
        {
            groupBox5.Visible = true;
            GrpInnSchedule.Visible = false;
            FlexGrdSchAmendment.Visible = true;
            GrdSchAmdDt.Visible = false;
            groupBox2.Visible = true;
            groupBox3.Visible = true;
            LblRemark.Visible = true;
            TxtRemarks.Visible = true;
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            FlexGrdSchAmendment.Focus();
            FlexGrdSchAmendment.Col = 8;
        }

        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }

        private void FlexGrdSchAmendment_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGrdSchAmendment.ColSel == 1)
                {
                    Callsearch("NewPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                    FrmV.ShowDialog(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdSchAmendment.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdSchAmendment);
                    SW.SWRowHeaderNocomp(FlexGrdSchAmendment);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdSchAmendment);
                SW.SWRowHeaderNocomp(FlexGrdSchAmendment);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdSchAmendment, FlexGrdSchAmendment.Cols.Count, 13);
            }
        }

        private void FlexGrdSchAmendment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlexGrdSchAmendment.ColSel == 1)
                    {
                        Callsearch("NewPart");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void TxteffFrom_Validated(object sender, EventArgs e)
        {

        }

        private void TxteffTo_Validated(object sender, EventArgs e)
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

        private void DtpEffFrom_ValueChanged(object sender, EventArgs e)
        {
            TxteffFrom.Text = Convert.ToDateTime(DtpEffFrom.Text).ToString("dd/MM/yyyy");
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

        private void DtpEffTo_ValueChanged(object sender, EventArgs e)
        {
            TxteffTo.Text = Convert.ToDateTime(DtpEffTo.Text).ToString("dd/MM/yyyy");
        }

        private bool ChkInnerGridShearingQty(DataTable DataTab)
        {
            string RetItmeCode, WoNo, polineno;
            Double RecQty = 0, DcQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 1; i < FlexGrdSchAmendment.Rows.Count; i++)
                {
                    if (Convert.ToDouble(FlexGrdSchAmendment[i, 10]) > 0)
                    {
                        DcQty = 0;
                        WoNo = Convert.ToString(FlexGrdSchAmendment[i, 1]);
                        RetItmeCode = Convert.ToString(FlexGrdSchAmendment[i, 5]);
                        RecQty = Convert.ToDouble(FlexGrdSchAmendment[i, 10]);
                        polineno = Convert.ToString(FlexGrdSchAmendment[i, 14]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DataTab.Rows[inti]["SchAmendmentNo"].ToString() == TxtLocationCode.Text+ TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim())
                                & (DataTab.Rows[inti]["WorkOrderNo"].ToString() == WoNo) & (DataTab.Rows[inti]["PoLineNo"].ToString() == polineno) 
                                & (DataTab.Rows[inti]["PartCode"].ToString() == RetItmeCode))
                            {
                                DcQty += Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (DcQty != RecQty)
                        {
                            MessageBox.Show("Schedule Amendment Qty and Inner Qty Mismatch in Row No::" + (i), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        DcQty = 0;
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

        private void FlexGrdSchAmendment_LeaveCell(object sender, EventArgs e)
        {
            if (FlexGrdSchAmendment.ColSel == 10)
            {
                for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString((FlexGrdSchAmendment[i + 1, 10]))))
                    {
                        string WoNo = Convert.ToString(FlexGrdSchAmendment[i + 1, 1]);
                        string ItemCode = Convert.ToString(FlexGrdSchAmendment[i + 1, 5]);
                        Double schqty = Convert.ToDouble(FlexGrdSchAmendment[i + 1, 10]);
                        string polineno = Convert.ToString(FlexGrdSchAmendment[i + 1, 14]);
                        Double ordqty = Convert.ToDouble(SW.SWGetTblFld("Qty", "ViwWoAmdNew", "WoNo", WoNo, "PartNo", ItemCode, "PoLineNo", polineno));

                        if (ordqty != 0)
                        {
                            if (schqty > ordqty)
                            {

                                MessageBox.Show("Amendment Quantity should not greater than Order Quantity");
                                FlexGrdSchAmendment[i + 1, 10] = "";
                                return;
                            }
                          
                        }
                        SubTotal();
                    }
                }
                int CurrentRow = FlexGrdSchAmendment.RowSel;
                DataTable DT = BL.CustomerScheduleAmendmentselect("InvoiceSheduleQuatity", "", TxtSchNo.Text, Convert.ToString((FlexGrdSchAmendment[CurrentRow, 5])),Convert.ToString((FlexGrdSchAmendment[CurrentRow, 1])), "", "", "", "");
                if (DT.Rows.Count > 0)
                {
                    if (Convert.ToString(DT.Rows[0]["SchNo"]) != "")
                    {
                    
                        //for (int i = 0; i < FlexGrdSchAmendment.Rows.Count - 1; i++)
                        //{
                        if (!string.IsNullOrEmpty(Convert.ToString((FlexGrdSchAmendment[CurrentRow, 10]))))
                        {
                            Double InvoiceQty = Convert.ToDouble(DT.Rows[0]["Qty"]);
                            Double schqty = Convert.ToDouble(FlexGrdSchAmendment[CurrentRow, 10]);
                            if (InvoiceQty != 0)
                            {
                                if (schqty < InvoiceQty)
                                {
                                    MessageBox.Show("Already " + " " + InvoiceQty + " Quantity has been invoiced for this schedule", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //MessageBox.Show("Amendment Quantity should not Less than Invoice Quantity");
                                    FlexGrdSchAmendment[CurrentRow, 10] = "";
                                    return;
                                }
                            }
                        }
                        //}
                    }

                }
                //else
                //{
                //}

            }
        }

        private void FlexEditScheAmendent_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexEditScheAmendent);
            FlexEditScheAmendent.Select(1, 1);
        }

        private void FlexGrdSchAmendment_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("NewPart");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Schamend");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFindPartNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = FlexGrdSchAmendment.Styles["Highlight"];
                if (cs == null)
                {
                    cs = FlexGrdSchAmendment.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = FlexGrdSchAmendment.Rows.Fixed; row < FlexGrdSchAmendment.Rows.Count; row++)
                {
                    for (int col = FlexGrdSchAmendment.Cols.Fixed; col < FlexGrdSchAmendment.Cols.Count; col++)
                    {
                        FlexGrdSchAmendment.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = FlexGrdSchAmendment.Rows.Fixed; row < FlexGrdSchAmendment.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(FlexGrdSchAmendment[row, 5]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(FlexGrdSchAmendment[row, 6]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(FlexGrdSchAmendment[row, 3]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = FlexGrdSchAmendment.Cols.Fixed; col < FlexGrdSchAmendment.Cols.Count; col++)
                        {
                            FlexGrdSchAmendment.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    FlexGrdSchAmendment.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
    }
}
