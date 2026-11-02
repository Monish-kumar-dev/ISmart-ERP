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
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmSubConPoSchAmd: Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();        
        Blayer BL = new Blayer();
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int Month;
        String Data ="0";
        int app = 0;
        String StrAction,ErrorResult;
        DataTable PageDt = new DataTable();
        DataTable DT = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt = new DataTable();

        public FrmSubConPoSchAmd()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int CurrentRow = FlexGrdPoSchAmd.Row;
            FlexGrdPoSchAmd[CurrentRow, 9] = "Click";
            //WaterMark();
        }
        public FrmSubConPoSchAmd(string ScheduleNo = "")
         {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            CmbStatus.Text = "Pending";
            DtData1.Columns.Add(new DataColumn("SubConPoSchAmdNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("Slno", typeof(int)));
            if (!String.IsNullOrEmpty(ScheduleNo))
            {
                TbCtrlSubConPOSch.SelectedTab.Text = "Add";
                TbCtrlSubConPOSch.TabPages.Remove(Edit);
                //label49.Visible = true;
                //CmbStatus.Visible = true;
                
                StrAction = "Approve";
                BtnSubmit.Text = "&Approve";

                DisplayHeaderTable("SelectHd", ScheduleNo);
                //TxtLocationCode.Text = Convert.ToString(ScheduleNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                string sp = Convert.ToString(ScheduleNo);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtAmendNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                TxtAccYear.Text = sps[1];
                DisplayDtTable("SelectDt", ScheduleNo);
                DisplayInner("SelectDtInner", ScheduleNo);
                TxtLocationCode.ReadOnly = true;
                TxtScCode.ReadOnly = true;
                TxtPoNo.ReadOnly = true;
                TxtRemark.ReadOnly = true;
                //FlexGrdPoSchAmd.Enabled = false;
                FlexGrdPoSchAmd.Cols[1].AllowEditing = false;
                FlexGrdPoSchAmd.Cols[8].AllowEditing = false;
                FlexGrdPoSchAmd.Cols[9].AllowEditing = false;
                FlexGrdPoSchAmd.Cols[11].AllowEditing = false;
                GrdSchDt.ReadOnly = true;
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
       
        private void FrmSubConPoSchAmd_Load(object sender, EventArgs e)
        {

            SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
        //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            
               label24.Visible = false;
                TxtUnit.Visible = false;
               // CodeGen();
               // FillGrid("Fill");
                SW.SWGridColor(GrdSchDt);
                SW.SWRowHeaderNo(GrdSchDt);
                SW.SWFormColor(this);
                SW.SWRowHeaderNocomp(FlexGrdPoSchAmd);
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //FillGrid("");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                //WaterMark();
                DataTable MainPart = new DataTable();
                // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
                MainPart = BL.SelectAppSetup("", "Load", 1002);
                if (MainPart.Rows.Count > 0)
                {
                    cmbApprovalStatus.DataSource = MainPart;
                    cmbApprovalStatus.ValueMember = "paramDtlID";
                    cmbApprovalStatus.DisplayMember = "displayValue";
                }
               // TxtPageNo.Text = "1";
                if (Data != "1")
                {
                    StrAction = "Save";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    SW.SWFormButtonStatus(this, "Save");
                    SW.SWFormButtonStatus(this, "");
                    DtData1.Columns.Add(new DataColumn("SubConPoSchAmdNo", typeof(String)));
                    DtData1.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                    DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
                    DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                    DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                    DtData1.Columns.Add(new DataColumn("Slno", typeof(int)));
                    TxtAmendDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    //CboMonth.SelectedIndex = 0;
                    FlexGrdPoSchAmd.Cols[8].Editor = this.textBox1;
                    FlexGrdPoSchAmd.Cols[11].Editor = this.textBox2;
                }
        }
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        private void FrmSubConPoSchAmd_KeyPress(object sender, KeyPressEventArgs e)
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
            if (BtnSubmit.Text == "&Submit" && !string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SubConPoSchAmdHD", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtAmendNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAmendDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);
            }
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1119");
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
                DRow1["docType"] = "1119";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = SchQty.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1119");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                // 1108 - as Supplier PO in C011 Param Details Table
                DRow1["C011_ID"] = "1119";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                //}
                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Amendment" + " " + com1.ToString() + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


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
                    FlexGrdPoSchAmd.Rows.Count = 1;
                    GrdSchDt.Rows.Clear();
                    SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("Fill");
                    FlexGrdPoSchAmd.Rows.Count = 2;
                    c1NumericEdit1.Value = "0.00";
                    c1TextBox1.Value = "";
                    int CurrentRow = FlexGrdPoSchAmd.Row;
                    FlexGrdPoSchAmd[CurrentRow, 8] = "Click";
                    TxtAmendDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    CboMonth.SelectedIndex = 0;
                    TxtLocationCode.Focus();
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
        private void InsertTable(string FlagType)
        
        {
            if (StrAction == "Save")
            {
                CodeGen();

            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SubConPoSchAmdNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OrderQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmendmentQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
           for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SubConPoSchAmdNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(FlexGrdPoSchAmd[i + 1, 1]);
                DRow["OperationCode"] = Convert.ToString(FlexGrdPoSchAmd[i + 1, 4]);
                DRow["OrderQty"] = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 6]);
                DRow["ScheduleQty"] = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 7]);
                DRow["AmendmentQty"] = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 8]);
                DRow["Remarks"] = Convert.ToString(FlexGrdPoSchAmd[i + 1, 11]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtInsert = BL.SubConSchAmdHd(com.ToString(), TxtSchDt.Text, TxtAccYear.Text, TxtSchNo.Text,
            SW.Combobox( CboMonth.Text), TxtYear.Text, TxtRemark.Text, TxtRevisionNo.Text, Convert.ToInt32(TxtAmendNo.Text), SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1, TxtLocationCode.Text, CmbStatus.Text, SchQty.Text, DTPFrom.Text, DTPTo.Text);
            
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Amendment" + " " + com.ToString() + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //  MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                FlexGrdPoSchAmd.Rows.Count=1;
                GrdSchDt.Rows.Clear();
                SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                SW.SWCntrlsClear(this);                     
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Fill");
                FlexGrdPoSchAmd.Rows.Count = 2;
                c1NumericEdit1.Value = "0.00";
                c1TextBox1.Value = "";
                int CurrentRow = FlexGrdPoSchAmd.Row;
                FlexGrdPoSchAmd[CurrentRow, 8] = "Click";
                TxtAmendDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                CboMonth.SelectedIndex = 0;
                TxtLocationCode.Focus();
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
              
        public void Callsearch(string _strOpt)
        {
                    switch (_strOpt)
                {
                    case "CustSch":
                        SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHAMDCUSTSCH", "CustSch", TxtLocationCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;

                    case "SchAmd":
                        SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHAMDSCHAMDN", "SchAmd", MdlAuto.StrAccYear, TxtsLocationName.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                         break;

                    case "Location":
                         SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHAMDLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "SchAmd1":
                        SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHAMDCUSTSCH1", "SchAmd1", MdlAuto.StrAccYear, TxtsLocationName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;

                    case "SchAmd2":
                        SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHAMDCUSTSCH2", "SchAmd2", MdlAuto.StrAccYear, TxtSAmdNo.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                        break;

                    case "SchamItem":
                        SW.SWComSearch("PurchaseCallSearch", "SUBCONPOSCHITEMN", "SchamItem", MdlAuto.StrAccYear, TxtSAmdNo.Text, TxtFrom.Text, TxtTo.Text, TxtsLocationName.Text, TxtSubConCode.Text, TxtScheduleMonth.Text, "", "");
                        break;

                    case "SchNamePo" :
                        SW.SWComSearch("PurchaseCallSearch", "SCPONAMESCH3", "SchNamePo", MdlAuto.StrAccYear, TxtSAmdNo.Text, TxtFrom.Text, TxtTo.Text, TxtsLocationName.Text, TxtItemCode.Text, TxtScheduleMonth.Text, "", "");
                        break;

                    case "ScPONOITEM":
                        SW.SWComSearch("PurchaseCallSearch", "ScPONOITEM", "ScPONOITEM", TxtPoNo.Text, TxtSchNo.Text, "", "", "", "", "", "", "");
                        break;
                    case "ScheduleMonthEdit":
                        SW.SWComSearch("PurchaseCallSearch", "ScScheduleMonthAmd", "ScheduleMonthEdit", MdlAuto.StrAccYear, TxtSAmdNo.Text, TxtFrom.Text, TxtTo.Text, TxtsLocationName.Text, TxtItemCode.Text, "", "", "");
                        break;
               }       
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SchAmd":
                    TxtSAmdNo.Text = FrmViewNew.listvar;
                    break;
                case "ScheduleMonthEdit":
                    TxtScheduleMonth.Text = FrmViewNew.listvar;
                    break;
                case "ScPONOITEM":

                    int RowCount = FlexGrdPoSchAmd.Rows.Count;
                    if ((FlexGrdPoSchAmd.Row + 1) == RowCount)
                    {
                        //if (SW.SWFlexGridCheckReapted(FlexGrdPoSchAmd, FrmViewNew.listvar, 1))
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdPoSchAmd, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 4))
                        {
                            RowCount = FlexGrdPoSchAmd.Rows.Count;
                            FlexGrdPoSchAmd[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlexGrdPoSchAmd[RowCount - 1, 2] = FrmViewNew.ListSubVar6;
                            FlexGrdPoSchAmd[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            FlexGrdPoSchAmd[RowCount - 1, 4] = FrmViewNew.ListSubVar1;

                            FlexGrdPoSchAmd[RowCount - 1, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdPoSchAmd[RowCount - 1, 9] = "Click";
                            FlexGrdPoSchAmd[RowCount - 1, 6] = FrmViewNew.ListSubVar3;
                            FlexGrdPoSchAmd[RowCount - 1, 7] = FrmViewNew.ListSubVar4;
                            FlexGrdPoSchAmd[RowCount - 1, 10] = FrmViewNew.ListSubVar5;

                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdPoSchAmd);
                    }
                    else
                    {
                        int selectedRow = FlexGrdPoSchAmd.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdPoSchAmd, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 4))
                        {

                            FlexGrdPoSchAmd[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlexGrdPoSchAmd[RowCount - 1, 2] = FrmViewNew.ListSubVar6;
                            FlexGrdPoSchAmd[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            FlexGrdPoSchAmd[RowCount - 1, 4] = FrmViewNew.ListSubVar1;

                            FlexGrdPoSchAmd[RowCount - 1, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdPoSchAmd[RowCount - 1, 9] = "Click";
                            FlexGrdPoSchAmd[RowCount - 1, 6] = FrmViewNew.ListSubVar3;
                            FlexGrdPoSchAmd[RowCount - 1, 7] = FrmViewNew.ListSubVar4;
                            FlexGrdPoSchAmd[RowCount - 1, 10] = FrmViewNew.ListSubVar5;
                        }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdPoSchAmd);
                    }
                    break;
                case "CustSch":
                    TxtSchNo.Text = FrmViewNew.listvar;
                    TxtSchDt.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                    TxtScCode.Text = FrmViewNew.ListSubVar1;
                    TxtScName.Text = FrmViewNew.ListSubVar2;
                    TxtPoNo.Text = FrmViewNew.ListSubVar3;
                    TxtPoDt.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar4).ToString("dd/MM/yyyy"));
                    CboMonth.Text = SW.SWGet_Name("SchMonth", "Tbl_SubConPoSchHd", "ScheduleNo", FrmViewNew.listvar);
                    TxtYear.Text = SW.SWGet_Name("SchYear", "Tbl_SubConPoSchHd", "ScheduleNo", FrmViewNew.listvar);

                    int count = 0;
                    SqlConnection con = new SqlConnection();
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select count(*) as 'Ret' from Tbl_SubConPoSchAmdHD where ScheduleNo='" + TxtSchNo.Text + "'", con);
                    SDA.Fill(DS, "Tbl_SubConPoSchAmdHD");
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
                  //  TxtRevisionNo.Enabled = true;
                    TxtRevisionNo.Text = count.ToString();
                    DisplayHeaderSchdule(FrmViewNew.listvar);
                    DataTable DT = BL.SubconSchAmdselect("ViwSCPOSchAmd", FrmViewNew.listvar,"","","", "","","","","","");
                    FlexGrdPoSchAmd.Rows.Count = 1;

                    if (DT.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            FlexGrdPoSchAmd.Rows.Add();
                            FlexGrdPoSchAmd[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                            FlexGrdPoSchAmd[i + 1, 2] = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            FlexGrdPoSchAmd[i + 1, 3] = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            FlexGrdPoSchAmd[i + 1, 3] = DT.Rows[i]["ItemName"].ToString();
                            FlexGrdPoSchAmd[i + 1, 4] = DT.Rows[i]["OpCode"].ToString();
                            FlexGrdPoSchAmd[i + 1, 5] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", DT.Rows[i]["OpCode"].ToString(), "", "", "", "");
                            FlexGrdPoSchAmd[i + 1, 6] = DT.Rows[i]["Qty"].ToString();
                            FlexGrdPoSchAmd[i + 1, 7] = DT.Rows[i]["SchQty"].ToString();
                            FlexGrdPoSchAmd[i + 1, 8] = DT.Rows[i]["SchQty"].ToString();
                            FlexGrdPoSchAmd[i + 1, 10] = DT.Rows[i]["Uom"].ToString();
                            FlexGrdPoSchAmd[i + 1, 9] = "Click";

                        }
                    }

                    SW.SWRowHeaderNoComp(FlexGrdPoSchAmd);

                    DataTable DTnew = BL.SubconSchAmdselect("ViwSCPOSchAmdinner", FrmViewNew.listvar, "", "", "", "", "", "", "", "","");
                    GrdSchDt.Rows.Clear();
                        if (DTnew.Rows.Count > 0)
                        {
                            //for (int i = 0; i < DT.Rows.Count; i++)
                            //{
                            //    GrdSchAmdDt.Rows.Add();
                            //    GrdSchAmdDt.Rows[i].Cells[0].Value = Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            //    GrdSchAmdDt.Rows[i].Cells[1].Value = DT.Rows[i]["ScheduleQty"].ToString();
                            DtData1 = DTnew.Copy();
                            //}
                            //SW.SWRowHeaderNo(GrdSchAmdDt);
                        }
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGridNew(DtData1, "DtData1");
                            }
                        }
                    CboMonth.Focus();
                    break;
                

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtSchNo.Focus();
                    break;
                case "SchAmd1":
                    TxtSAmdNo.Text = FrmViewNew.listvar;
                    TxtSAmdNo.ForeColor = Color.Black;
                    break;
                case "SchAmd2":
                    TxtsLocationName.Text = FrmViewNew.listvar;
                    TxtSLocation.Text = FrmViewNew.ListSubVar;
                    TxtSLocation.ForeColor = Color.Black;
                    break;

                case "SchamItem":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "SchNamePo":
                    TxtSubConCode.Text = FrmViewNew.listvar;
                    TxtSubConName.Text = FrmViewNew.ListSubVar;
                    break;
            }


        }


        public void DisplayHeaderSchdule(string SchNo)
        {

            DataTable DT = new DataTable();
            DT = BL.SelectSubConSch("SelectHd", SchNo, "", "", "", "", "", TxtAccYear.Text, "", "", "", "");
             if (DT.Rows.Count > 0)
            {
                TxtScCode.Text = DT.Rows[0]["SubContractCode"].ToString();
                TxtScName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SubContractCode"].ToString());
                TxtPoNo.Text = DT.Rows[0]["PoNo"].ToString();
                TxtPoDt.Text = (Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", DT.Rows[0]["PoNo"].ToString())).ToString("dd/MM/yyyy"));
                CboMonth.Text = SW.ComboboxEdit( DT.Rows[0]["SchMonth"].ToString());
                TxtYear.Text = DT.Rows[0]["SchYear"].ToString();
                TxtRemark.Text = DT.Rows[0]["Remarks"].ToString();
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

        }


      public void DisplayDtTable( String TypeString, String ScheduleNo)
       {
          DataTable DS1 = BL.SubconSchAmdselect("SelectDifference", TxtSchNo.Text, "", "", "", "", "", "", "", "", "");
           DT = BL.SubconSchAmdselect("SelectDt", ScheduleNo, "", "", "", "", "", "", "","","");
                FlexGrdPoSchAmd.Rows.Count = 1;
                int row = DT.Rows.Count;
                if (row>0)
                {
                    for(int i=0;i<row;i++)
                    {
                        FlexGrdPoSchAmd.Rows.Add();
                     
                        if (DS1.Rows.Count > 0)
                        {
                            for (int j = 0; j < DS1.Rows.Count; j++)
                            {
                                if (Convert.ToString(DS1.Rows[j]["ItemCode"]) == Convert.ToString(DT.Rows[i]["ItemCode"]))
                                {
                                    CellStyle cs = FlexGrdPoSchAmd.Styles.Add("First");
                                    cs.BackColor = Color.Violet;
                                    FlexGrdPoSchAmd.Rows[i + 1].Style = cs;
                                }

                            }
                        }
                        FlexGrdPoSchAmd[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                        //FlexGrdPoSchAmd[i + 1, 2] = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        //FlexGrdPoSchAmd[i + 1, 3] = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        FlexGrdPoSchAmd[i + 1, 2] = DT.Rows[i]["CustomerPartNo"].ToString();
                        FlexGrdPoSchAmd[i + 1, 3] = DT.Rows[i]["ItemName"].ToString();
                        FlexGrdPoSchAmd[i + 1, 4] = DT.Rows[i]["OperationCode"].ToString();
                       // FlexGrdPoSchAmd[i + 1, 5] = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", DT.Rows[i]["OperationCode"].ToString(), "", "", "", "");
                        FlexGrdPoSchAmd[i + 1, 5] = DT.Rows[i]["OperationName"].ToString();
                        FlexGrdPoSchAmd[i + 1, 6] = DT.Rows[i]["OrderQty"].ToString();
                        FlexGrdPoSchAmd[i + 1, 7] = DT.Rows[i]["ScheduleQty"].ToString();
                        FlexGrdPoSchAmd[i + 1, 8] = DT.Rows[i]["AmendmentQty"].ToString();
                        FlexGrdPoSchAmd[i + 1, 9] = "Click";
                        FlexGrdPoSchAmd[i + 1, 10] = SW.SWGetTblFld("UOM", "Tbl_SubConPoSchDt", "PartNo", DT.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                       
                    }
                }
                SW.SWRowHeaderNoComp(FlexGrdPoSchAmd);
                
           
        }

        public void DisplayInner( string Type,String SchAmdNo)
        {

              DataTable Dt = new DataTable();
              DataRow DRow = null;
              DtData1.Rows.Clear();
              string com = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtAccYear.Text;
              Dt = BL.SubconSchAmdselect(Type, SchAmdNo, "", "", "", "", "", "", "","","");

              for (int i = 0; i < Dt.Rows.Count; i++)
              {
                  DRow = DtData1.NewRow();
                  DRow["SubConPoSchAmdNo"] = Dt.Rows[i]["SubConPoSchAmdNo"].ToString();
                  DRow["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                  DRow["ScheduleDate"] = Convert.ToDateTime(Dt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                  DRow["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                  DRow["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                  DRow["Slno"] = Dt.Rows[i]["Slno"].ToString();
                  DtData1.Rows.Add(DRow);

              }

        }

        public void DisplayHeaderTable( String FlagType,String SchAmdNo)
        {


            DT = BL.SubconSchAmdselect("SelectHd", SchAmdNo, "", "", "", "", "", "", "","","");
            if (DT.Rows.Count > 0)
            {
                TxtAmendDate.Text = Convert.ToDateTime(DT.Rows[0]["SubConPoSchAmdDate"]).ToString("dd/MM/yyyy");
                TxtSchNo.Text = DT.Rows[0]["ScheduleNo"].ToString();
                TxtSchDt.Text = (Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "Tbl_SubConPoSchHd", "ScheduleNo", DT.Rows[0]["ScheduleNo"].ToString())).ToString("dd/MM/yyyy"));
                TxtScCode.Text = SW.SWGetTblFld("SubContractCode", "Tbl_SubConPoSchHd ", "ScheduleNo", TxtSchNo.Text, "", "", "", "");
                TxtScName.Text = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", TxtScCode.Text, "", "", "", "");
                TxtPoNo.Text = SW.SWGetTblFld("PoNo", "Tbl_SubConPoSchHd", "ScheduleNo", TxtSchNo.Text, "", "", "", "");
                TxtPoDt.Text = (Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", TxtPoNo.Text)).ToString("dd/MM/yyyy"));
                CboMonth.Text = DT.Rows[0]["ScheduleMonth"].ToString();
                TxtYear.Text = DT.Rows[0]["ScheduleYear"].ToString();
                TxtRemark.Text = DT.Rows[0]["Remarks"].ToString();
                TxtRevisionNo.Text = DT.Rows[0]["RevisionNo"].ToString();
                TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();
                DTPFrom.Text = DT.Rows[0]["EffictivefromDate"].ToString();
                DTPTo.Text = DT.Rows[0]["EffictiveToDate"].ToString();
                TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
            }                 
        }
       
        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                e.Handled = true;
           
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

     

        private void FrmSubConPoSch_FormClosing(object sender, FormClosingEventArgs e)
        {
           
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                //SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
           
        }
        
      private void FillGrid(string Event)
        {
            //FlexGrdSubconPOSchAmd.Rows.Count = 1;
            if (Event == "Fill")
            {
                DT = BL.SubconSchAmdselect("Fill", "", "", "", "", "", MdlAuto.StrAccYear, "", "","","");
            }
            else if (Event == "Textchanged")
            {
                DT = BL.SubconSchAmdselect("TextChanged", TxtSAmdNo.Text, TxtsLocationName.Text, TxtFrom.Text, TxtTo.Text, TxtScheduleMonth.Text, MdlAuto.StrAccYear, "", "", TxtItemCode.Text, TxtSubConName.Text);

            }
            else
            {
                DT = BL.SubconSchAmdselect("FillGrid", TxtSAmdNo.Text, "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text,"","");
            }

            FillData(DT, Event);
            SW.SWRowHeaderNocomp(FlexGrdSubconPOSchAmd);
        }

        private void FillData(DataTable FillDt,String Type)
        {
           // FlexGrdSubconPOSchAmd.Rows.Count = 1;
            int row = FillDt.Rows.Count;
            if (row > 0)
            {
                FlexGrdSubconPOSchAmd.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexGrdSubconPOSchAmd);
            }
            else
            {
                FlexGrdSubconPOSchAmd.DataSource = FillDt;
                FlexGrdSubconPOSchAmd.Refresh();
            }
               /* for (int i = 0; i < row; i++)
                {
                 
                    FlexGrdSubconPOSchAmd.Rows.Add();
                    if (Type == "")
                    {
                        FlexGrdSubconPOSchAmd[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexGrdSubconPOSchAmd[i + 1, 1] = FillDt.Rows[i]["SubConPoSchAmdNo"].ToString();
                    FlexGrdSubconPOSchAmd[i + 1, 2] = FillDt.Rows[i]["ScheduleNo"].ToString();
                    FlexGrdSubconPOSchAmd[i + 1, 3] = SW.SWGetTblFld("SubContractCode", "Tbl_SubConPoSchHd ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    string Part = SW.SWGetTblFld("SubContractCode", "Tbl_SubConPoSchHd ", "ScheduleNo", FillDt.Rows[i]["ScheduleNo"].ToString(), "", "", "", "");
                    FlexGrdSubconPOSchAmd[i + 1, 4] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", Part, "", "", "", "");
                    //FlexGrdSubconPOSchAmd[i + 1, 7] = FillDt.Rows[i]["LocationCode"].ToString();
                    FlexGrdSubconPOSchAmd[i + 1, 5] = FillDt.Rows[i]["ItemCode"].ToString();
                    FlexGrdSubconPOSchAmd[i + 1, 6] = FillDt.Rows[i]["Approval"].ToString();
                 
                }

                if (Type != "")
                {
                    SW.SWRowHeaderNocomp(FlexGrdSubconPOSchAmd);
                }*/
            

        }

        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 8]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
        }
      private void BtnCancel_Click(object sender, EventArgs e)
        {
          
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                  
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    GrdSchDt.Rows.Clear();
                    FlexGrdPoSchAmd.Rows.Count=1;
                    SW.SWCntrlsClear(this);  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid("Fill");
                    CboMonth.SelectedIndex = 0;
                    TxtLocationCode.Focus();
                    FlexGrdPoSchAmd.Rows.Count = 2;
                    c1NumericEdit1.Value = "0.00";
                    c1TextBox1.Value = "";
                    int CurrentRow = FlexGrdPoSchAmd.Row; 
                    if (CurrentRow >= 1)
                    {
                    FlexGrdPoSchAmd[CurrentRow, 9] = "Click";
                    }
                    TxtAmendDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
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
                    if (SW.ChkRepeatData("Tbl_SubConPoSchAmdHD", "SubConPoSchAmdNo", TxtSchNo.Text + "/" + TxtAccYear.Text))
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
                if ((SW.ValidateForm(this)) && (SW.SWFlxGridValidate(FlexGrdPoSchAmd)))
                {
                    if (StrAction != "Approve")
                    {
                        if (ChkInnerGridQty(DtData1) == false)
                        {
                            return;
                        }

                        if (ChkInnerQty() == false)
                        {
                            return;
                        }
                    }
                       
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                }
                    
                }
           
        

        private void FrmSubConPoSchAmd_Activated(object sender, EventArgs e)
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

        private void TxtPoNo1_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SchAmd");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
            FrmV.ShowDialog(this);
           
        }

        private void TxtPoNo1_KeyDown(object sender, KeyEventArgs e)
        {
           
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SchAmd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                     FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            
        }

        private void TxtPoNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SchAmd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                     FrmV.ShowDialog(this);
                    e.Handled = true;
                }
           
        }
     
        private void TxtPoNo1_Enter(object sender, EventArgs e)
        {
            /*
            if (TxtSAmdNo.Text == "Press F1 For Choose")
            {
                TxtSAmdNo.Text = "";
                TxtSAmdNo.ForeColor = Color.Black;
            }
           */
           
        }

        private void TxtPoNo1_Leave(object sender, EventArgs e)
        {
            /*
            if (TxtSAmdNo.Text.Length == 0)
            {
                TxtSAmdNo.Text = "Press F1 For Choose";
                TxtSAmdNo.ForeColor = Color.Gray;
            }*/
            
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
                    if (Convert.ToDouble(FlexGrdSubconPOSchAmd.Rows.Count) > 1)
                    {
                        //FillGrid("Fill");
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                        //WaterMark();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        TxtPageNo.Text = TotalPage.ToString();
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                       //FillGrid("");
                        TxtPageNo.Text = "1";
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        FillGrid("");
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtSubConCode.Clear();
                        TxtSubConName.Clear();
                        TxtSAmdNo.Clear();
                        TxtSLocation.Clear();
                        TxtScheduleMonth.Clear();
                    }
                    else
                    {
                        FillGrid("Fill");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FillGrid("");
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                        //WaterMark();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtSubConCode.Clear();
                        TxtSubConName.Clear();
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
                       int CurrentRow = FlexGrdPoSchAmd.Row;
                        if (CurrentRow >= 1)
                        {
                            FlexGrdPoSchAmd[CurrentRow, 8] = "Click";
                        }
                    }
                }
           
        }

      

        private void TxtPoNo1_TextChanged(object sender, EventArgs e)
        {
     
        }

       private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
            {
                SW.SWRowHeaderNo(GrdSchDt);
            }
           
        }

        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
            {
                SW.SWRowHeaderNo(GrdSchDt);
            }
            
        }

        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
            {
                if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
                {
                    TotalSchQty();
                    if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                    {

                        if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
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
        }

        private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
            {
                if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
                {
                    TotalSchQty();
                    if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                    {

                        if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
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
          
        }

        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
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
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            int CurrentRow = FlexGrdPoSchAmd.Row;
            string PartNo;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdPoSchAmd[CurrentRow,8]) > 0)
                    {
                        PartNo = Convert.ToString(FlexGrdPoSchAmd[CurrentRow, 1]);
                        Schqty = Convert.ToDouble(FlexGrdPoSchAmd[CurrentRow, 8]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["SubConPoSchAmdNo"].ToString() == TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() ==Convert.ToString(FlexGrdPoSchAmd[CurrentRow,1])))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Amendment Quantity and InnerGrid Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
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
        private void FillInnerGridNew(DataTable DataTab, string st)
        {
            Stringcheck();
            int CurrentRow = FlexGrdPoSchAmd.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdPoSchAmd[CurrentRow, 1])))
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
                        if ( 
                            ((DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGrdPoSchAmd[CurrentRow, 1]))))
                        {
                            GrdSchDt.Rows.Add();
                            GrdSchDt.Rows[intr].Cells["ScheduleDate"].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            //string date = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchDt.Rows[intr].Cells["Qty"].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            Stringcheck();
           int CurrentRow=FlexGrdPoSchAmd.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdPoSchAmd[CurrentRow,1])))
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
                            if ((DtData1.Rows[inti]["SubConPoSchAmdNo"].ToString() == TxtLocationCode.Text+ TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGrdPoSchAmd[CurrentRow, 1])))
                            {
                                GrdSchDt.Rows.Add();
                                GrdSchDt.Rows[intr].Cells["ScheduleDate"].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                //string date = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                GrdSchDt.Rows[intr].Cells["Qty"].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
          
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text != "&Approve")
            {
                Stringcheck();
                int CurrentRow = FlexGrdPoSchAmd.Row;
                TotalSchQty();
                double qty = Convert.ToDouble(FlexGrdPoSchAmd[CurrentRow, 8]);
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
                    String Year1;
                    Year1 = TxtYear.Text;
                    String Month2;
                    string Year;
                    Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                    Year = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("yyyy");
                    if (Month2 != Month1)
                    {
                        MessageBox.Show("Schedule date Should be for schedule month:" + Month1, SW.strCompanyName);
                        return;
                    }
                    if (Year != Year1)
                    {
                        MessageBox.Show("Schedule date Should be for schedule Year:" + Year1, SW.strCompanyName);
                        return;
                    }
                }
                if (qty == a)
                {
                    DataTable_Read();
                    Visibletrue();
                    GrpInnSchedule.Visible = false;
                    FlexGrdPoSchAmd.Visible = true;
                    GrdSchDt.Visible = false;
                    //  LblHelp1.Visible = false;


                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    LblRemark.Visible = true;
                    TxtRemark.Visible = true;
                    BtnSubmit.Visible = true;
                    BtnCancel.Visible = true;
                    FlexGrdPoSchAmd.Focus();
                    FlexGrdPoSchAmd.Col = 9;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            Skip:
                return;
            }
            else
            {
                Visibletrue();
                GrpInnSchedule.Visible = false;
                FlexGrdPoSchAmd.Visible = true;
                GrdSchDt.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                LblRemark.Visible = true;
                TxtRemark.Visible = true;
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                FlexGrdPoSchAmd.Focus();
                FlexGrdPoSchAmd.Col = 9;
            }
           
        }

        private void btnCancle_Click(object sender, EventArgs e)
        {
           
                FlexGrdPoSchAmd.Visible = true;
                GrpInnSchedule.Visible = false;
                GrdSchDt.Visible = false;
                Visibletrue();
               // LblHelp1.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                LblRemark.Visible = true;
                TxtRemark.Visible = true;
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                FlexGrdPoSchAmd.Focus();
                FlexGrdPoSchAmd.Col = 9;
           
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
               int CurrentRow = FlexGrdPoSchAmd.Row;
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                       DRow1["SubConPoSchAmdNo"] = Convert.ToString(TxtLocationCode.Text) +Convert.ToString( TxtAmendNo.Text) + "/" + Convert.ToString( TxtAccYear.Text);
                    DRow1["ItemCode"] = Convert.ToString(FlexGrdPoSchAmd[CurrentRow, 1]);
                    if (Convert.ToString(GrdSchDt.Rows[i].Cells["ScheduleDate"].Value) != "")
                    {
                        DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchDt.Rows[i].Cells["ScheduleDate"].Value).ToString("dd/MM/yyyy");
                        //string date = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchDt.Rows[i].Cells["ScheduleDate"].Value).ToString("dd/MM/yyyy");
                    }
                    DRow1["ScheduleQty"] = Convert.ToString(GrdSchDt.Rows[i].Cells["Qty"].Value);
                    DRow1["Slno"] = Convert.ToInt16(i + 1);
                    DRow1["RowNo"] = Convert.ToInt16(FlexGrdPoSchAmd.Rows.Count.ToString());
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
           
        }

        private void InnerDataDel(DataTable DT1)
        {
              int Currentrow=FlexGrdPoSchAmd.Row;
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) +Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartNo = Convert.ToString(FlexGrdPoSchAmd[Currentrow,1]);
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData1.Rows[j - 1]["ItemCode"].ToString() == PartNo)
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                            j -= 1;
                        }
                        else
                        {
                            if ((DtData1.Rows[j - 1]["SubConPoSchAmdNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == PartNo))
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                            j -= 1;
                        }
                    }
                }
           
        }

        private void InnerDataDelF2(DataTable DT1, String PartNo)
        {

            string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["SubConPoSchAmdNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == PartNo))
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                         FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
           
        }


        private void FlexGrdSubconPOSch_Click(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdSubconPOSchAmd.MouseRow > 0)
                {
                    int currentrow = FlexGrdSubconPOSchAmd.Row;
                    if (currentrow >= 1)
                    {

                        if (Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 1]) != "" || Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 1]) != null)
                        {
                            if (FlexGrdSubconPOSchAmd.ColSel == 7)
                            {

                                SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtLocationCode.Text = Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 7]);
                                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                string sp = Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAmendNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable("SelectHd", sp);
                                DisplayDtTable("SelectDt", sp);
                                DisplayInner("SelectDtInner", sp);
                                TbCtrlSubConPOSch.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlSubConPOSch.Focus();
                                FlexGrdSubconPOSchAmd.Col = 1;
                            }
                            else if (FlexGrdSubconPOSchAmd.ColSel == 8)
                            {
                                if ((SW.ChkReverseData("This SC Purchase Order Schedule Amendment", "Tbl_SubConPoSchAmdHD", "ScheduleNo", Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 1]), "Status", "Approved", " SC Purchase Order Schedule Amendment Approval")) == false)
                                {
                                    return;
                                }
                                StrAction = "Delete";
                                SW.SetFunctionalrights("Purchase", "SubCon Po Schedule Amendment");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allowed", CompanyName);
                                    return;
                                }

                                {
                                    FlexGrdSubconPOSchAmd.Col = 1;
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {

                                        //   textreadonly(TxtLocationCode, TxtScCode, TxtPoNo, "add");
                                        CboMonth.SelectedIndex = 0 ;
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SubconSchAmdselect("Delete", Convert.ToString(FlexGrdSubconPOSchAmd[currentrow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "","","");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        FlexGrdSubconPOSchAmd.Col = 1;
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSAmdNo.Clear();
                                            FillGrid("Fill");
                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            FlexGrdPoSchAmd.Rows.Count = 1;
                                            GrdSchDt.Rows.Clear();
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            TxtSchNo.ReadOnly = true;
                                            FillGrid("Fill");
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            ///WaterMark();
                                            TxtSchNo.Focus();
                                            FlexGrdPoSchAmd.Rows.Count = 2;
                                            c1NumericEdit1.Value = "0.00";
                                            c1TextBox1.Value = "";
                                            int Row = FlexGrdPoSchAmd.Row;
                                            FlexGrdPoSchAmd[Row, 8] = "Click";
                                            if (FlexGrdSubconPOSchAmd.Rows.Count > 1)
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
                                    FlexGrdSubconPOSchAmd.Col = 1;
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




        private void FlexGrdPoSchAmd_Click(object sender, EventArgs e)
        {
            
            try
            {
                int currentrow = FlexGrdPoSchAmd.Row;
                if (Convert.ToString(FlexGrdPoSchAmd[currentrow, 1]) != string.Empty)
                {

                    if (FlexGrdPoSchAmd.ColSel == 9)
                    {
                        if (CboMonth.Text == "Select")
                        {
                            FlexGrdPoSchAmd.Col = 10;
                            MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                            CboMonth.Focus();

                        }
                        else
                        {
                            Monthcheck();
                           
                        }

                        if ((FlexGrdPoSchAmd.ColSel == 9) &&  (CboMonth.Text != "Select"))
                            {
                      
                              checkqty();

                               if (Convert.ToDouble(FlexGrdPoSchAmd[currentrow, 8]) != 0.00)
                                {
                                    TxtInnMatCode.Text = Convert.ToString(FlexGrdPoSchAmd[currentrow, 1]);
                                    TxtInnMatName.Text = Convert.ToString(FlexGrdPoSchAmd[currentrow, 3]);
                                    txtschqty.Text = Convert.ToString(FlexGrdPoSchAmd[currentrow, 8]);
                                    GrpInnSchedule.Width = 571;
                                    GrpInnSchedule.Height = 320;
                                    GrpInnSchedule.Left = (this.Width / 2) - (GrpInnSchedule.Width / 2);
                                    FlexGrdPoSchAmd.Visible = false;
                                    GrdSchDt.Visible = true;
                                    GrpInnSchedule.Visible = true;
                                    {
                                        if (BtnSubmit.Text == "&Submit")
                                        {
                                            if (DtData1.Rows.Count >= 1)
                                            {
                                                FillInnerGridNew(DtData1, "DtData1");
                                            }
                                        }
                                        else
                                        {
                                            if (DtData1.Rows.Count >= 1)
                                            {
                                                FillInnerGrid(DtData1, "DtData1");
                                            }
                                        }
                                        TotalSchQty();
                                    }

                                    Visiblefalse();
                                    groupBox1.Visible = false;
                                    groupBox2.Visible = false;
                                    groupBox3.Visible = false;
                                }
                               else
                               {
                                   FlexGrdPoSchAmd.Col = 10;
                                   MessageBox.Show("Enter Amendment Qty", SW.strCompanyName);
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
        }

        #region Pagination

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SubconSchAmdselect("Fill", "", "","","","",MdlAuto.StrAccYear,"","","","");
            int rowCount = dt.Rows.Count;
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
            if (FlexGrdSubconPOSchAmd.Rows.Count > 1)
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
            if (Convert.ToDouble(FlexGrdSubconPOSchAmd.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("");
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
            if (Convert.ToDouble(FlexGrdSubconPOSchAmd.Rows.Count) > 1)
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

        private void TxtSchNo_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("CustSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                 FrmV.ShowDialog(this);
            }
        }

        private void TxtSchNo_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                     FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            } e.Handled = true;
        }

        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CustSch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                 FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSchNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtRevisionNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
         //  CodeGen();
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {

            TxtSAmdNo.Clear();
            TxtSLocation.Clear();
            TxtsLocationName.Clear();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            //WaterMark();
            FillGrid("Fill");
            TxtSAmdNo.Focus();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSubConCode.Clear();
            TxtSubConName.Clear();
        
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
            FillGrid("");
            TxtPageNo_Validated("", e);
            TxtsLocationName.Clear();
            TxtSAmdNo.Clear();
            TxtSAmdNo.Focus();
        }

        private void FlexGrdPoSchAmd_Leave(object sender, EventArgs e)
        {

        }

        private void FlexGrdPoSchAmd_LeaveCell(object sender, EventArgs e)
        {
       checkqty();
           
        }

         private void checkqty()
            {

               Stringcheck();
            if (FlexGrdPoSchAmd.ColSel == 8)
            {
                for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
                {
                    Double ordqty = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 6]);
                    Double schqty = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 8]);
                    if (ordqty != 0)
                    {
                        if (schqty > ordqty)
                        {
                            MessageBox.Show("Amentment Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            FlexGrdPoSchAmd[i + 1, 8] = 0.00;
                            return;
                        }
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

                string PoDate = TxtAmendDate.Text.Substring(0, 2);
                int PoDateCon = Convert.ToInt32(PoDate);
                int PoDateInt = Convert.ToInt32(PoDateCon + 1);

                string date = Convert.ToString(PoDateCon) + "/" + Convert.ToString(Month) + "/" + TxtYear.Text;

                DateTime D1 = Convert.ToDateTime(TxtAmendDate.Text);
                DateTime D2 = Convert.ToDateTime(date);

                if (D1 > D2)
                {
                    MessageBox.Show("Month Should not lessthan SchAmendment Month");
                    CboMonth.SelectedIndex = 0;
                    CboMonth.Focus();
                    FlexGrdPoSchAmd.Col = 10;
                    return;
                }
            }
        }
        private void Emp1()
        {
            if (TxtSAmdNo.Text == "")
            {
                TxtSAmdNo.ForeColor = Color.Gray;
                TxtSAmdNo.Text = "Press F1 For Choose";
                this.TxtSAmdNo.Leave += new System.EventHandler(this.TxtPoNo1_Leave);
                this.TxtSAmdNo.Enter += new System.EventHandler(this.TxtPoNo1_Enter);
            }
            if (TxtSLocation.Text == "")
            {
                TxtSLocation.ForeColor = Color.Gray;
                TxtSLocation.Text = "Press F1 For Choose";
                this.TxtSLocation.Leave += new System.EventHandler(this.TxtSLocation_Leave);
                this.TxtSLocation.Enter += new System.EventHandler(this.TxtSLocation_Enter);

            }

        }
        private void WaterMark()
        {

            TxtSAmdNo.ForeColor = Color.Gray;
            TxtSAmdNo.Text = "Press F1 For Choose";
            this.TxtSAmdNo.Leave += new System.EventHandler(this.TxtPoNo1_Leave);
            this.TxtSAmdNo.Enter += new System.EventHandler(this.TxtPoNo1_Enter);
            TxtSLocation.ForeColor = Color.Gray;
            TxtSLocation.Text = "Press F1 For Choose";
            this.TxtSLocation.Leave += new System.EventHandler(this.TxtSLocation_Leave);
            this.TxtSLocation.Enter += new System.EventHandler(this.TxtSLocation_Enter);
        }


        
        private void Emp()
        {
            if (TxtSAmdNo.Text == "Press F1 For Choose")
            {
                TxtSAmdNo.Text = "";
            }
            if (TxtSLocation.Text == "Press F1 For Choose")
            {
                TxtSLocation.Text = "";
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Textchanged");
            Emp1();
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            /*if (TxtSLocation.Text.Length == 0)
            {
                TxtSLocation.Text = "Press F1 For Choose";
                TxtSLocation.ForeColor = Color.Gray;
            }*/
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            /*if (TxtSLocation.Text == "Press F1 For Choose")
            {
                TxtSLocation.Text = "";
                TxtSLocation.ForeColor = Color.Black;
            }*/
           
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            {
                TxtFrom.Text = "";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SchAmd2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
            FrmV.Show(this);
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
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
            Stringcheck();
            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;
          
            try
            {
                DTMain.Columns.Add(new DataColumn("SubConPoSchAmdNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));

                for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["SubConPoSchAmdNo"] = Convert.ToString(TxtLocationCode.Text+ TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim());
                    DRow1["ItemCode"] = Convert.ToString(FlexGrdPoSchAmd[i + 1, 1]);
                    DRow1["ScheduleQty"] = Convert.ToDouble(FlexGrdPoSchAmd[i + 1, 8]);
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["SubConPoSchAmdNo"].ToString() != ""  && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            var Results = from row in DtData1.AsEnumerable()
                                          where ((row.Field<string>("SubConPoSchAmdNo") == DTMain.Rows[i]["SubConPoSchAmdNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DtData1.AsEnumerable()
                                              where ((row.Field<string>("SubConPoSchAmdNo") == DTMain.Rows[i]["SubConPoSchAmdNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                                              group row by new { SchAmdNo = row.Field<string>("SubConPoSchAmdNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                                              select new
                                              {
                                                  SchAmdNo = grp.Key.SchAmdNo,
                                                  ItemCode = grp.Key.ItemCode,
                                                  ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("SubConPoSchAmdNo", typeof(string));
                                dt.Columns.Add("ItemCode", typeof(string));
                                dt.Columns.Add("ScheduleQty", typeof(double));

                                //foreach (var item in newSort)
                                //{
                                //    dt.Rows.Add(item.SchAmdNo,item.ItemCode, item.ScheduleQty);
                                //}

                                //if (DTMain.Rows[i]["ScheduleQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
                                //{
                                //    int k = i + 1;
                                //    MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                //    ChkQty = false;
                                //    return false;
                                //}

                            }
                            //else
                            //{
                            //    int k = i + 1;
                            //    MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //    ChkQty = false;
                            //    return false;
                            //}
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SchAmd2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SchAmd2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
            
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
      
            SW.FlexAllowNumeric(textBox1, e);
        
        }

        private void FlexGrdPoSchAmd_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGrdPoSchAmd.Cols[8].Editor = this.textBox1;
            FlexGrdPoSchAmd.Cols[11].Editor = this.textBox2;
        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdPoSchAmd.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdPoSchAmd[i + 1, 8]) == "")
                {
                    FlexGrdPoSchAmd[i + 1, 8] = "0.00";
                }


            }
        }

        private void FlexGrdPoSchAmd_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void FlexGrdSubconPOSchAmd_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdSubconPOSchAmd);
            FlexGrdSubconPOSchAmd.Select(1, 1);
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SchamItem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
            FrmV.Show(this);

        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SchamItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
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
                Callsearch("SchamItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            /*if (TxtItemName.Text.Length == 0)
            {
                TxtItemName.Text = "Press F1 For Choose";
                TxtItemName.ForeColor = Color.Gray;
            }*/
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
           /* if (TxtItemName.Text == "Press F1 For Choose")
            {
                TxtItemName.Text = "";
                TxtItemName.ForeColor = Color.Black;
            }*/
        }

        private void TxtSubConName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SchNamePo");
            SWOT_MFG.FrmViewNew FrmV= new FrmViewNew(this,"SubPoSchAmd");
            FrmV.Show(this);
        }

        private void TxtSubConName_Enter(object sender, EventArgs e)
        {
            /*if (TxtSubConName.Text == "Press F1 For Choose")
            {
                TxtSubConName.Text = "";
                TxtSubConName.ForeColor = Color.Black;
            }*/
        }

        private void TxtSubConName_KeyDown(object sender, KeyEventArgs e)
        {
           
            int KeyCode = (int)Keys.F1;
            if ((int)e.KeyCode == KeyCode)
            {
                Callsearch("SchNamePo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSubConName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SchNamePo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
                e.Handled = true ;
            }
        }

        private void TxtSubConName_Leave(object sender, EventArgs e)
        {
            /*if (TxtSubConName.Text.Length == 0)
            {
                TxtSubConName.Text = "Press F1 For Choose";
                TxtSubConName.ForeColor = Color.Gray;
            }*/
        }

        private void FlexGrdPoSchAmd_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdPoSchAmd.Row;
            int keyCode = (int)Keys.F1;
            //if (Convert.ToString(FlexGrdPoSch[FlexGrdPoSch.Row, FlexGrdPoSch.ColSel]) != "")
            //{
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdPoSchAmd.Rows.Count > 1)
                {

                    SW.C1RowDelete(FlexGrdPoSchAmd);
                    SW.SWRowHeaderNoComp(FlexGrdPoSchAmd);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {

                SW.C1RowInsert(FlexGrdPoSchAmd);
                SW.SWRowHeaderNoComp(FlexGrdPoSchAmd);

            }
            // }



            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGrdPoSchAmd.ColSel == 1)
                {
                    DataSet dt = new DataSet();
                    dt = BL.Purchasesettingscreenselectdt("SelectSCF1", "");
                    int row1 = dt.Tables[0].Rows.Count;
                    if (row1 > 0)
                    {
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemF1"]) == 1)
                        {
                            if (BtnSubmit.Text != "&Approve")
                            {
                                //Callsearch("PONOItem");
                                Callsearch("ScPONOITEM");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                                FrmV.ShowDialog(this);
                            }
                        }
                    }
                }
            }
        }

        private void FrmSubConPoSchAmd_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void FlexGrdPoSchAmd_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int selectedRows = FlexGrdPoSchAmd.Row;
            //if (FlexGrdPoSchAmd.ColSel == 1)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        DataSet dt = new DataSet();
            //        dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
            //        int row1 = dt.Tables[0].Rows.Count;
            //        if (row1 > 0)
            //        {
            //            if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
            //            {

            //                Callsearch("PONOItem");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSch");
            //                FrmV.ShowDialog(this);
            //            }
            //        }
            //    }
            //}
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void FlexGrdPoSchAmd_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdPoSchAmd.RowSel >= 1)
                {
                    if (FlexGrdPoSchAmd.MouseRow > 0)
                    {
                        if (FlexGrdPoSchAmd.ColSel == 1)
                        {
                            DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                                {
                                    if (BtnSubmit.Text != "&Approve")
                                    {
                                        Callsearch("ScPONOITEM");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                                        FrmV.ShowDialog(this);
                                    }
                                }
                            }
                        }
                    }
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

        private void TxtSchNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScheduleMonthEdit");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
            FrmV.ShowDialog(this);
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ScheduleMonthEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubPoSchAmd");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid("");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
        }

     
    }
}