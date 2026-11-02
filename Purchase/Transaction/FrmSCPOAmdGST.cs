using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data.OleDb;
using System.Windows.Forms;
using System.Net;
using System.Net.Mail;
using C1.Win.C1FlexGrid;
namespace SWOT_MFG
{
    public partial class FrmSCPOAmdGST : Form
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
        String StrAction, ErrorResult, Approveditem;
        string PreparedByEmail, ApprovedByEmail = "";
        Double NetMatCost = 0, OpCost = 0;
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow8;
        int _intInc_No;
        String PONO;
        String PONONew;
        DataSet DS = new DataSet();
        DataTable dt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData1 = new DataTable();
        string Approve = "";
        String FilePath = "";
        String UplodeFile = "";
        string FileExtension = "";
        string po;
        DataTable DtDataPOSch = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        public FrmSCPOAmdGST(string SCPOAmd = "")
        {
            new FormBorderizer(this.Controls);
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;

            TxtApprovalRemarks.Visible = false;
            lblApprovalRemarks.Visible = false;
            TxtRem.Enabled = true;
            ChkPreClose.Enabled = true;
            Watermark();

            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
            //lblAppStatus.Visible = false;
            //CmbStatus.Visible = false;
            lblAppBy.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;

            String SCPOBudget = "";
            SCPOBudget = SW.SWGet_Name("PurchaseIndentSupplier", "Tbl_PurchaseSettingScreen", "PurchaseIndentSupplier", "Yes");
            if (SCPOBudget == "Yes")
            {
                LblDept.Visible = true;
                TxtDepartCode.Visible = true;
                TxtDepartName.Visible = true;
                TxtBudgetCode.Visible = true;
                TxtBudjName.Visible = true;
                LblBudget.Visible = true;
            }
            else
            {
                LblDept.Visible = false;
                TxtDepartCode.Visible = false;
                TxtBudgetCode.Visible = false;
                TxtBudjName.Visible = false;
                LblBudget.Visible = false;
                TxtDepartName.Visible = false;
            }

            if (!String.IsNullOrEmpty(SCPOAmd))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                Approve = "1";
                TbCtrlSCPO.TabPages.Remove(Edit);
                string sp = (Convert.ToString(SCPOAmd));
                string[] sps;
                po = SCPOAmd;
                TxtLocCode.Text = SW.SWGet_Name("LocationCode", "Tbl_SubConPoAmdHd", "SubConPoAmdNo", SCPOAmd);
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                string[] no = sp.Split('/');
                TxtPurAmdNo.Text = no[0].Substring(no[0].Length - 4, 4);
                // TxtPurAmdNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                TxtPurAmdDate.Text = Convert.ToDateTime(SW.SWGet_Name("SubConPoAmdDate", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", sp)).ToString("dd/MM/yyyy");
                sps = sp.Split("/".ToCharArray());
                //TxtPurOrdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocCode.Text.ToString().Length));
                TxtAccYear.Text = sps[1];
                DisplaySubHeaderTable(SCPOAmd);
                DisplayAmdDtTable(SCPOAmd);
                DisplayAmdInnerTable(SCPOAmd, "SupSchedule");
                DisplaypoTermsCondition(SCPOAmd, "sELECTerms");
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                check();
                TotCalculation();
                //lblAppStatus.Visible = true;
                //CmbStatus.Visible = true;
                lblAppBy.Visible = true;
                TxtApprovedBy.Visible = true;
                // TbCtrlSCPO.Edit.Visible=
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                // CmbPOType.Text = SW.SWGet_Name("POType", "Tbl_POSupplierHd", "PoNo", PoNo);
                //lblAppHelp.Visible = true;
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

                TxtApprovalRemarks.Visible = true;
                lblApprovalRemarks.Visible = true;
                TxtRem.Enabled = false;
                ChkPreClose.Enabled = false;
            }

        }

        public void call()
        {
            //StrAction = "Update";
            //BtnSubmit.Text = "&Update";
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        private void check()
        {
            for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
            {

                
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 16]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 17]) == "")
                {
                GrdflxSCPOAmd[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 18]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 19]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 20]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 21]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 21] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 22]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 23]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 24]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 24] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 25]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 25] = "0.00";
                }

            }

        }

        private void FrmSCQuot_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            String SCPOBudget = "";
            SCPOBudget = SW.SWGet_Name("PurchaseIndentSupplier", "Tbl_PurchaseSettingScreen", "PurchaseIndentSupplier", "Yes");
            if (SCPOBudget == "Yes")
            {
                LblDept.Visible = true;
             
                TxtDepartName.Visible = true;
                TxtBudgetCode.Visible = true;
                TxtBudjName.Visible = true;
                LblBudget.Visible = true;
                CmbMonth.Visible = true;
            }
            else
            {
                LblDept.Visible = false;
               
                TxtBudgetCode.Visible = false;
                TxtBudjName.Visible = false;
                LblBudget.Visible = false;
                TxtDepartName.Visible = false;
                CmbMonth.Visible = false;
                LblMonth.Visible = false;
            }

            if (Approve != "1")
            {
                SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                SW.SWFormColor(this);
                //FillGrid();
                GrdflxSCPOAmd.Rows.Count = 1;
                SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
                SW.SWRowHeaderNo(GrdSCPoInn);
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
                int CurrentRow = GrdflxSCPOAmd.Row;

                txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.SWFormButtonStatus(this, "");

                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                ChkPreClose.Enabled = false;
                //PnlSC.Visible = false;
                Grpinner.Visible = false;
                Grpinner.SendToBack();
                DtData1.Columns.Add("SubConPoAmdNo", typeof(String));
                DtData1.Columns.Add("ItemCode", typeof(String));
                DtData1.Columns.Add("OperationCode", typeof(String));
                DtData1.Columns.Add("Qty", typeof(String));
                DtData1.Columns.Add("Rate", typeof(Double));
                DtData1.Columns.Add("AmendmentRate", typeof(Double));
                DtData1.Columns.Add("Amount", typeof(Double));
                DtData1.Columns.Add("OPAmount", typeof(Double));
                DtData1.Columns.Add("MaterialCost", typeof(String));
                DtData1.Columns.Add("AmdMaterialCost", typeof(String));
                DtData1.Columns.Add("MaterialAmount", typeof(String));
               
                DtData1.Columns.Add("Slno", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                DtData1.Columns.Add("ScrapReturn", typeof(String));
                DtData1.Columns.Add("UOM", typeof(String));
                TxtLocCode.Focus();
                //FillGrid();
                //if (GrdSSuppEnq.Rows.Count > 1)
                //{
                //    //CmbPageSize.SelectedIndex = 0;
                //    //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //}
                //FillGrid();
                GrdflxSCPOAmd.Cols[5].Editor = this.textBox1;
                GrdflxSCPOAmd.Cols[6].Editor = this.textBox2;
                GrdflxSCPOAmd.Cols[14].Editor = this.textBox4;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
                
                
            }
            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
        }

        private void FrmSCQuot_KeyPress(object sender, KeyPressEventArgs e)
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

        private void ChangeRecord(String StrAction)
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
        private void InsertTable1(String Type)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1105");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocCode.Text + "" + TxtPurAmdNo.Text + '/' + TxtAccYear.Text;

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
                //for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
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
                DRow1["docType"] = "1105";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = TxtNetamt.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1105");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                DRow1["C011_ID"] = "1105";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                //}
                SqlCommand cmd3;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                cmd3 = new SqlCommand("update Tbl_SubConPoAmdHD set ApprovalRemarks='" + TxtApprovalRemarks.Text + "' where SubConPoAmdNo='" + com1.ToString() + "'", con);
                cmd3.ExecuteNonQuery();
                con.Close();

                DtInsert1 = BL.DocApproval(DtAllocate1, Type, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    PreparedByEmail = "";
                    ApprovedByEmail = "";
                    if (Txtprepared.Text != "")
                    {
                        PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", Txtprepared.Text);
                    }

                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

                    if (StrAction == "Update" && CmbStatus.Text == "Approved")
                    {
                        if (PreparedByEmail == "" && ApprovedByEmail == "")
                        {
                            MessageBox.Show("No Email ID For send a Message", SW.strCompanyName);
                        }
                        else
                        {
                            LoadReport(CmbStatus.Text);
                        }

                    }
                    if (StrAction == "Update" && CmbStatus.Text == "Not Approved")
                    {
                        if (PreparedByEmail == "" && ApprovedByEmail == "")
                        {
                            MessageBox.Show("No Email ID For send a Message", SW.strCompanyName);
                        }
                        else
                        {
                            LoadReport(CmbStatus.Text);
                        }
                    }
                    //if ((BtnSubmit.Text == "&Update"))
                    //{
                    //    if (CmbStatus.Text != "Pending")
                    //    {
                    //        this.Refresh();
                    //        this.Close();
                    //        FrmSubContractorApproval WorkOrderAmdApp = new FrmSubContractorApproval();
                    //        WorkOrderAmdApp.Dock = DockStyle.None;
                    //        WorkOrderAmdApp.Location = new Point(1, 0);
                    //        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                    //        WorkOrderAmdApp.BringToFront();
                    //        WorkOrderAmdApp.Show();
                    //    }
                    //}
                    if (StrAction == "Update" && CmbStatus.Text == "Approved")
                    {
                        SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                        SW.SWFormButtonStatus(this, "Exit");
                    }
                    DtData1.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtDataPOSch.Rows.Clear();
                    GrdSCPoInn.Rows.Clear();
                    GrdflxSCPOAmd.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CmbFreight.SelectedIndex = -1;
                    CmbModeOfDis.SelectedIndex = -1;
                    SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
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
                if (TxtLocCode.Text != "")
                {
                    _intInc_No = SW.SWGetMaxCode("Tbl_SubConPoAmdHD", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                    TxtPurAmdNo.Text = Convert.ToString(string.Format("{0:D4}", _intInc_No));
                    TxtPurAmdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }
        #region Digit
        private void digit()
        {
            if (TxtNetamt.Text == "") TxtNetamt.Text = "0.00";
            if (TxtRoundAmt.Text == "") TxtRoundAmt.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtShPer.Text == "") TxtShPer.Text = "0.00";
            if (TxtShAmt.Text == "") TxtShAmt.Text = "0.00";
            if (TxtSerTaxPer.Text == "") TxtSerTaxPer.Text = "0.00";
            if (TxtSerTaxAmt.Text == "") TxtSerTaxAmt.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtVatPer.Text == "") TxtVatPer.Text = "0.00";
            if (TxtVatAmt.Text == "") TxtVatAmt.Text = "0.00";
        }
        #endregion

        #region CalculateNetTotal
        private void CalculateNetTotal()
        {
            Stringcheck();
            digit();

            if (OpCost > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtSerTaxPer.Text != "")
                {
                    Double TaxPer = Convert.ToDouble(TxtSerTaxPer.Text);
                    Double Tax = TaxPer * ((OpCost / 100));
                    TxtSerTaxAmt.Text = STCOM.STRndFormatNo(Tax, 2).ToString();
                }
                if (TxtCessPer.Text != "")
                {
                    float Cessper = float.Parse(TxtCessPer.Text);
                    Double CessAmt = Cessper * ((OpCost / 100));
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtShPer.Text != "")
                {
                    float SHper = float.Parse(TxtShPer.Text);
                    Double ShAmt = SHper * ((OpCost / 100));
                    TxtShAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShAmt.Text)+Convert.ToDouble(TxtTaxTotal.Text));
                TxtNetamt.Text = NetAmt.ToString();
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();

            }
            else
            {
                digit();
            }
            if (NetMatCost > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtVatPer.Text != "")
                {
                    Double TaxPer = Convert.ToDouble(TxtVatPer.Text);
                    Double Tax = TaxPer * ((NetMatCost / 100));
                    TxtVatAmt.Text = STCOM.STRndFormatNo(Tax, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShAmt.Text) + Convert.ToDouble(TxtVatAmt.Text) + Convert.ToDouble(TxtTaxTotal.Text));
                TxtNetamt.Text = NetAmt.ToString();
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            //else
            //{
            //    TxtVatPer.Text = "0.00";
            //    TxtVatAmt.Text = "0.00";
            //}


            //if (Convert.ToDouble(TxtSubTotal.Text) > 0)
            //{
            //    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
            //    if (TxtSerTaxPer.Text != "")
            //    {
            //        Double TaxPer = Convert.ToDouble(TxtSerTaxPer.Text);
            //        Double Tax = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) / 100));
            //        TxtSerTaxAmt.Text = STCOM.STRndFormatNo(Tax, 2).ToString();
            //    }
            //    if (TxtCessPer.Text != "")
            //    {
            //        float Cessper = float.Parse(TxtCessPer.Text);
            //        Double CessAmt = Cessper * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
            //        TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
            //    }
            //    if (TxtShPer.Text != "")
            //    {
            //        float SHper = float.Parse(TxtShPer.Text);
            //        Double ShAmt = SHper * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
            //        TxtShAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
            //    }
            //    Double NetAmt;
            //    NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShAmt.Text));
            //    TxtNetamt.Text = NetAmt.ToString();
            //    TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            //}
            //else
            //{
            //    TxtCessAmt.Text = "0.00";
            //    TxtShAmt.Text = "0.00";
            //    TxtSerTaxAmt.Text = "0.00";
            //    TxtRoundAmt.Text = "0.00";
            //    TxtNetamt.Text = "0.00";
            //    TxtSubTotal.Text = "0.00";
            //}
        }
        #endregion

        private void TxtboxClear()
        {
            TxtCessPer.Clear();
            TxtCessAmt.Clear();
            TxtNetamt.Clear();
            TxtSubTotal.Clear();
            TxtRoundAmt.Clear();
            TxtShAmt.Clear();
            TxtShPer.Clear();
            TxtSerTaxAmt.Clear();
            TxtSerTaxPer.Clear();
            TxtVatAmt.Clear();
            TxtVatPer.Clear();
        }

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SubConPoAmdNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmendmentQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmendmentAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatAmount", typeof(String)));

            DtData.Columns.Add(new DataColumn("TaxPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UTGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("UTGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("EffectiveDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Slno", typeof(int)));
            DtData.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DrawingPath", typeof(String)));
            Approveditem = "";
            for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SubConPoAmdNo"] = Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 1]);
                DRow["Qty"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 4]);
                DRow["AmendmentQty"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 5]);
                DRow["UOM"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 7]);
                DRow["AmendmentAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 8]);
                DRow["OpAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 9]);
                DRow["MatAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 10]);

                DRow["TaxPer"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 16]);
                DRow["CGSTPer"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 17]);
                DRow["CGSTAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 18]);
                DRow["SGSTPer"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 19]);
                DRow["SGSTAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 20]);
                DRow["IGSTPer"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 21]);
                DRow["IGSTAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 22]);
                DRow["UTGSTPer"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 23]);
                DRow["UTGSTAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 24]);
                DRow["NetAmount"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 25]);

                DRow["Remarks"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 26]);

                String date = Convert.ToString(Convert.ToString(GrdflxSCPOAmd[i + 1, 27]));
                if (date != "" && date != "01/01/0001 00:00:00")
                {
                    DRow["EffectiveDate"] = (Convert.ToDateTime(GrdflxSCPOAmd[i + 1, 27]).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["EffectiveDate"] = "";
                }
                DRow["Slno"] = Convert.ToInt32(i + 1);
                DRow["DrawingNo"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 28]);
                DRow["DrawingPath"] = Convert.ToString(GrdflxSCPOAmd[i + 1, 31]);
                Approveditem = Approveditem + "Item " + " " + Convert.ToInt16(i + 1) + ":" + " " + Convert.ToString(GrdflxSCPOAmd[i + 1, 1]) + "  " + "----> " + Convert.ToString(GrdflxSCPOAmd[i + 1, 3]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;

            String RoundAmtWords = "";
            if (TxtRoundAmt.Text != "0.00")
            {
                RoundAmtWords = SW.SWAmtToWord(TxtRoundAmt.Text);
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
            String sChkScheduleFlag;
            if (ChkSchedule.Checked == true)
            {
                sChkScheduleFlag = "1";
            }
            else
            {
                sChkScheduleFlag = "0";
            }

            int PreClose = 0;
            if (ChkPreClose.Checked == true)
            {
                PreClose = 1;
            }
            int CheckReason = 0;
            if (chkReason.Checked == true)
            {
                CheckReason = 1;
            }
            else
            {
                CheckReason = 0;
            }
            if (chkReason.Checked == true)
            {
                txtReason.Visible = true;
                
            }
            else
            {
                txtReason.Visible = false;
                
            }
            if (chkReason.Checked == true && txtReason.Text == "")
            {
                MessageBox.Show(" Reason Should Be Must", SW.strCompanyName);
                txtReason.Focus();
                return;
            }

           // DataTable DtDataPOSchNew = new DataTable();
            //DtDataPOSchNew = BL.SelectPoAmdInner(PONONew, Type, DtAllocate1);
            //DtAllocatesch = DtData1;
            //DtAllocate1 = DtDataPOSchNew;
            DtAllocate6 = DtData7;
            DtInsert = BL.SubContPoAmd1GST(Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text), TxtAccYear.Text, Convert.ToInt32(TxtPurAmdNo.Text), TxtPurAmdDate.Text, (Convert.ToString(TxtLocCode.Text  + TxtPurOrdNo.Text + "/" + TxtAccyr.Text)),
             TxtDueDate.Text, TxtRevisionNo.Text, sChkOpenFlag.ToString(), sChkScheduleFlag.ToString(), TxtConctPerson.Text, txServicetaxCode.Text, TxtSerTaxPer.Text, TxtSerTaxAmt.Text,
            TxtCessPer.Text, TxtCessAmt.Text, TxtShPer.Text, TxtShAmt.Text, TxtDelivery.Text, TxtTerms.Text, CmbModeOfDis.Text, TxtSubTotal.Text, TxtNetamt.Text, TxtRemarks.Text,
             MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, TxtLocCode.Text, CmbFreight.Text, PreClose, TxtRem.Text, CmbStatus.Text, TxtApprovedBy.Text
             , TxtVatCode.Text, TxtVatName.Text, TxtVatPer.Text, TxtVatAmt.Text, TxtEffDate.Text, TxtValidupto.Text, TxtCGST.Text, TxtSGST.Text, TxtIGST.Text, DtAllocate6,
             TxtBudgetCode.Text, TxtBudjName.Text, TxtDepartCode.Text, CmbMonth.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, CheckReason, txtReason.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text));
                if (ApprovedPoPrint == "Yes")
                {
                    if (PONOApproved == "Approved")
                    {
                        if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text) + "')", "", "", "", 0, "");
                            frmrep.Show();
                        }
                    }
                }
                else
                {
                    if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text) + "')", "", "", "", 0, "");
                        frmrep.Show();
                    }
                }

                PreparedByEmail = "";
                ApprovedByEmail = "";
                if (Txtprepared.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", Txtprepared.Text);
                }

                ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

                //if (StrAction == "Update" && CmbStatus.Text == "Approved")
                //{
                //    if (PreparedByEmail == "" && ApprovedByEmail == "")
                //    {
                //        MessageBox.Show("No Email ID For send a Message", SW.strCompanyName);
                //    }
                //    else
                //    {
                //        LoadReport(CmbStatus.Text);
                //    }

                //}
                //if (StrAction == "Update" && CmbStatus.Text == "Not Approved")
                //{
                //    if (PreparedByEmail == "" && ApprovedByEmail == "")
                //    {
                //        MessageBox.Show("No Email ID For send a Message", SW.strCompanyName);
                //    }
                //    else
                //    {
                //        LoadReport(CmbStatus.Text);
                //    }
                //}
                if ((BtnSubmit.Text == "&Update"))
                {
                    if (CmbStatus.Text != "Pending")
                    {
                        this.Refresh();
                        this.Close();
                        FrmSubContractorApproval WorkOrderAmdApp = new FrmSubContractorApproval();
                        WorkOrderAmdApp.Dock = DockStyle.None;
                        WorkOrderAmdApp.Location = new Point(1, 0);
                        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                        WorkOrderAmdApp.BringToFront();
                        WorkOrderAmdApp.Show();
                    }
                }
                if (StrAction == "Update" && CmbStatus.Text == "Approved")
                {
                    SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                    SW.SWFormButtonStatus(this, "Exit");
                }
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData7.Rows.Clear();
                DtDataPOSch.Rows.Clear();
                GrdSCPoInn.Rows.Clear();
                GrdflxSCPOAmd.Rows.Count = 1;
                GrdTax.Rows.Count = 1;
                GrdTax.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                CmbFreight.SelectedIndex = -1;
                CmbModeOfDis.SelectedIndex = -1;
                SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtPurOrdNo.ReadOnly = true;
                txtServiceTaxName.Clear();
                txServicetaxCode.Clear();
                TxtSerTaxPer.Clear();
                TxtSerTaxAmt.Clear();
                TxtCessPer.Clear();
                TxtCessAmt.Clear();
                TxtShPer.Clear();
                TxtShAmt.Clear();
                TxtVatName.Clear();
                TxtVatPer.Clear();
                TxtVatCode.Clear();
                TxtVatAmt.Clear();
                TxtPurOrdNo.Focus();

                ChkPreClose.Checked = false;
                //ChkPreClose.Visible = false;
                CodeGen();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Purchase Order is" + " " + status + "" + Environment.NewLine;
            string PoAmdNo = Environment.NewLine + "PO Amendment No :" + " " + TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text + "" + Environment.NewLine;
            string PONo = Environment.NewLine + "PO No :" + " " + TxtPurOrdNo.Text + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Subcontractor Name :" + " " + TxtSubContName.Text + "" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "SUBCONTRACTOR PURCHASE ORDER AMENDMENT APPROVAL ";
            mail.Body = Msg + PoAmdNo + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
            if (PreparedByEmail != "")
            {
                mail.CC.Add(PreparedByEmail);
            }
            if (ApprovedByEmail != "")
            {
                mail.CC.Add(ApprovedByEmail);
            }

            mail.CC.Add("Sivalingam.m@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Sivalingam.m@swottech.in", "lingamsiva");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }

        #region CallSearch
        public void Callsearch(string _strOpt)
        {
            int selectedRow = GrdflxSCPOAmd.Row;
            switch (_strOpt)
            {
                case "PurOrd":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDSC", "PurOrd", TxtLocCode.Text, "", "", "", "", "", "", "", "");
                    break;

                case "SCEnqDt":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCENQDT", "SCEnqDt", TxtSubContCode.Text, "", "", "", "", "", "", "", "");
                    break;

                case "SCPo":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDPO", "SCPo", MdlAuto.StrAccYear, TxtSSCCode.Text, TxtSSCAmdNo.Text, TxtItemCode.Text, txtFrom.Text, txtTo.Text, TxtSLoccode.Text, "", "");
                    break;

                case "SCCode":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDSCCODE", "SCCode", MdlAuto.StrAccYear, TxtSSCPoNo.Text, TxtSSCAmdNo.Text, TxtItemCode.Text, txtFrom.Text, txtTo.Text, TxtSLoccode.Text, "", "");
                    break;

                case "ItemCode":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDITEM", "ItemCode", MdlAuto.StrAccYear, TxtSSCCode.Text, TxtSSCAmdNo.Text, TxtSSCPoNo.Text, txtFrom.Text, txtTo.Text, TxtSLoccode.Text, "", "");
                    break;

                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "SLocation":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDELOCATION", "SLocation", MdlAuto.StrAccYear, TxtSSCCode.Text, TxtItemCode.Text, TxtSSCPoNo.Text, txtFrom.Text, txtTo.Text, TxtSSCAmdNo.Text, "", "");
                    break;
                case "Terms":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTerms", "Terms", "", "", "", "", "", "", "", "", "");

                    break;

                case "AmendSCNo":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOAMDSCPOAMD", "AmendSCNo", MdlAuto.StrAccYear, TxtSSCCode.Text, TxtItemCode.Text, TxtSSCPoNo.Text, txtFrom.Text, txtTo.Text, TxtSLoccode.Text, "", "");
                    break;

                case "SubContractor":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSUBCONTRACTOR", "SubContractor", "", "", "", "", "", "", "", "", "");
                    break;

                case "SCVsOp":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCVSOP", "SCVsOp", Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]), TxtSubContCode.Text, "", "", "", "", "", "", "");
                    break;


                case "ServiceTax":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSERVICETAX", "ServiceTax", "", "", "", "", "", "", "", "", "");
                    break;
                case "TermsNew":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTermsNew", "TermsNew", "", "", "", "", "", "", "", "", "");
                    break;
                case "Department":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                    break;
                case "Scpobudget":

                    SW.SWComSearch("PurchaseCallSearch", "SCPOBUDGET", "Scpobudget", TxtDepartCode.Text, CmbMonth.Text, "", "", "", "", "", "", "");
                    break;
            }
        }

        #endregion

        #region Showrecords

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SCPo":
                    TxtSSCPoNo.Text = FrmViewNew.listvar;
                    break;

                case "Department":
                    TxtDepartCode.Text = FrmViewNew.listvar;
                    TxtDepartName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Scpobudget":
                    TxtBudgetCode.Text = FrmViewNew.listvar;
                    TxtBudjName.Text = FrmViewNew.ListSubVar;
                    break;

                case "SCCode":
                    TxtSSCCode.Text = FrmViewNew.listvar;
                    break;

                case "ItemCode":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    break;

                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                    if (TxtSubContCode.Text != "")
                    {
                        MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                    }
                    break;

                case "SLocation":
                    TxtSLoccode.Text = FrmViewNew.listvar;
                    TxtSLocName.Text = FrmViewNew.ListSubVar;
                    TxtPurAmdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    break;
                case "Terms":
                    int RowCount1 = FlxGrdCustItemMap.Rows.Count;
                    if ((FlxGrdCustItemMap.Row + 1) == RowCount1)
                    {
                        
                        if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                        {
                        RowCount1 = FlxGrdCustItemMap.Rows.Count;
                        FlxGrdCustItemMap[RowCount1 - 1, 1] = FrmViewNew.listvar;
                        FlxGrdCustItemMap[RowCount1 - 1, 2] = FrmViewNew.ListSubVar;
                        }

                        else
                        {
                            MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                        int selectRow1 = FlxGrdCustItemMap.Row;
                        if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                        {
                            FlxGrdCustItemMap[selectRow1, 1] = FrmViewNew.listvar;
                            FlxGrdCustItemMap[selectRow1, 2] = FrmViewNew.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    break;
                case "TermsNew":

                    TxtTermstype.Text = FrmViewNew.listvar;
                    DataTable dtnew = new DataTable();
                    dtnew = BL.SelectOpeamd(TxtTermstype.Text, "", "", "", "", MdlAuto.StrAccYear, "SeleteTermsType", "", "", "", "", "");
                    int rowew = dtnew.Rows.Count;
                    FlxGrdCustItemMap.Rows.Count = 1;
                    if (rowew > 0)
                    {
                        for (int i = 0; i < rowew; i++)
                        {
                            FlxGrdCustItemMap.Rows.Add();
                            FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 1] = dtnew.Rows[i]["TermsCondition"].ToString();
                            FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 2] = dtnew.Rows[i]["ID"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                        FlxGrdCustItemMap.Rows.Count = 1;
                        FlxGrdCustItemMap.Rows.Count = 2;
                    }
                    break;

                case "AmendSCNo":
                    TxtSSCAmdNo.Text = FrmViewNew.listvar;
                    break;

                case "PurOrd":
                    GrdflxSCPOAmd.Rows.Count = 1;
                    string sp = (Convert.ToString(FrmViewNew.listvar));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtPurOrdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocCode.Text.ToString().Length));
                    //TxtPurOrdNo.Text = FrmViewNew.listvar;
                    TxtAccyr.Text = sps[1];
                    TxtPurOrdDate.Text = FrmViewNew.ListSubVar;
                    TxtSubContCode.Text = FrmViewNew.ListSubVar1;
                    TxtSubContName.Text = FrmViewNew.ListSubVar2;
                     if (TxtLocCode.Text != "")
                        {
                        MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        }
                        if (TxtSubContCode.Text != "")
                        {
                            MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                        }
                        //if (string.IsNullOrEmpty(MdlAuto.LState) || string.IsNullOrEmpty(MdlAuto.VState))
                        //{
                        //    SWOT_MFG.FrmGSTPopUp FrmV = new SWOT_MFG.FrmGSTPopUp();
                        //    FrmV.ShowDialog(this);
                        //}
                    PONO = FrmViewNew.listvar;
                    int RevNo = SW.SWGetMaxCode("Tbl_SubConPoAmdHD", "RevisionNo", "", "PONO", sp, "");
                    TxtRevisionNo.Text = RevNo.ToString();
                    if (StrAction == "Save")
                    {
                        CodeGen();
                    }
                    DisplayHeaderTable(FrmViewNew.listvar);
                    DisplayDtTable(FrmViewNew.listvar);
                    DisplayInnerTable(FrmViewNew.listvar, "SupPOSchedule");
                    if (ChkOrder.Checked == true)
                    {
                        for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
                        {
                            GrdflxSCPOAmd[i + 1, 5] = "0.00";
                            textBox1.ReadOnly = true;
                            GrdflxSCPOAmd.Cols[5].AllowEditing = false;
                        }
                        GrdSCPoInn.Columns[2].ReadOnly = true;
                        TotCalculation();
                        //ChkSchedule.Checked = true;
                    }
                    else
                    {
                        for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
                        {
                            textBox1.ReadOnly = false;
                            GrdflxSCPOAmd.Cols[5].AllowEditing = true;
                        }
                        TotCalculation();
                        //ChkSchedule.Checked = false;
                    }

                    break;
                case "SCEnqDt":

                    int RowCount = GrdflxSCPOAmd.Rows.Count;
                    if (SW.SWFlexGridCheckReapted(GrdflxSCPOAmd, FrmViewNew.listvar, 1))
                    {
                        //GrdflxSCPOAmd.Rows.Add();
                        GrdflxSCPOAmd[RowCount - 1, 1] = FrmViewNew.listvar;
                        GrdflxSCPOAmd[RowCount - 1, 2] = FrmViewNew.ListSubVar2;
                        GrdflxSCPOAmd[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                        //GrdflxSCPOAmd[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                        GrdflxSCPOAmd[RowCount - 1, 7] = FrmViewNew.ListSubVar1;
                        GrdflxSCPOAmd[RowCount - 1, 16] = FrmViewNew.ListSubVar4;

                        GrdflxSCPOAmd[RowCount - 1, 27] = TxtEffDate.Text;

                    }
                    else
                    {
                        MessageBox.Show("This Product Code Is Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
                    break;

                case "SubContractor":
                    TxtSubContCode.Text = FrmViewNew.listvar;
                    TxtSubContName.Text = FrmViewNew.ListSubVar;
                    break;

                case "ServiceTax":
                    txServicetaxCode.Text = FrmViewNew.listvar;
                    txtServiceTaxName.Text = FrmViewNew.ListSubVar;

                    DataTable dt = BL.SelectOpe(txServicetaxCode.Text, "", "", "", "", "", "ServiceTax", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSerTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeExcise.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameExcise.Text = dt.Rows[0]["SDescription1"].ToString();

                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtLedgeCodeCess.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtLedgeNameCess.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgeCodeShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtLedgeNameShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "SCVsOp":

                    if (SW.SWGridCheckReapted(GrdSCPoInn, FrmViewNew.listvar, 0))
                    {
                        int selectedRow = GrdflxSCPOAmd.Row;
                        GrdSCPoInn.Rows.Add();
                        RowCount = GrdSCPoInn.RowCount;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[2].Value = Convert.ToString(GrdflxSCPOAmd[selectedRow, 5]);
                        GrdSCPoInn.Rows[RowCount - 2].Cells[3].Value = FrmViewNew.ListSubVar1;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[4].Value = FrmViewNew.ListSubVar1;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[11].Value = FrmViewNew.ListSubVar2;
                        GrdSCPoInn.Rows[RowCount - 1].Cells[0].Selected = true;
                        GrdSCPoInn.CurrentCell = GrdSCPoInn.Rows[RowCount - 1].Cells[0];
                    }
                    else
                    {
                        MessageBox.Show("This Opearation Code Already Exist", SW.strCompanyName);
                    }
                    break;
            }
        }
        #endregion

        #region CallsearchFill Header
        public void DisplayHeaderTable(String PONo)
        {
            // int selectedRow = GrdSSuppEnq.Row;
            DataSet DS = new DataSet();
            if (Approve != "1")
            {
                po = (Convert.ToString(FrmViewNew.listvar));
            }
            DS = BL.SelectOpe1amd(po, "", "", "", "", "", "SelectHdPo", "", "", "", "", "");
            if (DS.Tables[0].Rows.Count > 0)
            {
                string[] no = po.Split('/');

                TxtPurOrdNo.Text = no[0].Substring(no[0].Length - 8, 8);



                if (Convert.ToString(DS.Tables[0].Rows[0]["PODt"]) == "")
                {
                    TxtPurOrdDate.Text = "";
                }
                else
                {
                    TxtPurOrdDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["PODt"]).ToString("dd/MM/yyyy");
                }
                TxtQuotNo.Text = DS.Tables[0].Rows[0]["QuotNo"].ToString();
                TxtAccYear.Text = DS.Tables[0].Rows[0]["Accyr"].ToString();

                TxtSubContCode.Text = DS.Tables[0].Rows[0]["SCCode"].ToString();
                TxtSubContName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                if (DS.Tables[0].Rows[0]["DueDt"].ToString() == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DueDt"]).ToString("dd/MM/yyyy");
                }
                TxtConctPerson.Text = DS.Tables[0].Rows[0]["ContactPerson"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["OpenOrder"]).ToString() == "1")
                {
                    ChkOrder.Checked = true;
                }
                else
                {
                    ChkOrder.Checked = false;
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["Schedule"]).ToString() == "1")
                {
                    ChkSchedule.Checked = true;
                }
                else
                {
                    ChkSchedule.Checked = false;
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["PoClose"]) == "1")
                {
                    ChkPreClose.Checked = true;
                }
                else
                {
                    ChkPreClose.Checked = false;
                }
                TxtSerTaxPer.Text = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                TxtSerTaxAmt.Text = DS.Tables[0].Rows[0]["TaxAmt"].ToString();
                TxtCessPer.Text = DS.Tables[0].Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = DS.Tables[0].Rows[0]["CessAmt"].ToString();
                TxtShPer.Text = DS.Tables[0].Rows[0]["ShPer"].ToString();
                TxtShAmt.Text = DS.Tables[0].Rows[0]["ShAmt"].ToString();
                TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                TxtTerms.Text = DS.Tables[0].Rows[0]["Terms"].ToString();
                TxtDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                TxtPayment.Text = DS.Tables[0].Rows[0]["Payment"].ToString();
                TxtSubTotal.Text = DS.Tables[0].Rows[0]["GrandTotal"].ToString();
                TxtNetamt.Text = DS.Tables[0].Rows[0]["NetAmount"].ToString();
                TxtRoundAmt.Text = DS.Tables[0].Rows[0]["RoundAmount"].ToString();
                TxtLocCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                txtServiceTaxName.Text = DS.Tables[0].Rows[0]["Description"].ToString();
                txServicetaxCode.Text = DS.Tables[0].Rows[0]["Code"].ToString();
                txtAmtWords.Text = DS.Tables[0].Rows[0]["AmountInWord"].ToString();
                CmbFreight.Text = DS.Tables[0].Rows[0]["Fright"].ToString();
                CmbModeOfDis.Text = DS.Tables[0].Rows[0]["DespatchMode"].ToString();
                TxtVatCode.Text = DS.Tables[0].Rows[0]["VatCode"].ToString();
                TxtVatName.Text = DS.Tables[0].Rows[0]["VatDescription"].ToString();
                TxtVatPer.Text = DS.Tables[0].Rows[0]["VatPer"].ToString();
                TxtVatAmt.Text = DS.Tables[0].Rows[0]["VatAmount"].ToString();
                if (DS.Tables[0].Rows[0]["EffectiveDate"].ToString() == "")
                {
                    TxtEffDate.Text = "";
                }
                else
                {
                    TxtEffDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy");
                }

                if (DS.Tables[0].Rows[0]["Valid"].ToString() == "")
                {
                    TxtValidupto.Text = "";
                }
                else
                {
                    TxtValidupto.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["Valid"]).ToString("dd/MM/yyyy");
                }
                if (TxtLocCode.Text != "")
                {
                    MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                }
                if (TxtSubContCode.Text != "")
                {
                    MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                }

                //CmbMonth.Text = DS.Tables[0].Rows[0]["BudgetMonth"].ToString();
                TxtBudgetCode.Text = DS.Tables[0].Rows[0]["BudgetCode"].ToString();
                TxtBudjName.Text = SW.SWGet_Name("AccName", "Tbl_BudgetProposalDt", "AccCode", DS.Tables[0].Rows[0]["BudgetCode"].ToString());
                TxtDepartCode.Text = DS.Tables[0].Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                TxtSupRefNo.Text = DS.Tables[0].Rows[0]["ScRefCode"].ToString();
                if (DS.Tables[0].Rows[0]["ScRefDate"].ToString() == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ScRefDate"]).ToString("dd/MM/yyyy");
                }
            
        }
        }
        #endregion

        #region EditFillheader
        public void DisplaySubHeaderTable(String PONo)
        {
            string AmdPo = "";
            int selectedRow = GrdSSuppEnq.Row;
            DataSet DS = new DataSet();
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSSuppEnq[selectedRow, 3]);
                AmdPo = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                PONONew = Convert.ToString(GrdSSuppEnq[selectedRow, 3]);
            }
            else
            {
                AmdPo = PONo;
                po = SW.SWGet_Name("PONo", "Tbl_SubConPoAmdHd", "SubConPoAmdNo", AmdPo);
                PONONew = po;
            }
            DS = BL.SelectOpe1amd(AmdPo, "", "", "", "", "", "SelectHd", "", "", "", "", "");
            if (DS.Tables[0].Rows.Count > 0)
            {
                string[] no = po.Split('/');

                TxtPurOrdNo.Text = no[0].Substring(no[0].Length - 8, 8);

                if (Approve != "1")
                {
                    TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PoNo", Convert.ToString(GrdSSuppEnq[selectedRow, 3]))).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PoNo", po)).ToString("dd/MM/yyyy");
                }
                TxtRevisionNo.Text = DS.Tables[0].Rows[0]["RevisionNo"].ToString();
                TxtAccyr.Text = no[1];
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtLocCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                string GetPo = DS.Tables[0].Rows[0]["PONO"].ToString();
                TxtSubContCode.Text = SW.SWGet_Name("SCCode", "Tbl_SCPOHd", "PONo", GetPo);
                TxtSubContName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                if (DS.Tables[0].Rows[0]["DueDate"].ToString() == "" || DS.Tables[0].Rows[0]["DueDate"].ToString() == "01/01/1900 00:00:00")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DueDate"]).ToString("dd/MM/yyyy");
                }
                TxtConctPerson.Text = DS.Tables[0].Rows[0]["ContactPerson"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["OpenPO"]).ToString() == "1")
                {
                    ChkOrder.Checked = true;
                }
                else
                {
                    ChkOrder.Checked = false;
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["WithSchedule"]).ToString() == "1")
                {
                    ChkSchedule.Checked = true;
                }
                else
                {
                    ChkSchedule.Checked = false;
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["Reason"]).ToString() == "1")
                {
                    chkReason.Checked = true;
                    txtReason.Visible = true;
                    txtReason.Text = DS.Tables[0].Rows[0]["ValidReason"].ToString();
                }
                else
                {
                    chkReason.Checked = false;
                    txtReason.Visible = false;
                }

                txServicetaxCode.Text = DS.Tables[0].Rows[0]["TaxDescription"].ToString();
                txtServiceTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txServicetaxCode.Text);
                TxtSerTaxPer.Text = DS.Tables[0].Rows[0]["ServiceTaxPer"].ToString();
                TxtSerTaxAmt.Text = DS.Tables[0].Rows[0]["ServiceTaxAmt"].ToString();
                TxtCessPer.Text = DS.Tables[0].Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = DS.Tables[0].Rows[0]["CessAmt"].ToString();
                TxtShPer.Text = DS.Tables[0].Rows[0]["SHCessPer"].ToString();
                TxtShAmt.Text = DS.Tables[0].Rows[0]["SHCessAmt"].ToString();
                TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                TxtTerms.Text = DS.Tables[0].Rows[0]["PaymentTerms"].ToString();
                TxtDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                TxtSubTotal.Text = DS.Tables[0].Rows[0]["SubTotal"].ToString();
                TxtNetamt.Text = DS.Tables[0].Rows[0]["NetAmount"].ToString();
                TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                CmbFreight.Text = DS.Tables[0].Rows[0]["Freight"].ToString();
                CmbModeOfDis.Text = DS.Tables[0].Rows[0]["ModeOfDespatch"].ToString();
                TxtVatCode.Text = DS.Tables[0].Rows[0]["VatCode"].ToString();
                TxtVatPer.Text = DS.Tables[0].Rows[0]["VatPer"].ToString();
                TxtVatAmt.Text = DS.Tables[0].Rows[0]["VatAmount"].ToString();
                TxtVatName.Text = DS.Tables[0].Rows[0]["VatDescription"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["PoClose"]) == "1")
                {
                    ChkPreClose.Checked = true;
                }
                else
                {
                    ChkPreClose.Checked = false;
                }
                string PreparedBy = DS.Tables[0].Rows[0]["UserId"].ToString();
                string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                if (EmpCode != "")
                {
                    Txtprepared.Text = EmpCode;
                }
                else
                {
                    Txtprepared.Text = "";
                }
                TxtRem.Text = DS.Tables[0].Rows[0]["CloseRemarks"].ToString();
                if (DS.Tables[0].Rows[0]["Status"].ToString() == "")
                    CmbStatus.Text = "Pending";
                else
                    CmbStatus.Text = DS.Tables[0].Rows[0]["Status"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffDate.Text = "";
                }
                else
                {
                    TxtEffDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["Valid"]) == "")
                {
                    TxtValidupto.Text = "";
                }
                else
                {
                    TxtValidupto.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["Valid"]).ToString("dd/MM/yyyy");
                }
                if (TxtLocCode.Text != "")
                {
                    MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                }
                if (TxtSubContCode.Text != "")
                {
                    MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubContCode.Text);
                }
                CmbMonth.Text = DS.Tables[0].Rows[0]["BudgetMonth"].ToString();
                TxtBudgetCode.Text = DS.Tables[0].Rows[0]["BudgetCode"].ToString();
                TxtBudjName.Text = SW.SWGet_Name("AccName", "Tbl_BudgetProposalDt", "AccCode", DS.Tables[0].Rows[0]["BudgetCode"].ToString());
                TxtDepartCode.Text = DS.Tables[0].Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                TxtSupRefNo.Text = DS.Tables[0].Rows[0]["ScRefCode"].ToString();
                if (DS.Tables[0].Rows[0]["ScRefDate"].ToString() == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ScRefDate"]).ToString("dd/MM/yyyy");
                }
            }
        }

        #endregion

        #region Callsearch Dt
        public void DisplayDtTable(String PONo)
        {

            SqlConnection con;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            // SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_SCPODt where PONo='" + PONo + "' order by SINO", con);
            //SDA.Fill(DS, "Tbl_SCPODt");
            DS = BL.SelectOpe1amd("", "", "", PONo, "", "", "SuppPOAmd", "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdflxSCPOAmd.Rows.Add();
                    DataSet DS1 = new DataSet();
                    DS1 = BL.SelectOpe1amd("", "", TxtPurOrdNo.Text, "", "", "", "SelectDifference", "", "", "", "", "");
                   if(DS1.Tables[0].Rows.Count>0)
                   {
                       for (int j = 0; j < DS1.Tables[0].Rows.Count; j++)
                       {
                           if (Convert.ToString(DS1.Tables[0].Rows[j]["ItemCode"]) == Convert.ToString(DS.Tables[0].Rows[i]["ItemCode"]))
                           {
                               //C1.Win.C1FlexGrid.CellStyle cs;
                               //cs = GrdflxSupEnq.Rows[i].StyleDisplay;
                               //cs.BackColor = Color.Green;
                               //GrdflxSupEnq.Rows[i].Style = cs;

                               CellStyle cs = GrdflxSCPOAmd.Styles.Add("First");
                               cs.BackColor = Color.Violet;
                               GrdflxSCPOAmd.Rows[i + 1].Style = cs;
                           }

                       }
                   }
                    GrdflxSCPOAmd[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdflxSCPOAmd[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());     
                    GrdflxSCPOAmd[i + 1, 3] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdflxSCPOAmd[i + 1, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    GrdflxSCPOAmd[i + 1, 7] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    
                    GrdflxSCPOAmd[i + 1, 16] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 17] = DS.Tables[0].Rows[i]["CGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 18] = DS.Tables[0].Rows[i]["CGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 19] = DS.Tables[0].Rows[i]["SGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 20] = DS.Tables[0].Rows[i]["SGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 21] = DS.Tables[0].Rows[i]["IGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 22] = DS.Tables[0].Rows[i]["IGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 23] = DS.Tables[0].Rows[i]["UTGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 24] = DS.Tables[0].Rows[i]["UTGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 25] = DS.Tables[0].Rows[i]["NetAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 27] = TxtEffDate.Text;

                    GrdflxSCPOAmd[i + 1, 6] = "Click";

                    //HEMA
                    GrdflxSCPOAmd[i + 1, 5] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    GrdflxSCPOAmd[i + 1, 8] = DS.Tables[0].Rows[i]["Amount"].ToString();
                    GrdflxSCPOAmd[i + 1, 28] = DS.Tables[0].Rows[i]["DrawingNo"].ToString();
                    GrdflxSCPOAmd[i + 1, 31] = DS.Tables[0].Rows[i]["DrawingPath"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
                TotCalculation();
            }
        }
        #endregion

        #region EditFil Dt
        public void DisplayAmdDtTable(String PONo)
        {

            SqlConnection con;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_SubConPoAmdDt where SubConPoAmdNo='" + PONo + "' order by Slno", con);
            //SDA.Fill(DS, "Tbl_SubConPoAmdDt");
            DS = BL.SelectOpe1amd(PONo, "", (Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccyr.Text)), "", "", "", "SelectDifference", "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            GrdflxSCPOAmd.Rows.Count = 1;
            if (row > 0)
            {
                //DataSet DS1 = new DataSet();
                //DS1 = BL.SelectOpe1amd(PONo, "", (Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccyr.Text)), "", "", "", "SelectDifference", "", "", "", "", "");
                for (int i = 0; i < row; i++)
                {
                    GrdflxSCPOAmd.Rows.Add();


                    /*if (DS1.Tables[0].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS1.Tables[0].Rows.Count; j++)
                        {
                            if (Convert.ToString(DS1.Tables[0].Rows[j]["ItemCode"]) == Convert.ToString(DS.Tables[0].Rows[i]["ItemCode"]))
                            {
                                //C1.Win.C1FlexGrid.CellStyle cs;
                                //cs = GrdflxSCPOAmd.Rows[i].StyleDisplay;
                                //cs.BackColor = Color.Green;
                                //GrdflxSCPOAmd.Rows[i].Style = cs;

                                CellStyle cs = GrdflxSCPOAmd.Styles.Add("First");
                                cs.BackColor = Color.Violet;
                                GrdflxSCPOAmd.Rows[i + 1].Style = cs;
                            }

                        }
                    }*/


                    CellStyle cs = GrdflxSCPOAmd.Styles.Add("First");
                    cs.BackColor = Color.Green;
                    if (Convert.ToString(DS.Tables[0].Rows[i]["Flag"]) == "1")
                    {
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 5, cs);
                    }
                    else if (Convert.ToString(DS.Tables[0].Rows[i]["Flag"]) == "4")
                    {
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 6, cs);
                    }
                    else if (Convert.ToString(DS.Tables[0].Rows[i]["Flag"]) == "2")
                    {
                        GrdflxSCPOAmd.Rows[i + 1].Style = cs;
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 17, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 18, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 19, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 20, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 21, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 22, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 23, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 24, cs);
                        GrdflxSCPOAmd.SetCellStyle(i + 1, 25, cs);
                    }


                    GrdflxSCPOAmd[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdflxSCPOAmd[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", Convert.ToString(GrdflxSCPOAmd[i + 1, 1]));  
                    GrdflxSCPOAmd[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPOAmd[i + 1, 1]));//DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdflxSCPOAmd[i + 1, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    GrdflxSCPOAmd[i + 1, 5] = DS.Tables[0].Rows[i]["AmendmentQty"].ToString();
                    GrdflxSCPOAmd[i + 1, 7] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPOAmd[i + 1, 1]));
                    GrdflxSCPOAmd[i + 1, 8] = DS.Tables[0].Rows[i]["AmendmentAmount"].ToString();


                    GrdflxSCPOAmd[i + 1, 16] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 17] = DS.Tables[0].Rows[i]["CGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 18] = DS.Tables[0].Rows[i]["CGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 19] = DS.Tables[0].Rows[i]["SGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 20] = DS.Tables[0].Rows[i]["SGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 21] = DS.Tables[0].Rows[i]["IGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 22] = DS.Tables[0].Rows[i]["IGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 23] = DS.Tables[0].Rows[i]["UTGSTPer"].ToString();
                    GrdflxSCPOAmd[i + 1, 24] = DS.Tables[0].Rows[i]["UTGSTAmount"].ToString();
                    GrdflxSCPOAmd[i + 1, 25] = DS.Tables[0].Rows[i]["NetAmount"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[i]["EffectiveDate"].ToString()) == "" || Convert.ToString(DS.Tables[0].Rows[i]["EffectiveDate"].ToString()) == null)
                    {
                        GrdflxSCPOAmd[i + 1, 27] = "";
                    }
                    else
                    {
                        GrdflxSCPOAmd[i + 1, 27] = (Convert.ToDateTime(DS.Tables[0].Rows[i]["EffectiveDate"].ToString()).ToString("dd/MM/yyyy"));
                    }


                    GrdflxSCPOAmd[i + 1, 25] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    GrdflxSCPOAmd[i + 1, 28] = DS.Tables[0].Rows[i]["DrawingNo"].ToString();
                    GrdflxSCPOAmd[i + 1, 31] = DS.Tables[0].Rows[i]["DrawingPath"].ToString();
                    GrdflxSCPOAmd[i + 1, 6] = "Click";
                }
                SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
            }
        }
        #endregion


        #region InnerFill
        public void DisplayInnerTable(String PONo, String Type)
        {
           // DtDataPOSch = BL.SelectOpeamd(PONo, "", "", "", "", "", "SupPOSchedule", "", "", "", "", "");
            DtData1 = BL.SelectOpeamd(PONo, "", Convert.ToString(TxtLocCode.Text  + TxtPurAmdNo.Text + '/' + TxtAccYear.Text), "", "", "", "SupPOSchedule", "", "", "", "", "");


        }
        #endregion

        public void DisplaypoTermsCondition(string PoNo, String Type)
        {
            DtData7 = new DataTable();
            DataTable dt = new DataTable();
            DtData7.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData7.Columns.Add(new DataColumn("PoDate", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsId", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsType", typeof(string)));
            DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));
            dt = BL.SelectOpeamd(PoNo,"", Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text), "", "", "", "sELECTerms", "", "", "", "", "");
          
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    DRow8 = DtData7.NewRow();
                    DRow8["PoNo"] = dt.Rows[j]["PoNo"].ToString();
                    DRow8["TermsCondition"] = dt.Rows[j]["TermsCondition"].ToString();
                    DRow8["TermsId"] = dt.Rows[j]["TermsId"].ToString();
                    DRow8["TermsType"] = dt.Rows[j]["TermsType"].ToString();
                    DRow8["SINO"] = Convert.ToInt32(dt.Rows[j]["SINO"].ToString());
                    DtData7.Rows.Add(DRow8);
                }

            }
        }


        #region InnerEditFill
        public void DisplayAmdInnerTable(String PONo, String Type)
        {
            String InnerPo = SW.SWGet_Name("PoNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", PONo);
            DtData1 = BL.SelectOpeamd(PONo, InnerPo, "", "", "", "", "SupSchedule", "", "", "", "", "");
        }

        #endregion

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


        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }


        private void TxtPurOrdDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPurOrdDate_Leave(object sender, EventArgs e)
        {
            if (TxtPurOrdDate.Text != "")
            {
                if (TxtPurOrdDate.Text.Length < 10)
                {
                    SW.IsDate(TxtPurOrdDate.Text);
                    TxtPurOrdDate.Clear();
                    //TxtPurOrdDate.Focus();
                }
            }
        }


        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtDueDate);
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

        private void TxtDueDate_Leave(object sender, EventArgs e)
        {
            if (TxtDueDate.Text != "")
            {
                if (TxtDueDate.Text.Length < 10)
                {
                    SW.IsDate(TxtDueDate.Text);
                    TxtDueDate.Clear();
                    TxtDueDate.Focus();
                }
                else if (TxtDueDate.Text != "")
                {
                    if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtPurOrdDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Purchase Order Date") == false)
                    {
                        TxtDueDate.Text = "";
                        TxtDueDate.Focus();
                    }
                }
            }
        }


        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtQuotDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }


        private void TotCalculation()
        {
            Stringcheck();
            Double _Amount, _TotAmt, _OpAmount, _MatAmount, _OpTotAmt, _MatTotAmt, GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST;
            _TotAmt = 0; _OpTotAmt = 0; _MatTotAmt = 0; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00; GST = 0.00; _TotTax = 0.00; GST1 = 0.00;
            for (int i = 1; i < GrdflxSCPOAmd.Rows.Count; i++)
            {
                _Amount = Convert.ToDouble(GrdflxSCPOAmd[i, 8]);
                _OpAmount = Convert.ToDouble(GrdflxSCPOAmd[i, 9]);
                _MatAmount = Convert.ToDouble(GrdflxSCPOAmd[i, 10]);
                _TotAmt = _TotAmt + _Amount;
                _OpTotAmt = _OpTotAmt + _OpAmount;
                _MatTotAmt = _MatTotAmt + _MatAmount;


                if (Convert.ToDouble(GrdflxSCPOAmd[i, 16]) > 0.00)
                {
                    if (MdlAuto.LState == MdlAuto. VState)
                    {
                        GST = Convert.ToDouble(GrdflxSCPOAmd[i, 16]) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST1 = Convert.ToDouble(GrdflxSCPOAmd[i, 16]);
                        GST = 0.00;
                    }
                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }
                GrdflxSCPOAmd[i, 17] = GST;
                GrdflxSCPOAmd[i, 19] = GST;
                GrdflxSCPOAmd[i, 21] = GST1;
                GrdflxSCPOAmd[i, 18] = ((_Amount) * GST) / 100;
                GrdflxSCPOAmd[i, 20] = ((_Amount) * GST) / 100;
                GrdflxSCPOAmd[i, 22] = ((_Amount) * GST1) / 100;
                CGST = CGST + ((_Amount) * GST) / 100;
                SGST = SGST + ((_Amount) * GST) / 100;
                IGST = IGST + ((_Amount) * GST1) / 100;
                UTGST = 0.00;

                _Tax = Convert.ToDouble(GrdflxSCPOAmd[i, 18]) + Convert.ToDouble(GrdflxSCPOAmd[i, 20]) + Convert.ToDouble(GrdflxSCPOAmd[i, 22]) + Convert.ToDouble(GrdflxSCPOAmd[i, 24]);
                _Net = Math.Round((_Amount), 2) + _Tax;
                GrdflxSCPOAmd[i, 25] = Math.Round(_Net, 2);
                _TotTax = _TotTax + _Tax;

            }
            GrdTax.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = CGST.ToString();
                TxtCGST.Text = GrdTax[GrdTax.Rows.Count - 1, 2].ToString();
            }
            if (SGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = SGST.ToString();
                TxtSGST.Text = GrdTax[GrdTax.Rows.Count - 1, 2].ToString();
            }
            if (IGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = IGST.ToString();
                TxtIGST.Text = GrdTax[GrdTax.Rows.Count - 1, 2].ToString();
            }
            if (UTGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = UTGST.ToString();
            }
            GrdTax[0, 0] = "Sl No";
            SW.SWRowHeaderNocomp(GrdTax);
            TxtSubTotal.Text = _TotAmt.ToString();
            NetMatCost = _MatTotAmt;
            TxtTaxTotal.Text = _TotTax.ToString();
            OpCost = _OpTotAmt;
            //AmtCalculation();
            CalculateNetTotal();
        }


        private void AmtCalculation()
        {
            Stringcheck();
            int selectedRow = GrdflxSCPOAmd.Row;
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, _Matcost, _MatAmount, _GridMatAmount, _TotMatAmount, _NetTotal;
            _TotAmt = 0; _TotMatAmount = 0; _NetTotal = 0;
            for (int i = 0; i < GrdSCPoInn.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value) != 0.00 && Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value) != 0.00)
                {
                    _Qty = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[2].Value);
                    _Rate = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _Matcost = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value);
                    _MatAmount = Convert.ToDouble(_Qty * _Matcost);
                    GrdSCPoInn.Rows[i].Cells[5].Value = Convert.ToDouble(_Amount);
                    GrdSCPoInn.Rows[i].Cells[8].Value = Convert.ToDouble(_MatAmount);
                    _GridAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[5].Value);
                    _GridMatAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[8].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    _TotMatAmount = _TotMatAmount + _GridMatAmount;
                    // GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_TotMatAmount) + Convert.ToDouble(_TotAmt)).ToString();
                    GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_Amount) + Convert.ToDouble(_MatAmount)).ToString();

                }
                else if (Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value) == 0.00 && Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value) != 0.00)
                {
                    _Qty = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[2].Value);
                    _Rate = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[3].Value);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _Matcost = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value);
                    _MatAmount = Convert.ToDouble(_Qty * _Matcost);
                    GrdSCPoInn.Rows[i].Cells[5].Value = Convert.ToDouble(_Amount);
                    GrdSCPoInn.Rows[i].Cells[8].Value = Convert.ToDouble(_MatAmount);
                    _GridAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[5].Value);
                    _GridMatAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[8].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    _TotMatAmount = _TotMatAmount + _GridMatAmount;
                    // GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_TotMatAmount) + Convert.ToDouble(_TotAmt)).ToString();
                    GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_Amount) + Convert.ToDouble(_MatAmount)).ToString();
                }
                else if (Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value) != 0.00 && Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value) == 0.00)
                {
                    _Qty = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[2].Value);
                    _Rate = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _Matcost = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[6].Value);
                    _MatAmount = Convert.ToDouble(_Qty * _Matcost);
                    GrdSCPoInn.Rows[i].Cells[5].Value = Convert.ToDouble(_Amount);
                    GrdSCPoInn.Rows[i].Cells[8].Value = Convert.ToDouble(_MatAmount);
                    _GridAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[5].Value);
                    _GridMatAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[8].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    _TotMatAmount = _TotMatAmount + _GridMatAmount;
                    //  GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_TotMatAmount) + Convert.ToDouble(_TotAmt)).ToString();
                    GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_Amount) + Convert.ToDouble(_MatAmount)).ToString();
                }
                else if (Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value) == 0.00 && Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[7].Value) == 0.00)
                {
                    _Qty = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[2].Value);
                    _Rate = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[3].Value);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _Matcost = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[6].Value);
                    _MatAmount = Convert.ToDouble(_Qty * _Matcost);
                    GrdSCPoInn.Rows[i].Cells[5].Value = Convert.ToDouble(_Amount);
                    GrdSCPoInn.Rows[i].Cells[8].Value = Convert.ToDouble(_MatAmount);
                    _GridAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[5].Value);
                    _GridMatAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[8].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    _TotMatAmount = _TotMatAmount + _GridMatAmount;
                    // GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_TotMatAmount) + Convert.ToDouble(_TotAmt)).ToString();
                    GrdSCPoInn.Rows[i].Cells[9].Value = (Convert.ToDouble(_Amount) + Convert.ToDouble(_MatAmount)).ToString();
                }

            }
            _NetTotal = _TotAmt + _TotMatAmount;
            GrdflxSCPOAmd[selectedRow, 8] = _NetTotal.ToString();
            GrdflxSCPOAmd[selectedRow, 9] = _TotAmt.ToString();
            GrdflxSCPOAmd[selectedRow, 10] = _TotMatAmount.ToString();
        }
        private void GrdSCPoInn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            AmtCalculation();
            if (GrdSCPoInn.CurrentCell.ColumnIndex == 3 || GrdSCPoInn.CurrentCell.ColumnIndex == 4)
            {
                AmtCalculation();
            }
            if (GrdSCPoInn.CurrentCell.ColumnIndex == 0)
            {
                if (TxtQuotNo.Text == "")
                {

                }
            }
            if (GrdSCPoInn.RowCount > 1)
            {

            }
            else
            {

            }

            if (Convert.ToString(GrdSCPoInn.CurrentRow.Cells[0].Value) != "")
            {
                if (ChkOrder.Checked == true)
                {
                    GrdSCPoInn.CurrentRow.Cells[2].ReadOnly = true;
                    GrdSCPoInn.CurrentRow.Cells[3].ReadOnly = false;
                }
                else
                {
                    GrdSCPoInn.CurrentRow.Cells[2].ReadOnly = false;
                    GrdSCPoInn.CurrentRow.Cells[3].ReadOnly = false;
                }
            }
            else
            {
                GrdSCPoInn.CurrentRow.Cells[2].ReadOnly = true;
                GrdSCPoInn.CurrentRow.Cells[3].ReadOnly = true;
            }
        }

        private void GrdSCPoInn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            AmtCalculation();
            if (GrdSCPoInn.CurrentCell.ColumnIndex == 4 || GrdSCPoInn.CurrentCell.ColumnIndex == 5)
            {
                AmtCalculation();
            }


        }

        private void GrdSCPoInn_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSCPoInn.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtQuotNo.Text == "")
                        {
                            Callsearch("SCVsOp");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    int selectedRow = GrdflxSCPOAmd.Row;
                    String PartNo, OperationCode;
                    PartNo = Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]);
                    OperationCode = Convert.ToString(GrdSCPoInn.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdSCPoInn);
                    InnerDataDelF2(DtData1, PartNo, OperationCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCPoInn.Rows.Insert(GrdSCPoInn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSCPoInn);
            }
        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                SW.SWLabelVisibleFalse(this);
                SW.SWTxtBoxVisibleFalse(this);
                //   GrdflxSCPOAmd.Visible = false;

                DTP2.Visible = false;

                GrdSCPoInn.Visible = true;
                BtnOk.Visible = true;
                BtnCncel.Visible = true;
            }
            else if (Status == "Enable")
            {
                SW.SWLabelVisibleTrue(this);
                SW.SWTxtBoxVisibleTrue(this);

                DTP2.Visible = false;

                //GrdflxSCPOAmd.Visible = true;
                GrdSCPoInn.Visible = false;
                BtnOk.Visible = false;
                BtnCncel.Visible = false;
            }
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FillInnerGrid(DataTable DataTab, String st)
        {
            Stringcheck();
            int selectedRow = GrdflxSCPOAmd.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPOAmd[selectedRow, 1])))
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtDataPOSch")
                {
                    GrdSCPoInn.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtDataPOSch.Rows[inti]["PONo"].ToString() == (TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccyr.Text)) & (DtDataPOSch.Rows[inti]["ItemCode"].ToString() == TxtInnPartCode.Text))
                        {
                            GrdSCPoInn.Rows.Add();

                            GrdSCPoInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(DataTab.Rows[inti]["OperationCode"].ToString()));
                            if (Convert.ToDouble(GrdflxSCPOAmd[selectedRow, 5]) == 0.00 || Convert.ToString(GrdflxSCPOAmd[selectedRow, 5]) == null)
                            {
                                GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 4].ToString();
                            }
                            else
                            {
                                GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 5].ToString();
                            }
                            GrdSCPoInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Rate"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Rate"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OPAmount"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["MaterialCost"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MaterialAmount"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ScrapReturn"].ToString();


                            intr++;
                        }
                    }
                }
                else
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        GrdSCPoInn.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["ItemCode"].ToString() == TxtInnPartCode.Text))
                            {
                                GrdSCPoInn.Rows.Add();
                                GrdSCPoInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(DataTab.Rows[inti]["OperationCode"].ToString()));
                                if (Convert.ToDouble(GrdflxSCPOAmd[selectedRow, 5]) == 0.00 || Convert.ToString(GrdflxSCPOAmd[selectedRow, 5]) == null)
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 4].ToString();
                                }
                                else
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 5].ToString();
                                }
                                GrdSCPoInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Rate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["AmendmentRate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OPAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["MaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["AmdMaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MaterialAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ScrapReturn"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Uom"].ToString();
                                intr++;
                            }

                        }
                    }
                    else if (BtnSubmit.Text == "&Update")
                    {
                        GrdSCPoInn.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["SubConPoAmdNo"].ToString() == (TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text)) & (DtData1.Rows[inti]["ItemCode"].ToString() == TxtInnPartCode.Text))
                            {
                                GrdSCPoInn.Rows.Add();
                                GrdSCPoInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(DataTab.Rows[inti]["OperationCode"].ToString()));
                                if (Convert.ToDouble(GrdflxSCPOAmd[selectedRow, 5]) == 0.00 || Convert.ToString(GrdflxSCPOAmd[selectedRow, 5]) == null)
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 4].ToString();
                                }
                                else
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 5].ToString();
                                }
                                GrdSCPoInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Rate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["AmendmentRate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OPAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["MaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["AmdMaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MaterialAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ScrapReturn"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Uom"].ToString();

                                CellStyle cs = GrdflxSCPOAmd.Styles.Add("First");
                                cs.BackColor = Color.Green;
                                if (Convert.ToString(DataTab.Rows[inti]["Flag"]) == "1")
                                {
                                    GrdSCPoInn.Rows[intr].Cells[4].Style.BackColor = Color.LightGreen;
                                }
                                else if (Convert.ToString(DataTab.Rows[inti]["Flag"]) == "2")
                                {
                                    GrdSCPoInn.Rows[intr].DefaultCellStyle.BackColor = Color.LightGreen;
                                }
                                intr++;
                            }

                        }
                    }
                    else if (BtnSubmit.Text == "&Approve")
                    {
                        GrdSCPoInn.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["SubConPoAmdNo"].ToString() == (TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text)) & (DtData1.Rows[inti]["ItemCode"].ToString() == TxtInnPartCode.Text))
                            {
                                GrdSCPoInn.Rows.Add();
                                GrdSCPoInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(DataTab.Rows[inti]["OperationCode"].ToString()));
                                if (Convert.ToDouble(GrdflxSCPOAmd[selectedRow, 5]) == 0.00 || Convert.ToString(GrdflxSCPOAmd[selectedRow, 5]) == null)
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 4].ToString();
                                }
                                else
                                {
                                    GrdSCPoInn.Rows[intr].Cells[2].Value = GrdflxSCPOAmd[selectedRow, 5].ToString();
                                }
                                GrdSCPoInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Rate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["AmendmentRate"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OPAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["MaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["AmdMaterialCost"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MaterialAmount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ScrapReturn"].ToString();
                                GrdSCPoInn.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Uom"].ToString();

                                CellStyle cs = GrdflxSCPOAmd.Styles.Add("First");
                                cs.BackColor = Color.Green;
                                if (Convert.ToString(DataTab.Rows[inti]["Flag"]) == "1")
                                {
                                    GrdSCPoInn.Rows[intr].Cells[4].Style.BackColor = Color.LightGreen;
                                }
                                else if (Convert.ToString(DataTab.Rows[inti]["Flag"]) == "2")
                                {
                                    GrdSCPoInn.Rows[intr].DefaultCellStyle.BackColor = Color.LightGreen;
                                }
                                intr++;
                            }

                        }
                    }
                }
            }
        }


        private void InnerDataDel(DataTable DT1)
        {
            Stringcheck();
            int selectedRow = GrdflxSCPOAmd.Row;
            String POAmdNo = "";
            POAmdNo = Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]);

                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                    else if (BtnSubmit.Text == "&Update")
                    {
                        if ((DtData1.Rows[j - 1]["SubConPoAmdNo"].ToString() == POAmdNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                    else if (BtnSubmit.Text == "&Approve")
                    {
                        if ((DtData1.Rows[j - 1]["SubConPoAmdNo"].ToString() == POAmdNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
        }
        private void InnerDataDelPOSch(DataTable DT2)
        {
            int selectedRow = GrdflxSCPOAmd.Row;
            String PONo = "";
            PONo = Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text);
            int j = 0;
            j = DT2.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]);
                    if ((DtDataPOSch.Rows[j - 1]["PoNo"].ToString() == PONo && DtDataPOSch.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtDataPOSch.Rows.Remove(DtDataPOSch.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void InnerDataDelF2(DataTable DT1, String PartNo, String OperationCode)
        {
            String VntPONo = Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData1.Rows[j - 1][0].ToString() == VntPONo & (DtData1.Rows[j - 1][1].ToString() == PartNo) & (DtData1.Rows[j - 1][1].ToString() == OperationCode)))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void InnerDataDelInner(DataTable DT1, String PartNo)
        {
            String VntPONo = Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData1.Rows[j - 1][0].ToString() == VntPONo & (DtData1.Rows[j - 1][1].ToString() == PartNo)))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }
        private bool ChkInnerGridQty(DataTable DataTab)
        {
            String PartNo;
            Double OuterQty = 0, InnerQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(GrdflxSCPOAmd[i + 1, 1]);
                    if (Convert.ToDouble(GrdflxSCPOAmd[i + 1, 5]) != 0.00)
                    {
                        OuterQty = Convert.ToDouble(GrdflxSCPOAmd[i + 1, 5]);
                    }
                    else
                    {
                        OuterQty = Convert.ToDouble(GrdflxSCPOAmd[i + 1, 4]);
                    }
                    StrFlag = true;
                    int intj = 0;
                    // int intr=0;
                    intj = DataTab.Rows.Count;
                    InnerQty = 0;

                    if ((intj > 0))
                    {
                        while ((intj > 0))
                        {
                            if ((DataTab.Rows[intj - 1][1].ToString() == PartNo))
                            {
                                InnerQty = Convert.ToDouble(DataTab.Rows[intj - 1]["Qty"].ToString());
                            }
                            intj -= 1;
                        }
                    }
                    if (InnerQty != OuterQty)
                    {
                        MessageBox.Show("Main Grid Quantity and Inner Grid Operation Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                        StrFlag = false;
                        goto End;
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



        private void ChkOrder_CheckedChanged(object sender, EventArgs e)
        {
            
            //if (ChkOrder.Checked == true)
            //{
            //    for (int i = 0; i < GrdflxSCPOAmd.Rows.Count; i++)
            //    {
            //        GrdflxSCPOAmd[i, 3] = "0.00";
            //    }
            //    TotCalculation();
            //    ChkSchedule.Checked = true;
            //}
            //else
            //{
            //    TotCalculation();
            //    ChkSchedule.Checked = false;
            //}

            if (ChkOrder.Checked == true)
            {
                for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
                {
                    GrdflxSCPOAmd[i + 1, 5] = "0.00";
                    textBox1.ReadOnly = true;
                    GrdflxSCPOAmd.Cols[5].AllowEditing = false;
                }
                GrdSCPoInn.Columns[3].ReadOnly = true;
                TotCalculation();
                ChkSchedule.Checked = true;
            }
            else
            {
                for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
                {
                    textBox1.ReadOnly = false;
                    GrdflxSCPOAmd.Cols[5].AllowEditing = true;
                }
                TotCalculation();
                //ChkSchedule.Checked = false;
            }
        }

        private void GrdSCPo_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtSerTaxper_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtSerTaxPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSerTaxPer.Text)))
                {
                    TxtSerTaxPer.Text = "";
                    TxtSerTaxPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtSerTaxPer.Text), e);
        }

        private void TxtSerTaxPer_Validated(object sender, EventArgs e)
        {
            if (TxtSerTaxPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSerTaxPer.Text)))
                {
                    TxtSerTaxPer.Text = "";
                    TxtSerTaxPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtSerTaxper_Validating(object sender, CancelEventArgs e)
        {
            if (TxtSerTaxPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSerTaxPer.Text)))
                {
                    TxtSerTaxPer.Text = "";
                    TxtSerTaxPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtSerTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSerTaxAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                {
                    TxtCessPer.Text = "";
                    TxtCessPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtCessPer.Text), e);
        }

        private void TxtCessPer_Validated(object sender, EventArgs e)
        {
            if (TxtCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                {
                    TxtCessPer.Text = "";
                    TxtCessPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtCessPer_Validating(object sender, CancelEventArgs e)
        {
            if (TxtCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                {
                    TxtCessPer.Text = "";
                    TxtCessPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCessAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtShPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtShPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShPer.Text)))
                {
                    TxtShPer.Text = "";
                    TxtShPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtShPer.Text), e);
        }

        private void TxtShPer_Validated(object sender, EventArgs e)
        {
            if (TxtShPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShPer.Text)))
                {
                    TxtShPer.Text = "";
                    TxtShPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtShPer_Validating(object sender, CancelEventArgs e)
        {
            if (TxtShPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShPer.Text)))
                {
                    TxtShPer.Text = "";
                    TxtShPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtShAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtSubTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRoundAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSubContName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSubTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetamt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRoundAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSCPoInn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSCPoInn.CurrentCell.ColumnIndex == 0)
            {
                if (TxtQuotNo.Text == "")
                {
                    Callsearch("SCVsOp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.Show(this);
                }
            }
        }

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPodate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPodate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtinnerPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtinnerPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSCPoInn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSCPoInn);
        }

        private void AutoValue()
        {
            TxtSerTaxPer.Text = "12";
            TxtCessPer.Text = "2";
            TxtShPer.Text = "1";
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtQuotDate.Text != "")
            {
                if (SW.EntryDtChkGrt("Quotation Date", Convert.ToDateTime(TxtPurOrdDate.Text), Convert.ToDateTime(TxtQuotDate.Text), "Purchase Order Date") == false)
                {
                    TxtQuotDate.Text = "";
                    TxtQuotDate.Focus();
                }
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            if (TxtDueDate.Text != "")
            {
                if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtPurOrdDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Purchase Order Date") == false)
                {
                    TxtDueDate.Text = "";
                    TxtDueDate.Focus();
                }
            }
        }

        private void FrmSCPO_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
            //SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FillGrid()
        {
            //GrdSSuppEnq.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.SelectOpeamd("", "", "", "", "", MdlAuto.StrAccYear, "FillGrid", "", "", "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdSSuppEnq.DataSource = DS;
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
            else
            {
                GrdSSuppEnq.DataSource = DS;
                GrdSSuppEnq.Refresh();
            }
                /*for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    GrdSSuppEnq[i + 1, 1] = DS.Rows[i]["SubConPoAmdNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["SubConPoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Rows[i]["PoNo"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Rows[i]["PartyName"].ToString();
                    GrdSSuppEnq[i + 1, 8] = DS.Rows[i]["Status"].ToString();
                }*/
            
          
        }
        private void FillGrid1()
        {
           // GrdSSuppEnq.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.SelectOpeamd("", "", "", "", "", MdlAuto.StrAccYear, "FillGrid1", "", "", "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdSSuppEnq.DataSource = DS;
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
            else
            {
                GrdSSuppEnq.DataSource = DS;
                GrdSSuppEnq.Refresh();
            }
               /* for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    GrdSSuppEnq[i + 1, 1] = DS.Rows[i]["SubConPoAmdNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["SubConPoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Rows[i]["PoNo"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Rows[i]["PartyName"].ToString();
                    GrdSSuppEnq[i + 1, 8] = DS.Rows[i]["Status"].ToString();
                }*/
            
            
        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectOpeamd("", "", "", "", "", MdlAuto.StrAccYear, "FillGrid1", "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FillData(DataTable dt)
        {
            GrdSSuppEnq.Rows.Count = 1;
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = dt.Rows[i]["SubConPoAmdNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = SW.SWGet_Name("SubConPoAmdDate", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 3] = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("ItemCode", "Tbl_SubConPoAmdDt", "SubConPoAmdNo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSSuppEnq[i + 1, 4]));
                    GrdSSuppEnq[i + 1, 6] = SW.SWGet_Name("SCCode", "Tbl_SCPOHd", "PONO", Convert.ToString(GrdSSuppEnq[i + 1, 3]));
                    GrdSSuppEnq[i + 1, 7] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdSSuppEnq[i + 1, 6]));
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            //GrdSSuppEnq.Rows.Count = 1;
            TxtSSCCode.Clear();
            TxtItemCode.Clear();
            TxtSSCPoNo.Clear();
            TxtSLocName.Clear();
            FillGrid1();
            TxtSSCCode.Focus();
            comboBox1.SelectedIndex = -1;
            Watermark();
            txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
        }
        private bool Budget()
        {
            bool ChkBudgetAmt = true;
            DataTable DS = new DataTable();
            DS = BL.SelectOpe(TxtBudgetCode.Text, "", "", CmbMonth.Text, "", MdlAuto.StrAccYear, "PoAmendBudgetAmt", "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");
            if (DS.Rows.Count > 0)
            {
                String BudgetAmt = ""; Double BudgetAmtS = 0;
                Double SubTotalCost = 0;
                SubTotalCost = Convert.ToDouble(TxtSubTotal.Text);
                BudgetAmt = DS.Rows[0]["Amount"].ToString();
                BudgetAmtS = Convert.ToDouble(BudgetAmt);
                if (BudgetAmtS > 0)
                {
                    if (BudgetAmtS < SubTotalCost)
                    {

                        MessageBox.Show("PO Amendment Amount Should not be greater Than BUDGET AMOUNT... " + "Available BUDGET Amount is " + BudgetAmtS + " " + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkBudgetAmt = false;
                        //MessageBox.Show("ServicePO Amount Should not be greater Than BUDGET AMOUNT... " + BudgetAmtS + "  );

                    }
                    else
                    {
                        ChkBudgetAmt = true;
                    }
                }
            }
            return ChkBudgetAmt;
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            String TermsMan = SW.SWGet_Name("TermsCondMand", "Tbl_PurchaseSettingScreen", "TermsCondMand", "1");
            if (TermsMan == "1")
            {
                if (DtData7.Rows.Count == 0)
                {
                    MessageBox.Show("Please give Terms and Condition...");
                    return;
                }
            }
            if (BtnSubmit.Text == "&Submit")
            {
                CmbStatus.Text = "Pending";
                CodeGen();
                if (SW.ChkRepeatData("Tbl_SCPOHd", "PONo", TxtPurOrdNo.Text + "/" + TxtAccYear.Text))
                {
                    StrAction = "Save";
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                //string Status = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "PONO", TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccyr.Text);
                //if (Status == "Approved")
                //{
                //    if (SW.ChkReverseData("This Subcontrator  Purchase Order Amendment", "Tbl_SubConPoAmdHD", "PONO", TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccyr.Text, "", "", "Subcontrator Purchase Order Amendment  Approval"))
                //    {
                //        StrAction = "Update";
                //    }
                //    else
                //    {
                //        return;
                //    }
                //}
                StrAction = "Update";
                if (ChkPreClose.Checked == true)
                {
                    TxtRem.Tag = "S Reason";
                }
                else
                {
                    TxtRem.Tag = "";
                }
            }
            else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }
            String Status1 = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text);
            if (Status1 == "Approved")
            {
                if (SW.ChkReverseData("This Subcontractor  Purchase Order Amendment", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text, "", "", "Subcontractor Purchase Order Amendment  Approval"))
                {
                    StrAction = "Update";
                }
                else
                {
                    return;
                }
            }
            if (SW.ValidateForm(this))
            {
                if (ChkOrder.Checked == true)
                {
                    GrdflxSCPOAmd.Tag = "SOSOOOSOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    GrdflxSCPOAmd.Tag = "SOSOOOSNOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }


                if (SW.SWFlxGridValidate(GrdflxSCPOAmd))
                {

                    //if (ChkInnerQty() == false)
                    //{
                    //    return;
                    //}

                    if (ChkInnerGridQty(DtData1) == false)
                    {
                        return;
                    }
                    if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                    {
                        if (Budget() == false)
                        {
                            return;
                        }
                    }

                    if (ChkOrder.Checked == true)
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        //if (SW.SWGridValidate(GrdSCPoInn))
                        //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        //}
                    }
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
                Stringcheck();
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 1; i < GrdflxSCPOAmd.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSCPOAmd[i, 1]);
                    if (Convert.ToDouble(GrdflxSCPOAmd[i, 4]) != 0.00)
                    {
                        DRow1["ReceivedQty"] = Convert.ToDouble(GrdflxSCPOAmd[i, 5]);
                    }
                    else
                    {
                        DRow1["ReceivedQty"] = Convert.ToDouble(GrdflxSCPOAmd[i, 4]);
                    }
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                            {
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


        private bool ChkInnerQtyLinq(DataTable DTMain, int i, bool ChkQty)
        {
            Stringcheck();
            var Results = from row in DtData1.AsEnumerable()
                          where ((row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {


            }
            else
            {
                int k = i + 1;
                MessageBox.Show("Inner Grid Operation Code and Operation Name should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;

        }


        private void FrmSCPO_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData1.Rows.Clear();
                DtDataPOSch.Rows.Clear();
                GrdSCPoInn.Rows.Clear();
                GrdflxSCPOAmd.Rows.Count = 1;
                GrdTax.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;

               
                txtServiceTaxName.Clear();
                txServicetaxCode.Clear();
                TxtSerTaxPer.Clear();
                TxtSerTaxAmt.Clear();
                TxtCessPer.Clear();
                TxtCessAmt.Clear();
                TxtShPer.Clear();
                TxtShAmt.Clear();
                TxtPurOrdNo.Focus();
                // PnlSC.Visible = false;
                Grpinner.Visible = false;
                Grpinner.SendToBack();
                GrdTax.Rows.Count = 2;
                int CurrentRow = GrdflxSCPOAmd.Row;
                CmbFreight.SelectedIndex = -1;
                CmbModeOfDis.SelectedIndex = -1;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                //GrdflxSCPOAmd[CurrentRow, 4] = "Click";
                lblRem.Visible = false;
                TxtRem.Visible = false;
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {

            if (ChkOrder.Checked == true)
            {
                int selectedRow = GrdflxSCPOAmd.Row;
                InnerDataDel(DtData1);
                //InnerDataDelPOSch(DtDataPOSch);
                for (int i = 0; i < GrdSCPoInn.RowCount - 1; i++)
                {
                    if (StrAction == "Save")
                    {
                        CodeGen();
                    }
                    // InnerDataDelPOSch(DtDataPOSch);

                    String com = TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["SubConPoAmdNo"] = Convert.ToString(com);
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]);
                    DRow1["OperationCode"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[0].Value);
                    DRow1["Qty"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[2].Value);
                    //  DRow1["Rate"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[3].Value);
                    DRow1["Rate"] = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[3].Value);
                    if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[4].Value)))
                    {
                        DRow1["AmendmentRate"] = "0.00";
                    }
                    else
                    {
                        DRow1["AmendmentRate"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[4].Value);
                    }
                    DRow1["OPAmount"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[5].Value);
                    if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value)))
                    {
                        DRow1["MaterialCost"] = "0.00";
                    }
                    else
                    {
                        DRow1["MaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value);
                    }
                    //DRow1["MaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value);
                    //DRow1["MaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value);
                    if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[7].Value)))
                    {
                        DRow1["AmdMaterialCost"] = "0.00";
                    }
                    else
                    {
                        DRow1["AmdMaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[7].Value);
                    }
                    DRow1["MaterialAmount"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[8].Value);
                    DRow1["Amount"] = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[9].Value);
                    DRow1["ScrapReturn"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[10].Value);
                    DRow1["UOM"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[11].Value);
                    DRow1["Slno"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = GrdflxSCPOAmd.Rows.Count.ToString();
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                AmtCalculation();
                TotCalculation();
                MainVisibleStatus("Enable");
                //  PnlSC.Visible = false;
                Grpinner.Visible = false;
                Txtprepared.SendToBack();
                Grpinner.SendToBack();
                GrdflxSCPOAmd.Visible = true;
                // GrdSCPoInn.Tag = "SSNNONOOOO";
            }
            else
            {
                // GrdSCPoInn.Tag = "SSOOOOOOOO";
                if (SW.SWGridValidate(GrdSCPoInn))
                {
                    int selectedRow = GrdflxSCPOAmd.Row;
                    InnerDataDel(DtData1);
                    //InnerDataDelPOSch(DtDataPOSch);
                    for (int i = 0; i < GrdSCPoInn.RowCount - 1; i++)
                    {
                        if (StrAction == "Save")
                        {
                            CodeGen();
                        }
                        // InnerDataDelPOSch(DtDataPOSch);

                        String com = TxtLocCode.Text + TxtPurAmdNo.Text + "/" + TxtAccYear.Text;
                        DRow1 = DtData1.NewRow();
                        DRow1["SubConPoAmdNo"] = Convert.ToString(com);
                        DRow1["ItemCode"] = Convert.ToString(GrdflxSCPOAmd[selectedRow, 1]);
                        DRow1["OperationCode"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[0].Value);
                        DRow1["Qty"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[2].Value);
                        //  DRow1["Rate"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[3].Value);
                        DRow1["Rate"] = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[3].Value);
                        if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[4].Value)))
                        {
                            DRow1["AmendmentRate"] = "0.00";
                        }
                        else
                        {
                            DRow1["AmendmentRate"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[4].Value);
                        }
                        DRow1["OPAmount"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[5].Value);
                        //DRow1["MaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value);
                        if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value)))
                        {
                            DRow1["MaterialCost"] = "0.00";
                        }
                        else
                        {
                            DRow1["MaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[6].Value);
                        }
                        if (String.IsNullOrEmpty(Convert.ToString(GrdSCPoInn.Rows[i].Cells[7].Value)))
                        {
                            DRow1["AmdMaterialCost"] = "0.00";
                        }
                        else
                        {
                            DRow1["AmdMaterialCost"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[7].Value);
                        }
                        DRow1["MaterialAmount"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[8].Value);
                        DRow1["Amount"] = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[9].Value);
                        DRow1["ScrapReturn"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[10].Value);
                        DRow1["UOM"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[11].Value);
                        DRow1["Slno"] = Convert.ToInt32(i + 1);
                        DRow1["RowNo"] = GrdflxSCPOAmd.Rows.Count.ToString();
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    AmtCalculation();
                    TotCalculation();
                    MainVisibleStatus("Enable");
                    //  PnlSC.Visible = false;
                    Grpinner.Visible = false;
                    Txtprepared.SendToBack();
                    Grpinner.SendToBack();
                    GrdflxSCPOAmd.Visible = true;

                }
            }


        }

        private void BtnCncel_Click(object sender, EventArgs e)
        {
            //PnlSC.Visible = false;
            Grpinner.Visible = false;
            Grpinner.SendToBack();
            GrdflxSCPOAmd.Visible = true;
        }

        private void TxtRoundAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void GrdSCPoInn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSCPoInn);
        }

        private void TbCtrlSCPO_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSCPO.SelectedTab.Text == "Edit")
            {
                DtData1.Rows.Clear();
                GrdSCPoInn.Rows.Clear();
                GrdflxSCPOAmd.Rows.Count = 1;

                SW.SWCntrlsClear(this);
                StrAction = "Save";
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid();

                txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, "Cancel");
                Watermark();
                if (Convert.ToDouble(GrdSSuppEnq.Rows.Count) > 1)
                {

                    txtServiceTaxName.Clear();
                    txServicetaxCode.Clear();
                    TxtSerTaxPer.Clear();
                    TxtSerTaxAmt.Clear();
                    TxtCessPer.Clear();
                    TxtCessAmt.Clear();
                    TxtShPer.Clear();
                    TxtShAmt.Clear();
                }
                //FillGrid1();



                //if (Convert.ToDouble(GrdSSuppEnq.Rows.Count) > 1)
                //{

                //    FillGrid();
                //    CmbPageSize.SelectedIndex = 0;
                //    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //    FillGrid();

                //    TxtPageNo.Text = "1";
                //    TxtPageNo.ReadOnly = false;
                //    this.CurrentPageIndex = 1;
                //    TxtPageNo.Text = CurrentPageIndex.ToString();
                //    FillGrid();
                //}

                //else
                //{

                //    FillGrid();
                //    TxtPageNo.ReadOnly = true;
                //    CmbPageSize.SelectedIndex = 0;
                //    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //    TxtPageNo.Text = "1";
                //    BtnFirst.Visible = false;
                //    BtnLast.Visible = false;
                //    BtnPrevious.Visible = false;
                //    BtnNext.Visible = false;
                //    FillGrid();
                //}
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    DtData1.Rows.Clear();
                    GrdSCPoInn.Rows.Clear();
                    GrdflxSCPOAmd.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";

                }
            }
        }
        #region Watermark
        private void Watermark()
        {
            TxtSSCCode.ForeColor = Color.Gray;
            TxtSSCCode.Text = "Press F1 For Choose";
            this.TxtSSCCode.Leave += new System.EventHandler(this.TxtSSCCode_Leave);
            this.TxtSSCCode.Enter += new System.EventHandler(this.TxtSSCCode_Enter);
            TxtSSCPoNo.ForeColor = Color.Gray;
            TxtSSCPoNo.Text = "Press F1 For Choose";
            this.TxtSSCPoNo.Leave += new System.EventHandler(this.TxtSSCPoNo_Leave);
            this.TxtSSCPoNo.Enter += new System.EventHandler(this.TxtSSCPoNo_Enter);
            TxtItemCode.ForeColor = Color.Gray;
            TxtItemCode.Text = "Press F1 For Choose";
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);

            TxtSLoccode.Text = "Press F1 For Choose";
            this.TxtSLoccode.Leave += new System.EventHandler(this.TxtSLoccode_Leave);
            this.TxtSLoccode.Enter += new System.EventHandler(this.TxtSLoccode_Enter);
            TxtSLoccode.ForeColor = Color.Gray;

            TxtSSCAmdNo.Text = "Press F1 For Choose";
            this.TxtSSCAmdNo.Leave += new System.EventHandler(this.TxtSSCAmdNo_Leave);
            this.TxtSSCAmdNo.Enter += new System.EventHandler(this.TxtSSCAmdNo_Enter);
            TxtSSCAmdNo.ForeColor = Color.Gray;
        }
        #endregion

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                // CodeGen();
                //TxtSubContCode.Focus();
            }
        }

        private void TxtSubContCode_TextChanged(object sender, EventArgs e)
        {
            TxtDueDate.Focus();
        }

        private void TxtDueDate_TextChanged(object sender, EventArgs e)
        {
            TxtConctPerson.Focus();
        }

        private void TxtSSCCode_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                Callsearch("SCCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCCode_Enter(object sender, EventArgs e)
        {
            if (TxtSSCCode.Text == "Press F1 For Choose")
            {
                TxtSSCCode.Text = "";
                TxtSSCCode.ForeColor = Color.Black;
            }
        }

        private void TxtSSCCode_Leave(object sender, EventArgs e)
        {
            if (TxtSSCCode.Text.Length == 0)
            {
                TxtSSCCode.Text = "Press F1 For Choose";
                TxtSSCCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
                TxtItemCode.ForeColor = Color.Black;
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtItemCode.Text.Length == 0)
            {
                TxtItemCode.Text = "Press F1 For Choose";
                TxtItemCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCPoNo_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                Callsearch("SCPo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCPoNo_Enter(object sender, EventArgs e)
        {
            if (TxtSSCPoNo.Text == "Press F1 For Choose")
            {
                TxtSSCPoNo.Text = "";
                TxtSSCPoNo.ForeColor = Color.Black;
            }
        }

        private void TxtSSCPoNo_Leave(object sender, EventArgs e)
        {
            if (TxtSSCPoNo.Text.Length == 0)
            {
                TxtSSCPoNo.Text = "Press F1 For Choose";
                TxtSSCPoNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSSCPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCPo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }

                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }

        }

        private void TxtSSCPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCPo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void SFill()
        {
            //GrdSSuppEnq.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.SelectOpeamd(TxtSSCAmdNo.Text, TxtSSCCode.Text, TxtSSCPoNo.Text, txtFrom.Text, txtTo.Text, MdlAuto.StrAccYear, "Process", TxtItemCode.Text, TxtSLoccode.Text, "", "", comboBox1.Text);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdSSuppEnq.DataSource = DS;
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
               /* for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = DS.Rows[i]["SubConPoAmdNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["SubConPoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Rows[i]["PoNo"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Rows[i]["PartyName"].ToString();
                    GrdSSuppEnq[i + 1, 8] = DS.Rows[i]["Status"].ToString();
                }*/
            }
           
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        private void Emp()
        {
            if (TxtSSCCode.Text == "Press F1 For Choose")
            {
                TxtSSCCode.Text = "";
            }
            if (TxtSSCPoNo.Text == "Press F1 For Choose")
            {
                TxtSSCPoNo.Text = "";
            }
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
            }
            if (TxtSSCAmdNo.Text == "Press F1 For Choose")
            {
                TxtSSCAmdNo.Text = "";
            }
            if (TxtSLoccode.Text == "Press F1 For Choose")
            {
                TxtSLoccode.Text = "";
            }
        }

        private void Emp1()
        {
            if (TxtSSCCode.Text == "")
            {
                TxtSSCCode.ForeColor = Color.Gray;
                TxtSSCCode.Text = "Press F1 For Choose";
                this.TxtSSCCode.Leave += new System.EventHandler(this.TxtSSCCode_Leave);
                this.TxtSSCCode.Enter += new System.EventHandler(this.TxtSSCCode_Enter);
            }
            if (TxtSSCPoNo.Text == "")
            {
                TxtSSCPoNo.ForeColor = Color.Gray;
                TxtSSCPoNo.Text = "Press F1 For Choose";
                this.TxtSSCPoNo.Leave += new System.EventHandler(this.TxtSSCPoNo_Leave);
                this.TxtSSCPoNo.Enter += new System.EventHandler(this.TxtSSCPoNo_Enter);

            }
            if (TxtItemCode.Text == "")
            {
                TxtItemCode.ForeColor = Color.Gray;
                TxtItemCode.Text = "Press F1 For Choose";
                this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
                this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            }
            if (TxtSLoccode.Text == "")
            {
                TxtSLoccode.Text = "Press F1 For Choose";
                this.TxtSLoccode.Leave += new System.EventHandler(this.TxtSLoccode_Leave);
                this.TxtSLoccode.Enter += new System.EventHandler(this.TxtSLoccode_Enter);
                TxtSLoccode.ForeColor = Color.Gray;
            }
            if (TxtSSCAmdNo.Text == "")
            {
                TxtSSCAmdNo.Text = "Press F1 For Choose";
                this.TxtSSCAmdNo.Leave += new System.EventHandler(this.TxtSSCAmdNo_Leave);
                this.TxtSSCAmdNo.Enter += new System.EventHandler(this.TxtSSCAmdNo_Enter);
                TxtSSCAmdNo.ForeColor = Color.Gray;
            }
        }

        private void txtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, txtFrom);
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

        private void txtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(txtFrom, txtTo);
        }

        private void txtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(txtFrom, txtTo);
        }

        private void txtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(txtFrom, txtTo);
        }

        private void txtTo_Leave(object sender, EventArgs e)
        {
            if (txtTo.Text != "")
            {
                if (SW.ValidateLeafYear(txtTo) == false)
                {
                    SW.CheckDate(txtFrom, txtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void txtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, txtFrom);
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            txtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");

        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtTo.Text), Convert.ToDateTime(txtFrom.Text), "To Date") == false)
            {
                txtFrom.Text = "";
                txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            txtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (txtTo.Text != "")
            {
                if (txtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtFrom.Text), Convert.ToDateTime(txtTo.Text), "From Date") == false)
                    {
                        txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void TxtConctPerson_Leave(object sender, EventArgs e)
        {
            GrdflxSCPOAmd.Focus();
        }

        private void GrdflxSCPO_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdflxSCPOAmd.Row;
            if (CurrentRow != -2)
            {
                if (GrdflxSCPOAmd[CurrentRow, 1] != null)
                {
                    if (GrdflxSCPOAmd.ColSel == 6)
                    {

                        //PnlSC.Visible = true;
                        //PnlSC.BringToFront();

                        Grpinner.Visible = true;
                        Grpinner.BringToFront();

                        GrdflxSCPOAmd.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurAmdNo.Text;
                        TxtInnPodate.Text = TxtPurAmdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);


                        if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]) != "")
                        {
                            if (GrdflxSCPOAmd.ColSel == 6)
                            {

                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }

                                if (DtDataPOSch.Rows.Count >= 1 && DtData1.Rows.Count<= 0)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                                GrdSCPoInn.Focus();
                            }
                        }
                        for (int i = 0; i < GrdSCPoInn.RowCount; i++)
                        {
                            GrdSCPoInn.Rows[i].Cells[2].ReadOnly = false;
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");

                    }
                    else if (ChkOrder.Checked == true)
                    {
                        GrdflxSCPOAmd.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurAmdNo.Text;
                        TxtInnPodate.Text = TxtPurAmdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);

                        if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]) != "")
                        {
                            if (GrdflxSCPOAmd.ColSel == 6)
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                if (DtDataPOSch.Rows.Count >= 1 && DtData1.Rows.Count <= 0)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                            }
                        }
                        for (int i = 0; i < GrdSCPoInn.RowCount; i++)
                        {
                            GrdSCPoInn.Rows[i].Cells[2].Value = "0.00";
                            GrdSCPoInn.Rows[i].Cells[2].ReadOnly = true;
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");
                    }

                    else
                    {
                        if (GrdflxSCPOAmd.ColSel == 6)
                        {
                            if (ChkOrder.Checked == false)
                            {
                                if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 4]) != "0.00")
                                {
                                    MainVisibleStatus("Disable");
                                    TxtInnPoNo.Text = TxtPurAmdNo.Text;
                                    TxtInnPodate.Text = TxtPurAmdDate.Text;
                                    TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                                    TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);

                                    GrdflxSCPOAmd.Visible = true;
                                    // PnlSC.Visible = true;
                                    Grpinner.Visible = true;
                                    Grpinner.BringToFront();
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                    if (DtDataPOSch.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                    }
                                    GrdSCPoInn.Focus();
                                    MainVisibleStatus("Disable");
                                }
                            }
                            else if (ChkOrder.Checked == true)
                            {
                                GrdflxSCPOAmd.Visible = true;
                                MainVisibleStatus("Disable");
                                TxtInnPoNo.Text = TxtPurAmdNo.Text;
                                TxtInnPodate.Text = TxtPurAmdDate.Text;
                                TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);

                                //  PnlSC.Visible = true;
                                Grpinner.Visible = true;
                                Grpinner.BringToFront();
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                if (DtDataPOSch.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                                GrdSCPoInn.Focus();
                                MainVisibleStatus("Disable");
                            }
                        }
                    }
                    GrdflxSCPOAmd.Visible = true;
                }
            }
            TotCalculation();
        }

        private void GrdflxSCPO_Enter(object sender, EventArgs e)
        {
          
        }

        private void GrdflxSCPO_Leave(object sender, EventArgs e)
        {
          
        }

        private void GrdflxSCPO_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdflxSCPO_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void GrdSSuppEnq_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdSSuppEnq.Row;
            if (Convert.ToString(GrdSSuppEnq[selectedRow, 1]) != "" || Convert.ToString(GrdSSuppEnq[selectedRow, 1]) != null)
            {
                if (GrdSSuppEnq.ColSel == 9)
                {
                    SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    string sp = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                    string[] no = sp.Split('/');
                    TxtPurAmdNo.Text = no[0].Substring(no[0].Length - 4, 4);
                    // TxtPurAmdNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                    TxtPurAmdDate.Text = SW.SWGet_Name("SubConPoAmdDate", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", sp);
                    DisplaySubHeaderTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                    DisplayAmdDtTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                    DisplayAmdInnerTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "SupSchedule");
                    DisplaypoTermsCondition(Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "sELECTerms");
                    TotCalculation();
                    TbCtrlSCPO.SelectedTab = Add;
                    ChkPreClose.Visible = true;
                    ChkPreClose.Enabled = true;
                    TxtPurAmdNo.Focus();
                    GrdSSuppEnq.Col = 1;
                }
                else if (GrdSSuppEnq.ColSel == 10)
                {
                    if ((SW.ChkReverseData("This SC Purchase Order AmendMent  No", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "Status", "Approved", " SC Purchase Order Approval")) == false)
                    {
                        return;
                    }
                    StrAction = "Delete";
                    TxtPurAmdNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                    SW.SetFunctionalrights("Purchase", "SubCon PO Amendment GST");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allow", CompanyName);
                        return;
                    }
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            GrdSSuppEnq.Col = 1;
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectOpeamd(Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "", "", "", "", "", "Delete", MdlAuto.StrUserName, "", "", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSSCCode.Clear();
                                FillGrid();
                                //CmbPageSize.SelectedIndex = 0;
                                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                //TxtPageNo.Text = "1";

                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            if (GrdSSuppEnq.Rows.Count > 1)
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
                        GrdSSuppEnq.Col = 1;
                    }
                }
            }
        }

        private void GrdSCPoInn_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxSCPOAmd.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCVsOp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
                if (TotalPage < 0)
                {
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
            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }



        private void label17_Click(object sender, EventArgs e)
        {

        }

        private void TxtPurOrdNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PurOrd");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
            FrmV.ShowDialog(this);

        }

        private void TxtSLoccode_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCAmdNo_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                Callsearch("AmendSCNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }

        }

        private void TxtSLoccode_Enter(object sender, EventArgs e)
        {
            if (TxtSLoccode.Text == "Press F1 For Choose")
            {
                TxtSLoccode.Text = "";
                TxtSLoccode.ForeColor = Color.Black;
            }
        }
        private void TxtSLoccode_Leave(object sender, EventArgs e)
        {
            if (TxtSLoccode.Text.Length == 0)
            {
                TxtSLoccode.Text = "Press F1 For Choose";
                TxtSLoccode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSLoccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSLoccode_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCAmdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AmendSCNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCAmdNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (GrdSSuppEnq.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("AmendSCNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSSCAmdNo_Leave(object sender, EventArgs e)
        {
            if (TxtSLoccode.Text.Length == 0)
            {
                TxtSLoccode.Text = "Press F1 For Choose";
                TxtSLoccode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSSCAmdNo_Enter(object sender, EventArgs e)
        {
            if (TxtSLoccode.Text == "Press F1 For Choose")
            {
                TxtSLoccode.Text = "";
                TxtSLoccode.ForeColor = Color.Black;
            }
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
            FillGrid();
            TxtPageNo_Validated("", e);
            TxtSLoccode.Focus();
        }



        private void GrdflxSCPOAmd_TextChanged(object sender, EventArgs e)
        {
            if (GrdflxSCPOAmd.ColSel == 5)
            {
                SW.SWGridValidate(GrdSCPoInn);

            }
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
            SW.NumberFormat(textBox2);
        }

        private void GrdflxSCPOAmd_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GrdflxSCPOAmd.Cols[5].Editor = this.textBox1;
            GrdflxSCPOAmd.Cols[6].Editor = this.textBox2;
            GrdflxSCPOAmd.Cols[14].Editor = this.textBox4;
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdflxSCPOAmd.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 5]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 5] = "0.00";
                }

                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 8]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 8] = "0.00";

                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 9]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 10]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 10] = "0.00";
                }

                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 16]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 17]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 18]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 19]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 20]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 21]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 21] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 22]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 23]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(GrdflxSCPOAmd[i + 1, 24]) == "")
                {
                    GrdflxSCPOAmd[i + 1, 24] = "0.00";
                }
            }
        }

        private void GrdflxSCPOAmd_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void ChkPreClose_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPreClose.Checked == true)
            {
                lblRem.Visible = true;
                TxtRem.Visible = true;
                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectOpe(TxtLocCode.Text  + TxtPurOrdNo.Text + '/' + TxtAccYear.Text, "", "", "", "", MdlAuto.StrAccYear, "PRECLOSEPO", "", "", "", "");
                double PNDQtyValueCal = 0.00;
                if (DeleteDtData.Rows.Count > 0)
                {
                    object PNDQtyValue = DeleteDtData.Compute("Sum(POPending)", "");
                    if (Convert.ToString(PNDQtyValue) != "")
                    {
                        PNDQtyValueCal = Convert.ToDouble(PNDQtyValue);
                    }
                    else
                    {
                        PNDQtyValueCal = 0.00;
                    }
                }
                       int PreClose1;
                        if (ChkPreClose.Checked == true)
                        {
                            PreClose1 = 1;
                        }
                        else
                        {
                            PreClose1 = 0;
                        }
                        if (PreClose1 == 0)
                        {
                            if (PNDQtyValueCal > 0)
                            {
                                PopUp pop = new PopUp();
                                pop.Data(DeleteDtData, this, "SC PO", null);
                                pop.ShowDialog();
                            }
                            else
                            {
                                MessageBox.Show("Available Pending Qty is : 0", SW.strCompanyName);
                                ChkPreClose.Checked = false;
                            }
                        }
            }
            else
            {
                lblRem.Visible = false;
                TxtRem.Visible = false;
            }
        }

        private void GrdSSuppEnq_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
            GrdSSuppEnq.Select(1, 1);
        }

        private void GrdflxSCPOAmd_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdflxSCPOAmd.ColSel == 1)
            //{

            //    Callsearch("SCEnqDt");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmd");
            //    FrmV.ShowDialog(this);

            //}
            //}
            int selectedRow = GrdflxSCPOAmd.Row;

            //if (GrdflxSCPOAmd.ColSel == 1)
            //{
            if (selectedRow > 1)
            {
                Callsearch("SCEnqDt");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {

        }

        private void BtnListItem_Click_1(object sender, EventArgs e)
        {

            InnerPanel.Visible = true;
            GrpItemSelect.Visible = true;
            InnerPanel.BringToFront();
            GrpItemSelect.BringToFront();
            //  GrpCurrency.Visible = false;

            c1FlexGridItem.Rows.Count = 1;
            c1FlexGridItem.Rows.Count = 2;

            c1FlexGridItem.Visible = true;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable dt = new DataTable();

            dt = BL.SelectOpe("", TxtSubContCode.Text, "", "", "", "", "ItemType1", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGridItem.Rows.Add();
                    c1FlexGridItem[i + 1, 1] = dt.Rows[i]["Item Code"].ToString();
                    c1FlexGridItem[i + 1, 2] = dt.Rows[i]["Item Name"].ToString();
                    c1FlexGridItem[i + 1, 3] = dt.Rows[i]["Operation Code"].ToString();
                    c1FlexGridItem[i + 1, 4] = dt.Rows[i]["Operation Name"].ToString();
                    c1FlexGridItem[i + 1, 5] = dt.Rows[i]["Uom"].ToString();
                    c1FlexGridItem[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(c1FlexGridItem);
        }

        private void button1_Click(object sender, EventArgs e)
        {

            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
            //if (CmbPOType.Text == "IMPORT")
            //{
            //    GrpCurrency.Visible = true;
            //}
            //else
            //{
            //    GrpCurrency.Visible = false;
            ////}
            //GrdflxSCPOAmd.Rows.Count = 1;
            //GrdflxSCPOAmd.Rows.Count = 2;
            //DataTable dt = new DataTable();
            //DataTable DtItem = new DataTable();
            //DataRow DRow = null;
            //dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            //dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            //dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            //dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            //for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            //{
            //    if (Convert.ToBoolean(c1FlexGridItem[i, 5]) == true)
            //    {
            //        DRow = dt.NewRow();
            //        DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
            //        DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
            //        DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
            //        DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
            //        dt.Rows.Add(DRow);
            //        DtItem = dt;
            //    }
            //}

            //if (DtItem.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DtItem.Rows.Count; i++)
            //    {
            //        GrdflxSCPOAmd.Rows.Add();
            //        GrdflxSCPOAmd[i + 1, 1] = DtItem.Rows[i]["ItemCode"].ToString();
            //        GrdflxSCPOAmd[i + 1, 2] = DtItem.Rows[i]["ItemName"].ToString();
            //        GrdflxSCPOAmd[i + 1, 6] = DtItem.Rows[i]["Uom"].ToString();
            //        // Gr//dflxSCPOAmd[i + 1, 13] = DtItem.Rows[i]["Rate"].ToString();
            //        //GrdflxSupEnq[i + 1, 5] = DtItem.Rows[i]["ItemCode"].ToString();
            //        //GrdflxSupEnq[i + 1, 6] = DtItem.Rows[i]["ItemName"].ToString();
            //    }
            //}

            //SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
        }

        private void GrdflxSCPOAmd_LeaveCell(object sender, EventArgs e)
        {
            if (GrdflxSCPOAmd.ColSel == 16)
            {
                check();
                TotCalculation();
            }
        }

        private void GrdflxSCPOAmd_EnterCell(object sender, EventArgs e)
        {
            if (GrdflxSCPOAmd.ColSel == 16)
            {
                check();
                TotCalculation();
            }
        }

        private void GrdflxSCPOAmd_BeforeEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            string POOpen = SW.SWGet_Name("OpenOrder", "Tbl_SCPOHd", "PoNo", TxtPurOrdNo.Text);
            for (int i = 0; i < GrdflxSCPOAmd.Rows.Count; i++)
            {


                if (POOpen == "1")
                {
                    if (e.Row == i && e.Col == 3)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i && e.Col == 4)
                    {
                        e.Cancel = true;
                    }
                }
                else
                {
                    if (e.Row == i && e.Col == 3)
                    {
                        e.Cancel = false;
                    }
                    if (e.Row == i && e.Col == 4)
                    {
                        e.Cancel = false;
                    }
                }
            }
        }
        private void FillInnerGridTerms(DataTable DataTab, String st)
        {
            int selectedRow = FlxGrdCustItemMap.Row;
            //if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPO[selectedRow, 1])))
            //{
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData7")
            {
                FlxGrdCustItemMap.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData7.Rows[inti]["PONo"].ToString() == Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text)))
                    {
                        FlxGrdCustItemMap.Rows.Add();
                        FlxGrdCustItemMap[inti + 1, 1] = DataTab.Rows[inti]["TermsCondition"].ToString();
                        FlxGrdCustItemMap[inti + 1, 2] = DataTab.Rows[inti]["TermsId"].ToString();
                        TxtTermstype.Text = DataTab.Rows[inti]["TermsType"].ToString();
                        intr += 1;
                    }
                }
            }
            // }
        }


        private void BtnTerms_Click(object sender, EventArgs e)
        {
            PnlTermsCondition.Visible = true;
            FlxGrdCustItemMap.Visible = true;
            PnlTermsCondition.BringToFront();
            FlxGrdCustItemMap.BringToFront();
            TxtPDcNo1.Text = TxtPurAmdNo.Text;
            TxtPDcDate1.Text = TxtPurAmdDate.Text;
            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGridTerms(DtData7, "DtData7");
                }
                else
                {
                  
                  
                    FlxGrdCustItemMap.Rows.Count = 1;
                    //ShowRecord = "";
                    DataTable dt = BL.SelectOpeamd(Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + '/' + TxtAccYear.Text), "", "", "", "", "", "SuppPOAmdTerms", "", "", "", "", "");
                    int row = dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            FlxGrdCustItemMap.Rows.Add();

                            FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["TermsCondition"].ToString();
                            FlxGrdCustItemMap[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                            TxtTermstype.Text = dt.Rows[i]["TermsType"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);

                    }
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGridTerms(DtData7, "DtData7");
                }
                else
                {


                    FlxGrdCustItemMap.Rows.Count = 1;
                    //ShowRecord = "";
                    DataTable dt = BL.SelectOpeamd(Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + '/' + TxtAccYear.Text), "", "", "", "", "", "SuppPOAmdTerms", "", "", "", "", "");
                    int row = dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            FlxGrdCustItemMap.Rows.Add();

                            FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["TermsCondition"].ToString();
                            FlxGrdCustItemMap[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                            TxtTermstype.Text = dt.Rows[i]["TermsType"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);

                    }
                }

            }
        }

        private void BtnpacDet_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlxGrdCustItemMap.RowSel;
            DataTable DtData6 = new DataTable();

            DtData6.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            //  DtData6.Columns.Add(new DataColumn("PoDate", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TermsId", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData6.Columns.Add(new DataColumn("TermsType", typeof(string)));
            for (int j = 1; j < FlxGrdCustItemMap.Rows.Count; j++)
            {
                DRow8 = DtData6.NewRow();
                DRow8["PoAmdNo"] = Convert.ToString(TxtLocCode.Text + TxtPurAmdNo.Text + '/' + TxtAccYear.Text);
                DRow8["TermsCondition"] = Convert.ToString(FlxGrdCustItemMap[j, 1]);
                DRow8["TermsId"] = Convert.ToDouble(FlxGrdCustItemMap[j, 2]);
                DRow8["SINO"] = Convert.ToInt32(j);
                DRow8["TermsType"] = TxtTermstype.Text;
                DtData6.Rows.Add(DRow8);
                DtAllocate6 = DtData6;
            }
            DtData7 = DtData6.Copy();
            PnlTermsCondition.Visible = false;
        }

        private void BtnPacCancel_Click(object sender, EventArgs e)
        {
            PnlTermsCondition.Visible = false;
            FlxGrdCustItemMap.Rows.Count = 1;
        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                int selectedRow = FlxGrdCustItemMap.Row;
                Callsearch("Terms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);

            }
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;

            if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdCustItemMap.ColSel == 1)
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }
                //if (FlexGrdCustEnquiry.ColSel == 26)
                //{
                //    int selectedRow = FlexGrdCustEnquiry.RowSel;
                //    if (FlexGrdCustEnquiry[selectedRow, 1] != "")
                //    {
                //        FlexGrdCustEnquiry.Cols[26].AllowEditing = false;
                //        Callsearch("CustRevNo");
                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                //        FrmV.ShowDialog(this);
                //    }
                //}
            }


            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlxGrdCustItemMap.RowSel;
                int Col = FlxGrdCustItemMap.ColSel;

                FlxGrdCustItemMap.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }

        }

        private void TxtTermstype_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtTermstype_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TermsNew");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtTermstype_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TermsNew");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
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

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            } 
        }

        private void TxtBudgetCode_DoubleClick(object sender, EventArgs e)
        {
            {
                Callsearch("Scpobudget");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtBudgetCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Scpobudget");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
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

        private void TxtBudgetCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Scpobudget");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            } 
        }

        private void GrdflxSCPOAmd_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdflxSCPOAmd.Row;
            if (CurrentRow != -2)
            {
                if (GrdflxSCPOAmd[CurrentRow, 1] != null)
                {
                    if (GrdflxSCPOAmd.ColSel == 6)
                    {

                        //PnlSC.Visible = true;
                        //PnlSC.BringToFront();

                        Grpinner.Visible = true;
                        Grpinner.BringToFront();

                        GrdflxSCPOAmd.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurAmdNo.Text;
                        TxtInnPodate.Text = TxtPurAmdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);


                        if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]) != "")
                        {
                            if (GrdflxSCPOAmd.ColSel == 6)
                            {

                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }

                                if (DtDataPOSch.Rows.Count >= 1 && DtData1.Rows.Count <= 0)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                                GrdSCPoInn.Focus();
                            }
                        }
                        for (int i = 0; i < GrdSCPoInn.RowCount; i++)
                        {
                            GrdSCPoInn.Rows[i].Cells[2].ReadOnly = false;
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");

                    }
                    else if (ChkOrder.Checked == true)
                    {
                        GrdflxSCPOAmd.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurAmdNo.Text;
                        TxtInnPodate.Text = TxtPurAmdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);

                        if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]) != "")
                        {
                            if (GrdflxSCPOAmd.ColSel == 6)
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                if (DtDataPOSch.Rows.Count >= 1 && DtData1.Rows.Count <= 0)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                            }
                        }
                        for (int i = 0; i < GrdSCPoInn.RowCount; i++)
                        {
                            GrdSCPoInn.Rows[i].Cells[2].Value = "0.00";
                            GrdSCPoInn.Rows[i].Cells[2].ReadOnly = true;
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");
                    }

                    else
                    {
                        if (GrdflxSCPOAmd.ColSel == 6)
                        {
                            if (ChkOrder.Checked == false)
                            {
                                if (Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]) != "0.00")
                                {
                                    MainVisibleStatus("Disable");
                                    TxtInnPoNo.Text = TxtPurAmdNo.Text;
                                    TxtInnPodate.Text = TxtPurAmdDate.Text;
                                    TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                                    TxtinnerPartName.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 3]);

                                    GrdflxSCPOAmd.Visible = true;
                                    // PnlSC.Visible = true;
                                    Grpinner.Visible = true;
                                    Grpinner.BringToFront();
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                    if (DtDataPOSch.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                    }
                                    GrdSCPoInn.Focus();
                                    MainVisibleStatus("Disable");
                                }
                            }
                            else if (ChkOrder.Checked == true)
                            {
                                GrdflxSCPOAmd.Visible = true;
                                MainVisibleStatus("Disable");
                                TxtInnPoNo.Text = TxtPurAmdNo.Text;
                                TxtInnPodate.Text = TxtPurAmdDate.Text;
                                TxtInnPartCode.Text = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);

                                //  PnlSC.Visible = true;
                                Grpinner.Visible = true;
                                Grpinner.BringToFront();
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                if (DtDataPOSch.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtDataPOSch, "DtDataPOSch");
                                }
                                GrdSCPoInn.Focus();
                                MainVisibleStatus("Disable");
                            }
                        }
                    }
                    GrdflxSCPOAmd.Visible = true;
                }
            }
            if (GrdflxSCPOAmd.ColSel == 29)
            {
                DialogResult result = openFileDialog1.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    GrdflxSCPOAmd[CurrentRow, 31] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(GrdflxSCPOAmd[CurrentRow, 31]));
                    String Path = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 31]);
                    String Itemcode = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 1]);
                    String DawingNo = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 28]);
                    string item = Itemcode + DawingNo;
                    FileCopy(Path, item);
                    GrdflxSCPOAmd[CurrentRow, 31] = Convert.ToString(UplodeFile);
                }
            }
            if (GrdflxSCPOAmd.ColSel == 30)
            {
                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        string PAth = Convert.ToString(GrdflxSCPOAmd[CurrentRow, 29]);
                        string targetURL = "http:" + PAth;
                        System.Diagnostics.Process.Start(targetURL);
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdflxSCPOAmd[CurrentRow, 31]));
                    }
                }
                else
                {
                    System.Diagnostics.Process.Start(Convert.ToString(GrdflxSCPOAmd[CurrentRow, 31]));
                }
                
            }

            TotCalculation();
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                            string File = System.IO.Path.GetFileName(ExsitFile);

                            if (File == fileName + "." + sps.Last())
                            {
                                try
                                {
                                    System.IO.File.Delete(ExsitFile);
                                }
                                catch (System.IO.IOException iox)
                                {
                                    Console.WriteLine(iox.Message);
                                }
                            }
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\SCPO";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\SCPO\\" + fileName + "." + sps.Last();
                            string File = System.IO.Path.GetFileName(ExsitFile);

                            //if (File == fileName + "." + sps.Last())
                            //{
                            //    try
                            //    {
                            //        System.IO.File.Delete(ExsitFile);
                            //    }
                            //    catch (IOException iox)
                            //    {
                            //        Console.WriteLine(iox.Message);
                            //    }
                            //}
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                }
                else
                {
                    if (Convert.ToString(filepath) != "")
                    {
                        //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName = Item;
                        fileName = fileName.Replace("/", "-");

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\SCPOAMD";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\SCPOAMD\\" + fileName + "." + sps.Last();
                        string File = System.IO.Path.GetFileName(ExsitFile);

                        //if (File == fileName + "." + sps.Last())
                        //{
                        //    try
                        //    {
                        //        System.IO.File.Delete(ExsitFile);
                        //    }
                        //    catch (IOException iox)
                        //    {
                        //        Console.WriteLine(iox.Message);
                        //    }
                        //}
                        System.IO.File.Copy(sourceFile, destFile, true);
                    }
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void GrdflxSCPOAmd_Enter(object sender, EventArgs e)
        {
            check();
            int CurrentRow = GrdflxSCPOAmd.Row;
            if (CurrentRow != -2)
            {
                GrdflxSCPOAmd[CurrentRow, 6] = "Click";
                if (GrdflxSCPOAmd.ColSel == 7 || GrdflxSCPOAmd.ColSel == 8 || GrdflxSCPOAmd.ColSel == 9)
                {
                    TotCalculation();
                }
                if (TxtQuotNo.Text != "")
                {
                    if (GrdflxSCPOAmd.Rows.Count > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                    LblInsRow.Visible = true;
                }
                if (GrdflxSCPOAmd.ColSel == 1)
                {
                    LblHelp2.Visible = true;
                }
                else
                {
                    LblHelp2.Visible = false;
                }
            }
        }

        private void GrdflxSCPOAmd_KeyDown(object sender, KeyEventArgs e)
        {

            //if (GrdflxSCPOAmd.ColSel == 1)
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("SCEnqDt");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmd");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }

            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdflxSCPOAmd, GrdflxSCPOAmd.Cols.Count, 13);
            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    SW.C1RowDelete(GrdflxSCPOAmd);
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    SW.C1RowInsert(GrdflxSCPOAmd);
            //}
            //SW.SWRowHeaderNocomp(GrdflxSCPOAmd);
            int selectedRow = GrdflxSCPOAmd.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                //SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdflxSCPOAmd.ColSel == 4)
                {

                    {
                        if (selectedRow > 1)
                        {
                            Callsearch("SCEnqDt");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                            FrmV.ShowDialog(this);
                        }
                    }
                }

                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (Convert.ToString(GrdflxSCPOAmd[GrdflxSCPOAmd.Row, GrdflxSCPOAmd.ColSel]) != "")
            {
                if (e.KeyCode == Keys.F2)
                {
                    
                        SW.C1RowDelete(GrdflxSCPOAmd);
                        SW.SWRowHeaderNoComp(GrdflxSCPOAmd);
                    
                }
            }
            else
            {
                if (e.KeyCode == Keys.F2)
                {
                   
                        SW.C1RowDelete(GrdflxSCPOAmd);
                        SW.SWRowHeaderNoComp(GrdflxSCPOAmd);
                    
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxSCPOAmd);
                SW.SWRowHeaderNoComp(GrdflxSCPOAmd);
            }
            else if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdflxSCPOAmd, GrdflxSCPOAmd.Cols.Count, 13);
                SW.SWRowHeaderNoComp(GrdflxSCPOAmd);
            }
        }

        private void GrdflxSCPOAmd_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxSCPOAmd.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCEnqDt");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPoAmdGST");
                    FrmV.ShowDialog(this);
                }
                e.Handled = true;
            }
        }

        private void GrdflxSCPOAmd_Leave(object sender, EventArgs e)
        {
            Stringcheck();
            check();
            int CurrentRow = GrdflxSCPOAmd.Row;
            //   GrdflxSCPOAmd[CurrentRow, 4] = "Click";
            if (GrdflxSCPOAmd.ColSel == 7 || GrdflxSCPOAmd.ColSel == 9)
            {
                TotCalculation();
            }
            if (TxtQuotNo.Text != "")
            {
                if (GrdflxSCPOAmd.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                LblHelp2.Visible = false;
            }

            //PnlSC.Visible = false;
        }

        private void TxtValidupto_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtValidupto);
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

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
        //    try
        //    {
        //        int keyascii = 0;
        //        keyascii = Convert.ToInt32(e.KeyChar);
        //        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
        //        {
        //            if (SW.SWDateChar(keyascii) != 0)
        //            {
        //                e.Handled = true;
        //                SW.SWDate(keyascii, TxtEffDate);
        //            }
        //            else
        //            {
        //                e.Handled = true;
        //            }
        //        }
        //        else
        //        {
        //            e.Handled = false;
        //        }
        //    }

        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtValidupto.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void chkReason_CheckedChanged(object sender, EventArgs e)
        {
            if (chkReason.Checked == true)
            {
                txtReason.Visible = true;
            }
            else
            {
                txtReason.Visible = false;
            }
        }




    }
}




