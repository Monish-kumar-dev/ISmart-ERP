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
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
namespace SWOT_MFG
{
    public partial class FrmSCPO : Form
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
        String StrAction, ErrorResult ,Approveditem;
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "";
        int _intInc_No;
        DataSet DS = new DataSet();
        DataTable dt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int PageSize = 10;
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        string Approve = "";
        string po;
        public FrmSCPO(string PONo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
            lblAppStatus.Visible = false;
            CmbStatus.Visible = false;
            lblAppBy.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(PONo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                Approve = "1";
                TbCtrlSCPO.TabPages.Remove(Edit);
                string sp = (Convert.ToString(PONo));
                string[] sps;
                po = PONo;
                TxtLocCode.Text = SW.SWGet_Name("LocationCode", "Tbl_SCPOHd", "PoNo", PONo);
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                sps = sp.Split("/".ToCharArray());
                TxtPurOrdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocCode.Text.ToString().Length));
                TxtAccYear.Text = sps[1];
                DisplayHeaderTable(PONo);
                DisplayDtTable(PONo);
                DisplayInnerTable(PONo, "SelectInn");
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                lblAppStatus.Visible = true;
                CmbStatus.Visible = true;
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
            }
        }

        private void FrmSCQuot_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (Approve != "1")
            {
                SW.SetFunctionalrights("Purchase", "Sub Contractor PO");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
              
                SW.SWGridColor(GrdSCPoInn);
                GrdflxSCPO.Rows.Count = 2;
                SW.SWRowHeaderNocomp(GrdflxSCPO);
                SW.SWRowHeaderNo(GrdSCPoInn);
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
                int CurrentRow = GrdflxSCPO.Row;
                GrdflxSCPO[CurrentRow, 5] = "Click";
                txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.SWFormButtonStatus(this, "");
                PnlSC.Visible = false;
                Panel s = new Panel();
                ChkPreClose.Visible = false;
                ChkPreClose.Checked = false;
                DtData1.Columns.Add("PONo", typeof(String));
                DtData1.Columns.Add("ItemCode", typeof(String));
                DtData1.Columns.Add("OperationCode", typeof(String));
                DtData1.Columns.Add("OperationName", typeof(String));
                DtData1.Columns.Add("Qty", typeof(String));
                DtData1.Columns.Add("Rate", typeof(Double));
                DtData1.Columns.Add("Amount", typeof(Double));
                DtData1.Columns.Add("SINO", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                TxtLocCode.Focus();
                //CmbPageSize.SelectedIndex = 0;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbDelivery.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DefaultValue();
                GrdflxSCPO.Cols[3].Editor = this.textBox1;
                GrdflxSCPO.Cols[7].Editor = this.textBox3;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                // GrdflxSCPO.Cols[1].EditMask=new string(char ,);
                CmbStatus.Text = "Pending";
                button1.Enabled = false;
            }
        }

        private void DefaultValue()
        {
            txServicetaxCode.Text = "001";
            txtServiceTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txServicetaxCode.Text);
        }

        private void FrmSCQuot_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar == 13)
            //{
            //    SW.SWFormKeyPress(this, e.KeyChar);
            //}
            //else if (e.KeyChar == 39)
            //{
            //    e.Handled = true;
            //}
            //SW.EscapeEvent(this, e);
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
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocCode.Text != "")
                {
                    _intInc_No = SW.SWGetMaxCode("Tbl_SCPOHd", "IncNo", "LocationCode", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                    TxtPurOrdNo.Text = "PODJ" + Convert.ToString(string.Format("{0:D4}", _intInc_No));
                    TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }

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
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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

        private void CalculateNetTotal()
        {
            digit();
            if (Convert.ToDouble(TxtSubTotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtSerTaxPer.Text != "")
                {
                    Double TaxPer = Convert.ToDouble(TxtSerTaxPer.Text);
                    Double Tax = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) / 100));
                    TxtSerTaxAmt.Text = STCOM.STRndFormatNo(Tax, 2).ToString();
                }
                if (TxtCessPer.Text != "")
                {
                    float Cessper = float.Parse(TxtCessPer.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtShPer.Text != "")
                {
                    float SHper = float.Parse(TxtShPer.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
                    TxtShAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShAmt.Text));
                TxtNetamt.Text = NetAmt.ToString();
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                TxtCessAmt.Text = "0.00";
                TxtShAmt.Text = "0.00";
                TxtSerTaxAmt.Text = "0.00";
                TxtRoundAmt.Text = "0.00";
                TxtNetamt.Text = "0.00";
                TxtSubTotal.Text = "0.00";
            }
        }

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
        }

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            if (CmbFreight.Text == "Select")
            {
                CmbFreight.Text = "";
            }
            if (CmbModeOfDis.Text == "Select")
            {
                CmbModeOfDis.Text = "";
            }
            if (CmbDelivery.Text == "Select")
            {
                CmbDelivery.Text = "";
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PONo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            //DtData.Columns.Add(new DataColumn("IndividualRate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Operation", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            Approveditem = "";
            for (int i = 1; i < GrdflxSCPO.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["PONo"] = Convert.ToString(TxtLocCode.Text + "" + TxtPurOrdNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdflxSCPO[i, 1]);
                DRow["ItemName"] = Convert.ToString(GrdflxSCPO[i, 3]);
                DRow["Qty"] = Convert.ToString(GrdflxSCPO[i, 4]);
                DRow["UOM"] = Convert.ToString(GrdflxSCPO[i, 6]);
                //DRow["IndividualRate"] = Convert.ToString(GrdflxSCPO[i, 5]);
                // DRow["Rate"] = Convert.ToDouble(GrdflxSCPO[i, 7]);
                //DRow["Operation"] = Convert.ToString(GrdflxSCPO[i, 7]);
                DRow["Amount"] = Convert.ToString(GrdflxSCPO[i, 7]);
                DRow["Remarks"] = Convert.ToString(GrdflxSCPO[i, 8]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                Approveditem = Approveditem + "Item " + " " + i + ":" + " " + Convert.ToString(GrdflxSCPO[i, 1]) + "  " + "----> " + Convert.ToString(GrdflxSCPO[i, 3]) + Environment.NewLine;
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

            DtAllocatesch = DtData1;
            DtInsert = BL.SubContPo(Convert.ToString(TxtLocCode.Text + "" + TxtPurOrdNo.Text + "/" + TxtAccYear.Text), TxtAccYear.Text, _intInc_No, TxtPurOrdDate.Text,
            TxtQuotNo.Text, TxtQuotDate.Text, TxtSubContCode.Text,
            TxtSubContName.Text, TxtDueDate.Text, TxtConctPerson.Text, sChkOpenFlag.ToString(), sChkScheduleFlag.ToString(), TxtSerTaxPer.Text, TxtSerTaxAmt.Text,
            TxtCessPer.Text, TxtCessAmt.Text, TxtShPer.Text, TxtShAmt.Text, SW.Combobox(CmbDelivery.Text), TxtPayment.Text, TxtRemarks.Text, TxtTerms.Text, TxtSubTotal.Text,
            TxtNetamt.Text, TxtRoundAmt.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, TxtLocCode.Text,
            txtServiceTaxName.Text, txServicetaxCode.Text, SW.Combobox(CmbFreight.Text), SW.Combobox(CmbModeOfDis.Text), RoundAmtWords, PreClose, TxtRem.Text,CmbStatus.Text,TxtApprovedBy.Text,
            txtServiceTaxName.Text, txServicetaxCode.Text, TxtSerTaxPer.Text, TxtSerTaxAmt.Text, TxtEffectivedt.Text, TxtValidupto.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Convert.ToString(TxtLocCode.Text + "" + TxtPurOrdNo.Text + "/" + TxtAccYear.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                PreparedByEmail = "";
                ApprovedByEmail = "";
               if (TxtpreparedBy.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtpreparedBy.Text);
                }

                ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
             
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
                    SW.SetFunctionalrights("Purchase", "Sub Contractor PO");                  
                    SW.SWFormButtonStatus(this, "Exit");
                }
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                ClearData();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbDelivery.SelectedIndex = 0;
                SW.SetFunctionalrights("Purchase", "Sub Contractor PO");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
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
            string PONo = Environment.NewLine + "PO NO :" + " " + TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text + "" + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Subcontractor Name :" + " " + TxtSubContName.Text + "" + Environment.NewLine;

            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "SUBCONTRACTOR PURCHASE ORDER APPROVAL ";
            mail.Body = Msg + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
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
        private void ClearData()
        {
            GrdSCPoInn.Rows.Clear();
            GrdflxSCPO.Rows.Count = 1;
            SW.SWCntrlsClear(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtPurOrdNo.ReadOnly = true;
            ChkPreClose.Visible = false;
            ChkPreClose.Checked = false;
            TxtPurOrdDate.Clear();
            txtServiceTaxName.Clear();
            txServicetaxCode.Clear();
            TxtSerTaxPer.Clear();
            TxtSerTaxAmt.Clear();
            TxtCessPer.Clear();
            TxtCessAmt.Clear();
            TxtShPer.Clear();
            TxtShAmt.Clear();
            CmbFreight.SelectedIndex = -1;
            CmbModeOfDis.SelectedIndex = -1;
            CmbDelivery.SelectedIndex = -1;
            FillGrid();
            GrdflxSCPO.Rows.Count = 2;
            int CurrentRow = GrdflxSCPO.Row;
            if (CurrentRow >= 1)
            {

                GrdflxSCPO[CurrentRow, 5] = "Click";
            }
            DefaultValue();
            TxtLocCode.Focus();
            TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            lblRem.Visible = false;
            TxtRem.Visible = false;
        }

        public void Callsearch(string _strOpt)
        {
            int selectedRow = GrdflxSCPO.Row;
            switch (_strOpt)
            {
                case "SCPo":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCPO", "SCPo", MdlAuto.StrAccYear, TxtSSCCode.Text, TxtItemCode.Text, txtFrom.Text, txtTo.Text, "", "", "", "");
                    break;

                case "SCQuot":
                    //SW.SWComSearch("select QuotNo,QuotDt,SCCode,SCName,DueDt,ContactPerson from Tbl_SCQuotHd where Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "' and QuotNo Not In (Select QuotNo from Tbl_SCPOHd)", "SCQuot", "QuotNo", "QuotDt", this, "where", "Quotation No", "Quotation Date", "Desc", "SCCode", "SubContractor Code", "SCName", "SubContractor Name", "DueDt", "Due Date", "ContactPerson", "Contact Person", "", "", "", 0, "");
                    break;

                case "SCEnqDt":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCENQDT", "SCEnqDt", TxtSubContCode.Text, "", "", "", "", "", "", "", "");
                    break;

                case "SubContractor":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSUBCONTRACTOR", "SubContractor", "", "", "", "", "", "", "", "", "");
                    break;

                case "SCVsOp":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCVSOP", "SCVsOp", Convert.ToString(GrdflxSCPO[selectedRow, 1]), TxtSubContCode.Text, TxtPurOrdDate.Text, "", "", "", "", "", "");
                    break;

                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "ServiceTax":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSERVICETAX", "ServiceTax", "", "", "", "", "", "", "", "", "");
                    break;

                case "SCCode":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOSCCODE", "SCCode", MdlAuto.StrAccYear, TxtSSCPoNo.Text, TxtItemCode.Text, txtFrom.Text, txtTo.Text, "", "", "", "");
                    break;

                case "ItemCode":
                    SW.SWComSearch("PurchaseCallSearch", "SCPOITEMCODE", "ItemCode", MdlAuto.StrAccYear, TxtSSCPoNo.Text, TxtSSCCode.Text, txtFrom.Text, txtTo.Text, "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {


                case "SCPo":
                    TxtSSCPoNo.Text = FrmViewNew.listvar;
                    TxtSSCPoNo.ForeColor = Color.Black;
                    break;

                case "SCCode":
                    TxtSSCCode.Text = FrmViewNew.listvar;
                    TxtSSCCode.ForeColor = Color.Black;
                    break;

                case "ItemCode":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemCode.ForeColor = Color.Black;
                    break;

                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                   
                    DtData1.Rows.Clear();
                    GrdSCPoInn.Rows.Clear();
                    GrdflxSCPO.Rows.Count = 1;
                    GrdflxSCPO.Rows.Count = 2;

                    TxtSubContCode.Text = "";
                    TxtSubContName.Text = "";
                    TxtNetamt.Text = "0.0";
                    break;

                case "SCQuot":

                    TxtQuotNo.Text = FrmViewNew.listvar;
                    if (FrmViewNew.ListSubVar == "")
                    {
                        TxtQuotDate.Text = "";
                    }
                    else
                    {
                        TxtQuotDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    }
                    TxtSubContCode.Text = FrmViewNew.ListSubVar1;
                    TxtSubContName.Text = FrmViewNew.ListSubVar2;
                    if (FrmViewNew.ListSubVar3 == "")
                    {
                        TxtDueDate.Text = "";
                    }
                    else
                    {
                        TxtDueDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar3).ToString("dd/MM/yyyy");
                    }
                    TxtConctPerson.Text = FrmViewNew.ListSubVar4;
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_SCQuotDt where QuotNo='" + FrmViewNew.listvar + "' order by SINO", con);
                    SDA.Fill(DS, "Tbl_SCQuotDt");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 1; i < row; i++)
                        {
                            //GrdflxSCPO.Rows.Add();
                            GrdflxSCPO[i, 1] = DS.Tables[0].Rows[i]["ProductCode"].ToString();
                            GrdflxSCPO[i, 1] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ProductCode"].ToString());
                            GrdflxSCPO[i, 3] = DS.Tables[0].Rows[i]["ProductName"].ToString();
                            GrdflxSCPO[i, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                            GrdflxSCPO[i, 6] = DS.Tables[0].Rows[i]["UOM"].ToString();

                        }
                    }
                    GrdflxSCPO.Focus();
                    break;

                case "SCEnqDt":

                    int RowCount = GrdflxSCPO.Rows.Count;
                    if ((GrdflxSCPO.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(GrdflxSCPO, FrmViewNew.listvar, 1))
                        {
                            RowCount = GrdflxSCPO.Rows.Count;
                            // GrdflxSCPO.Rows.Add();
                            GrdflxSCPO[RowCount - 1, 1] = FrmViewNew.listvar;
                            GrdflxSCPO[RowCount - 1, 2] = FrmViewNew.ListSubVar2;
                            GrdflxSCPO[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            GrdflxSCPO[RowCount - 1, 6] = FrmViewNew.ListSubVar1;
                            GrdflxSCPO[RowCount - 1, 5] = "Click";
                        }
                        else
                        {
                            MessageBox.Show("This Product Code Is Already Exist", SW.strCompanyName);
                        }
                    }

                    else
                    {
                        int selectedRow = GrdflxSCPO.Row;
                        if (SW.SWFlexGridCheckReapted(GrdflxSCPO, FrmViewNew.listvar, 1))
                        {

                            GrdflxSCPO[selectedRow, 1] = FrmViewNew.listvar;
                            GrdflxSCPO[selectedRow, 2] = FrmViewNew.ListSubVar2;
                            GrdflxSCPO[selectedRow, 3] = FrmViewNew.ListSubVar;
                            GrdflxSCPO[selectedRow, 6] = FrmViewNew.ListSubVar1;
                            GrdflxSCPO[selectedRow, 5] = "Click";
                        }
                        else
                        {
                            MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdflxSCPO);

                    break;

                case "SubContractor":
                    //TxtSubContCode.Text = FrmViewNew.listvar;
                    //TxtSubContName.Text = FrmViewNew.ListSubVar;
                    //button1.Enabled = true;
                    //break;
                    // TxtSubContCode.Text = FrmViewNew.listvar;
                    //string a1 = SW.SWGet_Name("ChkSinglePo", "Tbl_SettingScreenNew", "PONO", FrmViewNew.listvar);
                    //if (a1 == "1")
                    //{
                    //    MessageBox.Show("This Supplier Code Already Moved Single PO Update the SCAmdment");
                    //    button1.Enabled = false;
                    //    TxtSubContCode.Clear();
                    //    TxtSubContName.Clear();
                    //    return;
                    //}
                    //else
                    //{
                    //    TxtSubContCode.Text = FrmViewNew.listvar;
                    //    TxtSubContName.Text = FrmViewNew.ListSubVar;
                    //    break;
                    //}
                     // TxtSubContCode.Text = FrmViewNew.listvar;
                   // string a1 = SW.SWGet_Name("PartyType", "Tbl_VendorHd", "SupCode", txtSuppCode.Text);
                     TxtSubContCode.Text = FrmViewNew.listvar;
                    string a1 = SW.SWGet_Name("Flag", "Tbl_SettingScreen", "Type", "Single Po For Single Vendor Supplier/SubContractor");
                    if (a1 == "1")
                    {
                        DataTable dt1 = new DataTable();
                        dt1 = BL.SelectOpe(TxtLocCode.Text, TxtSubContCode.Text, "", "", "", MdlAuto.StrAccYear, "ChkSinglePo", "", "", "", "");
                      
                        if (dt1.Rows.Count > 0)
                        {
                            MessageBox.Show("This SubContractor Code Already Moved SubContractor PO Please Update the SubContractorPoAmd");
                            button1.Enabled = false;
                            TxtSubContCode.Clear();
                            TxtSubContName.Clear();
                        }
                        else
                        {
                            TxtSubContCode.Text = FrmViewNew.listvar;
                            TxtSubContName.Text = FrmViewNew.ListSubVar;
                            button1.Enabled = true;
                        }

                    }
                    else
                    {
                        TxtSubContCode.Text = FrmViewNew.listvar;
                        TxtSubContName.Text = FrmViewNew.ListSubVar;
                        button1.Enabled = true;
                    }
                    break;
                   
                 
               
                case "ServiceTax":
                    txServicetaxCode.Text = FrmViewNew.listvar;
                    txtServiceTaxName.Text = FrmViewNew.ListSubVar;

                    DataTable dt = BL.SelectOpe(txServicetaxCode.Text, "", "", "", "", "", "ServiceTax", "", "", "","");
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

                    DataTable dtValidTill = BL.SelectOpe(FrmViewNew.listvar, TxtSubContCode.Text, Convert.ToString(GrdflxSCPO[GrdflxSCPO.Row, 1]), "", "", "", "ValidTill", "", "", "","");

                    string ValidTill = "";
                    if (dtValidTill.Rows.Count > 0)
                    {
                        ValidTill = Convert.ToString(dtValidTill.Rows[0]["ValidTill"]);
                        if (Convert.ToString(ValidTill) == "")
                        {
                            MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                            return;
                        }
                        else
                        {
                            //if (Convert.ToDateTime(ValidTill) > Convert.ToDateTime(TxtPurOrdDate.Text))
                            //{
                            //    MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                            //    return;
                            //}
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                        return;
                    }
                    if (SW.SWGridCheckReapted(GrdSCPoInn, FrmViewNew.listvar, 0))
                    {
                        int selectedRow = GrdflxSCPO.Row;
                        GrdSCPoInn.Rows.Add();
                        RowCount = GrdSCPoInn.RowCount;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdSCPoInn.Rows[RowCount - 2].Cells[2].Value = Convert.ToString(GrdflxSCPO[selectedRow, 4]);
                        DataTable dt1 = BL.SelectOpe(FrmViewNew.listvar, TxtSubContCode.Text, Convert.ToString(GrdflxSCPO[selectedRow, 1]), "", "", "", "Rate", "", "", "","");

                        if (dt1.Rows.Count > 0)
                        {
                            GrdSCPoInn.Rows[RowCount - 2].Cells[3].Value = dt1.Rows[0]["Rate"].ToString();
                        }
                        else
                        {
                            GrdSCPoInn.Rows[RowCount - 2].Cells[3].Value = 0;
                        }
                        GrdSCPoInn.Rows[RowCount - 1].Cells[0].Selected = true;
                        GrdSCPoInn.CurrentCell = GrdSCPoInn.Rows[RowCount - 1].Cells[0];
                        AmtCalculation();
                    }
                    else
                    {
                        MessageBox.Show("This Opearation Code Already Exist", SW.strCompanyName);
                    }
                    break;
            }
        }

        public void DisplayHeaderTable(String PONo)
        {
            int selectedRow = GrdSSuppEnq.Row;
            DataSet DS = new DataSet();
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
            }
            DS = BL.SelectOpe1(po, "", "", "", "", "", "SelectHd", "", "", "","");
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
                //if (DS.Tables[0].Rows[0]["QuotDt"].ToString() == "")
                //{
                //    TxtQuotDate.Text = "";
                //}
                //else
                //{
                //    TxtQuotDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["QuotDt"]).ToString("dd/MM/yyyy");
                //}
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
                if (Convert.ToString(DS.Tables[0].Rows[0]["Schedule"]) == "1")
                {
                    ChkSchedule.Checked = true;
                }
                else
                {
                    ChkSchedule.Checked = false;
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["POClose"]) == "1")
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
                //TxtDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                TxtPayment.Text = DS.Tables[0].Rows[0]["Payment"].ToString();
                TxtSubTotal.Text = DS.Tables[0].Rows[0]["GrandTotal"].ToString();
                TxtNetamt.Text = DS.Tables[0].Rows[0]["NetAmount"].ToString();
                TxtRoundAmt.Text = DS.Tables[0].Rows[0]["RoundAmount"].ToString();
                TxtLocCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                txtServiceTaxName.Text = DS.Tables[0].Rows[0]["Description"].ToString();
                txServicetaxCode.Text = DS.Tables[0].Rows[0]["Code"].ToString();
                txtAmtWords.Text = DS.Tables[0].Rows[0]["AmountInWord"].ToString();
                if (DS.Tables[0].Rows[0]["Fright"].ToString() == "")
                {
                    CmbFreight.Text = "Select";
                }
                else
                {
                    CmbFreight.Text = DS.Tables[0].Rows[0]["Fright"].ToString();
                }
                if (DS.Tables[0].Rows[0]["DespatchMode"].ToString() == "")
                {
                    CmbModeOfDis.Text = "Select";
                }
                else
                {
                    CmbModeOfDis.Text = DS.Tables[0].Rows[0]["DespatchMode"].ToString();
                }
                string PreparedBy = DS.Tables[0].Rows[0]["UserId"].ToString();
                string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                if (EmpCode != "")
                {
                    TxtpreparedBy.Text = EmpCode; 
                }
                else
                {
                    TxtpreparedBy.Text = "";
                }
                
                TxtRem.Text = DS.Tables[0].Rows[0]["CloseRemarks"].ToString();
                if (DS.Tables[0].Rows[0]["Status"].ToString() == "")
                    CmbStatus.Text = "Pending";
                else
                    CmbStatus.Text = DS.Tables[0].Rows[0]["Status"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                if (DS.Tables[0].Rows[0]["Delivery"].ToString() == "")
                {
                    CmbDelivery.Text = "Select";
                }
                else
                {
                    CmbDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["Valid"]) == "")
                {
                    TxtValidupto.Text = "";
                }
                else
                {
                    TxtValidupto.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["Valid"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffectivedt.Text = "";
                }
                else
                {
                    TxtEffectivedt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy");
                }

               
            }
        }

        public void DisplayDtTable(String PONo)
        {

            SqlConnection con;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_SCPODt where PONo='" + PONo + "' order by SINO", con);
            SDA.Fill(DS, "Tbl_SCPODt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdflxSCPO.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {
                    GrdflxSCPO.Rows.Add();
                    GrdflxSCPO[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdflxSCPO[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPO[i + 1, 1]));
                    GrdflxSCPO[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPO[i + 1, 1]));//DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdflxSCPO[i + 1, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                    GrdflxSCPO[i + 1, 5] = "Click";
                    GrdflxSCPO[i + 1, 6] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    //GrdflxSCPO[i + 1, 7] = DS.Tables[0].Rows[i]["Rate"].ToString();
                    GrdflxSCPO[i + 1, 7] = DS.Tables[0].Rows[i]["Amount"].ToString();
                    GrdflxSCPO[i + 1, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    //int CurrentRow = GrdflxSCPO.Row;

                }
                SW.SWRowHeaderNocomp(GrdflxSCPO);
            }
        }

        public void DisplayInnerTable(String PONo, String Type)
        {
            DtData1 = BL.SelectOpe(PONo, "", "", "", "", "", Type, "", "", "","");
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
                    TxtPurOrdDate.Focus();
                }
            }
        }

        private void TxtQuotNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SCQuot");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
            FrmV.ShowDialog(this);
        }

        private void TxtQuotNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtQuotNo, LblHelp1, 0);
        }

        private void TxtQuotNo_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii == 8 || ascii == 46)
            {
                TxtQuotNo.Clear();
                TxtQuotDate.Clear();
                TxtSubContCode.Clear();
                TxtSubContName.Clear();
                GrdSCPoInn.Rows.Clear();
                GrdflxSCPO.Rows.Count = 1;
                AutoValue();
                return;
            }
            else
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCQuot");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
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

        private void TxtQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                int ascii = Convert.ToInt16(e.KeyChar);
                if (ascii == 8 || ascii == 46)
                {
                    TxtQuotNo.Clear();
                    TxtQuotDate.Clear();
                    TxtSubContCode.Clear();
                    TxtSubContName.Clear();
                    GrdSCPoInn.Rows.Clear();
                    GrdflxSCPO.Rows.Count = 1;
                    AutoValue();
                    return;
                }
                else
                {
                    Callsearch("SCQuot");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtQuotNo_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtQuotDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void TxtQuotDate_Leave(object sender, EventArgs e)
        {
            if (TxtQuotDate.Text != "")
            {
                if (TxtQuotDate.Text.Length < 10)
                {
                    SW.IsDate(TxtQuotDate.Text);
                    TxtQuotDate.Clear();
                    TxtQuotDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Quotation Date", Convert.ToDateTime(TxtPurOrdDate.Text), Convert.ToDateTime(TxtQuotDate.Text), "Purchase Order Date") == false)
                    {
                        TxtQuotDate.Text = "";
                        TxtQuotDate.Focus();
                    }
                }
            }
        }

        private void TxtSubContCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtQuotNo.Text == "")
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSubContCode_Enter(object sender, EventArgs e)
        {
            if (TxtQuotNo.Text == "")
            {
                label5.Visible = true;
            }
        }

        private void TxtSubContCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtQuotNo.Text == "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubContractor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSubContCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtQuotNo.Text == "")
                {
                    Callsearch("SubContractor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtSubContCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtSubContName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
                    if (SW.ValidateLeafYear(TxtDueDate) == false)
                    {
                        if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtPurOrdDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Purchase Order Date") == false)
                        {
                            TxtDueDate.Text = "";
                            TxtDueDate.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");
                    }

                }
            }
        }



        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtQuotDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            TxtDueDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void TotCalculation()
        {
            Double _Amount, _TotAmt;
            _TotAmt = 0;
            for (int i = 1; i < GrdflxSCPO.Rows.Count; i++)
            {
                _Amount = Convert.ToDouble(GrdflxSCPO[i, 7]);
                _TotAmt = _TotAmt + _Amount;

            }
            TxtSubTotal.Text = _TotAmt.ToString();
            CalculateNetTotal();
        }

        private void AmtCalculation()
        {
            int selectedRow = GrdflxSCPO.Row;
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSCPoInn.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[2].Value);
                _Rate = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[3].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdSCPoInn.Rows[i].Cells[4].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSCPoInn.Rows[i].Cells[4].Value);
                _TotAmt = _TotAmt + _GridAmount;
            }
            GrdflxSCPO[selectedRow, 7] = _TotAmt.ToString();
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
                    LblInnF1.Visible = true;
                }
            }
            if (GrdSCPoInn.RowCount > 1)
            {
                LblInnRowDel.Visible = true;
            }
            else
            {
                LblInnRowDel.Visible = false;
            }
            LblInsRow1.Visible = true;
            if (Convert.ToString(GrdSCPoInn.CurrentRow.Cells[0].Value) != "")
            {
                GrdSCPoInn.CurrentRow.Cells[3].ReadOnly = true;
            }
            else
            {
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
            LblInnF1.Visible = false;
            LblInnRowDel.Visible = false;
            LblInsRow1.Visible = false;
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
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    int selectedRow = GrdflxSCPO.Row;
                    String PartNo, OperationCode;
                    PartNo = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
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
                GrdflxSCPO.Visible = false;

                //DTP2.Visible = false;
                //  DTP3.Visible = false;
                GrdSCPoInn.Visible = true;
                BtnOk.Visible = true;
                BtnCncel.Visible = true;
            }
            else if (Status == "Enable")
            {
                SW.SWLabelVisibleTrue(this);
                SW.SWTxtBoxVisibleTrue(this);
                // DTP2.Visible = false;
                //  DTP3.Visible = false;
                GrdflxSCPO.Visible = true;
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
            int selectedRow = GrdflxSCPO.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPO[selectedRow, 1])))
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdSCPoInn.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["PONo"].ToString() == (TxtLocCode.Text + "" + TxtPurOrdNo.Text + "/" + TxtAccYear.Text)) & (DtData1.Rows[inti]["ItemCode"].ToString() == TxtInnPartCode.Text))
                        {
                            GrdSCPoInn.Rows.Add();
                            GrdSCPoInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(DataTab.Rows[inti]["OperationCode"].ToString()));
                            GrdSCPoInn.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Rate"].ToString();
                            GrdSCPoInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Amount"].ToString();
                            intr += 1;
                        }
                    }
                }
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            int selectedRow = GrdflxSCPO.Row;
            String PONo = "";
            PONo = Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                    //string PoNo = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                    if ((DtData1.Rows[j - 1]["PONo"].ToString() == PONo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void InnerDataDelF2(DataTable DT1, String PartNo, String OperationCode)
        {
            String VntPONo = Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text);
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
            String VntPONo = Convert.ToString(TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text);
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
                for (int i = 0; i < GrdflxSCPO.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(GrdflxSCPO[i + 1, 1]);
                    OuterQty = Convert.ToDouble(GrdflxSCPO[i + 1, 4]);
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
            if (ChkOrder.Checked == true)
            {
                for (int i = 0; i < GrdflxSCPO.Rows.Count - 1; i++)
                {
                    GrdflxSCPO[i + 1, 4] = "0.00";
                    textBox1.ReadOnly = true;
                }
                TotCalculation();
                ChkSchedule.Checked = true;
            }
            else
            {
                for (int i = 0; i < GrdflxSCPO.Rows.Count - 1; i++)
                {
                    textBox1.ReadOnly = false;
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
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
            if (TxtPurOrdDate.Text != "")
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
            else
            {
                MessageBox.Show("Enter Purchase Order Date");
                TxtDueDate.Text = "";
                TxtDueDate.Focus();

            }
        }

        private void FrmSCPO_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Sub Contractor PO");
            //SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FillGrid()
        {
            GrdSSuppEnq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SelectOpe("", "", "", "", "", MdlAuto.StrAccYear, "Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    GrdSSuppEnq[i + 1, 1] = DS.Rows[i]["PONo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["PODt"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Rows[i]["SCName"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Rows[i]["Status"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
        }

        private void FillGrid1()
        {
            GrdSSuppEnq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SelectOpe("", "", "", "", "", MdlAuto.StrAccYear, "Fill1", "", "", "","");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    GrdSSuppEnq[i + 1, 1] = DS.Rows[i]["PONo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["PODt"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Rows[i]["SCName"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Rows[i]["Status"].ToString();
                }
            }

        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectOpe("", "", "", "", "", MdlAuto.StrAccYear, "Fill1", "", "", "","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)  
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
                    GrdSSuppEnq[i + 1, 1] = dt.Rows[i]["PONo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 3] = SW.SWGet_Name("ItemCode", "Tbl_SCPODt", "PONo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSSuppEnq[i + 1, 3]));
                    GrdSSuppEnq[i + 1, 5] = SW.SWGet_Name("SCCode", "Tbl_SCPOHd", "PONo", Convert.ToString(GrdSSuppEnq[i + 1, 1]));
                    GrdSSuppEnq[i + 1, 6] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdSSuppEnq[i + 1, 5]));
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            GrdSSuppEnq.Rows.Count = 1;
            TxtSSCCode.Clear();
            TxtItemCode.Clear();
            TxtSSCPoNo.Clear();
            FillGrid1();
            TxtSSCCode.Focus();
            comboBox1.SelectedIndex = -1;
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
            txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CmbStatus.Text = "Pending";
                CodeGen();
                if (SW.ChkRepeatData("Tbl_SCPOHd", "PONo", TxtPurOrdNo.Text + "/" + TxtAccYear.Text))
                {
                    StrAction = "Save";
                }
            }
            else
            {
                StrAction = "Update";
                if (ChkPreClose.Checked == true)
                {
                    TxtRem.Tag = "S Remarks";
                }
                else
                {
                    TxtRem.Tag = "";
                }
            }
            if (ChkOrder.Checked == true && TxtValidupto.Text == "")
            {
                MessageBox.Show("Valid Till Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
           
            string Status = SW.SWGet_Name("Status", "Tbl_SCPOHd", "PONo", TxtLocCode.Text + "" + TxtPurOrdNo.Text + '/' + TxtAccYear.Text);
            if (Status == "Approved")
            {
                if (SW.ChkReverseData("This SubContractor  Purchase Order ", "Tbl_SCPOHd", "PONo", TxtLocCode.Text + "" + TxtPurOrdNo.Text + '/' + TxtAccYear.Text, "", "", "SubContractor Purchase Order   Approval"))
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
                    GrdflxSCPO.Tag = "SOSOOSOO";
                }
                else
                {
                    GrdflxSCPO.Tag = "SOSNOSNO";
                }

                if (SW.SWFlxGridValidate(GrdflxSCPO))
                {
                    if (ChkInnerQty() == false)
                    {
                        return;
                    }

                    if (ChkInnerGridQty(DtData1) == false)
                    {
                        return;
                    }
                    if (txtServiceTaxName.Text == "")
                    {

                        if (MessageBox.Show("Tax Description Not Specified Do You Want to Continue ? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        }
                        else
                        {
                            return;
                        }

                    }
                    if (txtServiceTaxName.Text != "")
                    {


                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }

                    }
                    //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //{
                    //    ChangeRecord(StrAction);
                    //}
                }
            }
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
                SW.SetFunctionalrights("Purchase", "Sub Contractor PO");

                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData1.Rows.Clear();
                GrdSCPoInn.Rows.Clear();
                GrdflxSCPO.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid();
                ChkPreClose.Visible = false;
                ChkPreClose.Checked = false;
                // TxtPurOrdDate.Clear();
                txtServiceTaxName.Clear();
                txServicetaxCode.Clear();
                TxtSerTaxPer.Clear();
                TxtSerTaxAmt.Clear();
                TxtCessPer.Clear();
                TxtCessAmt.Clear();
                TxtShPer.Clear();
                TxtShAmt.Clear();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbDelivery.SelectedIndex = 0;
                TxtLocCode.Focus();
                PnlSC.Visible = false;
                GrdflxSCPO.Rows.Count = 2;
                int CurrentRow = GrdflxSCPO.Row;
                if (CurrentRow >= 1)
                {

                    GrdflxSCPO[CurrentRow, 5] = "Click";
                }
                DefaultValue();
                TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdflxSCPO.Row;

            if (ChkOrder.Checked == false)
            {
                GrdSCPoInn.Tag = "SSNNN";
            }
            else
            {
                GrdSCPoInn.Tag = "SS000";
            }


            if (SW.SWGridValidate(GrdSCPoInn))
            {
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdSCPoInn.RowCount - 1; i++)
                {

                    // int selectedRow = GrdflxSCPO.Row;
                  
                    String com = TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["PONo"] = Convert.ToString(com);
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                    string ss = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                    DRow1["OperationCode"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[0].Value);
                    DRow1["OperationName"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[1].Value);
                    DRow1["Qty"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[2].Value);
                    DRow1["Rate"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[3].Value);
                    DRow1["Amount"] = Convert.ToString(GrdSCPoInn.Rows[i].Cells[4].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = GrdflxSCPO.Rows.Count.ToString();
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                //}
                AmtCalculation();
                TotCalculation();
                MainVisibleStatus("Enable");
                PnlSC.Visible = false;
                GrdflxSCPO.Visible = true;
                GrdflxSCPO.Col = 6;
            }
        }

        private void BtnCncel_Click(object sender, EventArgs e)
        {
            PnlSC.Visible = false;
            GrdflxSCPO.Visible = true;
            //GrdSCPoInn.Rows.Clear();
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

                //  DtData1.Rows.Clear();
                // GrdSCPoInn.Rows.Clear();
                // GrdflxSCPO.Rows.Count = 2;

                //SW.SWCntrlsClear(this);
                //StrAction = "Save";
                txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, "Cancel");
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
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));

                if (GrdSSuppEnq.Rows.Count > 1)
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                }
                else
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                }

                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid();
                TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

            }
            else
            {
                if (StrAction == "Cancel")
                {
                    // DtData1.Rows.Clear();
                    //  GrdSCPoInn.Rows.Clear();
                    //GrdflxSCPO.Rows.Count = 2;
                    // SW.SWCntrlsClear(this);
                    //StrAction = "Save";
                    //BtnSubmit.Text = "&Submit";
                    TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void txtServiceTaxName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ServiceTax");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
            FrmV.ShowDialog(this);
        }

        private void txtServiceTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ServiceTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
            }
        }

        private void txtServiceTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar.ToString() != "\r")
            {
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                Callsearch("ServiceTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {

            }
        }

        private void TxtSubContCode_TextChanged(object sender, EventArgs e)
        {
            TxtDueDate.Focus();
        }

        private void TxtDueDate_TextChanged(object sender, EventArgs e)
        {
            //TxtConctPerson.Focus();
        }

        private void TxtSSCCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SCCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
            FrmV.ShowDialog(this);
        }

        private void TxtSSCCode_Enter(object sender, EventArgs e)
        {
            if (TxtSSCCode.Text == "Press F1 For Choose")
            {
                TxtSSCCode.Text = "";
                TxtSSCCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSSCCode_Leave(object sender, EventArgs e)
        {
            if (TxtSSCCode.Text.Length == 0)
            {
                TxtSSCCode.Text = "Press F1 For Choose";
                TxtSSCCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SCCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SCCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtSSCCode.Clear();
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
                TxtItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtItemCode.Text.Length == 0)
            {
                TxtItemCode.Text = "Press F1 For Choose";
                TxtItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtItemCode.Clear();
        }

        private void TxtSSCPoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SCPo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
            FrmV.ShowDialog(this);
        }

        private void TxtSSCPoNo_Enter(object sender, EventArgs e)
        {
            if (TxtSSCPoNo.Text == "Press F1 For Choose")
            {
                TxtSSCPoNo.Text = "";
                TxtSSCPoNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSSCPoNo_Leave(object sender, EventArgs e)
        {
            if (TxtSSCPoNo.Text.Length == 0)
            {
                TxtSSCPoNo.Text = "Press F1 For Choose";
                TxtSSCPoNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSSCPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SCPo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSCPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("SCPo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtSSCPoNo.Clear();
        }

        private void SFill()
        {
            GrdSSuppEnq.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.SelectOpe1(TxtSSCPoNo.Text, TxtSSCCode.Text, TxtItemCode.Text, txtFrom.Text, txtTo.Text, MdlAuto.StrAccYear, "Search", "", "", "", comboBox1.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = DS.Tables[0].Rows[i]["PONo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["PODt"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdSSuppEnq[i + 1, 4] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdSSuppEnq[i + 1, 5] = DS.Tables[0].Rows[i]["SCCode"].ToString();
                    GrdSSuppEnq[i + 1, 6] = DS.Tables[0].Rows[i]["SCName"].ToString();
                    GrdSSuppEnq[i + 1, 7] = DS.Tables[0].Rows[i]["Status"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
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
            if (SW.ValidateLeafYear(txtTo) == false)
            {
                SW.CheckDate(txtFrom, txtTo);
            }
            else
            {
                MessageBox.Show("Invalid Date");
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                    SW.SWDate(keyascii, txtTo);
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
            if (DTP4.Text != "")
            {
                txtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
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
            GrdflxSCPO.Focus();
        }

        private void GrdflxSCPO_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdflxSCPO.Row;
            GrdflxSCPO[CurrentRow, 5] = "Click";
            int selectedRow = GrdflxSCPO.Row;
            if (GrdflxSCPO[selectedRow, 1] != null)
            {
                if (GrdflxSCPO.ColSel == 5)
                {
                    if (ChkOrder.Checked == false)
                    {
                        PnlSC.Visible = true;
                        PnlSC.BringToFront();
                        GrdflxSCPO.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurOrdNo.Text;
                        TxtInnPodate.Text = TxtPurOrdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPO[selectedRow, 3]);

                        if (Convert.ToString(GrdflxSCPO[selectedRow, 1]) != "")
                        {
                            if (GrdflxSCPO.ColSel == 5)
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                GrdSCPoInn.Focus();
                            }
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");
                    }
                    else if (ChkOrder.Checked == true)
                    {

                        PnlSC.Visible = true;
                        PnlSC.BringToFront();

                        GrdflxSCPO.Visible = true;
                        MainVisibleStatus("Disable");
                        TxtInnPoNo.Text = TxtPurOrdNo.Text;
                        TxtInnPodate.Text = TxtPurOrdDate.Text;
                        TxtInnPartCode.Text = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                        TxtinnerPartName.Text = Convert.ToString(GrdflxSCPO[selectedRow, 3]);

                        if (Convert.ToString(GrdflxSCPO[selectedRow, 1]) != "")
                        {
                            if (GrdflxSCPO.ColSel == 5)
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                GrdSCPoInn.Focus();
                            }
                        }
                        TotCalculation();
                        MainVisibleStatus("Disable");
                    }
                }
                else
                {
                    if (GrdflxSCPO.ColSel == 5)
                    {
                        if (ChkOrder.Checked == false)
                        {
                            if (Convert.ToString(GrdflxSCPO[selectedRow, 4]) != "0.00")
                            {
                                MainVisibleStatus("Disable");
                                TxtInnPoNo.Text = TxtPurOrdNo.Text;
                                TxtInnPodate.Text = TxtPurOrdDate.Text;
                                TxtInnPartCode.Text = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                                TxtinnerPartName.Text = Convert.ToString(GrdflxSCPO[selectedRow, 3]);

                                GrdflxSCPO.Visible = true;
                                PnlSC.Visible = true;
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                GrdSCPoInn.Focus();
                                MainVisibleStatus("Disable");
                            }
                        }
                        else if (ChkOrder.Checked == true)
                        {
                            GrdflxSCPO.Visible = true;
                            MainVisibleStatus("Disable");
                            TxtInnPoNo.Text = TxtPurOrdNo.Text;
                            TxtInnPodate.Text = TxtPurOrdDate.Text;
                            TxtInnPartCode.Text = Convert.ToString(GrdflxSCPO[selectedRow, 1]);

                            PnlSC.Visible = true;
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                            }
                            GrdSCPoInn.Focus();
                            MainVisibleStatus("Disable");
                        }
                    }
                }
                GrdflxSCPO.Visible = true;
            }
        }

        private void GrdflxSCPO_Enter(object sender, EventArgs e)
        {
            // GrdflxSCPO.Select(1,1);
            int CurrentRow = GrdflxSCPO.Row;
            GrdflxSCPO[CurrentRow, 5] = "Click";
            if (GrdflxSCPO.ColSel == 7 || GrdflxSCPO.ColSel == 8 || GrdflxSCPO.ColSel == 9)
            {
                TotCalculation();
            }
            if (TxtQuotNo.Text != "")
            {
                if (GrdflxSCPO.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            if (GrdflxSCPO.ColSel == 1)
            {
                LblHelp2.Visible = true;
            }
            else
            {
                LblHelp2.Visible = false;
            }
        }

        private void GrdflxSCPO_Leave(object sender, EventArgs e)
        {
            int CurrentRow = GrdflxSCPO.Row;
            GrdflxSCPO[CurrentRow, 5] = "Click";
            if (GrdflxSCPO.ColSel == 7 || GrdflxSCPO.ColSel == 9)
            {
                TotCalculation();
            }
            if (TxtQuotNo.Text != "")
            {
                if (GrdflxSCPO.Rows.Count > 1)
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

        private void GrdflxSCPO_KeyDown(object sender, KeyEventArgs e)
        {
            Stringcheck();

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdflxSCPO, GrdflxSCPO.Cols.Count, 13);
            }

            if (GrdflxSCPO.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCEnqDt");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                        FrmV.ShowDialog(this);
                    }
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdflxSCPO);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxSCPO);
            }

            SW.SWRowHeaderNocomp(GrdflxSCPO);
        }

        private void GrdflxSCPO_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxSCPO.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SCEnqDt");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdSSuppEnq_Click(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.MouseRow > 0)
            {
                int selectedRow = GrdSSuppEnq.Row;
                if (Convert.ToString(GrdSSuppEnq[selectedRow, 1]) != "" || Convert.ToString(GrdSSuppEnq[selectedRow, 1]) != null)
                {
                    if (GrdSSuppEnq.ColSel == 8)
                    {

                        SW.SetFunctionalrights("Purchase", "Sub Contractor PO");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                        string[] no = sp.Split('/');
                        TxtPurOrdNo.Text = no[0].Substring(no[0].Length - 8, 8);
                        TxtPurOrdNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                        TxtPurOrdDate.Text = SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", sp);
                        DisplayHeaderTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                        DisplayInnerTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "SelectInn");
                        TbCtrlSCPO.SelectedTab = Add;
                        ChkPreClose.Visible = true;
                        TxtPurOrdNo.Focus();
                        GrdSSuppEnq.Col = 1;

                    }
                    else if (GrdSSuppEnq.ColSel == 9)
                    {
                        if ((SW.ChkReverseData("This SC Purchase Order  No", "Tbl_SCPOHd", "PONo", Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "Status", "Approved", " SC Purchase Order Approval")) == false)
                        {
                            return;
                        }
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Purchase", "Sub Contractor PO");
                        TxtPurOrdNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdSSuppEnq.Col = 1;
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectOpe(Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "", "", "", "", "", "Delete", MdlAuto.StrUserName, "", "","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSCCode.Clear();
                                    ClearData();
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    TxtPageNo.Text = "1";
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid();
                                    txtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                    txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    if (SW.SWValidateDate(Convert.ToDateTime(txtTo.Text).ToString("MM/dd/yyyy")) == false)
                                    {
                                        txtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                                    }
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, "Cancel");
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
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));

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
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid();
                                    TxtPurOrdDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            GrdSSuppEnq.Col = 1;
                        }
                    }
                }
            }

        }

        private void GrdSCPoInn_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxSCPO.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCVsOp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                    FrmV.ShowDialog(this);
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
            if (GrdSSuppEnq.Rows.Count > 1)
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

        private void GrdSSuppEnq_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdflxSCPO_DoubleClick(object sender, EventArgs e)
        {
            if (GrdflxSCPO.ColSel == 1)
            {

                Callsearch("SCEnqDt");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPo");
                FrmV.ShowDialog(this);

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
            TxtSSCPoNo.Focus();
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

                for (int i = 1; i < GrdflxSCPO.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSCPO[i, 1]);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdflxSCPO[i, 4]);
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

        private void GrdflxSCPO_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdflxSCPO.Cols[4].Editor = this.textBox1;
            GrdflxSCPO.Cols[8].Editor = this.textBox3;
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdflxSCPO.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdflxSCPO[i + 1, 4]) == "")
                {
                    GrdflxSCPO[i + 1, 4] = "0.00";
                }

            }
        }

        private void GrdflxSCPO_AfterEdit(object sender, RowColEventArgs e)
        {
            Stringcheck();
        }

        private void GrdSCPoInn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void ChkPreClose_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPreClose.Checked == true)
            {
                lblRem.Visible = true;
                TxtRem.Visible = true;
                string ISPOAmd = "";
                ISPOAmd = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHd", "PONO", TxtLocCode.Text + "" + TxtPurOrdNo.Text + '/' + TxtAccYear.Text);
                if (Convert.ToString(ISPOAmd) == "")
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectOpe(TxtLocCode.Text + "" + TxtPurOrdNo.Text + '/' + TxtAccYear.Text, "", "", "", "", MdlAuto.StrAccYear, "PRECLOSEPO", "", "", "","");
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

                    if (PNDQtyValueCal > 0)
                    {
                        PopUp pop = new PopUp();
                        pop.Data(DeleteDtData, this, "SC PO",null);
                        pop.ShowDialog();
                    }
                    else
                    {
                        MessageBox.Show("Available Pending Qty is : 0", SW.strCompanyName);
                        ChkPreClose.Checked = false;
                    }
                }
                else
                {
                    MessageBox.Show("This purchase order moved to Purchase order amendment", SW.strCompanyName);
                    ChkPreClose.Checked = false;
                }
            }
            else
            {
                lblRem.Visible = false;
                TxtRem.Visible = false;
            }
        }

        private void GrdSSuppEnq_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
            GrdSSuppEnq.Select(1, 1);
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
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
            // dt = BL.POSupplierSelect("ItemType", "", "", TxtSubContCode.Text, "", "", "", "", "", "", "");
            dt = BL.SelectOpe("", TxtSubContCode.Text, "", "", "", "", "ItemType", "", "", "", "");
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

        private void TxtValidupto_Enter(object sender, EventArgs e)
        {

            
        }

        private void TxtValidupto_Leave(object sender, EventArgs e)
        {
            label33.Visible = false;
            if (TxtValidupto.Text != "")
            {
                if (TxtValidupto.TextLength < 10)
                {
                    SW.IsDate(TxtValidupto.Text);
                    TxtValidupto.Clear();
                    TxtValidupto.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtValidupto) == false)
                    {
                        // if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtEffecDt.Text), "Purchase Order Date") == false)
                        {
                            TxtValidupto.Text = "";
                            TxtValidupto.Focus();
                        }

                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");
                    }
                }
            }

        }

        private void TxtEffectivedt_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(DTP3, label33, 0);
            label33.Visible = true;
        }

        private void TxtEffectivedt_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEffectivedt);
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            //TxtValidupto.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void TxtEffectivedt_Leave(object sender, EventArgs e)
        {

            label17.Visible = false;
            if (TxtEffectivedt.Text != "")
            {
                if (TxtEffectivedt.TextLength < 10)
                {
                    SW.IsDate(TxtEffectivedt.Text);
                    TxtEffectivedt.Clear();
                    TxtEffectivedt.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtEffectivedt) == false)
                    {
                        // if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtEffecDt.Text), "Purchase Order Date") == false)
                        {
                            TxtEffectivedt.Text = "";
                            TxtEffectivedt.Focus();
                        }

                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");
                    }
                }
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
           
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtEffectivedt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP10_ValueChanged(object sender, EventArgs e)
        {
            TxtValidupto.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void BtnOKk_Click(object sender, EventArgs e)
        {

        }

        private void BtnOKk_Click_1(object sender, EventArgs e)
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
            //}
            GrdflxSCPO.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            dt.Columns.Add(new DataColumn("OperationName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i, 7]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["OperationCode"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["OperationName"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 5]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 6]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdflxSCPO.Rows.Add();
                    GrdflxSCPO[i + 1, 1] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdflxSCPO[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPO[i + 1, 1]));
                    GrdflxSCPO[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSCPO[i + 1, 1]));
                    GrdflxSCPO[i + 1, 6] = DtItem.Rows[i]["Uom"].ToString();

                }
            }

            SW.SWRowHeaderNocomp(GrdflxSCPO);
        }

        
    }
}




