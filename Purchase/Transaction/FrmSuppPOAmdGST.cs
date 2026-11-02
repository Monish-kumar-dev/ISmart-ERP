using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Net;
using System.Net.Mail;
using C1.Win.C1FlexGrid;
using System.IO;
namespace SWOT_MFG
{
    public partial class FrmSuppPOAmdGST : Form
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
        //SqlConnection con;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, ErrorResult, ShowRecord, Approveditem;
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "";
        int _intIncNo;
        string Potype = "";
        string Approve = "";
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtDataPOSch = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow8;
        String LState = "", VState = "";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataRow DRow1 = null;
        string po;
        DataTable DtData9 = new DataTable();
        DataRow DRow9;
        DataTable DtAllocate9 = new DataTable();
        DataTable DtDataCom = new DataTable();
        DataTable DtAllocateCom = new DataTable();
        DataRow DRowCom = null;
        String FilePath = "";
        String UplodeFile = "";
        string FileExtension = "";
        public FrmSuppPOAmdGST(string AmndNo = "")
        {
            InitializeComponent();
            lblApprovalStatus1.Visible = false;
            cmbApprovalStatus1.Visible = false;
            //TxtApprovalRemarks.Visible = false;
            //lblApprovalRemarks.Visible = false;
            new FormBorderizer(this.Controls);
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Choose";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
            txtSSupplierName.ForeColor = Color.Gray;
            txtSSupplierName.Text = "Press F1 For Choose";
            this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
            this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
            TxtSPoNo.ForeColor = Color.Gray;
            TxtSPoNo.Text = "Press F1 For Choose";
            this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
            this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            txtSSPoNo.ForeColor = Color.Gray;
            txtSSPoNo.Text = "Press F1 For Choose";
            this.txtSSPoNo.Leave += new System.EventHandler(this.txtSSPoNo_Leave);
            this.txtSSPoNo.Enter += new System.EventHandler(this.txtSSPoNo_Enter);

            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            groupBox4.Enabled = true;
            CmbStatus.Text = "Pending";
            label28.Visible = false;
            CmbStatus.Visible = false;
            label29.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            PnlSchedule.Visible = false;



            //DtDataCom.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            //DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
            //DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
            //DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));


            if (!String.IsNullOrEmpty(AmndNo))
            {
                Approve = "1";
                string sp = (Convert.ToString(AmndNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                String AppLocCode = SW.SWGet_Name("LocationCode", "Tbl_POSupplierAmdHd", "PoAmdNo", sp);
                TxtAccYr.Text = sps[1];
                TxtPOAccYr.Text = sps[1];
                //if (Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", AmndNo)).ToString("dd/MM/yyyy") == "")
                //    TxtPoDate.Text = "";
                //else
                //    TxtPoDate.Text = Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", AmndNo)).ToString("dd/MM/yyyy");
                sps = sp.Split("/".ToCharArray());
                TbCtrlSuppPo.TabPages.Remove(Edit);
                //   TxtPOAmdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                TxtPOAmdNo.Text = Convert.ToString(AmndNo).Substring(sps[0].Length - 5, 5);
                po = AmndNo;
                // TxtAmndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(AppLocCode.ToString().Length))+"/"+TxtAccYear.Text;
                DisplayHeaderTable(AmndNo);
                DisplayDtTable(AmndNo);
                DisplaypoTermsCondition(AmndNo);
                CalculateNetTotal();
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                label28.Visible = true;
                label29.Visible = true;
                //   lblAppHelp.Visible = true;
                CmbStatus.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;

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
                lblApprovalStatus1.Visible = true;
                cmbApprovalStatus1.Visible = true;
                InnerPanel.Visible = false;
                //lblApprovalRemarks.Visible = true;
                //TxtApprovalRemarks.Visible = true;
                //TxtRem.Enabled = false;
                //ChkPreClose.Enabled = false;
            }
        }

        public void call()
        {
            //StrAction = "Update";
            //BtnSubmit.Text = "&Update";
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtPOAmdDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPOAmdDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPOAmdDt.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCode("Tbl_POSupplierAmdHd", "Inc_No", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtPOAmdNo.Text = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                    DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                }
            }
            if (TxtPreparedByCode.Text.Trim() == "")
            {
                TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
            }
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
            else if (StrAction == "Approve")
            {
                StrFlagtype = "Approve";
                InsertTable1(StrFlagtype);

            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "POSuppAmd":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDPOSUPPAMD", "POSuppAmd", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, txtSSPoNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "");
                    break;

                case "SLocation":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, txtSSPoNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "");
                    break;

                case "POSupp":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDPOSUPP", "POSupp", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, txtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "");
                    break;

                case "SSupplier":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSPoNo.Text, txtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "");
                    break;

                case "PurOrd":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDPURORD", "PurOrd", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "InspBy":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "AppBy":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDAPPBY", "AppBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "TermsNew":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTermsNew", "TermsNew", "", "", "", "", "", "", "", "", "");

                    break;
                case "Terms":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTerms", "Terms", CmbSTType.Text, "", "", "", "", "", "", "", "");

                    break;
                case "ToLocation":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDLOCATION", "ToLocation", "", "", "", "", "", "", "", "", "");
                    break;

                case "VendorItemMap":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDVENDORITEMMAP", "VendorItemMap", txtSuppCode.Text, "", "", "", "", "", "", "", "");
                    break;

                case "ExciseTax":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDEXCISETAX", "ExciseTax", "", "", "", "", "", "", "", "", "");
                    break;

                case "SalesTax":
                    if (CmbSTType.Text == "CST")
                    {
                        SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDSALESTAX", "SalesTax", CmbSTType.Text, "", "", "", "", "", "", "", "");
                    }
                    else if (CmbSTType.Text == "VAT")
                    {
                        SW.SWComSearch("PurchaseCallSearch", "SUPPPOAMDSALESTAX", "SalesTax", CmbSTType.Text, "", "", "", "", "", "", "", "");
                    }
                    break;
                case "Currency":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                    break;

                case "Department":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                    break;
                case "RequestBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERRequestBy", "RequestBy", "", "", "", "", "", "", "", "", "");
                    break;

                case "PaymentTermsSupp":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPAYMENTTERMS", "PaymentTermsSupp", "", "", "", "", "", "", "", "", "");
                    break;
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

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {

            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (Approve != "1")
            {

                SW.SWRowHeaderNocomp(GrdflxSupEnq);
                ShowRecord = "Cancel";
                GrdflxSupEnq.Rows.Count = 1;
                ShowRecord = "";
                SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
                GrdSsupPoAmnd.Rows.Count = 1;
                //SW.SWRowHeaderNo(GrdSchedule);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //TxtPageNo.Text = "1";
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";

                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                //ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                GrdflxSupEnq.Cols["AmdQty"].Editor = this.textBox1;
                GrdflxSupEnq.Cols["AmdRate"].Editor = this.textBox2;
                GrdflxSupEnq.Cols["PackingPer"].Editor = this.textBox3;
                GrdflxSupEnq.Cols["DiscountPer"].Editor = this.Txtdis;
                CodeGen();
                CmbSTType.SelectedIndex = 0;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                DtData1.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtDataCom.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));

                TxtLocationCode.Focus();
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
                PnlSchedule.Visible = false;
                InnerPanel.Visible = false;
                GrpItemSelect.Visible = false;
                //button4.Enabled = true;
                button4.Enabled = false;
            }
            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus1.DataSource = MainPart;
                cmbApprovalStatus1.ValueMember = "paramDtlID";
                cmbApprovalStatus1.DisplayMember = "displayValue";
            }
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

            DtData9.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            DtData9.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData9.Columns.Add(new DataColumn("SupplierCode", typeof(string)));
            DtData9.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData9.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData9.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData9.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData9.Columns.Add(new DataColumn("SINO", typeof(string)));

        }

        private void TxtboxClear()
        {
            TxtCessPer.Clear();
            TxtCessAmt.Clear();
            txtEdAmount.Clear();
            txtEdPer.Clear();
            TxtGrandTotal.Clear();
            TxtNetTotal.Clear();
            TxtOtherCharges.Clear();
            TxtPackFwdAmt.Clear();
            TxtPackFwdPer.Clear();
            TxtRoundAmt.Clear();
            TxtShCessAmt.Clear();
            TxtShCessPer.Clear();
            TxtSTAmt.Clear();
            TxtSTPer.Clear();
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
            string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
            string PONo = txtPoNo.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CommonItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmdRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("POClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("POCloseDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));

            DtData.Columns.Add(new DataColumn("PackingPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackingAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightAmount", typeof(string)));

            DtData.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("EffectiveDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ETA", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("HsnCode", typeof(string)));

            Approveditem = "";
            for (int i = 1; i < GrdflxSupEnq.Rows.Count; i++)
            {
                String sPoClose = Convert.ToString(GrdflxSupEnq[i, "Rate"]);
                String chkPoclose;
                if (sPoClose == "True")
                {
                    chkPoclose = "1";
                }
                else
                {
                    chkPoclose = "0";
                }
                DRow = DtData.NewRow();
                DRow["PoAmdNo"] = Convert.ToString(com);
                DRow["PurIndNo"] = Convert.ToString(GrdflxSupEnq[i, "IndentNo"]);
                if (Convert.ToString(GrdflxSupEnq[i, "IndentDate"]) != "")
                {
                    DRow["PurIndDate"] = (Convert.ToDateTime(GrdflxSupEnq[i, "IndentDate"]).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["PurIndDate"] = Convert.ToString(GrdflxSupEnq[i, "IndentDate"]);
                }
                DRow["ItemCode"] = Convert.ToString(GrdflxSupEnq[i, "ItemCode"]);
                DRow["CustomerPartNo"] = Convert.ToString(GrdflxSupEnq[i, "CustomerPartNo"]);
                DRow["CommonItemCode"] = Convert.ToString(GrdflxSupEnq[i, "CommonItemCode"]);
                DRow["Model"] = Convert.ToString(GrdflxSupEnq[i, "Model"]);
                DRow["ReqQty"] = Convert.ToString(GrdflxSupEnq[i, "ReqQty"]);
                DRow["OrdQty"] = Convert.ToString(GrdflxSupEnq[i, "OrdQty"]);
                DRow["AmdQty"] = Convert.ToString(GrdflxSupEnq[i, "AmdQty"]);
                DRow["UOM"] = Convert.ToString(GrdflxSupEnq[i, "UOM"]);
                DRow["Rate"] = Convert.ToString(GrdflxSupEnq[i, "Rate"]);
                DRow["AmdRate"] = Convert.ToString(GrdflxSupEnq[i, "AmdRate"]);
                DRow["Amount"] = Convert.ToString(GrdflxSupEnq[i, "Amount"]);
                DRow["AccessibleRate"] = Convert.ToString(GrdflxSupEnq[i, "AccessibleRate"]);
                DRow["AccessibleAmount"] = Convert.ToString(GrdflxSupEnq[i, "AccessibleAmount"]);
                DRow["POClose"] = Convert.ToString(chkPoclose);
                if (Convert.ToString(GrdflxSupEnq[i, "POCloseDate"]) != "")
                {
                    DRow["POCloseDate"] = (Convert.ToString(GrdflxSupEnq[i, "POCloseDate"]).ToString()).Substring(0, 10);
                }
                else
                {
                    DRow["POCloseDate"] = Convert.ToString(GrdflxSupEnq[i, "POCloseDate"]);
                }
                DRow["Purpose"] = Convert.ToString(GrdflxSupEnq[i, "Purpose"]);
                DRow["DiscountPer"] = Convert.ToString(GrdflxSupEnq[i, "DiscountPer"]);
                DRow["DiscountAmount"] = Convert.ToString(GrdflxSupEnq[i, "DiscountAmount"]);
                DRow["TotalAmount"] = Convert.ToString(GrdflxSupEnq[i, "TotalAmount"]);


                DRow["PackingPer"] = Convert.ToString(GrdflxSupEnq[i, "PackingPer"]);
                DRow["PackingAmount"] = Convert.ToString(GrdflxSupEnq[i, "PackingAmount"]);
                DRow["FreightPer"] = Convert.ToString(GrdflxSupEnq[i, "FreightPer"]);
                DRow["FreightAmount"] = Convert.ToString(GrdflxSupEnq[i, "FreightAmount"]);

                DRow["GstPercentage"] = Convert.ToString(GrdflxSupEnq[i, "GstPercentage"]);
                DRow["CGstPercentage"] = Convert.ToString(GrdflxSupEnq[i, "CGstPercentage"]);
                DRow["CGstAmount"] = Convert.ToString(GrdflxSupEnq[i, "CGstAmount"]);
                DRow["SGstPercentage"] = Convert.ToString(GrdflxSupEnq[i, "SGstPercentage"]);
                DRow["SGstAmount"] = Convert.ToString(GrdflxSupEnq[i, "SGstAmount"]);
                DRow["IGstPercentage"] = Convert.ToString(GrdflxSupEnq[i, "IGstPercentage"]);
                DRow["IGstAmount"] = Convert.ToString(GrdflxSupEnq[i, "IGstAmount"]);
                DRow["UGstPercentage"] = Convert.ToString(GrdflxSupEnq[i, "UGstPercentage"]);
                DRow["UGstAmount"] = Convert.ToString(GrdflxSupEnq[i, "UGstAmount"]);
                DRow["NetAmount"] = Convert.ToString(GrdflxSupEnq[i, "NetAmount"]);
                DRow["Remarks"] = Convert.ToString(GrdflxSupEnq[i, "Remarks"]);
                DRow["EffectiveDate"] = Convert.ToString(GrdflxSupEnq[i, "EffectiveDate"]);

                String date = Convert.ToString(Convert.ToString(GrdflxSupEnq[i, "ETA"]));
                if (date != "" && date != "01/01/0001 00:00:00")
                {
                    DRow["ETA"] = (Convert.ToDateTime(GrdflxSupEnq[i, "ETA"]).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["ETA"] = "";
                }
               // DRow["ETA"] = Convert.ToString(GrdflxSupEnq[i, "ETA"]);


                DRow["HsnCode"] = Convert.ToString(GrdflxSupEnq[i, "HsnCode"]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                Approveditem = Approveditem + "Item " + " " + i + ":" + " " + Convert.ToString(GrdflxSupEnq[i, "ItemCode"]) + "  " + "----> " + Convert.ToString(GrdflxSupEnq[i, "ItemName"]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String sChkOpenFlag;
            if (ChkOpenPo.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }
            String sChkScheduleFlag;
            if (ChkWithSchedule.Checked == true)
            {
                sChkScheduleFlag = "1";
            }
            else
            {
                sChkScheduleFlag = "0";
            }
            String sChkCloseFlag;
            if (ChkPreClose.Checked == true)
            {
                sChkCloseFlag = "1";
            }
            else
            {
                sChkCloseFlag = "0";
            }
            String RoundAmtWords = "";
            if (TxtRoundAmt.Text != "0.00")
            {
                RoundAmtWords = SW.SWAmtToWord(TxtRoundAmt.Text);
            }
            if (TxtTCSAmount.Text == "")
            {
                TxtTCSAmount.Text = "0.00";
            }
            DtAllocatesch = DtData1;
            DtAllocate6 = DtData7;
            DtAllocate9 = DtData9;
            DtAllocateCom = DtDataCom;
            DtInsert = BL.POSupplierAmdGST(com.ToString(), TxtAccYr.Text, TxtPOAmdDt.Text, PONo.ToString(), TxtPOAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text, TxtOurRefDt.Text,
             sChkOpenFlag, sChkCloseFlag, TxtValidupto1.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text,
             TxtSTPer.Text, TxtSTAmt.Text, SW.Combobox(CmbSTType.Text), TxtOtherCharges.Text, TxtPaymentTerms.Text, SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text,
             TxtRoundAmt.Text, TxtRemarks.Text, _intIncNo, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(),
             TxtPreparedByCode.Text, TxtAppBy.Text, TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text), txtDeliveryCode.Text, TxtRevisionNo.Text, txtCurrencyCode.Text, Potype,
             TxtCurrencyValue.Text, sChkScheduleFlag, TxtRem.Text, TxtDiscountAmount.Text, TxtReqByCode.Text, TxtdepartCode.Text, CmbStatus.Text, TxtApprovedBy.Text, TxtEffDate.Text,
             TxtCGST.Text, TxtSGST.Text, TxtIGST.Text, TxtDueDate.Text, DtAllocate6, DtAllocate9, DtAllocateCom,TxtTCSPer.Text,TxtTCSAmount.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                PreparedByEmail = "";
                ApprovedByEmail = "";
                RequstedByEmail = "";
                if (TxtPreparedByCode.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                }

                if (MdlAuto.StrLoginEmployeeCode != "")
                {
                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                }

                if (TxtReqByCode.Text != "")
                {
                    RequstedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                }
                MessageBox.Show("PO Amendment No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //if (StrAction == "Update" && CmbStatus.Text == "Approved")
                //{
                //    if (PreparedByEmail == "" && ApprovedByEmail == "" && RequstedByEmail == "")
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
                //    if (PreparedByEmail == "" && ApprovedByEmail == "" && RequstedByEmail == "")
                //    {
                //        MessageBox.Show("No Email ID For send a Message", SW.strCompanyName);
                //    }
                //    else
                //    {
                //        LoadReport(CmbStatus.Text);
                //    }

                //}
                if ((BtnSubmit.Text == "&Update" || BtnSubmit.Text == "&Approve"))
                {
                    if (CmbStatus.Text != "Pending")
                    {
                        this.Refresh();
                        this.Close();
                        FrmPurchaseOrderApproval WorkOrderAmdApp = new FrmPurchaseOrderApproval();
                        WorkOrderAmdApp.Dock = DockStyle.None;
                        WorkOrderAmdApp.Location = new Point(1, 0);
                        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                        WorkOrderAmdApp.BringToFront();
                        WorkOrderAmdApp.Show();

                    }
                }
                if (StrAction == "Update" && CmbStatus.Text == "Approved")
                {
                    SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                    SW.SWFormButtonStatus(this, "Exit");
                }
                ShowRecord = "Cancel";
                GrdflxSupEnq.Rows.Count = 1;
                ShowRecord = "";
                //GrdSchedule.Rows.Clear();
                DtData1.Rows.Clear();
                DtData7.Rows.Clear();
                DtDataCom.Rows.Clear();
                DtDataPOSch.Rows.Clear();
                SW.SWCntrlsClear(this);
                CmbSTType.SelectedIndex = 0;
                CmbFreight.SelectedIndex = 0;
                GrdTax.Rows.Count = 1;
                CmbModeOfDis.SelectedIndex = 0;
                SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                PnlSchedule.Visible = false;
                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                DTPDueDate.CustomFormat = "";
                CodeGen();

                //ChkWithSchedule.Enabled = true;                            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1103");
             if (Approval != "")
             {
                 if (StrAction == "Save")
                 {
                     CodeGen();
                 }

                 DataTable DtInsert1 = new DataTable();
                 DataTable DtData1 = new DataTable();
                 DataTable DtAllocate1 = new DataTable();
                 string com1 = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
                 string PONo = txtPoNo.Text;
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
                 //for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
                 //{
                 String ChkApproved;
                 if (cmbApprovalStatus1.SelectedValue.ToString() == "1202")
                 {
                     ChkApproved = "Y";
                 }
                 else
                 {
                     ChkApproved = "N";
                 }
                 if (cmbApprovalStatus1.SelectedValue.ToString() == "1203")
                 {
                     ChkApproved = "R";
                 }
                 DRow1 = DtData1.NewRow();
                 DRow1["docType"] = "1103";
                 DRow1["docNo"] = com1.ToString();
                 DRow1["docValue"] = TxtNetTotal.Text;
                 DRow1["reqDateTime"] = "";
                 DRow1["remarks"] = "";
                 DRow1["isApproved"] = ChkApproved;
                 DRow1["apprDateTime"] = "";
                 DRow1["markAsNextLevelApproval"] = "";
                 string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1103");

                 if (apprNotificationIDVal == "")
                 {
                     String EmpCode = SW.SWGet_NameTwo("PrimaryEmpcode", "ViwSetupAlternate", "Empcode", MdlAuto.StrLoginEmployeeCode, "docType", "1103");
                     apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", EmpCode, "docType", "1103");

                 }

                 DRow1["ID"] = apprNotificationIDVal;
                 DRow1["CC"] = "";
                 DRow1["C011_ID"] = "1103";
                 DtData1.Rows.Add(DRow1);
                 DtAllocate1 = DtData1;

                 // }

                 SqlCommand cmd3;
                 SqlConnection con;
                 con = SW.SwotConnection();
                 con.Open();
                 cmd3 = new SqlCommand("update Tbl_POSupplierAmdHd set ApprovalRemarks='" + TxtApprovalRemarks.Text + "' where PoAmdNo='" + com1.ToString() + "'", con);
                 cmd3.ExecuteNonQuery();
                 con.Close();

                 DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                 ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                 if (ErrorResult == "No Error" || ErrorResult == "No Records")
                 {
                     PreparedByEmail = "";
                     ApprovedByEmail = "";
                     RequstedByEmail = "";
                     //if (TxtPreparedByCode.Text != "")
                     //{
                     //    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                     //}

                     //if (MdlAuto.StrLoginEmployeeCode != "")
                     //{
                     //    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                     //}

                     //if (TxtReqByCode.Text != "")
                     //{
                     //    RequstedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                     //}
                     //MessageBox.Show("PO Amendment No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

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


                     //if ((BtnSubmit.Text == "&Update"))
                     //{
                     //    if (CmbStatus.Text != "Pending")
                     //    {
                     //        this.Refresh();
                     //        this.Close();
                     //        FrmPurchaseOrderApproval WorkOrderAmdApp = new FrmPurchaseOrderApproval();
                     //        WorkOrderAmdApp.Dock = DockStyle.None;
                     //        WorkOrderAmdApp.Location = new Point(1, 0);
                     //        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                     //        WorkOrderAmdApp.BringToFront();
                     //        WorkOrderAmdApp.Show();

                     //    }
                     //}
                     if (StrAction == "Approve" && CmbStatus.Text == "Approved")
                     {
                         SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                         SW.SWFormButtonStatus(this, "Exit");
                     }
                     ShowRecord = "Cancel";
                     GrdflxSupEnq.Rows.Count = 1;
                     ShowRecord = "";
                     //GrdSchedule.Rows.Clear();
                     GrdTax.Rows.Count = 1;
                     DtData1.Rows.Clear();
                     DtDataPOSch.Rows.Clear();
                     SW.SWCntrlsClear(this);
                     CmbSTType.SelectedIndex = 0;
                     CmbFreight.SelectedIndex = 0;
                     CmbModeOfDis.SelectedIndex = 0;
                     SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                     SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                     StrAction = "Save";
                     SW.SWFormButtonStatus(this, "Save");
                     TxtLocationCode.Focus();
                     PnlSchedule.Visible = false;
                     ChkPreClose.Checked = false;
                     ChkPreClose.Visible = false;
                     CodeGen();
                     //ChkWithSchedule.Enabled = true;                            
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "POSuppAmd":
                    TxtSPoNo.Text = FrmViewNew.listvar;
                    TxtSPoNo.ForeColor = Color.Black;
                    break;
                case "POSupp":
                    txtSSPoNo.Text = FrmViewNew.listvar;
                    txtSSPoNo.ForeColor = Color.Black;
                    break;
                case "SSupplier":
                    txtSSupplierName.Text = FrmViewNew.ListSubVar;
                    txtSSupplierName.ForeColor = Color.Black;
                    break;
                case "SLocation":
                    txtSLocationCode.Text = FrmViewNew.listvar;
                    txtSLocationName.Text = FrmViewNew.ListSubVar;
                    txtSLocationCode.ForeColor = Color.Black;
                    break;

                case "Department":
                    TxtdepartCode.Text = FrmViewNew.listvar;
                    TxtDepartName.Text = FrmViewNew.ListSubVar;
                    break;
                case "RequestBy":
                    TxtReqByCode.Text = FrmViewNew.listvar;
                    txtReqByName.Text = FrmViewNew.ListSubVar;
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

                    dtnew = BL.POSupplierSelect("SeleteTermsType", TxtTermstype.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "", "");
                    int row = dtnew.Rows.Count;
                    FlxGrdCustItemMap.Rows.Count = 1;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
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
                case "PurOrd":
         
                    string sp = (Convert.ToString(FrmViewNew.listvar));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                    TxtPOAccYr.Text = sps[1];

                    txtPoNo.Text = FrmViewNew.listvar;
                    TxtPoDate.Text = FrmViewNew.ListSubVar;
                    txtSuppCode.Text = FrmViewNew.ListSubVar1;
                    TxtSuppName.Text = FrmViewNew.ListSubVar2;
                    txtCurrencyCode.Text = FrmViewNew.ListSubVar3;
                    txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", FrmViewNew.ListSubVar3);
                    TxtDelivery.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", txtPoNo.Text);
                    Placeofdespatchname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtDelivery.Text);
                    //String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                  
                    //if (Convert.ToString(S1) != "")
                    //{
                    //    TxtTCSPer.Text = Convert.ToString(S1);
                    //}
                    //else
                    //{
                    //    TxtTCSPer.Text = "0.00";
                    //}
                    DisplayOnlyPOHeaderTable(FrmViewNew.listvar);
                    int RevNo = SW.SWGetMaxCode("Tbl_POSupplierAmdHd", "RevisionNo", "", "PoNo", sp, "");
                    TxtRevisionNo.Text = RevNo.ToString();
                    if (RevNo > 1)
                    {
                        String AmdNo = SW.SWGetTblFld("PoAmdNo", "Tbl_POSupplierAmdHd", "SupCode", txtSuppCode.Text, "PoNo", txtPoNo.Text, "RevisionNo", (RevNo - 1).ToString());
                        DisplayDtTable(AmdNo);

                        DisplayPOScheduleTable(AmdNo);
                        DisplaypoTermsCondition(AmdNo);

                    }
                    else
                    {
                        DisplayPODtTable(FrmViewNew.listvar);
                        DisplayPOScheduleTable(FrmViewNew.listvar);
                        Displaypoteroms(FrmViewNew.listvar);
                        DisplaypoExcel(FrmViewNew.listvar);


                    }
                    String PoType = SW.SWGet_Name("POType", "Tbl_POSupplierHd", "PoNo", sp);
                    GrdflxSupEnq.Cols[41].Visible = false;
                    if (PoType == "ASSET")
                    {
                        GrdflxSupEnq.Cols[41].Visible = true;
                       
                    }
                        

                                                         
                   
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtSuppCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    }

                    break;

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    //TxtDelivery.Text = FrmViewNew.ListSubVar;
                   
                    txtPoNo.Focus();
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtSuppCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    }
                    CodeGen();
                    break;

                case "ToLocation":
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    TxtDelivery.Text = FrmViewNew.ListSubVar;
                    break;

                case "InspBy":
                    TxtInspBy.Text = FrmViewNew.ListSubVar;
                    TxtPreparedByCode.Text = FrmViewNew.listvar;
                    TxtAppBy.Focus();
                    break;

                case "AppBy":
                    TxtAppBy.Text = FrmViewNew.ListSubVar;
                    break;

                case "ExciseTax":
                    DataTable dt = new DataTable();
                    txtExcisetaxCode.Text = FrmViewNew.listvar;
                    txtExciseTaxName.Text = FrmViewNew.ListSubVar;
                    dt = BL.POSupplierAmdSelect("ExciseTaxValue", txtExcisetaxCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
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
                            TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgeCodeShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtLedgeNameShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "SalesTax":
                    txtSaleTaxCode.Text = FrmViewNew.listvar;
                    txtSaleTaxName.Text = FrmViewNew.ListSubVar;
                    DataTable dtST = BL.POSupplierAmdSelect("ExciseTaxValue", txtSaleTaxCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "", "", "", "");
                    if (dtST.Rows.Count > 0)
                    {
                        if (dtST.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dtST.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeSaleTax.Text = dtST.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameSaleTax.Text = dtST.Rows[0]["SDescription1"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;


                case "VendorItemMap":
                    //GrdflxSupEnq.Rows.Count = 1;
                    int RowCount = GrdflxSupEnq.Rows.Count;

                    if (SW.SWFlexGridCheckReapted(GrdflxSupEnq, FrmViewNew.listvar,3))
                    {
                        //GrdflxSupEnq.Rows.Add();

                        GrdflxSupEnq[RowCount - 1, "ItemCode"] = FrmViewNew.listvar;
                        GrdflxSupEnq[RowCount - 1, "ItemName"] = FrmViewNew.ListSubVar;
                        GrdflxSupEnq[RowCount - 1, "CustomerPartnO"] = FrmViewNew.ListSubVar1;
                        GrdflxSupEnq[RowCount - 1, "CommonItemCode"] = FrmViewNew.listvar;
                        GrdflxSupEnq[RowCount - 1, "CommonItemName"] = FrmViewNew.ListSubVar;
                        GrdflxSupEnq[RowCount - 1, "UOM"] = FrmViewNew.ListSubVar2;
                        GrdflxSupEnq[RowCount - 1, "Rate"] = FrmViewNew.ListSubVar3;
                        GrdflxSupEnq[RowCount - 1, "AmdRate"] = FrmViewNew.ListSubVar3;
                        GrdflxSupEnq[RowCount - 1, "GstPercentage"] = FrmViewNew.ListSubVar4;
                        GrdflxSupEnq[RowCount - 1, "HsnCode"] = FrmViewNew.ListSubVar5;
                        GrdflxSupEnq[RowCount - 1, "EffectiveDate"] = SW.SWDateNow().ToString("dd/MM/yyyy");
                        GrdflxSupEnq[RowCount - 1, "ETA"] = SW.SWDateNow().ToString("dd/MM/yyyy");

                    }
                    else
                    {
                        MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                    }
                    break;

                case "Currency":
                    txtCurrencyCode.Text = FrmViewNew.listvar;
                    txtCurrencyName.Text = FrmViewNew.ListSubVar;

                    break;

                case "PaymentTermsSupp":
                    TxtPaymentTerms.Text = FrmViewNew.listvar;
                    break;

            }
        }

        public void DisplayHeaderTable(string PoNo)
        {
            int selectedRow = GrdSsupPoAmnd.Row;
            DataTable dt = new DataTable();

            if (Approve != "1")
            {
                po = Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]);
            }

            dt = BL.POSupplierAmdSelect("SelectHd", po, "", "", "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {

                if (Convert.ToString(dt.Rows[0]["PoAmdDate"]) == "")
                {
                    TxtPOAmdDt.Text = "";
                }
                else
                {
                    TxtPOAmdDt.Text = (Convert.ToDateTime(dt.Rows[0]["PoAmdDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }


                if (Approve != "1")
                {
                    txtPoNo.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 3]);
                    TxtPoDate.Text = Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", Convert.ToString(GrdSsupPoAmnd[selectedRow, 3]))).ToString("dd/MM/yyyy");
                }
                else
                {
                    txtPoNo.Text = dt.Rows[0]["PoNo"].ToString();
                    TxtPoDate.Text = Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", dt.Rows[0]["PoNo"].ToString())).ToString("dd/MM/yyyy");
                }
                txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                TxtSupRefNo.Text = dt.Rows[0]["SupRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["SupRefDate"]) == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["SupRefDate"]).ToString("dd/MM/yyyy"));
                }
                TxtOurRefNo.Text = dt.Rows[0]["OurRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["OurRefDate"]) == "")
                {
                    TxtOurRefDt.Text = "";
                }
                else
                {
                    TxtOurRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["OurRefDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["ChkOpen"].ToString()) == "1")
                {
                    ChkOpenPo.Checked = true;
                }
                else
                {
                    ChkOpenPo.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["ChkClose"].ToString()) == "1")
                {
                    ChkPreClose.Checked = true;
                }
                else
                {
                    ChkPreClose.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    TxtValidupto1.Text = "";
                }
                else
                {
                    TxtValidupto1.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
                TxtPackFwdPer.Text = dt.Rows[0]["PackFwdPer"].ToString();
                TxtPackFwdAmt.Text = dt.Rows[0]["PackFwdAmt"].ToString();
                txtEdPer.Text = dt.Rows[0]["EDPer"].ToString();
                txtEdAmount.Text = dt.Rows[0]["EDAmt"].ToString();
                TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                TxtShCessPer.Text = dt.Rows[0]["SHCessPer"].ToString();
                TxtShCessAmt.Text = dt.Rows[0]["SHCessAmt"].ToString();
                TxtSTPer.Text = dt.Rows[0]["TaxPer"].ToString();
                TxtSTAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                CmbSTType.Text = dt.Rows[0]["TaxType"].ToString();
                TxtOtherCharges.Text = dt.Rows[0]["Charges"].ToString();
                TxtPaymentTerms.Text = dt.Rows[0]["PayTerm"].ToString();
                CmbModeOfDis.Text = dt.Rows[0]["Despatch"].ToString();
                txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                //TxtInspBy.Text = dt.Rows[0]["InspBy"].ToString();
                //TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                CmbFreight.Text = dt.Rows[0]["FrieghtType"].ToString();
                TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", txtCurrencyCode.Text);
                //ChkWithSchedule.Enabled = false;
                TxtPreparedByCode.Text = dt.Rows[0]["InspBy"].ToString();
                TxtInspBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                if (TxtInspBy.Text.Trim() == "")
                {
                    TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                    TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
                }
                Potype = dt.Rows[0]["POType"].ToString();
                TxtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                if (Convert.ToString(dt.Rows[0]["ChkSch"].ToString()) == "1")
                {
                    ChkWithSchedule.Checked = true;
                }
                else
                {
                    ChkWithSchedule.Checked = false;
                }
                TxtRem.Text = dt.Rows[0]["CloseRemarks"].ToString();
                TxtReqByCode.Text = dt.Rows[0]["RequestBy"].ToString();
                txtReqByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                TxtdepartCode.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtdepartCode.Text);
                TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();

                //TxtTCSPer.Text = dt.Rows[0]["TCSPer"].ToString();
                //TxtTCSAmount.Text = dt.Rows[0]["TCSAmount"].ToString();

                if (dt.Rows[0]["Status"].ToString() == "")
                    CmbStatus.Text = "Pending";
                else
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffDate.Text = "";
                }
                else
                {
                    TxtEffDate.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    TxtValidupto1.Text = "";
                }
                else
                {
                    TxtValidupto1.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
                TxtTCSAmount.Text = dt.Rows[0]["TCSPer"].ToString();
                //txtTcsAmount.Text = dt.Rows[0]["TcsAmount"].ToString();

                if (Convert.ToString(dt.Rows[0]["TCSAmount"].ToString()) == "")
                {
                    TxtTCSAmount.Text = "0.00";
                }
                else
                {
                    TxtTCSAmount.Text = dt.Rows[0]["TCSAmount"].ToString();
                }
            }
            //dt = BL.POSupplierAmdSelect("SelectDifference", po, "", "", "", "", "", "", "", "", "", "");
            //     if (dt.Rows.Count > 0)
            //     {
            //     }
        }

        public void DisplaypoTermsCondition(string PoNo)
        {
           
            DataTable Dt = new DataTable();
            DtData7 = new DataTable();
            DtData7.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            //DtData7.Columns.Add(new DataColumn("PoDate", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsId", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsType", typeof(string)));
            DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));

            DataTable dt = BL.POSupplierAmdSelect("SuppPOAmdTerms", PoNo, "", "", "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    DRow8 = DtData7.NewRow();
                    DRow8["PoAmdNo"] = dt.Rows[j]["PoAmdNo"].ToString();
                    DRow8["TermsCondition"] = dt.Rows[j]["TermsCondition"].ToString();
                    DRow8["TermsId"] = dt.Rows[j]["TermsId"].ToString();
                    DRow8["SINO"] = Convert.ToInt32(dt.Rows[j]["SINO"].ToString());
                    DRow8["TermsType"] = dt.Rows[j]["TermsType"].ToString();
                    DtData7.Rows.Add(DRow8);
                }

            }
        }
        public void DisplayDtTable(string PoNo)
        {
            int selectedRow = GrdSsupPoAmnd.Row;
            ShowRecord = "Cancel";
            GrdflxSupEnq.Rows.Count = 1;
            ShowRecord = "";
            // string po;
            //if (Approve != "1")
            //{
            //    po = Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]);
            //}
            DataTable dt = BL.POSupplierAmdSelect("SelectDt", PoNo, txtPoNo.Text, "", "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                DataTable dt1 = BL.POSupplierAmdSelect("SelectDifference", "", txtPoNo.Text, "", "", "", "", "", "", "", "", "");
                for (int i = 0; i < row; i++)
                {
                    GrdflxSupEnq.Rows.Add();
                    GrdflxSupEnq[i + 1, "IndentNo"] = dt.Rows[i]["PurchaseIndentNo"].ToString();
                    //if (Convert.ToString(Convert.ToDateTime(dt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy")) == "")
                    //{
                    //    GrdflxSupEnq[i + 1, 2] = "";
                    //}
                    //else
                    //{
                    //    GrdflxSupEnq[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    //}
                    if (dt.Rows[i]["PurchaseIndentNo"].ToString() != "")
                    {
                        String IndDt = Convert.ToDateTime(SW.SWGet_Name("Indent_Dt", "Tbl_PurIndentHd", "Indent_No", dt.Rows[i]["PurchaseIndentNo"].ToString())).ToString("dd/MM/yyyy");
                        GrdflxSupEnq[i + 1, "IndentDate"] = IndDt;
                    }
                   
                    /* if (dt1.Rows.Count > 0)
                     {
                         for (int j = 0; j < dt1.Rows.Count; j++)
                         {
                             if (Convert.ToString(dt1.Rows[j]["ItemCode"]) == Convert.ToString(dt.Rows[i]["ItemCode"]))
                             {
                                 //C1.Win.C1FlexGrid.CellStyle cs;
                                 //cs = GrdflxSupEnq.Rows[i].StyleDisplay;
                                 //cs.BackColor = Color.Green;
                                 //GrdflxSupEnq.Rows[i].Style = cs;

                                 CellStyle cs = GrdflxSupEnq.Styles.Add("First");
                                 cs.BackColor = Color.Green;
                                 GrdflxSupEnq.Rows[i+1].Style = cs;
                              }
                            
                         }

                     }*/

                    CellStyle cs = GrdflxSupEnq.Styles.Add("First");
                    cs.BackColor = Color.Green;
                    if (Convert.ToString(dt.Rows[i]["Flag"]) == "1")
                    {
                        GrdflxSupEnq.SetCellStyle(i + 1, 11, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 15, cs);
                    }
                    else if (Convert.ToString(dt.Rows[i]["Flag"]) == "2")
                    {
                        GrdflxSupEnq.SetCellStyle(i + 1, 11, cs);
                    }
                    else if (Convert.ToString(dt.Rows[i]["Flag"]) == "3")
                    {
                        GrdflxSupEnq.SetCellStyle(i + 1, 15, cs);
                    }
                    else if (Convert.ToString(dt.Rows[i]["Flag"]) == "4")
                    {
                        GrdflxSupEnq.Rows[i + 1].Style = cs;
                        GrdflxSupEnq.SetCellStyle(i + 1, 22, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 3, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 4, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 7, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 10, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 13, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 14, cs);
                        GrdflxSupEnq.SetCellStyle(i + 1, 16, cs);
                    }

                    GrdflxSupEnq[i + 1, "ItemCode"] = dt.Rows[i]["ItemCode"].ToString();
                    GrdflxSupEnq[i + 1, "ItemName"] = dt.Rows[i]["ItemName"].ToString();
                    //GrdflxSupEnq[i + 1, "CustomerPartNo"] = dt.Rows[i]["CustomerPartNo"].ToString();
                    if (Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == null)
                    {
                        GrdflxSupEnq[i + 1, "CustomerPartNo"] = SW.SWGet_Name("CustomerpartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "CustomerPartNo"] = dt.Rows[i]["CustomerPartNo"].ToString();
                    }
                    GrdflxSupEnq[i + 1, "CommonItemCode"] = dt.Rows[i]["CommonItemCode"].ToString();
                    if (!string.IsNullOrEmpty(dt.Rows[i]["CommonItemCode"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "CommonItemName"] = dt.Rows[i]["ItemName"].ToString();
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "CommonItemName"] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["CommonItemCode"].ToString());
                    }

                    GrdflxSupEnq[i + 1, "Model"] = dt.Rows[i]["Model"].ToString();
                    GrdflxSupEnq[i + 1, "ReqQty"] = dt.Rows[i]["ReqQty"].ToString();
                    GrdflxSupEnq[i + 1, "OrdQty"] = dt.Rows[i]["OrdQty"].ToString();
                    if (dt.Rows[i]["AmdQty"].ToString() == "")
                    {
                        GrdflxSupEnq[i + 1, "AmdQty"] = "0.00";
                       
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "AmdQty"] = dt.Rows[i]["AmdQty"].ToString();
                    }
                    GrdflxSupEnq[i + 1, "UOM"] = dt.Rows[i]["UOM"].ToString();
                    GrdflxSupEnq[i + 1, "Rate"] = dt.Rows[i]["Rate"].ToString();
                    GrdflxSupEnq[i + 1, "AmdRate"] = dt.Rows[i]["AmdRate"].ToString();
                    //GrdflxSupEnq[i + 1, "AmdRate"] = SW.SWGet_NameTwo("Rate", "ViwSupAmdRate", "SupplierCode", txtSuppCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GrdflxSupEnq[i + 1, "Amount"] = dt.Rows[i]["Amount"].ToString();
                    GrdflxSupEnq[i + 1, "AccessibleRate"] = dt.Rows[i]["AccessibleRate"].ToString();
                    GrdflxSupEnq[i + 1, "AccessibleAmount"] = dt.Rows[i]["AccessibleAmount"].ToString();


                    if (dt.Rows[i]["POCloseDate"].ToString() == "")
                    {
                        GrdflxSupEnq[i + 1, "POCloseDate"] = "";
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "POCloseDate"] = Convert.ToDateTime(dt.Rows[i]["POCloseDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdflxSupEnq[i + 1, "DiscountPer"] = dt.Rows[i]["DiscountPer"].ToString();
                    GrdflxSupEnq[i + 1, "DiscountAmount"] = dt.Rows[i]["DiscountAmount"].ToString();
                    GrdflxSupEnq[i + 1, "TotalAmount"] = dt.Rows[i]["TotalAmount"].ToString();

                    GrdflxSupEnq[i + 1, "PackingPer"] = dt.Rows[i]["PackingPer"].ToString();
                    GrdflxSupEnq[i + 1, "PackingAmount"] = dt.Rows[i]["PackingAmount"].ToString();
                    GrdflxSupEnq[i + 1, "FreightPer"] = dt.Rows[i]["FreightPer"].ToString();
                    GrdflxSupEnq[i + 1, "FreightAmount"] = dt.Rows[i]["FreightAmount"].ToString();

                    GrdflxSupEnq[i + 1, "Purpose"] = dt.Rows[i]["Purpose"].ToString();
                    GrdflxSupEnq[i + 1, "GstPercentage"] = dt.Rows[i]["GstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "CGstPercentage"] = dt.Rows[i]["CGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "CGstAmount"] = dt.Rows[i]["CGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "SGstPercentage"] = dt.Rows[i]["SGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "SGstAmount"] = dt.Rows[i]["SGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "IGstPercentage"] = dt.Rows[i]["IGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "IGstAmount"] = dt.Rows[i]["IGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "UGstPercentage"] = dt.Rows[i]["UGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "UGstAmount"] = dt.Rows[i]["UGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "NetAmount"] = dt.Rows[i]["NetAmount"].ToString();
                    GrdflxSupEnq[i + 1, "Remarks"] = dt.Rows[i]["Remarks"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["EffectiveDate"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "EffectiveDate"] = "";
                    }
                    else
                    {

                        GrdflxSupEnq[i + 1, "EffectiveDate"] = Convert.ToDateTime(dt.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                    }
                    if (string.IsNullOrEmpty(dt.Rows[i]["ETA"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "ETA"] = TxtPoDate.Text;
                    }
                    else
                    {

                        GrdflxSupEnq[i + 1, "ETA"] = Convert.ToDateTime(dt.Rows[i]["ETA"]).ToString("dd/MM/yyyy");
                    }
                    GrdflxSupEnq[i + 1, "HsnCode"] = dt.Rows[i]["HsnCode"].ToString();
                    GrdflxSupEnq[i + 1, "Schedule"] = "Click";
                }
                SW.SWRowHeaderNocomp(GrdflxSupEnq);
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
                SubTotal();
                State();
            }
        }

        public void DisplayOnlyPOHeaderTable(string PoNo)
        {
            DataTable dt = new DataTable();

            dt = BL.POSupplierSelect("SelectAmdpo", PoNo, "", "", "", "", TxtAccYr.Text, "", "", "", "", "");

            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["PoDate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["PoDate"]).ToString("dd/MM/yyyy"));
                }

                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }
                txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                TxtSupRefNo.Text = dt.Rows[0]["SupRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["SupRefDate"]) == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["SupRefDate"]).ToString("dd/MM/yyyy"));
                }
                TxtOurRefNo.Text = dt.Rows[0]["OurRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["OurRefDate"]) == "")
                {
                    TxtOurRefDt.Text = "";
                }
                else
                {
                    TxtOurRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["OurRefDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["ChkOpen"].ToString()) == "1")
                {
                    ChkOpenPo.Checked = true;
                }
                else
                {
                    ChkOpenPo.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["ChkClose"].ToString()) == "1")
                {
                    ChkPreClose.Checked = true;
                }
                else
                {
                    ChkPreClose.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    TxtValidupto1.Text = "";
                }
                else
                {
                    TxtValidupto1.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
                TxtPackFwdPer.Text = dt.Rows[0]["PackFwdPer"].ToString();
                TxtPackFwdAmt.Text = dt.Rows[0]["PackFwdAmt"].ToString();
                txtEdPer.Text = dt.Rows[0]["EDPer"].ToString();
                txtEdAmount.Text = dt.Rows[0]["EDAmt"].ToString();
                TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                TxtShCessPer.Text = dt.Rows[0]["SHCessPer"].ToString();
                TxtShCessAmt.Text = dt.Rows[0]["SHCessAmt"].ToString();
                TxtSTPer.Text = dt.Rows[0]["TaxPer"].ToString();
                TxtSTAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                CmbSTType.Text = dt.Rows[0]["TaxType"].ToString();
                TxtOtherCharges.Text = dt.Rows[0]["Charges"].ToString();
                TxtPaymentTerms.Text = dt.Rows[0]["PayTerm"].ToString();
                CmbModeOfDis.Text = dt.Rows[0]["Despatch"].ToString();
                txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
               // TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtPreparedByCode.Text = dt.Rows[0]["InspBy"].ToString();
                TxtInspBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                if (TxtInspBy.Text.Trim() == "")
                {
                    TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                    TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
                }
                txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                CmbFreight.Text = dt.Rows[0]["FrieghtType"].ToString();
                //ChkWithSchedule.Enabled = false;
                Potype = CmbFreight.Text = dt.Rows[0]["POType"].ToString();
                TxtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                if (Convert.ToString(dt.Rows[0]["ChkSch"].ToString()) == "1")
                {
                    ChkWithSchedule.Checked = true;
                }
                else
                {
                    ChkWithSchedule.Checked = false;
                }

                TxtReqByCode.Text = dt.Rows[0]["RequestBy"].ToString();
                txtReqByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                TxtdepartCode.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtdepartCode.Text);
                //TxtRem.Text = dt.Rows[0]["CloseRemarks"].ToString();
                if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffDate.Text = "";
                }
                else
                {
                    TxtEffDate.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                }
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
            }
        }

        public void DisplayPOHeaderTable(string PoNo)
        {
            DataTable dt = new DataTable();

            dt = BL.POSupplierSelect("SelectHd", PoNo, "", "", "", "", TxtAccYr.Text, "", "", "","","");

            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["PoDate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["PoDate"]).ToString("dd/MM/yyyy"));
                }

                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }
                txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                TxtSupRefNo.Text = dt.Rows[0]["SupRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["SupRefDate"]) == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["SupRefDate"]).ToString("dd/MM/yyyy"));
                }
                TxtOurRefNo.Text = dt.Rows[0]["OurRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["OurRefDate"]) == "")
                {
                    TxtOurRefDt.Text = "";
                }
                else
                {
                    TxtOurRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["OurRefDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["ChkOpen"].ToString()) == "1")
                {
                    ChkOpenPo.Checked = true;
                }
                else
                {
                    ChkOpenPo.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["ChkClose"].ToString()) == "1")
                {
                    ChkPreClose.Checked = true;
                }
                else
                {
                    ChkPreClose.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    TxtValidupto1.Text = "";
                }
                else
                {
                    TxtValidupto1.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
                TxtPackFwdPer.Text = dt.Rows[0]["PackFwdPer"].ToString();
                TxtPackFwdAmt.Text = dt.Rows[0]["PackFwdAmt"].ToString();
                txtEdPer.Text = dt.Rows[0]["EDPer"].ToString();
                txtEdAmount.Text = dt.Rows[0]["EDAmt"].ToString();
                TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                TxtShCessPer.Text = dt.Rows[0]["SHCessPer"].ToString();
                TxtShCessAmt.Text = dt.Rows[0]["SHCessAmt"].ToString();
                TxtSTPer.Text = dt.Rows[0]["TaxPer"].ToString();
                TxtSTAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                CmbSTType.Text = dt.Rows[0]["TaxType"].ToString();
                TxtOtherCharges.Text = dt.Rows[0]["Charges"].ToString();
                TxtPaymentTerms.Text = dt.Rows[0]["PayTerm"].ToString();
                CmbModeOfDis.Text = dt.Rows[0]["Despatch"].ToString();
                txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtPreparedByCode.Text = dt.Rows[0]["InspBy"].ToString();
                TxtInspBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                if (TxtInspBy.Text.Trim() == "")
                {
                    TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                    TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
                }
                txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                CmbFreight.Text = dt.Rows[0]["FrieghtType"].ToString();
                //ChkWithSchedule.Enabled = false;
                Potype = CmbFreight.Text = dt.Rows[0]["POType"].ToString();
                TxtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                if (Convert.ToString(dt.Rows[0]["ChkSch"].ToString()) == "1")
                {
                    ChkWithSchedule.Checked = true;
                }
                else
                {
                    ChkWithSchedule.Checked = false;
                }

                TxtReqByCode.Text = dt.Rows[0]["RequestBy"].ToString();
                txtReqByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                TxtdepartCode.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtdepartCode.Text);
                //TxtRem.Text = dt.Rows[0]["CloseRemarks"].ToString();
                if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffDate.Text = "";
                }
                else
                {
                    TxtEffDate.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                }
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
            }
        }

        public void DisplayPODtTable(string PoNo)
        {
            ShowRecord = "Cancel";
            GrdflxSupEnq.Rows.Count = 1;
            ShowRecord = "";
            DataTable dt = BL.POSupplierAmdSelect("SuppPOAmd", PoNo, "", "", "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdflxSupEnq.Rows.Add();
                    GrdflxSupEnq[i + 1, "IndentNo"] = dt.Rows[i]["PurIndNo"].ToString();
                    if (Convert.ToString(dt.Rows[i]["Indent_Dt"]) == "")
                    {
                        GrdflxSupEnq[i + 1, "IndentDate"] = "";
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "IndentDate"] = Convert.ToDateTime(dt.Rows[i]["Indent_Dt"]).ToString("dd/MM/yyyy");
                    }
                    GrdflxSupEnq[i + 1, "ItemCode"] = dt.Rows[i]["ItemCode"].ToString();

                    GrdflxSupEnq[i + 1, "ItemName"] = dt.Rows[i]["ItemName"].ToString();
                    if (Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == null)
                    {
                        GrdflxSupEnq[i + 1, 5] = SW.SWGet_Name("CustomerpartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, 5] = dt.Rows[i]["CustomerPartNo"].ToString();
                    }
                    //GrdflxSupEnq[i + 1, "CustomerPartNo"] = dt.Rows[i]["CustomerPartNo"].ToString();
                    GrdflxSupEnq[i + 1, "CommonItemCode"] = dt.Rows[i]["CommonItemCode"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["CommonItemCode"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "CommonItemCode"] = "";
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "CommonItemCode"] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["CommonItemCode"].ToString());
                    }
                    GrdflxSupEnq[i + 1, "Model"] = dt.Rows[i]["Model"].ToString();
                    GrdflxSupEnq[i + 1, "ReqQty"] = dt.Rows[i]["ReqQty"].ToString();
                    if (Convert.ToDouble(dt.Rows[i]["OrdQty"]) == 0.00)
                    {
                        GrdflxSupEnq[i + 1, "OrdQty"] = dt.Rows[i]["ReqQty"].ToString();
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "OrdQty"] = dt.Rows[i]["OrdQty"].ToString();
                    }
                    if (Convert.ToDouble(dt.Rows[i]["OrdQty"]) == 0.00)
                    {
                        GrdflxSupEnq[i + 1, "AmdQty"] = dt.Rows[i]["ReqQty"].ToString();
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "AmdQty"] = dt.Rows[i]["OrdQty"].ToString();
                    }
                    GrdflxSupEnq[i + 1, "UOM"] = dt.Rows[i]["UOM"].ToString();
                    if (Convert.ToDouble(dt.Rows[i]["Rate"]) == 0.00)
                    {
                        GrdflxSupEnq[i + 1, "Rate"] = dt.Rows[i]["AccessibleRate"].ToString();
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "Rate"] = dt.Rows[i]["Rate"].ToString();
                    }
                    if (Convert.ToDouble(dt.Rows[i]["Rate"]) == 0.00)
                    {
                        GrdflxSupEnq[i + 1, 15] = dt.Rows[i]["AccessibleRate"].ToString();
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, 15] = dt.Rows[i]["Rate"].ToString();
                    }
                    //GrdflxSupEnq[i + 1, "AmdRate"] = dt.Rows[i]["AmdRate"].ToString();
                        String Rate = SW.SWGet_NameTwo("Rate", "ViwSupAmdRate", "SupplierCode", txtSuppCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdflxSupEnq[i + 1, 15] = Rate;
                    GrdflxSupEnq[i + 1, "Amount"] = dt.Rows[i]["Amount"].ToString();
                    GrdflxSupEnq[i + 1, 17] = dt.Rows[i]["AccessibleRate"].ToString();
                    GrdflxSupEnq[i + 1, "AccessibleAmount"] = dt.Rows[i]["AccessibleAmount"].ToString();

                    if (dt.Rows[i]["POCloseDate"].ToString() == "")
                    {
                        GrdflxSupEnq[i + 1, "POCloseDate"] = "";
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "POCloseDate"] = Convert.ToDateTime(dt.Rows[i]["POCloseDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdflxSupEnq[i + 1, "DiscountPer"] = dt.Rows[i]["DiscountPer"].ToString();
                    GrdflxSupEnq[i + 1, "DiscountAmount"] = dt.Rows[i]["DiscountAmount"].ToString();
                    GrdflxSupEnq[i + 1, "TotalAmount"] = dt.Rows[i]["TotalAmount"].ToString();
                    GrdflxSupEnq[i + 1, "Purpose"] = dt.Rows[i]["Purpose"].ToString();


                    GrdflxSupEnq[i + 1, "PackingPer"] = dt.Rows[i]["PackingPer"].ToString();
                    GrdflxSupEnq[i + 1, "PackingAmount"] = dt.Rows[i]["PackingAmount"].ToString();
                    GrdflxSupEnq[i + 1, "FreightPer"] = dt.Rows[i]["FreightPer"].ToString();
                    GrdflxSupEnq[i + 1, "FreightAmount"] = dt.Rows[i]["FreightAmount"].ToString();

                    //GrdflxSupEnq[i + 1, 20] = dt.Rows[i]["Purpose"].ToString();
                    GrdflxSupEnq[i + 1, "GstPercentage"] = dt.Rows[i]["GstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "CGstPercentage"] = dt.Rows[i]["CGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "CGstAmount"] = dt.Rows[i]["CGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "SGstPercentage"] = dt.Rows[i]["SGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "SGstAmount"] = dt.Rows[i]["SGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "IGstPercentage"] = dt.Rows[i]["IGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "IGstAmount"] = dt.Rows[i]["IGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "UGstPercentage"] = dt.Rows[i]["UGstPercentage"].ToString();
                    GrdflxSupEnq[i + 1, "UGstAmount"] = dt.Rows[i]["UGstAmount"].ToString();
                    GrdflxSupEnq[i + 1, "NetAmount"] = dt.Rows[i]["NetAmount"].ToString();
                    GrdflxSupEnq[i + 1, "Remarks"] = dt.Rows[i]["Remarks"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["EffectiveDate"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "EffectiveDate"] = "";
                    }
                    else
                    {

                        GrdflxSupEnq[i + 1, "EffectiveDate"] = Convert.ToDateTime(dt.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                    }
                    if (string.IsNullOrEmpty(dt.Rows[i]["ETA"].ToString()))
                    {
                        GrdflxSupEnq[i + 1, "ETA"] = TxtPoDate.Text;
                    }
                    else
                    {

                        GrdflxSupEnq[i + 1, "ETA"] = Convert.ToDateTime(dt.Rows[i]["ETA"]).ToString("dd/MM/yyyy");
                    }
                    GrdflxSupEnq[i + 1, "HsnCode"] = dt.Rows[i]["HsnCode"].ToString();
                    GrdflxSupEnq[i + 1, "Schedule"] = "Click";
                }
                SW.SWRowHeaderNocomp(GrdflxSupEnq);
                SubTotal();

            }
        }

        public void DisplayPOScheduleTable(string PoNo)
        {
            DtDataPOSch = BL.POSupplierAmdSelect("SupPOSchedule", PoNo, "", "", "", "", "", TxtAccYr.Text, "", "", "", "");
        }
        public void Displaypoteroms(string PoNo)
        {
            DtData7 = BL.POSupplierAmdSelect("SuppPOTerms", PoNo, "", "", "", "", "", TxtAccYr.Text, "", "", "", "");
        }
        public void DisplaypoExcel(string PoNo)
        {
            DtDataCom = BL.POSupplierAmdSelect("SuppPOExcel", PoNo, "", "", "", "", "", TxtAccYr.Text, "", "", "", "");
        }
        public void DisplayScheduleTable(string PoAmdNo)
        {

            DtData1.Rows.Clear();
            DataTable Dt = new DataTable();

            Dt = BL.POSupplierAmdSelect("SupSchedule", PoAmdNo, "", "", "", "", "", TxtAccYr.Text, "", "", "", "");

            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PoAmdNo"] = Dt.Rows[i]["PoAmdNo"].ToString();
                DRow1["PurchaseIndentNo"] = Dt.Rows[i]["PurIndNo"].ToString();
                DRow1["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                DRow1["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                DRow1["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                DRow1["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                DRow1["SINO"] = Dt.Rows[i]["SINO"].ToString();
                DtData1.Rows.Add(DRow1);
            }
            // DtData1 = 
        }

        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void Digit()
        {
            if (txtEdPer.Text == "") txtEdPer.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtPackFwdPer.Text == "") TxtPackFwdPer.Text = "0.00";
            if (txtEdAmount.Text == "") txtEdAmount.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
            if (TxtPackFwdAmt.Text == "") TxtPackFwdAmt.Text = "0.00";
            if (TxtGrandTotal.Text == "") TxtGrandTotal.Text = "0.00";
            if (TxtNetTotal.Text == "") TxtNetTotal.Text = "0.00";
            if (TxtRoundAmt.Text == "") TxtRoundAmt.Text = "0.00";
            if (TxtAccessTot.Text == "") TxtAccessTot.Text = "0.00";
            if (TxtDiscountAmount.Text == "") TxtDiscountAmount.Text = "0.00";
        }

        private void ChkOrdQty()
        {
            Double AmdQty, OrdQty;
            string ItemCode = "";
            for (int i = 1; i < GrdflxSupEnq.Rows.Count - 1; i++)
            {
                ItemCode = Convert.ToString(GrdflxSupEnq[i, 3]);
                AmdQty = Convert.ToDouble(GrdflxSupEnq[i, 10]);
                OrdQty = Convert.ToDouble(GrdflxSupEnq[i, 9]);
                //grnqty = Convert.ToDouble(SW.SWGet_SumQtyTwo("ReceivedQty", "Tbl_GrnSchedule", "PoNo", TxtLocationCode.Text + "" + txtPoNo.Text + "/" + TxtPOAccYr.Text, "ItemCode", ItemCode));

                //if (AmdQty > 0)
                //{
                //    if (AmdQty < grnqty)
                //    {
                //        MessageBox.Show("Already Recevied Qty :" + grnqty);
                //        GrdflxSupEnq[i,10] = 0;
                //        return;
                //    }
                //}
            }
        }

        private void CalculateNetTotal()
        {
            Digit();
            Stringcheck();
            if (Convert.ToDouble(TxtGrandTotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                //if (TxtPackFwdPer.Text != "0.00")
                //{
                //    Double PFPer = Convert.ToDouble(TxtPackFwdPer.Text);
                //    Double PFAmt = PFPer * ((Convert.ToDouble(TxtGrandTotal.Text)) / 100);
                //    TxtPackFwdAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                //}
                if (txtEdPer.Text != "0.00")
                {
                    Double Edper = Convert.ToDouble(txtEdPer.Text);
                    Double Ed = Edper * ((Convert.ToDouble(TxtAccessTot.Text) + Convert.ToDouble(TxtPackFwdAmt.Text)) / 100);
                    txtEdAmount.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                }
                if (TxtCessPer.Text != "0.00")
                {
                    float Cessper = float.Parse(TxtCessPer.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtShCessPer.Text != "0.00")
                {
                    float SHper = float.Parse(TxtShCessPer.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                if (TxtSTPer.Text != "0.00")
                {
                    float TaxPer = float.Parse(TxtSTPer.Text);
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmount.Text)) / 100);
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }
                Double TCSLimit1, TCSAmount = 0.00;
                TxtTCSPer.Text = "0.00";
                TxtTCSAmount.Text = "0.00";
                //if (MdlAuto.CompanyName != "Umaa Engineers")
                //{
                //    if (Convert.ToString(TxtTCSPer.Text) != "0.00")
                //    {
                //        String S = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                //        String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                //        String S2 = SW.SWGet_Name("TCSLimit", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                //        if (Convert.ToString(S) == "Yes" && Convert.ToString(S2) == "5000000")
                //        {
                //            if (TxtTCSPer.Text != "")
                //            {
                //                DataTable TCSLimit = new DataTable();
                //                TCSLimit = BL.SelectSupplierMaster(txtSuppCode.Text, "VendorAmendmentTCSLimit", SW.AccountYear(), "", "");
                //                Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                //                double OverallSubTotal = Convert.ToDouble(TCSLimit.Rows[0]["TCSLimit"]);
                //                double CurrentSubTotal = Convert.ToDouble(TxtNetTotal.Text);
                //                Double TCS = OverallSubTotal + CurrentSubTotal;
                //                if (TCS >= 5000000)
                //                {

                //                    TCSLimit1 = Convert.ToDouble(TxtNetTotal.Text);
                //                    TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                //                    TxtTCSAmount.Text = (TCSAmount).ToString();

                //                    //GrdTaxDetails.Rows.Add();
                //                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                //                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                //                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                //                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();
                //                }
                //                else
                //                {

                //                    TxtTCSAmount.Text = "0.00";

                //                }
                //            }
                //        }
                //        else if (Convert.ToString(S) == "Yes")
                //        {

                //            TxtTCSPer.Text = "0.075";
                //            Double TcsPer = Convert.ToDouble(TxtTCSPer.Text);
                //            TCSLimit1 = Convert.ToDouble(TxtNetTotal.Text);
                //            TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                //            TxtTCSAmount.Text = (TCSAmount).ToString();

                //            //GrdTaxDetails.Rows.Add();
                //            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                //            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                //            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                //            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();

                //        }
                //        else if (Convert.ToString(S) == "No")
                //        {
                //            TxtTCSPer.Text = "0.00";
                //            TxtTCSAmount.Text = "0.00";
                //        }
                //        else
                //        {
                //            TxtTCSPer.Text = "0.00";
                //            TxtTCSAmount.Text = "0.00";
                //        }
                //    }
                //    else
                //    {
                //        TxtTCSPer.Text = "0.00";
                //        TxtTCSAmount.Text = "0.00";
                //    }
                //}
                //else
                //{
                //    TxtTCSPer.Text = "0.00";
                //    TxtTCSAmount.Text = "0.00";
                //}
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtTCSAmount.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtTaxtotal.Text) + Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmount.Text));
                TxtNetTotal.Text = NetAmt.ToString("0.00");
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                TxtCessAmt.Text = "0.00";
                TxtShCessAmt.Text = "0.00";
                txtEdAmount.Text = "0.00";
                TxtPackFwdAmt.Text = "0.00";
                TxtSTAmt.Text = "0.00";
                TxtOtherCharges.Text = "0.00";
                TxtGrandTotal.Text = "0.00";
                TxtNetTotal.Text = "0.00";
                TxtRoundAmt.Text = "0.00";
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtSupRefDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPackFwdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtPackFwdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
                {
                    TxtPackFwdPer.Text = "";
                    TxtPackFwdPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtPackFwdPer.Text), e);
        }

        private void txtEdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (txtEdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                {
                    txtEdPer.Text = "";
                    txtEdPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(txtEdPer.Text), e);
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

        private void TxtShCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtShCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                {
                    TxtShCessPer.Text = "";
                    TxtShCessPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtShCessPer.Text), e);
        }

        private void TxtSTPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtSTPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                {
                    TxtSTPer.Text = "";
                    TxtSTPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtSTPer.Text), e);
        }

        private void TxtOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.AllowNumeric(TxtOtherCharges, e);

        }

        private void txtEdAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSTAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            TxtOurRefDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtValidupto.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void FrmSuppPOAmd_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 14)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void TxtPackFwdPer_Validated(object sender, EventArgs e)
        {
            if (TxtPackFwdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
                {
                    TxtPackFwdPer.Text = "";
                    TxtPackFwdPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void txtEdPer_Validated(object sender, EventArgs e)
        {
            if (txtEdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                {
                    txtEdPer.Text = "";
                    txtEdPer.Focus();
                }
            }
            CalculateNetTotal();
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

        private void TxtShCessPer_Validated(object sender, EventArgs e)
        {
            if (TxtShCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                {
                    TxtShCessPer.Text = "";
                    TxtShCessPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtSTPer_Validated(object sender, EventArgs e)
        {
            if (TxtSTPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                {
                    TxtSTPer.Text = "";
                    TxtSTPer.Text = "";
                    TxtSTPer.Focus();
                }
            }
            CalculateNetTotal();
        }

        private void TxtOtherCharges_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtOtherCharges);
            CalculateNetTotal();
        }

        private void TxtPoDate_Leave(object sender, EventArgs e)
        {

            if (TxtPoDate.Text.Length < 10)
            {
                SW.IsDate(TxtPoDate.Text);
                TxtPoDate.Clear();
            }
        }


        private void TxtSupRefDt_Leave(object sender, EventArgs e)
        {

            if (TxtSupRefDt.Text != "")
            {
                if (TxtSupRefDt.TextLength < 10)
                {
                    SW.IsDate(TxtSupRefDt.Text);
                    TxtSupRefDt.Clear();
                    TxtSupRefDt.Focus();
                }
            }
        }


        private void TxtOurRefDt_Leave(object sender, EventArgs e)
        {

            if (TxtOurRefDt.Text != "")
            {
                if (TxtOurRefDt.TextLength < 10)
                {
                    SW.IsDate(TxtOurRefDt.Text);
                    TxtOurRefDt.Clear();
                    TxtOurRefDt.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtOurRefDt) == false)
                    {
                        if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                        {
                            TxtOurRefDt.Text = "";
                            TxtOurRefDt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");
                    }
                }
            }
        }


        private void TxtValidupto_Leave(object sender, EventArgs e)
        {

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
                    if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                    {
                        TxtValidupto.Text = "";
                        TxtValidupto.Focus();
                    }
                }
            }
        }

        private void TxtSupRefDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtSupRefDt);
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

        private void TxtOurRefDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtOurRefDt);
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

        private void TxtValidupto_KeyPress(object sender, KeyPressEventArgs e)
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

        private void Calculate()
        {
            TxtPackFwdPer.Text = "0";
            TxtPackFwdAmt.Text = "0";
            txtEdPer.Text = "0";
            txtEdAmount.Text = "0";
            TxtCessPer.Text = "0";
            TxtCessAmt.Text = "0";
            TxtShCessPer.Text = "0";
            TxtShCessAmt.Text = "0";
            TxtSTPer.Text = "0";
            TxtSTAmt.Text = "0";
            TxtOtherCharges.Text = "0";
            TxtGrandTotal.Text = "0";
            TxtNetTotal.Text = "0";
            TxtRoundAmt.Text = "0";
        }

        private void ChkOpenPo_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkOpenPo.Checked == true)
            //{
            //    for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            //    {
            //        GrdflxSupEnq[i + 1, 15] = "0.00";
            //    }
            //    SubTotal();
            //    ChkWithSchedule.Checked = true;
            //}
            if (ChkOpenPo.Checked == true)
            {
                label37.Visible = false;
                DTPDueDate.Visible = false;
                TxtDueDate.Visible = false;
                //for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
                //{
                //    GrdflxSupEnq[i + 1, 10] = "0.00";
                    textBox1.ReadOnly = true;
                    GrdflxSupEnq.Cols[11].AllowEditing = false;
                //}
                SubTotal();

                ChkWithSchedule.Checked = true;
            }
            else
            {
                label37.Visible = true;
                DTPDueDate.Visible = true;
                TxtDueDate.Visible = true;
                //for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
                //{
                    textBox1.ReadOnly = false;
                   GrdflxSupEnq.Cols[11].AllowEditing = true;
                //}
                SubTotal();

                //ChkWithSchedule.Checked = false;
            }
        }

        private void SubTotal()
        {
            Stringcheck();
            Double _Qty, _Rate, _Amount, TotalAmt, _accessibleAmt, _accessibleRate, AccessTotalAmt, _DisPer,
                __DisAmount, __TotDisAmount, GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST, _PFPer, _PFAmt, Freightper, FreightAmount, FreightAmount1, _PFAmt1;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0; GST1 = 0.00;
            GST = 0.00; _TotTax = 0.00; _Tax = 0.00; _Net = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00; _PFPer = 0.00; _PFAmt = 0.00; _PFAmt1 = 0.00;
            Freightper = 0.00; FreightAmount = 0.00; FreightAmount1 = 0.00;

            for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GrdflxSupEnq[i + 1, "Amount"]) == 0.00 || Convert.ToDouble(GrdflxSupEnq[i + 1, "Amount"]) == null)
                {
                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]) == 0.00 || Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]) == null)
                    {
                        _Qty = Convert.ToDouble(GrdflxSupEnq[i + 1, "OrdQty"]);
                    }
                    else
                    {
                        _Qty = Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]);
                    }
                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]) == 0.00 || Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]) == null)
                    {
                        _Rate = Convert.ToDouble(GrdflxSupEnq[i + 1, "Rate"]);
                    }
                    else
                    {
                        _Rate = Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]);
                    }
                   
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _DisPer = Convert.ToDouble(GrdflxSupEnq[i + 1, "DiscountPer"]);
                    __DisAmount = _Amount * (_DisPer / 100);

                    _accessibleRate = Convert.ToDouble(GrdflxSupEnq[i + 1, "AccessibleRate"]);
                    _accessibleAmt = Convert.ToDouble(_Qty * _accessibleRate);
                    GrdflxSupEnq[i + 1, "Amount"] = Math.Round(_Amount, 2);
                    GrdflxSupEnq[i + 1, "AccessibleAmount"] = Math.Round(_accessibleAmt, 2);
                    GrdflxSupEnq[i + 1, "DiscountAmount"] = Math.Round(__DisAmount, 2);
                    GrdflxSupEnq[i + 1, "TotalAmount"] = Math.Round((_Amount - __DisAmount), 2);


                    _PFPer = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingPer"]);

                    if (_PFPer > 0)
                    {

                        GrdflxSupEnq[i + 1, "PackingAmount"] = Math.Round(((_Amount - __DisAmount) * (_PFPer / 100)), 2);
                        _PFAmt = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingAmount"]);
                        _PFAmt1 = _PFAmt1 + Convert.ToDouble(_PFAmt);
                    }
                    else
                    {
                         GrdflxSupEnq[i + 1, "PackingAmount"] = 0.00;
                        _PFAmt = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingAmount"]);
                        _PFAmt1 = _PFAmt1 + _PFAmt;
                    }

                    TxtPackFwdAmt.Text = _PFAmt1.ToString("0.00");

                    Freightper = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightPer"]);

                    if (Freightper > 0)
                    {

                        GrdflxSupEnq[i + 1, "FreightAmount"] = Math.Round(((_Amount - __DisAmount) * (Freightper / 100)), 2);
                        FreightAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightAmount"]);
                        FreightAmount1 = FreightAmount1 + Convert.ToDouble(FreightAmount);
                    }
                    else
                    {
                        GrdflxSupEnq[i + 1, "FreightAmount"] = 0.00;
                        FreightAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightAmount"]);
                        FreightAmount1 = FreightAmount1 + FreightAmount;
                    }

                    TxtFreight.Text = FreightAmount1.ToString("0.00");

                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]) > 0.00)
                    {
                        if (LState == VState)
                        {
                            GST = Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]) / 2;
                            GST1 = 0.00;
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]);
                        }
                    }
                    else
                    {
                        GST = 0.00;
                    }
                    GrdflxSupEnq[i + 1, "CGstPercentage"] = GST;
                    GrdflxSupEnq[i + 1, "SGstPercentage"] = GST;
                    GrdflxSupEnq[i + 1, "IGstPercentage"] = GST1;
                    GrdflxSupEnq[i + 1, "CGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100, 2);
                    GrdflxSupEnq[i + 1, "SGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100, 2);
                    GrdflxSupEnq[i + 1, "IGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100, 2);
                    CGST = CGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                    SGST = SGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                    IGST = IGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100;
                    UTGST = 0.00;

                    _Tax = Convert.ToDouble(GrdflxSupEnq[i + 1, "CGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "SGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "IGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "UGstAmount"]);
                    _Net = Math.Round((_Amount - __DisAmount), 2) + _Tax;
                    GrdflxSupEnq[i + 1, "NetAmount"] = Math.Round(_Net, 2);
                    _TotTax = _TotTax + _Tax;


                    TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                    __TotDisAmount += __DisAmount;
                    AccessTotalAmt = AccessTotalAmt + Convert.ToDouble(_accessibleAmt);
                }
                else
                {
                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]) == 0.00 || Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]) == null)
                    {
                        _Qty = Convert.ToDouble(GrdflxSupEnq[i + 1, "OrdQty"]);
                    }
                    else
                    {
                        _Qty = Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdQty"]);
                    }
                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]) == 0.00 || Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]) == null)
                    {
                        _Rate = Convert.ToDouble(GrdflxSupEnq[i + 1, "Rate"]);
                    }
                    else
                    {
                        _Rate = Convert.ToDouble(GrdflxSupEnq[i + 1, "AmdRate"]);
                    }
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    _DisPer = Convert.ToDouble(GrdflxSupEnq[i + 1, "DiscountPer"]);
                    __DisAmount = _Amount * (_DisPer / 100);
                    _accessibleRate = Convert.ToDouble(GrdflxSupEnq[i + 1, "AccessibleRate"]);
                    _accessibleAmt = Convert.ToDouble(_Qty * _accessibleRate);
                    GrdflxSupEnq[i + 1, "Amount"] = Math.Round(_Amount, 2);
                    GrdflxSupEnq[i + 1, "DiscountAmount"] = Math.Round(__DisAmount, 2);
                    GrdflxSupEnq[i + 1, "TotalAmount"] = Math.Round((_Amount - __DisAmount), 2);
                    GrdflxSupEnq[i + 1, "AccessibleAmount"] = Math.Round(_accessibleAmt, 2);

                    _PFPer = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingPer"]);

                    if (_PFPer > 0)
                    {

                        GrdflxSupEnq[i + 1, "PackingAmount"] = Math.Round(((_Amount - __DisAmount) * (_PFPer / 100)), 2);
                        _PFAmt = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingAmount"]);
                        _PFAmt1 = _PFAmt1 + Convert.ToDouble(_PFAmt);
                    }
                    else
                    {
                        _PFAmt = Convert.ToDouble(GrdflxSupEnq[i + 1, "PackingAmount"]);
                        _PFAmt1 = _PFAmt1 + _PFAmt;
                    }

                    TxtPackFwdAmt.Text = _PFAmt1.ToString("0.00");

                    Freightper = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightPer"]);

                    if (Freightper > 0)
                    {

                        GrdflxSupEnq[i + 1, "FreightAmount"] = Math.Round(((_Amount - __DisAmount) * (Freightper / 100)), 2);
                        FreightAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightAmount"]);
                        FreightAmount1 = FreightAmount1 + Convert.ToDouble(FreightAmount);
                    }
                    else
                    {
                        FreightAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, "FreightAmount"]);
                        FreightAmount1 = FreightAmount1 + FreightAmount;
                    }

                    TxtFreight.Text = FreightAmount1.ToString("0.00");

                    if (Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]) > 0.00)
                    {
                        if (LState == VState)
                        {
                            GST = Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]) / 2;
                            GST1 = 0.00;
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = Convert.ToDouble(GrdflxSupEnq[i + 1, "GstPercentage"]);
                        }
                    }
                    else
                    {
                        GST = 0.00;
                    }
                    GrdflxSupEnq[i + 1, "CGstPercentage"] = GST;
                    GrdflxSupEnq[i + 1, "SGstPercentage"] = GST;
                    GrdflxSupEnq[i + 1, "IGstPercentage"] = GST1;
                    GrdflxSupEnq[i + 1, "CGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100, 2);
                    GrdflxSupEnq[i + 1, "SGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100, 2);
                    GrdflxSupEnq[i + 1, "IGstAmount"] = Math.Round(((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100, 2);
                    CGST = CGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                    SGST = SGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                    IGST = IGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100;
                    UTGST = 0.00;

                    _Tax = Convert.ToDouble(GrdflxSupEnq[i + 1, "CGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "SGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "IGstAmount"]) + Convert.ToDouble(GrdflxSupEnq[i + 1, "UGstAmount"]);
                    _Net = Math.Round((_Amount - __DisAmount), 2) + _Tax;
                    GrdflxSupEnq[i + 1, "NetAmount"] = Math.Round(_Net, 2);
                    _TotTax = _TotTax + _Tax;


                    TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                    __TotDisAmount += __DisAmount;
                    AccessTotalAmt = AccessTotalAmt + Convert.ToDouble(_accessibleAmt);
                }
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
            SW.SWRowHeaderNocomp(GrdTax);
            TxtTaxtotal.Text = _TotTax.ToString("0.00");
            TxtAccessTot.Text = AccessTotalAmt.ToString("0.00");
            TxtDiscountAmount.Text = __TotDisAmount.ToString("0.00");
            TxtGrandTotal.Text = TotalAmt.ToString("0.00");
            CalculateNetTotal();
        }
        private void State()
        {
            //double CGST = 0.00, SGST = 0.00, IGST = 0.00, UGST = 0.00;
            // LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            // if (txtSuppCode.Text != "")
            // {
            //     SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
            // }
            // if (TxtLocationCode.Text != "")
            // {
            //     LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            // }
            // if (txtSuppCode.Text != "")
            // {
            //     SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
            // }
            // //if (!string.IsNullOrEmpty(MdlAuto.LocationState) || !string.IsNullOrEmpty(MdlAuto.SupplierState))
            // //{
            // //    SWOT_MFG.FrmGSTPopUp FrmV = new SWOT_MFG.FrmGSTPopUp();
            // //    FrmV.ShowDialog(this);
            // //}
            // if (LocationState == SupplierState)
            // {
            //     double _A, _Rate, _Percentage, _Amount, _Gstamount, _NetAmount, _Gstamount1;
            //     int selectedRow = GrdflxSupEnq.Row;
            //     for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            //     {
            //         _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
            //         _Percentage = _A / 2;
            //         _Amount = Math.Round((_Percentage / 100), 2);
            //         GrdflxSupEnq[i + 1, 25] = _Percentage;
            //         GrdflxSupEnq[i + 1, 27] = _Percentage;
            //         _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            //         GrdflxSupEnq[i + 1, 26] = Math.Round(_Gstamount, 2);
            //         CGST = CGST + _Gstamount;
            //         _Gstamount1 = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            //         GrdflxSupEnq[i + 1, 28] = Math.Round(_Gstamount1, 2);
            //         SGST = SGST + _Gstamount;
            //         _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 26]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 28]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            //         GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);

            //     }

            // }
            // else if (LocationState != SupplierState)
            // {

            //     double _A, _Rate, _Percentage, _Amount, _NetAmount, _Gstamount;
            //     int selectedRow = GrdflxSupEnq.Row;
            //     for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            //     {
            //         _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
            //         _Percentage = _A;
            //         _Amount = Math.Round((_Percentage / 100), 2);
            //         GrdflxSupEnq[i + 1, 29] = _Percentage;
            //         _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            //         GrdflxSupEnq[i + 1, 30] = Math.Round(_Gstamount, 2);
            //         IGST = IGST + _Gstamount;
            //         _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 30]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            //         GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);
            //     }
            // }
            // //else if (LocationState != SupplierState)
            // //{

            // //    double _A, _Rate, _Percentage, _Amount, _NetAmount, _Gstamount;
            // //    int selectedRow = GrdflxSupEnq.Row;
            // //    for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            // //    {
            // //        _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
            // //        _Percentage = _A;
            // //        _Amount = Math.Round((_Percentage / 100), 2);
            // //        GrdflxSupEnq[i + 1, 31] = _Percentage;
            // //        _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            // //        GrdflxSupEnq[i + 1, 32] = Math.Round(_Gstamount, 2);
            // //        UGST = UGST + _Gstamount;
            // //        _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 32]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
            // //        GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);
            // //    }
            // //}
            // GrdTaxDetails.Rows.Count = 1;
            // if (CGST > 0.00)
            // {
            //     GrdTaxDetails.Rows.Add();
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString("0.00");
            //     TxtCGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            // }
            // if (SGST > 0.00)
            // {
            //     GrdTaxDetails.Rows.Add();
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString("0.00");
            //     TxtSGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            // }
            // if (IGST > 0.00)
            // {
            //     GrdTaxDetails.Rows.Add();
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            //     TxtIGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            // }
            // if (UGST > 0.00)
            // {
            //     GrdTaxDetails.Rows.Add();
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UGST";
            //     GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            // }
            // TxtTaxtotal.Text = (CGST + SGST + IGST + UGST).ToString("0.00");
            // SW.SWRowHeaderNocomp(GrdTaxDetails);

        }

        private void CmbTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPackFwdAmt_Validated(object sender, EventArgs e)
        {
            //SW.NumberFormat(TxtPackFwdAmt);
            //CalculateNetTotal();
        }

        private void txtEdAmount_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtCessAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtShCessAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtSTAmt_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtGrandTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRoundAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtSupRefDt.Text != "")
            {
                if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                {
                    TxtSupRefDt.Text = "";
                    TxtSupRefDt.Focus();
                }
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            if (TxtOurRefDt.Text != "")
            {
                if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                {
                    TxtOurRefDt.Text = "";
                    TxtOurRefDt.Focus();
                }
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (TxtValidupto.Text != "")
            {
                if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                {
                    TxtValidupto.Text = "";
                    TxtValidupto.Focus();
                }
            }
        }

        private void txtEdAmount_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSTAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbTaxType_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }

        private void TxtGrandTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRoundAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtFreight.Text, e);
            //CalculateNetTotal();
        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {
            //CalculateNetTotal();
        }

        private void GridSuppPOAmd_Validated(object sender, EventArgs e)
        {
            SubTotal();

        }

        private void AutoValue()
        {
            txtEdPer.Text = "12";
            TxtCessPer.Text = "2";
            TxtShCessPer.Text = "1";
        }

        private void FrmSuppPOAmd_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "PO Amendment GST");

            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("InspBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("AppBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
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
                StrAction = "Save";
            }
            else if (BtnSubmit.Text == "&Update")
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
             else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }
          
            if (ChkOpenPo.Checked == true)
            {
                GrdflxSupEnq.Tag = "OOSSOOOOOOOOONOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
            }
            else
            {
                GrdflxSupEnq.Tag = "OOSSOOOOOONOSNOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
            }
            string Status = SW.SWGet_Name("Status", "Tbl_POSupplierAmdHd", "PoAmdNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
            if (Status == "Approved")
            {
                if (SW.ChkReverseData("This Supplier  Purchase Order Amendment", "Tbl_POSupplierAmdHd", "PoAmdNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text, "", "", "Supplier Purchase Order Amendment  Approval"))
                {
                    StrAction = "Update";
                }
                else
                {
                    return;
                }
            }

            if (CmbFreight.Text == "Select")
            {
                MessageBox.Show("Freight should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbFreight.Focus();
                return;
            }

            if (SW.SWFlxGridValidate(GrdflxSupEnq))
            {

                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }

            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                ShowRecord = "Cancel";
                GrdflxSupEnq.Rows.Count = 1;
                ShowRecord = "";
                GrdSchedule.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                GrdTax.Rows.Count = 1;
                CmbSTType.SelectedIndex = 0;
               
                   
                CodeGen();
                //ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                GrpCurrency.Visible = false;
                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
                GrdflxSupEnq.Cols[41].Visible = false;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid1();
            TxtSPoNo.Clear();
            txtSLocationName.Clear();
            comboBox1.SelectedIndex = -1;
            //TxtFrom.Clear();
            //TxtTo.Clear();
            //FillGrid1();
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Choose";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
            txtSSupplierName.ForeColor = Color.Gray;
            txtSSupplierName.Text = "Press F1 For Choose";
            this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
            this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
            TxtSPoNo.ForeColor = Color.Gray;
            TxtSPoNo.Text = "Press F1 For Choose";
            this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
            this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            txtSSPoNo.ForeColor = Color.Gray;
            txtSSPoNo.Text = "Press F1 For Choose";
            this.txtSSPoNo.Leave += new System.EventHandler(this.txtSSPoNo_Leave);
            this.txtSSPoNo.Enter += new System.EventHandler(this.txtSSPoNo_Enter);
            txtSLocationCode.Focus();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //TxtSPoNo.Focus();
        }

        private void FillGrid()
        {
            //GrdSsupPoAmnd.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POSupplierAmdSelect("FillGrid", "", "", "", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");
            if (dt.Rows.Count > 0)
            {
                GrdSsupPoAmnd.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
            }
            else
            {
                GrdSsupPoAmnd.DataSource = dt;
                GrdSsupPoAmnd.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSsupPoAmnd.Rows.Add();
                    GrdSsupPoAmnd[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdSsupPoAmnd[i + 1, 1] = dt.Rows[i]["PoAmdNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSsupPoAmnd[i + 1, 3] = dt.Rows[i]["PoNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GrdSsupPoAmnd[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    //GrdSsupPoAmnd[i+1,4] = dt.Rows[i]["PartyName"].ToString();
                    //GrdSsupPoAmnd[i,6] = dt.Rows[i]["LocationCode"].ToString();
                    //GrdSsupPoAmnd[i,7] = dt.Rows[i]["LocationName"].ToString();
                }*/
            
           
        }

        private void FillGrid1()
        {
            //GrdSsupPoAmnd.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POSupplierAmdSelect("FillGrid1", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                GrdSsupPoAmnd.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
            }
            else
            {
                GrdSsupPoAmnd.DataSource = dt;
                GrdSsupPoAmnd.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSsupPoAmnd.Rows.Add();
                    GrdSsupPoAmnd[i + 1, 1] = dt.Rows[i]["PoAmdNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSsupPoAmnd[i + 1, 3] = dt.Rows[i]["PoNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GrdSsupPoAmnd[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    //GrdSsupPoAmnd[i + 1, 4] = dt.Rows[i]["PartyName"].ToString();
                    //GrdSsupPoAmnd[i,6] = dt.Rows[i]["LocationCode"].ToString();
                    //GrdSsupPoAmnd[i,7] = dt.Rows[i]["LocationName"].ToString();
                }*/
                 
            
        }

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("POSuppAmd");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {
            if (TxtSPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
                TxtSPoNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("POSuppAmd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("POSuppAmd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtSPoNo.Clear();
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPoNo.Text.Length == 0)
            {
                TxtSPoNo.Text = "Press F1 For Choose";
                TxtSPoNo.ForeColor = Color.Gray;
            }
        }

        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
            {
                //GrdflxSupEnq.Rows.Count = 1;
                //GrdSchedule.Rows.Clear();
                //SW.SWCntrlsClear(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }

                //StrAction = "Save";
                //StrAction = "Cancel";
                //   SW.SWFormButtonStatus(this, "Cancel");
                // CodeGen();
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Choose";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
                txtSSupplierName.ForeColor = Color.Gray;
                txtSSupplierName.Text = "Press F1 For Choose";
                this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
                txtSSPoNo.ForeColor = Color.Gray;
                txtSSPoNo.Text = "Press F1 For Choose";
                this.txtSSPoNo.Leave += new System.EventHandler(this.txtSSPoNo_Leave);
                this.txtSSPoNo.Enter += new System.EventHandler(this.txtSSPoNo_Enter);
                if (GrdSsupPoAmnd.Rows.Count > 1)
                {
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                }
                else
                {
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;

                }
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //TxtPageNo.Text = "1";
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid();
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    // GrdflxSupEnq.Rows.Count = 1;
                    // GrdSchedule.Rows.Clear();
                    //  SW.SWCntrlsClear(this);
                    //   CmbFreight.SelectedIndex = -1;
                    //  CmbModeOfDis.SelectedIndex = -1;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    PnlSchedule.Visible = false;
                    CodeGen();
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtPoDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtOurRefDt_Validated(object sender, EventArgs e)
        {

        }

        private void TxtValidupto_Validated(object sender, EventArgs e)
        {
            if (TxtValidupto.Text != "")
            {
                if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                {
                    TxtValidupto.Text = "";
                    TxtValidupto.Focus();
                }
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblHelp.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblHelp.Visible = false;

            }
        }

        private void FrmSuppPOAmd_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (SW.ValidateLeafYear(TxtTo) == false)
            {
                SW.CheckDate(TxtFrom, TxtTo);
            }
            else
            {
                MessageBox.Show("Invalid Date");
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            {
                TxtFrom.Text = "";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            if (DTP6.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
        }

        private void btnSchOk_Click(object sender, EventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
            int selectedRow = GrdflxSupEnq.Row;
            if (Math.Round(Convert.ToDouble(TxtOrderQty.Text)) == Math.Round(Convert.ToDouble(TxtTotSchQty.Text)))
            {

                InnerDataDelPoSch(DtDataPOSch);
                InnerDataDel(DtData1);

                string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    //if (GrdSchedule.Rows[i].Cells[1].Value == null) 
                    //{
                    DRow1 = DtData1.NewRow();
                    DRow1["PoAmdNo"] = Convert.ToString(com);
                    if (Convert.ToString(GrdflxSupEnq[selectedRow, "IndentNo"]) != "")
                    {
                        DRow1["PurchaseIndentNo"] = Convert.ToString(GrdflxSupEnq[selectedRow, "IndentNo"]);
                    }
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSupEnq[selectedRow, "ItemCode"]);
                    DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                    DRow1["ScheduleQty"] = Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                    DRow1["RowNo"] = GrdflxSupEnq.Rows.Count.ToString();
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocatesch = DtData1;
                    //}
                }
                GrdflxSupEnq.Focus();
                PnlSchedule.SendToBack();
                PnlSchedule.Visible = false;
            }
            else
            {
                MessageBox.Show("Schedule Quantity is MissMatch", SW.strCompanyName);
            }
        }

        private void InnerDataDelPoSch(DataTable DT1)
        {
            int selectedRow = GrdflxSupEnq.Row;
            string PoNo = "";
            PoNo = Convert.ToString(TxtLocationCode.Text + txtPoNo.Text + "/" + TxtPOAccYr.Text);

            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(GrdflxSupEnq[selectedRow, "ItemCode"]);
                    string PurIndNo = Convert.ToString(GrdflxSupEnq[selectedRow, "IndentNo"]);

                    if ((DtDataPOSch.Rows[j - 1]["PoNo"].ToString() == PoNo && DtDataPOSch.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtDataPOSch.Rows.Remove(DtDataPOSch.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void InnerDataDel(DataTable DT2)
        {
            int selectedRow = GrdflxSupEnq.Row;
            string PoAmdNo = "";
            PoAmdNo = Convert.ToString(TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
            int j = 0;
            j = DT2.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(GrdflxSupEnq[selectedRow, "ItemCode"]);
                    string PurIndNo = Convert.ToString(GrdflxSupEnq[selectedRow, "IndentNo"]);
                    if ((DtData1.Rows[j - 1]["PoAmdNo"].ToString() == PoAmdNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void GrdSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void GrdSchedule_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void ScheduleCalc()
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void GrdSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdSchedule);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdSchedule.Rows.Insert(GrdSchedule.CurrentRow.Index, DataGrid);
            }
        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {
            GrdSchedule.Rows.Clear();
            PnlSchedule.SendToBack();
            PnlSchedule.Visible = false;
        }

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ExciseTax");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Choose the TaxType");
            }
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Choose the TaxType");
                }
            }
        }

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar.ToString() != "\r")
            {
                if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Choose the TaxType");
                }
            }
        }

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar.ToString() != "\r")
            {
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PurOrd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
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

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PurOrd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void CmbFreight_TextChanged(object sender, EventArgs e)
        {
            if (CmbFreight.Text == "To Pay")
            {
                TxtFreight.Visible = true;
                //TxtFreight.Tag = "N Freight";
            }
            else
            {
                TxtFreight.Visible = false;
                //TxtFreight.Tag = "O Freight";
            }
        }

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelpName.Visible = true;
            }
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void CmbFreight_SelectedValueChanged(object sender, EventArgs e)
        {
            if (CmbFreight.Text == "To Pay")
            {
                TxtFreight.Visible = true;
                //TxtFreight.Tag = "N Freight";
            }
            else
            {
                TxtFreight.Visible = false;
                //TxtFreight.Tag = "O Freight";
            }
        }

        private void TxtPOAmdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPOAmdDt_Leave(object sender, EventArgs e)
        {
            if (TxtPOAmdDt.Text.Length < 10)
            {
                SW.IsDate(TxtPOAmdDt.Text);
                TxtPOAmdDt.Clear();
            }
        }

        private void DTPAmdDt_ValueChanged(object sender, EventArgs e)
        {
            TxtPOAmdDt.Text = Convert.ToDateTime(DTPAmdDt.Text).ToString("dd/MM/yyyy");
        }

        private void txtPoNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PurOrd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
        }

        private void txtPoNo_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label21.Visible = true;
            }
        }

        private void txtPoNo_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label21.Visible = false;
            }
        }

        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Choose")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Gray;
            }
        }

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text.Length == 0)
            {
                txtSLocationCode.Text = "Press F1 For Choose";
                txtSLocationCode.ForeColor = Color.Gray;
            }
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            txtSLocationCode.Clear();
            txtSLocationName.Clear();
        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
            }
        }

        private void txtSSPoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("POSupp");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void txtSSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("POSupp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtSSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("POSupp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtSSPoNo_Enter(object sender, EventArgs e)
        {
            if (txtSSPoNo.Text == "Press F1 For Choose")
            {
                txtSSPoNo.Text = "";
                txtSSPoNo.ForeColor = Color.Gray;
            }
        }

        private void txtSSPoNo_Leave(object sender, EventArgs e)
        {
            if (txtSSPoNo.Text.Length == 0)
            {
                txtSSPoNo.Text = "Press F1 For Choose";
                txtSSPoNo.ForeColor = Color.Gray;
            }
        }

        private void txtSSupplierName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SSupplier");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void txtSSupplierName_Enter(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text == "Press F1 For Choose")
            {
                txtSSupplierName.Text = "";
                txtSSupplierName.ForeColor = Color.Gray;
            }
        }

        private void txtSSupplierName_Leave(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text.Length == 0)
            {
                txtSSupplierName.Text = "Press F1 For Choose";
                txtSSupplierName.ForeColor = Color.Gray;
            }
        }

        private void txtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void Emp()
        {
            if (txtSLocationCode.Text == "Press F1 For Choose")
            {
                txtSLocationCode.Text = "";
            }
            if (txtSSupplierName.Text == "Press F1 For Choose")
            {
                txtSSupplierName.Text = "";
            }
            if (TxtSPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
            }
            if (txtSSPoNo.Text == "Press F1 For Choose")
            {
                txtSSPoNo.Text = "";
            }
        }

        private void Emp1()
        {
            if (txtSLocationCode.Text == "")
            {
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Choose";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            }
            if (txtSSupplierName.Text == "")
            {
                txtSSupplierName.ForeColor = Color.Gray;
                txtSSupplierName.Text = "Press F1 For Choose";
                this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);

            }
            if (TxtSPoNo.Text == "")
            {
                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            }
            if (txtSSPoNo.Text == "")
            {
                txtSSPoNo.ForeColor = Color.Gray;
                txtSSPoNo.Text = "Press F1 For Choose";
                this.txtSSPoNo.Leave += new System.EventHandler(this.txtSSPoNo_Leave);
                this.txtSSPoNo.Enter += new System.EventHandler(this.txtSSPoNo_Enter);
            }
        }

        private void SFill()
        {
            //GrdSsupPoAmnd.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POSupplierAmdSelect("TextChanged", TxtSPoNo.Text, txtSSPoNo.Text, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "", "", comboBox1.Text);
            if (dt.Rows.Count > 0)
            {
                GrdSsupPoAmnd.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSsupPoAmnd.Rows.Add();
                    GrdSsupPoAmnd[i + 1, 1] = dt.Rows[i]["PoAmdNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoAmdDate"]).ToString("dd/MM/yyyy");
                    GrdSsupPoAmnd[i + 1, 3] = dt.Rows[i]["PoNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GrdSsupPoAmnd[i + 1, 5] = dt.Rows[i]["Status"].ToString();

                }*/
               
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        private void GrdflxSupEnq_Enter(object sender, EventArgs e)
        {

        }

        private void GrdflxSupEnq_Leave(object sender, EventArgs e)
        {

        }

        private void GrdflxSupEnq_Validated(object sender, EventArgs e)
        {
            if (GrdflxSupEnq.ColSel == 11)
            {
                SubTotal();

            }
            SubTotal();

            //GSTCalculation();
        }

        private void GrdflxSupEnq_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdflxSupEnq, 0, 13);
            //}

            //  int selectedRow = GrdflxSupEnq.Row;
            //if ((GrdflxSupEnq.ColSel == 12) && e.KeyCode == Keys.Enter)
            //{
            //    if (GrdflxSupEnq[selectedRow, 3].ToString() != "" & GrdflxSupEnq[selectedRow, 4].ToString() != "" & Convert.ToDouble(GrdflxSupEnq[selectedRow, 10]) > 0)
            //    {
            //        PnlSchedule.Visible = true;
            //        PnlSchedule.BringToFront();
            //        GrdSchedule.Focus();
            //        TxtItemcode.Text = (GrdflxSupEnq[selectedRow, 3]).ToString();
            //        TxtItemName.Text = (GrdflxSupEnq[selectedRow, 4]).ToString();
            //        TxtOrderQty.Text = (GrdflxSupEnq[selectedRow, 10]).ToString();
            //        GrdSchedule.Focus();
            //        GrdSchedule.CurrentRow.Cells[0].Selected = true;
            //        GrdSchedule.Rows.Clear();

            //        if (DtData1.Rows.Count >= 1)
            //        {
            //            int intCount = DtData1.Rows.Count;
            //            int intRow;
            //            intRow = 0;
            //            if (intCount > 0)
            //            {
            //                string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtPOAccYr.Text;
            //                for (int i = 0; i <= intCount - 1; i++)
            //                {
            //                    if ((DtData1.Rows[i]["PurIndNo"].ToString() == GrdflxSupEnq[selectedRow, 1].ToString()) && (DtData1.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtData1.Rows[i]["PoAmdNo"].ToString() == com))
            //                    {
            //                        GrdSchedule.Rows.Add();
            //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                        intRow++;
            //                    }
            //                }
            //                ScheduleCalc();
            //            }
            //        }
            //        if (DtDataPOSch.Rows.Count >= 1)
            //        {
            //            int intCount = DtDataPOSch.Rows.Count;
            //            int intRow;
            //            intRow = 0;
            //            if (intCount > 0)
            //            {
            //                string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtPOAccYr.Text;
            //                for (int i = 0; i <= intCount - 1; i++)
            //                {
            //                    if ((DtDataPOSch.Rows[i]["PurIndNo"].ToString() == GrdflxSupEnq[selectedRow, 1].ToString()) && (DtDataPOSch.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtDataPOSch.Rows[i]["PoNo"].ToString() == com))
            //                    {
            //                        GrdSchedule.Rows.Add();
            //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtDataPOSch.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtDataPOSch.Rows[i]["ScheduleQty"].ToString();
            //                        intRow++;
            //                    }
            //                }
            //                ScheduleCalc();
            //            }
            //        }
            //    }
            //}
            // SW.SWRowHeaderNocomp(GrdflxSupEnq);
            GrdflxSupEnq.Focus();
            int selectedRow = GrdflxSupEnq.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                //SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdflxSupEnq.ColSel == 3)
                {

                    {
                        if (selectedRow > 1)
                        {
                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                            FrmV.ShowDialog(this);
                        }
                    }
                }

                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            //if (Convert.ToString(GrdflxSupEnq[GrdflxSupEnq.Row, GrdflxSupEnq.ColSel]) != "")
            //{
            //    if (e.KeyCode == Keys.F2)
            //    {
            //        if (selectedRow > 1)
            //        {
            //            SW.C1RowDelete(GrdflxSupEnq);
            //            SW.SWRowHeaderNoComp(GrdflxSupEnq);
            //        }
            //    }
            //}
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    InnerDataDel(DtData1);
                    SW.C1RowDelete(GrdflxSupEnq);
                }
            }
            else
            {
                //if (selectedRow > 1)
                //{
                //    SW.C1RowDelete(GrdflxSupEnq);
                //}
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxSupEnq);
                SW.SWRowHeaderNoComp(GrdflxSupEnq);
            }
            else if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdflxSupEnq, GrdflxSupEnq.Cols.Count, 13);
                SW.SWRowHeaderNoComp(GrdflxSupEnq);
            }
        }

        private void GrdflxSupEnq_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRow = GrdflxSupEnq.Row;
            if (GrdflxSupEnq.ColSel == 10 && e.KeyChar != (int)Keys.Escape && e.KeyChar == (int)Keys.Enter)
            {
                if ((!string.IsNullOrEmpty(Convert.ToString(GrdflxSupEnq[selectedRow, 3])) || !string.IsNullOrEmpty(Convert.ToString(GrdflxSupEnq[selectedRow, 3]))) && Convert.ToDouble(GrdflxSupEnq[selectedRow, 11]) > 0)
                {
                    PnlSchedule.BringToFront();
                    TxtItemcode.Text = (GrdflxSupEnq[selectedRow, 3]).ToString();
                    TxtItemName.Text = (GrdflxSupEnq[selectedRow, 4]).ToString();
                    TxtOrderQty.Text = (GrdflxSupEnq[selectedRow, 11]).ToString();
                }
            }
        }

        private void GrdflxSupEnq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdflxSupEnq.ColSel == 3)
            //{
            //    //if (ChkOpenPo.Checked == false)
            //    {
            //        Callsearch("VendorItemMap");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmd");
            //         FrmV.ShowDialog(this);
            //    }
            //}
            int selectedRow = GrdflxSupEnq.Row;
            if (GrdflxSupEnq.ColSel == 3)
            {
                if (selectedRow > 1)
                {
                    //if (GrdflxSupEnq.Rows.Count < 1)
                    //{

                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                        FrmV.ShowDialog(this);
                    }
                    //  }
                }
            }
        }

        private void txtPoNo_TextChanged(object sender, EventArgs e)
        {
            if (txtPoNo.Text != "")
            {
                if (txtPoNo.Text.Substring(2, 2) == "IM")
                {
                    GrpCurrency.Visible = true;
                }
            }
        }

        private void GrdflxSupEnq_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();

            int selectedRow = GrdflxSupEnq.Row;
            if (GrdflxSupEnq.ColSel == 22)
            {
                if (Convert.ToDouble(GrdflxSupEnq[selectedRow, 22]) > 100)
                {

                    MessageBox.Show("Discount Percentage should not be greater then 100:", SW.strCompanyName);
                    GrdflxSupEnq[selectedRow, 22] = "0.00";
                }
            }
            //if ((GrdflxSupEnq.ColSel == 10))
            //{
            //    if (GrdflxSupEnq[selectedRow, 3].ToString() != "" & GrdflxSupEnq[selectedRow, 4].ToString() != "" & Convert.ToDouble(GrdflxSupEnq[selectedRow, 10]) > 0)
            //    {
            //        PnlSchedule.Visible = true;
            //        PnlSchedule.BringToFront();
            //        GrdSchedule.Focus();
            //        TxtItemcode.Text = (GrdflxSupEnq[selectedRow, 3]).ToString();
            //        TxtItemName.Text = (GrdflxSupEnq[selectedRow, 4]).ToString();
            //        TxtOrderQty.Text = (GrdflxSupEnq[selectedRow, 10]).ToString();
            //        GrdSchedule.Focus();
            //        GrdSchedule.CurrentRow.Cells[0].Selected = true;
            //        GrdSchedule.Rows.Clear();

            //        if (DtData1.Rows.Count >= 1)
            //        {
            //            int intCount = DtData1.Rows.Count;
            //            int intRow;
            //            intRow = 0;
            //            if (intCount > 0)
            //            {
            //                string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtPOAccYr.Text;
            //                for (int i = 0; i <= intCount - 1; i++)
            //                {
            //                    if ((DtData1.Rows[i]["PurchaseIndentNo"].ToString() == GrdflxSupEnq[selectedRow, 1].ToString()) && (DtData1.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtData1.Rows[i]["PoAmdNo"].ToString() == com))
            //                    {
            //                        GrdSchedule.Rows.Add();
            //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                        intRow++;
            //                    }
            //                }
            //                ScheduleCalc();
            //            }
            //        }
            //        if (DtDataPOSch.Rows.Count >= 1)
            //        {
            //            int intCount = DtDataPOSch.Rows.Count;
            //            int intRow;
            //            intRow = 0;
            //            if (intCount > 0)
            //            {
            //                string com = txtPoNo.Text;
            //                //TxtLocationCode.Text + txtPoNo.Text + "/" + TxtPOAccYr.Text;
            //                for (int i = 0; i <= intCount - 1; i++)
            //                {
            //                    if ((DtDataPOSch.Rows[i]["PurIndNo"].ToString() == GrdflxSupEnq[selectedRow, 1].ToString()) && (DtDataPOSch.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtDataPOSch.Rows[i]["PoNo"].ToString() == com))
            //                    {
            //                        GrdSchedule.Rows.Add();
            //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtDataPOSch.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtDataPOSch.Rows[i]["ScheduleQty"].ToString();
            //                        intRow++;
            //                    }
            //                }
            //                ScheduleCalc();
            //            }
            //        }
            //    }
            //}
            SW.SWRowHeaderNocomp(GrdflxSupEnq);

        }

        private void GrdSsupPoAmnd_Click(object sender, EventArgs e)
        {

        }

        private void FillData(DataTable dt)
        {
            GrdSsupPoAmnd.Rows.Count = 1;
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSsupPoAmnd.Rows.Add();
                    GrdSsupPoAmnd[i + 1, 1] = dt.Rows[i]["PoAmdNo"].ToString();
                    GrdSsupPoAmnd[i + 1, 2] = Convert.ToDateTime(SW.SWGet_Name("PoAmdDate", "Tbl_POSupplierAmdHd", "PoAmdNo", dt.Rows[i]["PoAmdNo"].ToString())).ToString("dd/MM/yyyy");
                    GrdSsupPoAmnd[i + 1, 3] = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoAmdNo", dt.Rows[i]["PoAmdNo"].ToString());
                    GrdSsupPoAmnd[i + 1, 4] = SW.SWGet_Name("SupCode", "Tbl_POSupplierAmdHd", "PoAmdNo", dt.Rows[i]["PoAmdNo"].ToString());
                    GrdSsupPoAmnd[i + 1, 5] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", GrdSsupPoAmnd[i + 1, 4].ToString());
                }
                SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.POSupplierAmdSelect("FillGrid1", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }


        private void GrdflxSupEnq_Click(object sender, EventArgs e)
        {

            Stringcheck();
            if (GrdflxSupEnq.ColSel == 11)
            {
                int selectedRow = GrdflxSupEnq.Row;
                Double AmdQty, OrdQty;
                string ItemCode = "";
                for (int i = 1; i < GrdflxSupEnq.Rows.Count - 1; i++)
                {
                    ItemCode = Convert.ToString(GrdflxSupEnq[i, 3]);
                    AmdQty = Convert.ToDouble(GrdflxSupEnq[i, 10]);
                    OrdQty = Convert.ToDouble(GrdflxSupEnq[i, 9]);
                    double grnqty = Convert.ToDouble(SW.SWGet_SumQtyTwo("ReceivedQty", "Tbl_GrnSchedule", "PoNo", TxtLocationCode.Text + "" + txtPoNo.Text + "/" + TxtPOAccYr.Text, "ItemCode", ItemCode));

                    if (AmdQty > 0)
                    {
                        if (AmdQty < grnqty)
                        {
                            MessageBox.Show("Already Recevied Qty :" + grnqty);
                            GrdflxSupEnq[i, 10] = 0;
                            return;
                        }
                    }
                }

                //if ((!string.IsNullOrEmpty(Convert.ToString(GrdflxSupEnq[selectedRow, 1])) || !string.IsNullOrEmpty(Convert.ToString(GrdflxSupEnq[selectedRow, 3]))) && (GrdflxSupEnq.ColSel == 11))
                //{
                //    if (Convert.ToDouble(GrdflxSupEnq[selectedRow, 10]) == 0.00)
                //    {
                //        PnlSchedule.Visible = true;
                //        PnlSchedule.BringToFront();
                //        TxtItemcode.Text = (GrdflxSupEnq[selectedRow, 3]).ToString();
                //        TxtItemName.Text = (GrdflxSupEnq[selectedRow, 4]).ToString();
                //        TxtOrderQty.Text = (GrdflxSupEnq[selectedRow, 9]).ToString();
                //        GrdSchedule.Focus();

                //        if (DtData1.Rows.Count >= 1)
                //        {
                //            int intCount = DtData1.Rows.Count;
                //            GrdSchedule.Rows.Clear();
                //            int intRow;
                //            intRow = 0;
                //            if (intCount > 0)
                //            {
                //                string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
                //                string ItemCodes = Convert.ToString(GrdflxSupEnq[selectedRow, 3]);
                //                for (int i = 0; i <= intCount - 1; i++)
                //                {
                //                    if ((DtData1.Rows[i]["ItemCode"].ToString() == ItemCodes) && (DtData1.Rows[i]["PoAmdNo"].ToString() == com))
                //                    {
                //                        GrdSchedule.Rows.Add();
                //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                        intRow++;
                //                    }
                //                }
                //                ScheduleCalc();
                //            }
                //        }
                //        if (DtDataPOSch.Rows.Count >= 1)
                //        {
                //            int intCount = DtDataPOSch.Rows.Count;
                //            int intRow;
                //            intRow = 0;
                //            if (intCount > 0)
                //            {
                //                string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtPOAccYr.Text;
                //                for (int i = 0; i <= intCount - 1; i++)
                //                {
                //                    if ((DtDataPOSch.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtDataPOSch.Rows[i]["PoNo"].ToString() == com))
                //                    {
                //                        GrdSchedule.Rows.Add();
                //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtDataPOSch.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtDataPOSch.Rows[i]["ScheduleQty"].ToString();
                //                        intRow++;
                //                    }
                //                }
                //                ScheduleCalc();
                //            }
                //        }
                //    }
                //    else
                //    {
                //        PnlSchedule.Visible = true;
                //        PnlSchedule.BringToFront();
                //        TxtItemcode.Text = (GrdflxSupEnq[selectedRow, 3]).ToString();
                //        TxtItemName.Text = (GrdflxSupEnq[selectedRow, 4]).ToString();
                //        TxtOrderQty.Text = (GrdflxSupEnq[selectedRow, 10]).ToString();
                //        GrdSchedule.Focus();

                //        if (DtData1.Rows.Count >= 1)
                //        {
                //            int intCount = DtData1.Rows.Count;
                //            GrdSchedule.Rows.Clear();
                //            int intRow;
                //            intRow = 0;
                //            if (intCount > 0)
                //            {
                //                string com;
                //                if (StrAction == "Update")
                //                {
                //                    com = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtPOAccYr.Text;
                //                }
                //                else
                //                {
                //                     com = TxtLocationCode.Text;
                //                }
                //                string ItemCodes = Convert.ToString(GrdflxSupEnq[selectedRow, 3]);
                //                for (int i = 0; i <= intCount-1; i++)
                //                {
                //                    if ((DtData1.Rows[i]["ItemCode"].ToString() == ItemCodes) && (DtData1.Rows[i]["PoAmdNo"].ToString() == com))
                //                    {
                //                        GrdSchedule.Rows.Add();
                //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                        intRow++;
                //                    }
                //                }
                //                ScheduleCalc();
                //            }
                //        }
                //        if (DtDataPOSch.Rows.Count >= 1)
                //        {
                //            int intCount = DtDataPOSch.Rows.Count;
                //            GrdSchedule.Rows.Clear();
                //            int intRow;
                //            intRow = 0;
                //            if (intCount > 0)
                //            {
                //                string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtPOAccYr.Text;
                //                for (int i = 0; i <= intCount - 1; i++)
                //                {
                //                    if ((DtDataPOSch.Rows[i]["ItemCode"].ToString() == GrdflxSupEnq[selectedRow, 3].ToString()) && (DtDataPOSch.Rows[i]["PoNo"].ToString() == com))
                //                    {
                //                        GrdSchedule.Rows.Add();
                //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtDataPOSch.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtDataPOSch.Rows[i]["ScheduleQty"].ToString();
                //                        intRow++;
                //                    }
                //                }
                //                ScheduleCalc();
                //            }
                //        }
                //    }   
                //}
                ChkOrdQty();
            }

            SubTotal();

            if (GrdflxSupEnq.ColSel == 42)
            {
               
                int selectedRow = GrdflxSupEnq.Row;

                

                PanelContent.Visible = true;
                PanelContent.BringToFront();
                GridContent.Visible = true;
                GridContent.BringToFront();

           

                DisplayContent(txtPoNo.Text);

                TxtContItemCode.Text = Convert.ToString(GrdflxSupEnq[selectedRow, 3]);

                if (DtData9.Rows.Count >= 1)
                {
                    FillInnerGridScrap(DtData9, "DtData9");
                }
            }

        }

        private void GrdSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            Stringcheck();
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void BtnPrevious_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged_1(object sender, EventArgs e)
        {
            if (GrdSsupPoAmnd.Rows.Count > 1)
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

        private void TxtPageNo_Validated_1(object sender, EventArgs e)
        {
            if (GrdSsupPoAmnd.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void button5_Click(object sender, EventArgs e)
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

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            {
                TxtPageNo.Text = "1";
            }
            FillGrid();
            TxtPageNo_Validated_1("", e);
            txtSLocationCode.Focus();

        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void GrdflxSupEnq_EnterCell(object sender, EventArgs e)
        {
            int selectedRow = GrdflxSupEnq.Row;
            if (selectedRow != -2)
            {
                if (ShowRecord != "Cancel")
                {
                    if (GrdflxSupEnq[selectedRow, 11] == null)
                    {
                        GrdflxSupEnq[selectedRow, 11] = 0;
                    }
                    if (GrdflxSupEnq[selectedRow, 14] == null)
                    {
                        GrdflxSupEnq[selectedRow, 14] = 0;
                    }
                    if (GrdflxSupEnq.ColSel == 14)
                    {
                        if (StrAction == "Save")
                        {
                            GrdflxSupEnq[selectedRow, 16] = Convert.ToString(GrdflxSupEnq[selectedRow, 14]);
                            SubTotal();

                            GrdflxSupEnq[selectedRow, 17] = Convert.ToString(GrdflxSupEnq[selectedRow, 15]);
                        }
                        ChkOrdQty();
                        SubTotal();

                    }
                    else if (GrdflxSupEnq.ColSel == 12)
                    {
                        ChkOrdQty();
                    }
                    if (GrdflxSupEnq.ColSel == 17)
                    {
                        ChkOrdQty();
                        SubTotal();

                    }
                    if (GrdflxSupEnq.ColSel == 3)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            //lblhelp1.Visible = true;
                        }
                    }
                    if (GrdflxSupEnq.ColSel == 3 && Convert.ToString(GrdflxSupEnq[selectedRow, 3]) == "")
                    {
                        //lblhelp1.Visible = true;
                    }
                    //lblRowIns.Visible = true;
                    if (GrdflxSupEnq.Rows.Count > 1)
                    {
                        //lblrowDelete.Visible = true;
                    }
                    else
                    {
                        //lblrowDelete.Visible = false;
                    }
                    if (GrdflxSupEnq.ColSel == 15)
                    {
                        SubTotal();

                    }
                    if (GrdflxSupEnq.ColSel == 26)
                    {
                        SubTotal();
                    }

                }
            }
        }

        private void GrdflxSupEnq_LeaveCell(object sender, EventArgs e)
        {
            //int selectedRow = GrdflxSupEnq.Row;
            //if (selectedRow != -2)
            //{
            //    if (ShowRecord != "Cancel")
            //    {
            //        if (GrdflxSupEnq[selectedRow, 10] == null)
            //        {
            //            GrdflxSupEnq[selectedRow, 10] = 0;
            //        }
            //        if (GrdflxSupEnq[selectedRow, 13] == null)
            //        {
            //            GrdflxSupEnq[selectedRow, 13] = 0;
            //        }
            //        if (GrdflxSupEnq.ColSel == 14)
            //        {
            //            if (StrAction == "Save")
            //            {
            //                GrdflxSupEnq[selectedRow, 15] = Convert.ToString(GrdflxSupEnq[selectedRow, 13]);
            //                SubTotal();
            //                GrdflxSupEnq[selectedRow, 16] = Convert.ToString(GrdflxSupEnq[selectedRow, 14]);
            //            }
            //            ChkOrdQty();
            //            SubTotal();
            //        }
            //        if (GrdflxSupEnq.ColSel == 13)
            //        {
            //            ChkOrdQty();
            //            SubTotal();
            //        }
            //        if (GrdflxSupEnq.ColSel == 11)
            //        {
            //            ChkOrdQty();
            //        }
            //        //lblhelp1.Visible = false;
            //        //lblhelp2.Visible = false;
            //        //lblRowIns.Visible = false;
            //        //lblrowDelete.Visible = false;
            //        SubTotal();
            //    }
            //}
            if (GrdflxSupEnq.ColSel == 26)
            {
                SubTotal();
            }
        }

        private void TxtDelivery_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
        }

        private void TxtPackFwdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.AllowNumeric(TxtPackFwdAmt, e);

        }

        private void GrdSsupPoAmnd_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdSsupPoAmnd.MouseRow > 0)
            {
                int selectedRow = GrdSsupPoAmnd.Row;
                if (selectedRow >= 1)
                {
                    if (Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]) != "")
                    {
                        if (GrdSsupPoAmnd.ColSel == 7)
                        {
                            SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtLocationCode.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 6]);
                            TxtLocationName.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 7]);
                            string sp = (Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtPOAmdNo.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                            TxtAccYr.Text = sps[1];
                            string sp1 = (Convert.ToString(GrdSsupPoAmnd[selectedRow, 3]));
                            string[] sps1;
                            sps1 = sp1.Split("/".ToCharArray());
                            txtPoNo.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 3]).Substring(sps[0].Length - 5, 9);
                            TxtPOAccYr.Text = sps1[1];
                            txtSuppCode.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 4]);
                            TxtSuppName.Text = Convert.ToString(GrdSsupPoAmnd[selectedRow, 5]);
                            DisplayHeaderTable(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            DisplayDtTable(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            DisplaypoTermsCondition(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            DisplayScheduleTable(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            DisplayContentTable(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            DisplayExcel(Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]));
                            ChkPreClose.Visible = true;
                            TbCtrlSuppPo.SelectedTab = Add;
                            TxtLocationCode.Focus();
                            //ChkWithSchedule.Enabled = true;
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdSsupPoAmnd.ColSel == 8)
                        {
                            //if (SW.ChkReverseData("This Purchase Order No", "SupGrnHd", "PurchaseOrderNo", Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]), "", "", "Supplier GRN"))
                            //{
                            //    if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSuppAmdHd", "PoNo", Convert.ToString(GridSPOSuppAmd.CurrentRow.Cells[0].Value), "", "", "Purchase Order Amendment"))
                            //    {

                            if ((SW.ChkReverseData("This Purchase Order Amendment No", "Tbl_POSupplierAmdHd", "PoAmdNo", Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]), "Status", "Approved", "Purchase Order Approval")) == false)
                            {
                                return;
                            }

                            SW.SetFunctionalrights("Purchase", "PO Amendment GST");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                FrmSuppPOAmd_Activated("", e);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.POSupplierAmdSelect("Delete", Convert.ToString(GrdSsupPoAmnd[selectedRow, 1]), "", "", "", "", "", "", MdlAuto.StrUserName, "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSPoNo.Clear();
                                    ShowRecord = "Cancel";
                                    GrdflxSupEnq.Rows.Count = 1;
                                    ShowRecord = "";
                                    GrdSchedule.Rows.Clear();
                                    DtData1.Rows.Clear();
                                    DtDataPOSch.Rows.Clear();
                                    SW.SWCntrlsClear(this);
                                    CmbSTType.SelectedIndex = 0;
                                    CmbFreight.SelectedIndex = 0;
                                    CmbModeOfDis.SelectedIndex = 0;
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    TxtLocationCode.Focus();
                                    PnlSchedule.Visible = false;
                                    //ChkWithSchedule.Enabled = true;
                                    if (GrdSsupPoAmnd.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;

                                    }
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    TxtPageNo.Text = "1";
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                GrdSsupPoAmnd.Col = 1;
                                //}
                                //}
                                //}
                            }
                        }
                    }
                }
            }

        }
        //private bool ChkInnerQty()
        //{

        //    bool ChkQty = true;

        //    DataTable DTMain = new DataTable();
        //    DataRow DRow1;

        //    try
        //    {
        //        DTMain.Columns.Add(new DataColumn("PoNo1", typeof(string)));
        //        DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
        //        DTMain.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));

        //        for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
        //        {
        //            DRow1 = DTMain.NewRow();
        //            DRow1["PoNo1"] = Convert.ToString(TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
        //            DRow1["ItemCode"] = Convert.ToString(GrdflxSupEnq[i + 1, 3]);
        //            DRow1["ScheduleQty"] = Convert.ToDouble(GrdflxSupEnq[i + 1, 10]);
        //            DTMain.Rows.Add(DRow1);
        //        }

        //        if (DtData1.Rows.Count > 0)
        //        {
        //            for (int i = 0; i < DTMain.Rows.Count; i++)
        //            {
        //                if (DTMain.Rows[i]["PoNo1"].ToString() != "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
        //                {
        //                    var Results = from row in DtData1.AsEnumerable()
        //                                  where ((row.Field<string>("PoAmdNo") == DTMain.Rows[i]["PoNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
        //                                  select row;
        //                    DataTable Found = new DataTable();
        //                    if (Results.Any())
        //                    {
        //                        Found = Results.CopyToDataTable();
        //                    }

        //                    if (Found.Rows.Count > 0)
        //                    {
        //                        var newSort = from row in DtData1.AsEnumerable()
        //                                      where ((row.Field<string>("PoAmdNo") == DTMain.Rows[i]["PoNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
        //                                      group row by new { PoAmdNo = row.Field<string>("PoAmdNo"), ItemCode = row.Field<string>("ItemCode") } into grp
        //                                      select new
        //                                      {
        //                                          PoNo1 = grp.Key.PoAmdNo,
        //                                          ItemCode = grp.Key.ItemCode,
        //                                          ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
        //                                      };


        //                        DataTable dt = new DataTable();
        //                        dt.Columns.Add("PoNo1", typeof(string));
        //                        dt.Columns.Add("ItemCode", typeof(string));
        //                        dt.Columns.Add("ScheduleQty", typeof(double));

        //                        foreach (var item in newSort)
        //                        {
        //                            dt.Rows.Add(item.PoNo1, item.ItemCode, item.ScheduleQty);
        //                        }

        //                        if (DTMain.Rows[i]["ScheduleQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
        //                        {
        //                            int k = i + 1;
        //                            MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                            ChkQty = false;
        //                            return false;
        //                        }

        //                    }
        //                    else
        //                    {
        //                        int k = i + 1;
        //                        MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                        ChkQty = false;
        //                        return false;
        //                    }
        //                }

        //            }
        //        }
        //        DTMain.Rows.Clear();
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("" + ex + "");
        //    }
        //    return ChkQty;
        //}

        private void PnlSchedule_Paint(object sender, PaintEventArgs e)
        {

        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (GrdSsupPoAmnd.Rows.Count > 1)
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

        private void GrdflxSupEnq_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GrdflxSupEnq.Cols[10].Editor = this.textBox1;
            GrdflxSupEnq.Cols[14].Editor = this.textBox2;
            GrdflxSupEnq.Cols[24].Editor = this.textBox3;
            GrdflxSupEnq.Cols[21].Editor = this.Txtdis;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }


        private void Stringcheck()
        {
            for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdflxSupEnq[i + 1, 11]) == "")
                {
                    GrdflxSupEnq[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(GrdflxSupEnq[i + 1, 15]) == "")
                {
                    GrdflxSupEnq[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(GrdflxSupEnq[i + 1, 22]) == "")
                {
                    GrdflxSupEnq[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GrdflxSupEnq[i + 1, 23]) == "")
                {
                    GrdflxSupEnq[i + 1, 23] = "0.00";
                }
            }
        }

        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Currency");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void txtCurrencyCode_Enter(object sender, EventArgs e)
        {
            LblHlpCurrency.Visible = true;
        }

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            LblHlpCurrency.Visible = false;
        }

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void GrdSchedule_Validated(object sender, EventArgs e)
        {

        }
        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("PurchaseIndentNote", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 1; i < GrdflxSupEnq.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["PurchaseIndentNote"] = Convert.ToString(GrdflxSupEnq[i, "IndentNo"]);
                    DRow1["ItemCode"] = Convert.ToString(GrdflxSupEnq[i, 3]);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdflxSupEnq[i, 10]);
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["PurchaseIndentNote"].ToString() != "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                            {
                                return false;
                            }

                        }
                        else if (DTMain.Rows[i]["PurchaseIndentNote"].ToString() == "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq1(DTMain, i, ChkQty) == false)
                            {
                                return false;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Schedule date and schedule qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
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
            var Results = from row in DtData1.AsEnumerable()
                          where ((row.Field<string>("PurchaseIndentNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString().Trim()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData1.AsEnumerable()
                              where ((row.Field<string>("PurchaseIndentNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                              group row by new { PurIndNo = row.Field<string>("PurchaseIndentNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                              select new
                              {
                                  PurchaseIndentNote = grp.Key.PurIndNo,
                                  ItemCode = grp.Key.ItemCode,
                                  ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
                              };


                DataTable dt = new DataTable();
                dt.Columns.Add("PurchaseIndentNote", typeof(string));
                dt.Columns.Add("ItemCode", typeof(string));
                dt.Columns.Add("ScheduleQty", typeof(double));

                foreach (var item in newSort)
                {
                    dt.Rows.Add(item.PurchaseIndentNote, item.ItemCode, item.ScheduleQty);
                }

                if (DTMain.Rows[i]["ReceivedQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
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

            return ChkQty;

        }

        private bool ChkInnerQtyLinq1(DataTable DTMain, int i, bool ChkQty)
        {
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
                var newSort = from row in DtData1.AsEnumerable()
                              where ((row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                              group row by new { ItemCode = row.Field<string>("ItemCode") } into grp
                              select new
                              {
                                  ItemCode = grp.Key.ItemCode,
                                  ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
                              };


                DataTable dt = new DataTable();
                //dt.Columns.Add("PurchaseIndentNote", typeof(string));
                dt.Columns.Add("ItemCode", typeof(string));
                dt.Columns.Add("ScheduleQty", typeof(double));

                foreach (var item in newSort)
                {
                    dt.Rows.Add(item.ItemCode, item.ScheduleQty);
                }

                if (DTMain.Rows[i]["ReceivedQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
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
            return ChkQty;
        }

        private void ChkPreClose_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPreClose.Checked == true)
            {
                lblRem.Visible = true;
                TxtRem.Visible = true;
                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.POSupplierSelect("PRECLOSEPO", txtPoNo.Text, "", "", "", "", "", MdlAuto.StrUserName, "", "", "", "");
                double PNDQtyValueCal = 0.00;
                if (DeleteDtData.Rows.Count > 0)
                {
                    object PNDQtyValue = DeleteDtData.Compute("Sum(PendingQty)", "");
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
                    pop.Data(DeleteDtData, this, "Supplier PO", null);
                    pop.ShowDialog();
                    // ChkPreClose.Checked = false;
                }
                else
                {
                    MessageBox.Show("Available Pending Qty is : 0", SW.strCompanyName);
                    // ChkPreClose.Checked = false;
                }
            }
            else
            {
                lblRem.Visible = false;
                TxtRem.Visible = false;
            }
        }

        private void Txtdis_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(Txtdis, e);
        }

        private void Txtdis_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(Txtdis);
        }

        private void textBox8_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_Enter(object sender, EventArgs e)
        {
            label30.Visible = true;
        }

        private void TxtDepartName_Leave(object sender, EventArgs e)
        {
            label30.Visible = false;
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtReqByName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtReqByName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtReqByName_Enter(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void txtReqByName_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void txtReqByName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RequestBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void GrdSsupPoAmnd_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSsupPoAmnd);
            GrdSsupPoAmnd.Select(1, 1);
        }
        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Purchase order is" + " " + status + "" + Environment.NewLine;
            string POAmdNo = Environment.NewLine + "PO Amendment No :" + " " + TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text + Environment.NewLine;
            string PONo = Environment.NewLine + "Purchase Order No :" + " " + txtPoNo.Text + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;

            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "PURCHASE ORDER AMENDMENT APPROVAL ";
            mail.Body = Msg + POAmdNo + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
            if (PreparedByEmail != "")
            {
                mail.CC.Add(PreparedByEmail);
            }
            if (ApprovedByEmail != "")
            {
                mail.CC.Add(ApprovedByEmail);
            }
            if (RequstedByEmail != "")
            {
                mail.CC.Add(RequstedByEmail);
            }
            mail.CC.Add("Sivalingam.m@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Sivalingam.m@swottech.in", "lingamsiva");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }

        private void LblHelpName_Click(object sender, EventArgs e)
        {

        }

        private void BtnOk_Click(object sender, EventArgs e)
        {

        }

        private void BtnOk_Click_1(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
        }
        //private void GSTCalculation()
        //{
        //    double CGST = 0.00, SGST = 0.00, IGST = 0.00, UGST = 0.00;
        //    LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
        //    if (txtSuppCode.Text != "")
        //    {
        //        SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
        //    }
        //    if (TxtLocationCode.Text != "")
        //    {
        //        LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
        //    }
        //    if (txtSuppCode.Text != "")
        //    {
        //        SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
        //    }

        //    //if (!string.IsNullOrEmpty(MdlAuto.LocationState) || !string.IsNullOrEmpty(MdlAuto.SupplierState))
        //    //{
        //    //    SWOT_MFG.FrmGSTPopUp FrmV = new SWOT_MFG.FrmGSTPopUp();
        //    //    FrmV.ShowDialog(this);
        //    //}
        //    if (LocationState == SupplierState)
        //    {
        //        double _A, _Rate, _Percentage, _Amount, _Gstamount, _NetAmount, _Gstamount1;
        //        int selectedRow = GrdflxSupEnq.Row;
        //        for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
        //        {
        //            _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
        //            _Percentage = _A / 2;
        //            _Amount = Math.Round((_Percentage / 100), 2);
        //            GrdflxSupEnq[i + 1, 25] = _Percentage;
        //            GrdflxSupEnq[i + 1, 27] = _Percentage;
        //            _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //            GrdflxSupEnq[i + 1, 26] = Math.Round(_Gstamount, 2);
        //            CGST = CGST + _Gstamount;
        //            _Gstamount1 = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //            GrdflxSupEnq[i + 1, 28] = Math.Round(_Gstamount1, 2);
        //            SGST = SGST + _Gstamount;
        //            _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 26]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 28]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //            GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);

        //        }

        //    }
        //    else if (LocationState != SupplierState)
        //    {

        //        double _A, _Rate, _Percentage, _Amount, _NetAmount, _Gstamount;
        //        int selectedRow = GrdflxSupEnq.Row;
        //        for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
        //        {
        //            _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
        //            _Percentage = _A;
        //            _Amount = Math.Round((_Percentage / 100), 2);
        //            GrdflxSupEnq[i + 1, 29] = _Percentage;
        //            _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //            GrdflxSupEnq[i + 1, 30] = Math.Round(_Gstamount, 2);
        //            IGST = IGST + _Gstamount;
        //            _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 30]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //            GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);
        //        }
        //    }
        //    //else if (LocationState != SupplierState)
        //    //{

        //    //    double _A, _Rate, _Percentage, _Amount, _NetAmount, _Gstamount;
        //    //    int selectedRow = GrdflxSupEnq.Row;
        //    //    for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
        //    //    {
        //    //        _A = Convert.ToDouble(GrdflxSupEnq[i + 1, 24]);
        //    //        _Percentage = _A;
        //    //        _Amount = Math.Round((_Percentage / 100), 2);
        //    //        GrdflxSupEnq[i + 1, 31] = _Percentage;
        //    //        _Gstamount = _Amount * Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //    //        GrdflxSupEnq[i + 1, 32] = Math.Round(_Gstamount, 2);
        //    //        UGST = UGST + _Gstamount;
        //    //        _NetAmount = Convert.ToDouble(GrdflxSupEnq[i + 1, 32]) + Convert.ToDouble(GrdflxSupEnq[i + 1, 23]);
        //    //        GrdflxSupEnq[i + 1, 33] = Math.Round(_NetAmount, 2);
        //    //    }
        //    //}
        //    GrdTaxDetails.Rows.Count = 1;
        //    if (CGST > 0.00)
        //    {
        //        GrdTaxDetails.Rows.Add();
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString();
        //    }
        //    if (SGST > 0.00)
        //    {
        //        GrdTaxDetails.Rows.Add();
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString();
        //    }
        //    if (IGST > 0.00)
        //    {
        //        GrdTaxDetails.Rows.Add();
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString();
        //    }
        //    if (UGST > 0.00)
        //    {
        //        GrdTaxDetails.Rows.Add();
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UGST";
        //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString();
        //    }

        //    SW.SWRowHeaderNocomp(GrdTaxDetails);

        //}
        private void button4_Click(object sender, EventArgs e)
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
            //dt = BL.POSupplierSelect("ItemType", "", "", txtSuppCode.Text, "", "", "", "", "", "", CmbPOType.Text);
            string a = SW.SWGet_Name("POType", "Tbl_PosupplierHd", "SupCode", txtSuppCode.Text);
            // dt = BL.POSupplierSelect("ItemType", "", "", TxtSubContCode.Text, "", "", "", "", "", "", "");
            dt = BL.POSupplierSelect("ItemType1", "", "", txtSuppCode.Text, "", "", "", "", "", "", a.ToString(), "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGridItem.Rows.Add();
                    c1FlexGridItem[i + 1, 1] = dt.Rows[i]["Item Code"].ToString();
                    c1FlexGridItem[i + 1, 2] = dt.Rows[i]["Item Name"].ToString();
                    c1FlexGridItem[i + 1, 3] = dt.Rows[i]["Uom"].ToString();
                    c1FlexGridItem[i + 1, 4] = dt.Rows[i]["Rate"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(c1FlexGridItem);
        }

        private void label10_Click(object sender, EventArgs e)
        {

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
                    if ((DtData7.Rows[inti]["PoAmdNo"].ToString() == (TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text)))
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
        private void FillInnerGridTermsNew(DataTable DataTab, String st)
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
                    if ((DtData7.Rows[inti]["PoAmdNo"].ToString() == (txtPoNo.Text)))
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
            TxtPDcNo1.Text = txtPoNo.Text;
            TxtPDcDate1.Text = TxtPoDate.Text;
            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGridTermsNew(DtData7, "DtData7");

                }
               
            }

            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGridTerms(DtData7, "DtData7");
                    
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
            DtData6.Columns.Add(new DataColumn("TermsType", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int j = 1; j < FlxGrdCustItemMap.Rows.Count; j++)
            {
                DRow8 = DtData6.NewRow();
                DRow8["PoAmdNo"] = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                    FrmV.ShowDialog(this);
                }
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

        private void TxtPaymentTerms_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PaymentTermsSupp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPaymentTerms_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PaymentTermsSupp");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtValidupto1.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            dateTimePicker1.Refresh();
           
        }

        private void TxtTermstype_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TermsNew");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
            FrmV.ShowDialog(this);
        }

        private void TxtTermstype_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TermsNew");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SuppPOAmdGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void BtnContOk_Click(object sender, EventArgs e)
        {
            try
            {



                InnerDataDelRP4(DtData9, "");
               
                int selectedRow = GrdflxSupEnq.Row;

                for (int i = 0; i < GridContent.RowCount - 1; i++)
                {
                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

                    DRow9 = DtData9.NewRow();
                    DRow9["PoAmdNo"] = Convert.ToString(com);
                    DRow9["PoNo"] = txtPoNo.Text;
                    DRow9["SupplierCode"] = txtSuppCode.Text;
                    DRow9["ItemCode"] = Convert.ToString(GrdflxSupEnq[selectedRow, 3]);
                    DRow9["Description"] = Convert.ToString(GridContent.Rows[i].Cells[0].Value);
                    DRow9["Quantity"] = Convert.ToString(GridContent.Rows[i].Cells[1].Value);
                    DRow9["Rate"] = Convert.ToString(GridContent.Rows[i].Cells[2].Value);
                    DRow9["SINO"] = Convert.ToInt32(i + 1);
                    DtData9.Rows.Add(DRow9);
                    DtAllocate9 = DtData9;
                }
                PanelContent.Visible = false;
                GridContent.Visible = false;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnContcancel_Click(object sender, EventArgs e)
        {
            GridContent.Visible = false;
            PanelContent.Visible = false;
            GridContent.Rows.Clear();
        }

        private void InnerDataDelRP4(DataTable DT1, String Decription)
        {
            try
            {
                int selectedRow = GrdflxSupEnq.Row;

                String PoNo = txtPoNo.Text;
                string SupplierCode = txtSuppCode.Text;
                int j = 0;
                j = DtData9.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData9.Rows[j - 1]["PoNo"].ToString() == PoNo) && (DtData9.Rows[j - 1]["SupplierCode"].ToString() == SupplierCode) && (DtData9.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdflxSupEnq[selectedRow, 3])))
                        {
                            DtData9.Rows.Remove(DtData9.Rows[j - 1]);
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

        private void FillInnerGridScrap(DataTable DataTab, string st)
        {
            try
            {
                int selectedRow = GrdflxSupEnq.Row;

                string str = null;
                str = DataTab.ToString();
                if (st == "DtData9")
                {
                    GridContent.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData9.Rows[inti]["PoNo"].ToString() == txtPoNo.Text && DtData9.Rows[inti]["SupplierCode"].ToString() == txtSuppCode.Text && DtData9.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdflxSupEnq[selectedRow, 3])))
                        {
                            GridContent.Rows.Add();
                            GridContent.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Description"].ToString();
                            GridContent.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Quantity"].ToString();
                            GridContent.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Rate"].ToString();
                            intr += 1;
                        }
                        SW.SWRowHeaderNo(GridContent);
                    }
                }
                // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayContentTable(String PoNo)
        {
            DtData9 = BL.POSupplierAmdSelect("SelectContent1", "", "", "", PoNo, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");
        }
        public void DisplayExcel(String PoNo)
        {
            DtDataCom = BL.POSupplierAmdSelect("SelectExcel", "", "", "", PoNo, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");
        }
        
        private void InnerDataDelF2SC(DataTable DT1, String Description)
        {
            try
            {
                int selectedRow = GrdflxSupEnq.Row;
                string ItemCode = Convert.ToString(GrdflxSupEnq[selectedRow, 3]);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData9.Rows[j - 1][0].ToString() == ItemCode))
                        {
                            DtData9.Rows.Remove(DtData9.Rows[j - 1]);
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

        private void GridContent_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GridContent.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GridContent, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {

                    e.SuppressKeyPress = false;

                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String Decription;
                    Decription = Convert.ToString(GridContent.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GridContent);
                    InnerDataDelF2SC(DtData9, Decription);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridContent.Rows.Insert(GridContent.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GridContent);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayContent(String pono)
        {

            GridContent.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.POSupplierAmdSelect("SelectContent", "", "", "", pono, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");

            int row = dt.Rows.Count;
            int J = GridContent.Rows.Count - 1;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    GridContent.Rows.Add();
                    GridContent.Rows[J].Cells[0].Value = dt.Rows[i]["Description"].ToString();
                    GridContent.Rows[J].Cells[1].Value = dt.Rows[i]["Quantity"].ToString();
                    GridContent.Rows[J].Cells[2].Value = dt.Rows[i]["Rate"].ToString();
                    J++;
                }
            }


        }

        private void GridContent_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridContent);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

            }
        }
        private void FillInnerGridCom1(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    //if ((DataTab.Rows[inti]["EnquiryNo"].ToString() == TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text))
                    //{
                    FlexCommonAttach.Rows.Count += 1;
                    FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DocNo"].ToString();
                    FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                    fill = true;
                    intr += 1;
                    //}

                }
            }

        }
        private void FillInnerGridCom(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["PoAmdNo"].ToString() == TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text))
                    {
                        FlexCommonAttach.Rows.Count += 1;
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DocNo"].ToString();
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                        fill = true;
                        intr += 1;
                    }

                }
            }

        }
        private void btnatch_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = true;
            PanelCommonAttch.BringToFront();
            FlexCommonAttach.BringToFront();
            FlexCommonAttach.Rows.Count = 1;
            TxtinnCust.Text = txtSuppCode.Text;
            TxtInneCustName.Text = TxtSuppName.Text;
            ////if(bt
            //if (FlexCommonAttach.Rows.Count == 1)
            //{
            //    FlexCommonAttach.Rows.Count = 1;
            //    FlexCommonAttach.Rows.Count = 2;
            //}
            if (DtDataCom.Rows.Count >= 1)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    FillInnerGridCom1(DtDataCom, "DtDataCom");
                }
                else
                {
                    FillInnerGridCom(DtDataCom, "DtDataCom");
                }
                if (FlexCommonAttach.Rows.Count == 1)
                {

                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }
            else
            {
                if (FlexCommonAttach.Rows.Count == 1)
                {
                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }

        }

        private void BtnComm_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
            FlexCommonAttach.Rows.Count = 1;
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
                                catch (IOException iox)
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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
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
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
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
        private void InnerDataDelEcxelCom(DataTable DT2)
        {
            try
            {

                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtDataCom.Rows[j - 1]["PoAmdNo"].ToString() == TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text))
                        {
                            DtDataCom.Rows.Remove(DtDataCom.Rows[j - 1]);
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
        private void BtnCommOk_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexCommonAttach.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexCommonAttach[i, 4]);
                String Drawingno = Convert.ToString(FlexCommonAttach[i, 1]);
                string item = txtSuppCode.Text + "-" + TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text + "-" + Drawingno + "-" + i;
                FileCopy(Path, item);
                FlexCommonAttach[i, 4] = Convert.ToString(UplodeFile);
            }
            InnerDataDelEcxelCom(DtDataCom);
            for (int j = 1; j < FlexCommonAttach.Rows.Count; j++)
            {
                DRowCom = DtDataCom.NewRow();
                DRowCom["PoAmdNo"] = TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text;
                DRowCom["FielPath"] = Convert.ToString(FlexCommonAttach[j, 4]);
                DRowCom["DocNo"] = Convert.ToString(FlexCommonAttach[j, 1]);
                DRowCom["SINO"] = Convert.ToInt32(j);
                DtDataCom.Rows.Add(DRowCom);
                DtAllocateCom = DtDataCom;
            }
            //if (DtDataCom.Rows.Count > 0)
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = DtDataCom.Rows.Count + " Attachment Available";
            //    LblAttachment.ForeColor = Color.Green;
            //}
            //else
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
        }

        private void FlexCommonAttach_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexCommonAttach.Row;
            if (FlexCommonAttach.ColSel == 2)
            {

                DialogResult result = openFileDialog1.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexCommonAttach[selectedRow, 4] = file;
                    FileExtension = Path.GetExtension(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                }
            }
            if (FlexCommonAttach.ColSel == 3)
            {
                if (Convert.ToString(FlexCommonAttach[selectedRow, 4]) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            string PAth = Convert.ToString(FlexCommonAttach[selectedRow, 4]);
                            string targetURL = "http:" + PAth;
                            System.Diagnostics.Process.Start(targetURL);
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                    }
                }

            }
        }

        private void FlexCommonAttach_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexCommonAttach.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexCommonAttach);
                    SW.SWRowHeaderNocomp(FlexCommonAttach);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexCommonAttach.RowSel;
                int Col = FlexCommonAttach.ColSel;

                FlexCommonAttach.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexCommonAttach);
                SW.SWRowHeaderNocomp(FlexCommonAttach);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexCommonAttach, FlexCommonAttach.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexCommonAttach);
        }

        private void btnatch_Click_1(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = true;
            PanelCommonAttch.BringToFront();
            FlexCommonAttach.BringToFront();
            FlexCommonAttach.Rows.Count = 1;
            TxtinnCust.Text = txtSuppCode.Text;
            TxtInneCustName.Text = TxtSuppName.Text;
            ////if(bt
            //if (FlexCommonAttach.Rows.Count == 1)
            //{
            //    FlexCommonAttach.Rows.Count = 1;
            //    FlexCommonAttach.Rows.Count = 2;
            //}
            if (DtDataCom.Rows.Count >= 1)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    FillInnerGridCom1(DtDataCom, "DtDataCom");
                }
                else
                {
                    FillInnerGridCom(DtDataCom, "DtDataCom");
                }
                if (FlexCommonAttach.Rows.Count == 1)
                {

                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }
            else
            {
                if (FlexCommonAttach.Rows.Count == 1)
                {
                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }

        }

        private void DTPDueDate_ValueChanged(object sender, EventArgs e)
        {
            TxtDueDate.Text = Convert.ToDateTime(DTPDueDate.Text).ToString("dd/MM/yyyy");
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
                if (TxtDueDate.TextLength < 10)
                {
                    SW.IsDate(TxtDueDate.Text);
                    TxtDueDate.Clear();
                    TxtDueDate.Focus();
                }
               
            }
        }

        private void TxtValidupto1_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtValidupto1);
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

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEffDate);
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

        private void TxtDueDate_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void DTPDueDate_ValueChanged_1(object sender, EventArgs e)
        {
            TxtDueDate.Text = Convert.ToDateTime(DTPDueDate.Text).ToString("dd/MM/yyyy");
        }

        private void ChkSelAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSelAll.Checked == true)
                {
                    int i = 0;
                    int grdcount = c1FlexGridItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGridItem[i + 1, 5] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = c1FlexGridItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGridItem[i + 1, 5] = false;
                        i++;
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