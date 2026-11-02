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
//using C1.Win.FlagFiles;
using C1.Win.C1FlexGrid;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmServicePoAmendmentGST : Form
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

        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "";
        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();        
        int Count = 0;
        String LState = "", VState = "";
        String StrAction, ErrorResult, Approveditem;
        int _intIncNo;
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        int PageSize = 10;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string Approve = "";
        string po;
        String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        public FrmServicePoAmendmentGST(string ServiceAmendNo = "")
        {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            TxtApprovalRemarks.Visible = false;
            lblApprovalRemarks.Visible = false;
            ChkPOClose.Enabled = true;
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

            TxtSPurchaseorderNo.ForeColor = Color.Gray;
            TxtSPurchaseorderNo.Text = "Press F1 For Choose";
            this.TxtSPurchaseorderNo.Leave += new System.EventHandler(this.TxtSPurchaseorderNo_Leave);
            this.TxtSPurchaseorderNo.Enter += new System.EventHandler(this.TxtSPurchaseorderNo_Enter);

            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
            lblAppStatus.Visible = false;
            CmbStatus.Visible = false;
            //lblAppBy.Visible = false;
            //TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(ServiceAmendNo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                Approve = "1";
                string sp = (Convert.ToString(ServiceAmendNo));
                string[] sps;
                TbCtrlSuppPo.TabPages.Remove(Edit);
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_ServicePOAmdHd", "AmendServicePoNo", ServiceAmendNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                sps = sp.Split("/".ToCharArray());
                txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                TxtAccYr.Text = sps[1];
                PaymentTerms();
                DisplayHeaderTable(ServiceAmendNo);
                DisplayDtTable(ServiceAmendNo);
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                lblAppStatus.Visible = true;
                CmbStatus.Visible = true;
                //lblAppBy.Visible = true;
                //TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                //TxtApprovedBy.Text = EmployeeName;
                //CmbPOType.Text = SW.SWGet_Name("POType", "Tbl_POSupplierHd", "PoNo", PoNo);
                //lblAppHelp.Visible = true;
                if (BtnSubmit.Text == "&Approve")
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
                    lblAppStatus.Visible = true;
                    CmbStatus.Visible = true;
                }
                lblApprovalStatus.Visible = true;
                cmbApprovalStatus.Visible = true;
                TxtApprovalRemarks.Visible = true;
                lblApprovalRemarks.Visible = true;
                ChkPOClose.Enabled = false;
                txtPoNo.Enabled = false;
                txtSuppCode.Enabled = false;
                TxtSupRefNo.Enabled = false;
                TxtOurRefNo.Enabled = false;
                DTP2.Enabled = false;
                DTP3.Enabled = false;
                TxtDepartName.Enabled = false;
                txtIndent.Enabled = false;
                GridService.Cols[7].AllowEditing = false;
                GridService.Cols[8].AllowEditing = false;
                GridService.Cols[7].AllowEditing = false;
                GridService.Cols[15].AllowEditing = false;
                GridService.Cols[18].AllowEditing = false;
                GridService.Cols[25].AllowEditing = false;
                GridService.Cols[1].AllowEditing = false;
                TxtLocationCode.Enabled = false;
                TxtPackFwdAmt.Enabled = false;
                TxtOtherCharges.Enabled = false;
                TxtInspBy.Enabled = false;
                CmbModeOfDis.Enabled = false;
                TxtPaymentTerms.Enabled = false;
                TxtDelivery.Enabled = false;
                CmbFreight.Enabled = false;
                TxtInsurance.Enabled = false;
            }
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
                    _intIncNo = SW.SWGetMaxCode("Tbl_ServicePOAmdHd", "Inc_No", "LocationCode", "AmendServiceAccyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtPOAmdNo.Text ="POADS"+ Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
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

        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "displayValue", "Service PO Amendment");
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
                DRow1["docType"] = "1115";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = TxtNetTotal.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1115");
                if (apprNotificationIDVal != "")
                {
                    DRow1["ID"] = apprNotificationIDVal;
                }
                DRow1["CC"] = "";
                // 1102 - as Service PO in C011 Param Details Table
                DRow1["C011_ID"] = "1115";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                SqlCommand cmd3;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                cmd3 = new SqlCommand("update Tbl_ServicePOAmdHd set ApprovalRemarks='" + TxtApprovalRemarks.Text + "' where AmendServicePoNo='" + com1.ToString() + "'", con);
                cmd3.ExecuteNonQuery();
                con.Close();

                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Purchase Order No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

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
                    }

                    GridService.Rows.Count = 1;
                    GrdTax.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    this.Close();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            else
            {
                StrAction = "Update";
                //CmbStatus.Text = "Approved";
                InsertTable(StrAction);

            }
        }
        public void Callsearch(string _strOpt)
        {
      
                switch (_strOpt)
                {
                    case "POSupp":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOPOSUPP1", "POSupp", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, TxtSPurchaseorderNo.Text, "", "", "");
                        break;
                    case "POSuppPono":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOPONO", "POSuppPono", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, TxtSPoNo.Text, "", "", "");
                        break;

                    case "Department":
                        SW.SWComSearch("ServicePOAmdCallsearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ServicePODetails":
                        SW.SWComSearch("ServicePOAmdCallsearch", "ServicePODetails", "ServicePODetails", "", "", "", "", "", "", "", "", "");
                        break;

                   
                    case "SLocation":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOSLOCATION1", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, TxtSPurchaseorderNo.Text, "", "", "");
                        break;

                   
                    case "SSupplier":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOSSUPPLIER1", "SSupplier", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtSPurchaseorderNo.Text, "", "", "");
                        break;
                    

                       case "Sup":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOSUP", "Sup", "", "", "", "", "", "", "", "", "");
                        break;
        
                       case "InspBy":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                        break;

                       case "UOM":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOUOM", "UOM", "", "", "", "", "", "", "", "", "");
                        break;
                       case "VendorItemMap":

                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOVENDORITEMMAP", "VendorItemMap", "", "", "", "", "", "", "", "", "");
                        break;
                       case "Location":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                       case "ExciseTax":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOEXCISETAX", "ExciseTax", "", "", "", "", "", "", "", "", "");
                        break;

                       case "ToLocation":
                        SW.SWComSearch("ServicePOAmdCallsearch", "SERVICEPOTOLOCATION", "ToLocation", "", "", "", "", "", "", "", "", "");
                        break;
 
                }
         
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {
           
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            CmbStatus.Text = "Pending";
            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            if (Approve != "1")
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNocomp(GridService);
                SW.SWRowHeaderNocomp(GridServicePO);
                SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
               // FillGrid();
                TxtPageNo.Text = "1";
                TxtLocationCode.Focus();
                ChkWithSchedule.Enabled = true;
                lblAppStatus.Visible = false;
                CmbStatus.Visible = false;
                CmbStatus.Text = "Pending";
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }
                CodeGen();
                GridService.Cols[6].Editor = this.textBox1;
                GridService.Cols[25].Editor = this.textBox2;
                GridService.Cols[12].Editor = this.textBox3;
                GridService.Cols[15].Editor = this.textBox4;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbStatus.Text = "Pending";
                PaymentTerms();
            }

        }
        private void PaymentTerms()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.POSupplierSelect("PaymentTerms", "", "", "", "", "", "", "", "", "", "", "");
            if (dt45.Rows.Count > 0)
            {
                TxtPaymentTerms.Items.Clear();
                TxtPaymentTerms.Items.Add("Select");
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    TxtPaymentTerms.Items.Add(dt45.Rows[i]["Description"].ToString());
                }
                TxtPaymentTerms.Text = "Select";
            }

        }
        private void TxtboxClear()
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            txtPoNo.Clear();
            TxtAccYr.Clear();
            TxtSupRefDt.Clear();
            TxtSupRefNo.Clear();
            TxtOurRefNo.Clear();
            TxtOurRefDt.Clear();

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
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtPOAmdNo.Text +"/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ServiceAmendPoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ServiceCode", typeof(string)));      
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmendQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmendRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));          
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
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
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));

            Approveditem = "";
            for (int i = 1; i < GridService.Rows.Count ; i++)
            {
                if (Convert.ToString(GridService[i, 1]) != "")
                {
                    DRow = DtData.NewRow();
                    DRow["ServiceAmendPoNo"] = Convert.ToString(com);
                    DRow["ItemCode"] = Convert.ToString(GridService[i, 1]);
                    DRow["ServiceCode"] = Convert.ToString(GridService[i, 4]);
                    DRow["OrdQty"] = Convert.ToString(GridService[i, 6]);
                    DRow["AmendQty"] = Convert.ToString(GridService[i, 7]);
                    DRow["UOM"] = Convert.ToString(GridService[i, 8]);
                    DRow["Rate"] = Convert.ToString(GridService[i, 9]);
                    DRow["AmendRate"] = Convert.ToString(GridService[i, 10]);
                    DRow["DiscountPer"] = Convert.ToString(GridService[i, 12]);
                    DRow["DiscountAmount"] = Convert.ToString(GridService[i, 13]);
                    DRow["TotalAmount"] = Convert.ToString(GridService[i, 14]);
                    DRow["TaxPer"] = Convert.ToString(GridService[i, 15]);
                    DRow["CGSTPer"] = Convert.ToString(GridService[i, 16]);
                    DRow["CGSTAmount"] = Convert.ToString(GridService[i, 17]);
                    DRow["SGSTPer"] = Convert.ToString(GridService[i, 18]);
                    DRow["SGSTAmount"] = Convert.ToString(GridService[i, 19]);
                    DRow["IGSTPer"] = Convert.ToString(GridService[i, 20]);
                    DRow["IGSTAmount"] = Convert.ToString(GridService[i, 21]);
                    DRow["UTGSTPer"] = Convert.ToString(GridService[i, 22]);
                    DRow["UTGSTAmount"] = Convert.ToString(GridService[i, 23]);
                    DRow["NetAmount"] = Convert.ToString(GridService[i, 24]);
                    DRow["Remarks"] = Convert.ToString(GridService[i, 25]);
                    DRow["SINO"] = Convert.ToInt32(i);
                    string ServiceName = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", Convert.ToString(GridService[i, 1]));
                    Approveditem = Approveditem + "Service " + " " + i + ":" + " " + Convert.ToString(GridService[i, 1]) + "  " + "----> " + ServiceName + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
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
            String sChkCloseFlag;
            if (ChkPOClose.Checked == true)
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
            string FilePath = "";
            if (Convert.ToString(TxtfileUpload.Text) != "")
            {
                String Path = Convert.ToString(TxtfileUpload.Text);
                FileCopy1(Path);
                FilePath = Convert.ToString(UplodeFile);

            }

            DtAllocatesch = DtData1;
            DtInsert = BL.POAmendServiceHd(txtPoNo.Text, txtpoAccyr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text, TxtOurRefDt.Text,
            sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text,
            TxtSTPer.Text, TxtSTAmt.Text, CmbSTType.Text, TxtOtherCharges.Text, TxtPaymentTerms.Text,SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text,
            TxtRoundAmt.Text, TxtRemarks.Text, Convert.ToString(_intIncNo), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(), TxtInspBy.Text, TxtAppBy.Text,
            TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text), txtDeliveryCode.Text, CmbStatus.Text, TxtDiscountAmt.Text, TxtDepartCode.Text, txtIndent.Text, FilePath, com.ToString(), TxtPOAmdDt.Text, TxtAccYr.Text, TxtRevisionNo.Text, TxtEffDate.Text, textBox5.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                PreparedByEmail = "";
                ApprovedByEmail = "";
                RequstedByEmail = "";
                if (TxtInspBy.Text != "")
                {
                    string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", TxtInspBy.Text);
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", EmpCode);
                }

                if (MdlAuto.StrLoginEmployeeCode != "")
                {
                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                }

                MessageBox.Show("Service PO No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                if ((BtnSubmit.Text == "&Update"))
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
                 SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                    SW.SWFormButtonStatus(this, "Exit");
                }

                GridService.Rows.Count = 1;
                DtData1.Rows.Clear();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                TxtboxClear();
                txtSuppCode.Clear();
                TxtSuppName.Clear();
                txtExcisetaxCode.Clear();
                txtExciseTaxName.Clear();
                TxtDelivery.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                ChkWithSchedule.Enabled = true;
                GridService.Rows.Count = 2;
                TxtfileUpload.Clear();
                TxtPaymentTerms.SelectedIndex = -1;
                PaymentTerms();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "POSupp":
                        TxtSPoNo.Text = FrmViewNew.listvar;
                        break;
                    case "POSuppPono":
                        TxtSPurchaseorderNo.Text = FrmViewNew.listvar;
                        break;
                    case "SSupplier":
                        TxtSupCode.Text = FrmViewNew.listvar;
                        txtSSupplierName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "SLocation":
                        txtSLocationCode.Text = FrmViewNew.listvar;
                        txtSLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Department":
                        TxtDepartCode.Text = FrmViewNew.listvar;
                        TxtDepartName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ServicePODetails":
                        string sp = (Convert.ToString(FrmViewNew.listvar));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtpoAccyr.Text = sps[1];

                        txtPoNo.Text = FrmViewNew.listvar;
                        TxtPoDate.Text = FrmViewNew.ListSubVar;
                        txtSuppCode.Text = FrmViewNew.ListSubVar1;
                        TxtSuppName.Text = FrmViewNew.ListSubVar2;
                        int RevNo = SW.SWGetMaxCode("Tbl_ServicePOAmdHd", "RevisionNo", "", "ServicePoNo", sp, "");
                        TxtRevisionNo.Text = RevNo.ToString();
                        DisplayPOHeaderTable(FrmViewNew.listvar);
                        DisplayPODtTable(FrmViewNew.listvar);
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
                        TxtDelivery.Text = FrmViewNew.ListSubVar;
                         TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                         if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                         {
                             TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                         }
                         LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                         if (txtSuppCode.Text != "")
                         {
                             VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                         }
                        break;
                    case "ToLocation":
                        txtDeliveryCode.Text = FrmViewNew.listvar;
                        TxtDelivery.Text = FrmViewNew.ListSubVar;
                        break;


                    case "Sup":
                        txtSuppCode.Text = FrmViewNew.listvar;
                        TxtSuppName.Text = FrmViewNew.ListSubVar;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (txtSuppCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                        }
                        TxtSupRefNo.Focus();
                        break;                   

                    case "VendorItemMap":                     

                        int RowCount = GridService.Rows.Count;                      
                        if ((GridService.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;                                

                                GridService[RowCount - 1,4] = FrmViewNew.listvar;
                               GridService[RowCount - 1,5]  = FrmViewNew.ListSubVar;                                                                   
                            }
                            else
                            {
                                MessageBox.Show("This Service Code are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        else
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;

                                GridService[RowCount - 1, 4] = FrmViewNew.listvar;
                                GridService[RowCount - 1, 5] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Service Code are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        break;

                    case "InspBy":
                        TxtInspBy.Text = FrmViewNew.ListSubVar;
                        TxtAppBy.Focus();
                        break;
                    case "UOM":
                        int Selectrow = GridService.Row;
                        GridService[Selectrow,5] = FrmViewNew.listvar;
                        break;
                    case "AppBy":
                        TxtAppBy.Text = FrmViewNew.ListSubVar;
                        break;                   

                    case"ExciseTax":
                    txtExcisetaxCode.Text=FrmViewNew.listvar;
                    txtExciseTaxName.Text=FrmViewNew.ListSubVar;
                    DataTable dt = dt = BL.POAmendServiceSelect("ExciseTaxValue", txtExcisetaxCode.Text, "", "", "", "", "", "", "", "");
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
                }
           
        }
        public void DisplayHeaderTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
            DataTable dt = new DataTable();
            string po = Convert.ToString(GridServicePO[SelectedRow, 1]);
            if (Approve != "1")
            {
                po = Convert.ToString(GridServicePO[SelectedRow, 1]);
            }
            else
            {
                po = PoNo;
            }
            string sp = (PoNo);
            string[] sps;
            sps = sp.Split("/".ToCharArray());
            TxtPOAmdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
            dt = BL.POAmendServiceSelect("SelectHd", po, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["ServicePoDate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["ServicePoDate"]).ToString("dd/MM/yyyy"));
                }
                txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[0]["SupCode"].ToString());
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
                    ChkPOClose.Checked = true;
                }
                else
                {
                    ChkPOClose.Checked = false;
                }
                //if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                //{
                //    TxtValidupto.Text = "";
                //}
                //else
                //{
                //    TxtValidupto.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                //}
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
                CmbModeOfDis.Text = SW.ComboboxEdit(dt.Rows[0]["Despatch"].ToString());
                txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtInspBy.Text = dt.Rows[0]["InspBy"].ToString();
                TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                TxtApprovalRemarks.Text = Convert.ToString(dt.Rows[0]["ApprovalRemarks"]);
                txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                CmbFreight.Text = SW.ComboboxEdit(dt.Rows[0]["FrieghtType"].ToString());
                TxtDiscountAmt.Text = dt.Rows[0]["DiscountAmount"].ToString();
                ChkWithSchedule.Enabled = false;
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
                CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                TxtDepartCode.Text = dt.Rows[0]["DepartmentCode"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                txtIndent.Text = dt.Rows[0]["Indent"].ToString();
                TxtfileUpload.Text = dt.Rows[0]["FilePath"].ToString();
                txtpoAccyr.Text = dt.Rows[0]["AmendServiceAccyear"].ToString();
                TxtEffDate.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                txtPoNo.Text = dt.Rows[0]["ServicePoNo"].ToString();
                TxtPOAmdDt.Text = dt.Rows[0]["AmendServicePoDate"].ToString();
                TxtAccYr.Text = dt.Rows[0]["Accyear"].ToString();
                TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    textBox5.Text = "";
                }
                else
                {
                    textBox5.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
            }

        }

        public void DisplayPOHeaderTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
                DataTable dt = new DataTable();
                dt = BL.POServiceSelect("SelectHd", PoNo, "", "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["ServicePoDate"]) == "")
                    {
                        TxtPoDate.Text = "";
                    }
                    else
                    {
                        TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["ServicePoDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[0]["SupCode"].ToString());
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
                        ChkPOClose.Checked = true;
                    }
                    else
                    {
                        ChkPOClose.Checked = false;
                    }
                    if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                    {
                        TxtValidupto.Text = "";
                    }
                    else
                    {
                        TxtValidupto.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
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
                    CmbModeOfDis.Text = SW.ComboboxEdit(dt.Rows[0]["Despatch"].ToString());
                    txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                    TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                    TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                    TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                    TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtInspBy.Text = dt.Rows[0]["InspBy"].ToString();
                    TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                    txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                    txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                    txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                    txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                    CmbFreight.Text = SW.ComboboxEdit(dt.Rows[0]["FrieghtType"].ToString());
                    TxtDiscountAmt.Text = dt.Rows[0]["DiscountAmount"].ToString();
                    ChkWithSchedule.Enabled = false;
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtSuppCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    }
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                    TxtDepartCode.Text = dt.Rows[0]["Department"].ToString();
                    TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                    //txtIndent.Text = dt.Rows[0]["Indent"].ToString();
                    //TxtfileUpload.Text = dt.Rows[0]["FilePath"].ToString();
                    ChkOpenPo.Visible = true;
                }
           
        }
        public void DisplayDtTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
            GridService.Rows.Count = 1;



            if (Approve != "1")
            {
                po = Convert.ToString(GridServicePO[SelectedRow, 1]);
            }
            else
            {
                po = PoNo;
            }

            DataTable dt = BL.POAmendServiceSelect("SelectDt", po, "", "", "", "", "", "", "", "");

            DataTable dt2 = BL.POServiceSelect("SelectDt", txtPoNo.Text, "", "", "", "", "", "", "", "");
            DataTable dt1 = BL.POServiceSelect("SelectDifference", txtPoNo.Text, "", "", "", "", "", "", "", "");
            // DataTable dt1 = BL.POAmendServiceSelect("SelectDifference", po, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridService.Rows.Add();
                    //if (Approve == "0")
                    //{
                    //    GridService.Cols[10].Style.BackColor = Color.DarkSeaGreen; 
                    //    GridService.Cols[7].Style.BackColor = Color.DarkSeaGreen;
                    //}
                    GridService[i + 1, 4] = dt.Rows[i]["ServiceCode"].ToString();
                    GridService[i + 1, 5] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", Convert.ToString(GridService[i + 1, 4]));
                    GridService[i + 1, 6] = dt.Rows[i]["OrdQty"].ToString();
                    GridService[i + 1, 7] = dt.Rows[i]["AmendQty"].ToString();
                    GridService.Cols[7].AllowEditing = true;
                    GridService[i + 1, 8] = dt.Rows[i]["UOM"].ToString();
                    GridService[i + 1, 9] = dt.Rows[i]["Rate"].ToString();
                    GridService[i + 1, 10] = dt.Rows[i]["AmendRate"].ToString();
                    GridService.Cols[10].AllowEditing = true;
                    GridService[i + 1, 11] = dt.Rows[i]["Amount"].ToString();
                    GridService[i + 1, 12] = dt.Rows[i]["DiscountPer"].ToString();
                    GridService[i + 1, 13] = dt.Rows[i]["DiscountAmount"].ToString();
                    GridService[i + 1, 14] = dt.Rows[i]["TotalAmount"].ToString();
                    GridService[i + 1, 15] = dt.Rows[i]["TaxPer"].ToString();
                    GridService[i + 1, 16] = dt.Rows[i]["CGSTPer"].ToString();
                    GridService[i + 1, 17] = dt.Rows[i]["CGSTAmount"].ToString();
                    GridService[i + 1, 18] = dt.Rows[i]["SGSTPer"].ToString();
                    GridService[i + 1, 19] = dt.Rows[i]["SGSTAmount"].ToString();
                    GridService[i + 1, 20] = dt.Rows[i]["IGSTPer"].ToString();
                    GridService[i + 1, 21] = dt.Rows[i]["IGSTAmount"].ToString();
                    GridService[i + 1, 22] = dt.Rows[i]["UTGSTPer"].ToString();
                    GridService[i + 1, 23] = dt.Rows[i]["UTGSTAmount"].ToString();
                    GridService[i + 1, 24] = dt.Rows[i]["NetAmount"].ToString();
                    GridService[i + 1, 25] = dt.Rows[i]["Remarks"].ToString();
                    GridService[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GridService[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridService[i + 1, 1]));
                    GridService[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridService[i + 1, 1]));

                }
                //for (int k = 0; k < dt.Rows.Count; k++)
                //{
                //    GridService.Rows.Add();

                    for (int j = 0; j < dt1.Rows.Count; j++)
                    {
                        if (dt.Rows.Count > 0 && dt1.Rows.Count > 0)
                        {
                            if (Convert.ToString(dt.Rows[j]["AmendRate"]) != Convert.ToString(dt1.Rows[j]["AmendRate"]))
                            {

                                GridService.Cols[10].Style.BackColor = Color.LightGreen;
                                // GridService.Cols[7].Style.BackColor = Color.White;
                            }
                            if (Convert.ToString(dt.Rows[j]["OrdQty"]) != Convert.ToString(dt1.Rows[j]["OrdQty"]))
                            {
                                //GridService.Cols[10].Style.BackColor = Color.White;
                                GridService.Cols[7].Style.BackColor = Color.LightGreen;
                            }
                        }
                    }
                //}
                    SW.SWRowHeaderNocomp(GridService);
                    SubTotal();

                }

            }
        

        public void DisplayPODtTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
            GridService.Rows.Count = 1;

           
            DataTable dt = BL.POServiceSelect("SelectDt", PoNo, "", "", "", "", "", "", "", "");
            DataTable dt1 = BL.POServiceSelect("SelectDifference", PoNo, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridService.Rows.Add();

                    {
                        for (int j = 0; j < dt1.Rows.Count; j++)
                        {
                            if (dt.Rows.Count > 0 && dt1.Rows.Count > 0)
                            {
                                if (Convert.ToString(dt1.Rows[j]["AmendRate"]) != Convert.ToString(dt.Rows[j]["AmendRate"]))
                                {

                                    GridService.Cols[10].Style.BackColor = Color.LightGreen;
                                    // GridService.Cols[7].Style.BackColor = Color.White;
                                }
                                if (Convert.ToString(dt1.Rows[j]["OrdQty"]) != Convert.ToString(dt.Rows[j]["OrdQty"]))
                                {
                                    //GridService.Cols[10].Style.BackColor = Color.White;
                                    GridService.Cols[7].Style.BackColor = Color.LightGreen;
                                }
                            }
                        }
                    }

                    //CellStyle cs = GridService.Styles.Add("First");
                    //cs.BackColor = Color.Green;
                    //if (Convert.ToString(dt.Rows[i]["AmendRate"]) == "AmendRate")
                    //{
                    //   // GridService.SetCellStyle(i + 1, 7, cs);
                    //    GridService.SetCellStyle(i + 1, 10, cs);
                    //}
                    //else if (Convert.ToString(dt.Rows[i]["OrdQty"]) == "OrdQty")
                    //{
                    //    GridService.SetCellStyle(i + 1, 7, cs);
                    //}
                    //else if (Convert.ToString(dt.Rows[i]["Flag"]) == "3")
                    //{
                    //    GridService.SetCellStyle(i + 1, 10, cs);
                    //}      


                    GridService[i + 1, 4] = dt.Rows[i]["ServiceCode"].ToString();
                    GridService[i + 1, 5] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", Convert.ToString(GridService[i + 1, 4]));
                    GridService[i + 1, 6] = dt.Rows[i]["OrdQty"].ToString();
                    GridService[i + 1, 7] = dt.Rows[i]["OrdQty"].ToString();
                    GridService.Cols[7].AllowEditing = true;
                    GridService[i + 1, 8] = dt.Rows[i]["UOM"].ToString();
                    GridService[i + 1, 9] = dt.Rows[i]["Rate"].ToString();
                    GridService[i + 1, 10] = dt.Rows[i]["Rate"].ToString();
                    GridService.Cols[10].AllowEditing = true;
                    GridService[i + 1, 11] = dt.Rows[i]["Amount"].ToString();
                    GridService[i + 1, 12] = dt.Rows[i]["DiscountPer"].ToString();
                    GridService[i + 1, 13] = dt.Rows[i]["DiscountAmount"].ToString();
                    GridService[i + 1, 14] = dt.Rows[i]["TotalAmount"].ToString();
                    GridService[i + 1, 15] = dt.Rows[i]["TaxPer"].ToString();
                    GridService[i + 1, 16] = dt.Rows[i]["CGSTPer"].ToString();
                    GridService[i + 1, 17] = dt.Rows[i]["CGSTAmount"].ToString();
                    GridService[i + 1, 18] = dt.Rows[i]["SGSTPer"].ToString();
                    GridService[i + 1, 19] = dt.Rows[i]["SGSTAmount"].ToString();
                    GridService[i + 1, 20] = dt.Rows[i]["IGSTPer"].ToString();
                    GridService[i + 1, 21] = dt.Rows[i]["IGSTAmount"].ToString();
                    GridService[i + 1, 22] = dt.Rows[i]["UTGSTPer"].ToString();
                    GridService[i + 1, 23] = dt.Rows[i]["UTGSTAmount"].ToString();
                    GridService[i + 1, 24] = dt.Rows[i]["NetAmount"].ToString();
                    GridService[i + 1, 25] = dt.Rows[i]["Remarks"].ToString();
                    GridService[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GridService[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridService[i + 1, 1]));
                    GridService[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridService[i + 1, 1]));


                    
                }
                        SW.SWRowHeaderNocomp(GridService);
                        SubTotal();


            }
        }

        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sup");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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

        private void txtSuppCode_DoubleClick(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
          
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
        }

        private void CalculateNetTotal()
        {
            Stringcheck();
            Digit();

            if (Convert.ToDouble(TxtGrandTotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                if (txtEdPer.Text != "0.00")
                {
                    Double Edper = Convert.ToDouble(txtEdPer.Text);
                    Double Ed = Edper * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text)) / 100);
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
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) / 100);
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) +
                    Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtTaxTotal.Text) + 
                    Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                TxtNetTotal.Text = NetAmt.ToString("0.00");
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                
            }
            else
            {
                Digit();
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtSupRefDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");      
        }

        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
          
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

                CalculateNetTotal();
                SW.SWNumeric(TxtOtherCharges.Text, e);
        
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

        private void FrmPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
      
                if (e.KeyChar == 13)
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

                CalculateNetTotal();
          
        }

        private void txtSuppCode_Leave(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    lblHelp.Visible = false;
                }
        
        }

        private void txtSuppCode_Enter(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    lblHelp.Visible = true;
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
                    else
                    {
                        if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                        {
                            if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                            {
                                TxtSupRefDt.Text = "";
                                TxtSupRefDt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid Date");

                        }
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

     

       

        private void SubTotal()
        {
            Stringcheck();
            double _Qty, _Rate, _Amount, TotalAmt, AccessTotalAmt, _DisPer, __DisAmount, __TotDisAmount, GST, GST1=0.00, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0; GST = 0.00; _Tax = 0.00; _Net = 0.00; _TotTax = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00;
            int selectedRow = GridService.Row;
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GridService[i + 1, 7]);
                _Rate = Convert.ToDouble(GridService[i + 1, 10]);
                _DisPer = Convert.ToDouble(GridService[i + 1, 12]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                __DisAmount = _Amount * (_DisPer / 100);
          
                GridService[i + 1, 11] = Math.Round(_Amount, 2);
                GridService[i + 1, 13] = Math.Round(__DisAmount, 2);
                GridService[i + 1, 14] = Math.Round((_Amount - __DisAmount), 2);
                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                __TotDisAmount += __DisAmount;

                if (Convert.ToDouble(GridService[i + 1, 15]) > 0.00)
                {

                    if (LState == VState)
                    {
                        GST = Convert.ToDouble(GridService[i + 1, 15]) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = Convert.ToDouble(GridService[i + 1, 15]);
                    }

                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }
                GridService[i + 1, 16] = GST;
                GridService[i + 1, 18] = GST;
                GridService[i + 1, 20] = GST1;
                GridService[i + 1, 17] = ((_Amount - __DisAmount) * GST) / 100;
                GridService[i + 1, 19] = ((_Amount - __DisAmount) * GST) / 100;
                GridService[i + 1, 21] = ((_Amount - __DisAmount) * GST1) / 100;
                SGST = SGST + ((_Amount - __DisAmount) * GST) / 100;
                CGST = CGST + ((_Amount - __DisAmount) * GST) / 100;
                IGST = IGST + ((_Amount - __DisAmount) * GST1) / 100;
                UTGST = 0.00;
                _Tax = Convert.ToDouble(GridService[i + 1, 17]) + Convert.ToDouble(GridService[i + 1, 19]) + Convert.ToDouble(GridService[i + 1, 21]) + Convert.ToDouble(GridService[i + 1, 23]);
                _Net = Math.Round((_Amount - __DisAmount), 2) + _Tax;
                GridService[i + 1, 24] = Math.Round(_Net, 2);
                _TotTax = _TotTax + _Tax;


            }
            GrdTax.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = CGST.ToString();
            }
            if (SGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = SGST.ToString();
            }
            if (IGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = IGST.ToString();
            }
            if (UTGST > 0.00)
            {
                GrdTax.Rows.Add();
                GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                GrdTax[GrdTax.Rows.Count - 1, 2] = UTGST.ToString();
            }
            SW.SWRowHeaderNocomp(GrdTax);
            TxtTaxTotal.Text = _TotTax.ToString("0.00");
            TxtAccessTot.Text = AccessTotalAmt.ToString("0.00");
            TxtGrandTotal.Text = TotalAmt.ToString("0.00");
            TxtDiscountAmt.Text = __TotDisAmount.ToString("0.00");
            CalculateNetTotal();
        }

        private void CmbTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {
       e.Handled = true;
           
        }

        private void TxtPackFwdAmt_Validated(object sender, EventArgs e)
        {

                CalculateNetTotal();
           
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

        private void TxtSupRefNo_Leave(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_POSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtSupRefNo.Clear();
                            TxtSupRefNo.Focus();
                        }
                    }
                }
          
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
            SW.AllowNumeric(TxtFreight, e);

                CalculateNetTotal();          
        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {
                CalculateNetTotal();    
        }
        private void AutoValue()
        {
            txtEdPer.Text = "12";
            TxtCessPer.Text = "2";
            TxtShCessPer.Text = "1";
        }

        private void FrmPOSupplier_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Service PO Amendment");
            SW.SWFormButtonStatus(this, "Exit");        
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
        }

        
        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
         
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
                label5.Visible = false;           
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("AppBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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

            if (BtnSubmit.Text == "&Submit")
            {
                CmbStatus.Text = "Pending";
                CodeGen();
                StrAction = "Save";
                if (TxtEffDate.Text == "")
                {
                    MessageBox.Show("Effective Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEffDate.Focus();
                    return;
                }
                if (textBox5.Text == "")
                {
                    MessageBox.Show("Valid Till should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    textBox5.Focus();
                    return;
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
            if (StrAction == "Approve")
            {
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    return;
                }
            }
            string Status = SW.SWGet_Name("isApproved", "Tbl_ServicePOAmdHd", "AmendServicePoNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
            if (Status == "Y")
            {
                if (SW.ChkReverseData("This Service Purchase Order", "Tbl_ServicePOAmdHd", "AmendServicePoNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text, "", "", "ServicePo Approval"))
                {
                    StrAction = "Update";
                }
                else
                {
                    return;
                }
            }
            string PoNoStatus = "";
            PoNoStatus = SW.SWGet_Name("Status", "Tbl_ServicePOAmdHd", "ServicePoNo", txtPoNo.Text);
            if (PoNoStatus == "Pending")
            {
                if (SW.ChkReverseData("This Service Purchase Order", "Tbl_ServicePOAmdHd", "ServicePoNo", txtPoNo.Text, "", "", "ServicePo Approval"))
                {
                    StrAction = "Update";
                }
                else
                {
                    return;
                }
            }
            if (ChkOpenPo.Checked == true)
            {
                GridService.Tag = "SOOSSOOSNNOOOOOOOOOOOOOOO";
            }
            else
            {
                GridService.Tag = "SOOSSNNSNNNOONOOOOOOOOOOO";
            }
            if (SW.SWFlxGridValidate(GridService))
            {
                if (SW.ValidateForm(this))
                {
                    if (StrAction == "Save")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    if (StrAction == "Update")
                    {
                        string Status1 = SW.SWGet_Name("Status", "Tbl_ServicePOAmdHd", "AmendServicePoNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
                        if (Status1 == "Rejected")
                        {
                            if (MessageBox.Show("Do You Want to Continue ? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    return;
                                }
                            }
                        }
                    }
                    if (StrAction == "Update")
                    {
                        string apprlevel = SW.SWGet_Name("apprlevel", "Tbl_ServicePOAmdHd", "AmendServicePoNo", TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text);
                        if (apprlevel != "1")
                        {
                            MessageBox.Show("This Service Purchase Order '" + TxtLocationCode.Text + TxtPOAmdNo.Text + "/" + TxtAccYr.Text + "' Moved to Approval", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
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


        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GridService.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                CodeGen();
                ChkWithSchedule.Enabled = true;
                GridService.Rows.Count = 2;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                TxtfileUpload.Clear();
                TxtPaymentTerms.SelectedIndex = -1;
                PaymentTerms();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

                TxtSPoNo.Clear();
                txtSLocationName.Clear();
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Choose";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
                txtSSupplierName.ForeColor = Color.Gray;
                txtSSupplierName.Text = "Press F1 For Choose";
                this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
                TxtSPurchaseorderNo.ForeColor = Color.Gray;
                TxtSPurchaseorderNo.Text = "Press F1 For Choose";
                this.TxtSPurchaseorderNo.Leave += new System.EventHandler(this.TxtSPurchaseorderNo_Leave);
                this.TxtSPurchaseorderNo.Enter += new System.EventHandler(this.TxtSPurchaseorderNo_Enter);

                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
                FillGrid1();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtSLocationCode.Focus();
         
        }

        private void FillGrid()
        {
            GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POAmendServiceSelect("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["AmendServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["AmendServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["EmployeeName"].ToString();
                    GridServicePO[i + 1, 7] = Convert.ToString(dt.Rows[i]["ApprovalRemarks"]);
                }
            }
            SW.SWRowHeaderNocomp(GridServicePO);           
        }

        private void FillGrid1()
        {
            GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POAmendServiceSelect("FillGrid1", "", "", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["AmendServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["AmendServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["EmployeeName"].ToString();
                    GridServicePO[i + 1, 7] = Convert.ToString(dt.Rows[i]["ApprovalRemarks"]);
                }
            }
            SW.SWRowHeaderNocomp(GridServicePO);           
        }

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("POSupp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
           
        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {
                if (TxtSPoNo.Text == "Press F1 For Choose")
                {
                    TxtSPoNo.Text = "";
                    TxtSPoNo.ForeColor = Color.Black;
                }          
        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
         
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
         
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {

                if (TxtSPoNo.Text.Length == 0)
                {
                    TxtSPoNo.Text = "Press F1 For Choose";
                    TxtSPoNo.ForeColor = Color.LightGray;
                }
         
        }
        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {

                if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    if (GridServicePO.Rows.Count > 1)
                    {
                        GridService.Rows.Count = 1;
                        //SW.SWCntrlsClear(this);                   
                        StrAction = "Save";
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        txtSLocationCode.ForeColor = Color.Gray;
                        txtSLocationCode.Text = "Press F1 For Choose";
                        this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                        this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
                        txtSSupplierName.ForeColor = Color.Gray;
                        txtSSupplierName.Text = "Press F1 For Choose";
                        this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                        this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);


                        TxtSPurchaseorderNo.ForeColor = Color.Gray;
                        TxtSPurchaseorderNo.Text = "Press F1 For Choose";
                        this.TxtSPurchaseorderNo.Leave += new System.EventHandler(this.TxtSPurchaseorderNo_Leave);
                        this.TxtSPurchaseorderNo.Enter += new System.EventHandler(this.TxtSPurchaseorderNo_Enter);

                        TxtSPoNo.ForeColor = Color.Gray;
                        TxtSPoNo.Text = "Press F1 For Choose";
                        this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                        this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        FillGrid();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                        FillGrid();
                        GridService.Rows.Count = 2;
                    }
                    else
                    {
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FillGrid();
                    }
                 
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridService.Rows.Count = 1;
                      SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GridService.Rows.Count = 2;
                        CodeGen();
                    }
                }
           
        }



        private void TxtSupRefNo_Validated(object sender, EventArgs e)
        {
                if (BtnSubmit.Text == "&Submit")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_POSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtSupRefNo.Clear();
                            TxtSupRefNo.Focus();
                        }
                    }
                }
        }

        private void TxtSupRefDt_Validated(object sender, EventArgs e)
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

        private void TxtOurRefDt_Validated(object sender, EventArgs e)
        {
                //if (TxtOurRefDt.Text != "")
                //{
                //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                //    {
                //        TxtOurRefDt.Text = "";
                //        TxtOurRefDt.Focus();
                //    }
                //}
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
           
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label4.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label4.Visible = false;
               // CodeGen();
            }
        }

        private void FrmPOSupplier_Activated(object sender, EventArgs e)
        {

              //  String Temp = "";
              //  //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
              //  if (Temp == "")
              //  {
              //      MdlAuto.StrUpate = "1";
              //  }
              //  else
              //  {
              //      MdlAuto.StrUpate = "1";
              //  }
              //  String Temp1 = "";
              ////  Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
              //  if (Temp1 == "")
              //  {
              //      MdlAuto.StrDelete = "1";
              //  }
              //  else
              //  {
              //      MdlAuto.StrDelete = "1";
              //  }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {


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
       
        private void TxtTo_Enter(object sender, EventArgs e)
        {
        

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
               

        private void DTP5_Validated(object sender, EventArgs e)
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
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                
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
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");         
        }      
        
        
        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);

        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
          
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }            
        }

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }            
        }

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
 
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);

                }            
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }            
        }

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbFreight_TextChanged(object sender, EventArgs e)
        {
            if (CmbFreight.Text == "To Pay")
            {
                TxtFreight.Visible = true;
            }
            else
            {
                TxtFreight.Visible = false;
            }
        }

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {          
                    //Callsearch("ToLocation");
                    //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    //FrmV.ShowDialog(this);             
          
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label3, lblHelp, 0);
            }
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {
                    //int keyCode = (int)Keys.F1;
                    //if ((int)e.KeyCode == keyCode)
                    //{
                    //    Callsearch("ToLocation");
                    //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    //    FrmV.ShowDialog(this);
                    //}
                    //else
                    //{
                    //    e.SuppressKeyPress = false;
                    //}                
           
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
                    //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    //{
                    //    Callsearch("ToLocation");
                    //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    //    FrmV.ShowDialog(this);
                    //    e.Handled = true;
                    //}             
          
        }               
        private void txtSSupplierName_Enter(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text == "Press F1 For Choose")
            {
                txtSSupplierName.Text = "";
                txtSSupplierName.ForeColor = Color.Black;
            }
        }

        private void txtSSupplierName_Leave(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text.Length == 0)
            {
                txtSSupplierName.Text = "Press F1 For Choose";
                txtSSupplierName.ForeColor = Color.LightGray;
            }
        }

        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Choose")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Black;
            }
        }

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text.Length == 0)
            {
                txtSLocationCode.Text = "Press F1 For Choose";
                txtSLocationCode.ForeColor = Color.LightGray;
            }
        }

        private void txtSSupplierName_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
                }
            }
          else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
          
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        private void SFill()
        {
            GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POAmendServiceSelect("TextChanged", TxtSPoNo.Text, txtSLocationCode.Text, TxtSupCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["AmendServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["AmendServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["EmployeeName"].ToString();
                    GridServicePO[i + 1, 7] = Convert.ToString(dt.Rows[i]["ApprovalRemarks"]);
                }
                SW.SWRowHeaderNocomp(GridServicePO);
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
            if (TxtSPurchaseorderNo.Text == "Press F1 For Choose")
            {
                TxtSPurchaseorderNo.Text = "";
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
            if (TxtSPurchaseorderNo.Text == "")
            {
                TxtSPurchaseorderNo.ForeColor = Color.Gray;
                TxtSPurchaseorderNo.Text = "Press F1 For Choose";
                this.TxtSPurchaseorderNo.Leave += new System.EventHandler(this.TxtSPurchaseorderNo_Leave);
                this.TxtSPurchaseorderNo.Enter += new System.EventHandler(this.TxtSPurchaseorderNo_Enter);
            }


        }

        private void GridService_KeyDown(object sender, KeyEventArgs e)
       {
            int selectedRow = GridService.Row;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    //SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridService.ColSel == 4)
                    {

                        {
                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (GridService.ColSel == 8)
                    {
                        {
                            Callsearch("UOM");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (Convert.ToString(GridService[GridService.Row, GridService.ColSel]) != "")
                {
                    if (e.KeyCode == Keys.F2)
                    {
                        SW.C1RowDelete(GridService);
                        SW.SWRowHeaderNoComp(GridService);
                    }
                }
                else
                {

                }

                if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GridService);
                    SW.SWRowHeaderNoComp(GridService);
                }
                else if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GridService, GridService.Cols.Count, 13);
                    SW.SWRowHeaderNoComp(GridService);
                }


               
           
        }

        private void GridService_Click(object sender, EventArgs e)
        {
            SubTotal();
        }
        private void GridService_Enter(object sender, EventArgs e)
        {

            int selectedRow = GridService.Row;
            if (GridService.ColSel == 4)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        lblhelp1.Visible = true;
                    }
                }
            if (GridService.ColSel == 4 && Convert.ToString(GridService[selectedRow,4]) == "")
                {
                    lblhelp1.Visible = true;
                }
                lblRowIns.Visible = true;
                if (GridService.Rows.Count > 1)
                {
                    lblrowDelete.Visible = true;
                }
                else
                {
                    lblrowDelete.Visible = false;
                }
                SubTotal();
        }

        private void GridService_Leave(object sender, EventArgs e)
        {
                lblhelp1.Visible = false;
                lblhelp2.Visible = false;
                lblRowIns.Visible = false;
                lblrowDelete.Visible = false;
                SubTotal();       
        }

        private void GridService_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridService.ColSel == 4)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                        FrmV.Show(this);
                    }
                }
            if (GridService.ColSel == 8)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                        FrmV.Show(this);
                    }              
            }
            SubTotal();
        }

        private void GridService_Validated(object sender, EventArgs e)
        {           
                SubTotal();           
        }

        private void GridServicePO_Click(object sender, EventArgs e)
        {
            int SelectedRow = GridServicePO.Row;
            if (Convert.ToString(GridServicePO[SelectedRow,1]) != "")
                {
                    if (GridServicePO.ColSel == 8)
                    {
                     SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        //TxtLocationCode.Text = Convert.ToString(GridServicePO[SelectedRow,5]);
                        //TxtLocationName.Text = Convert.ToString(GridServicePO[SelectedRow,6]);
                        string sp = (Convert.ToString(GridServicePO[SelectedRow,1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtPOAmdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYr.Text = sps[1];
                        //txtSuppCode.Text = Convert.ToString(GridServicePO[SelectedRow,3]);
                        //TxtSuppName.Text = Convert.ToString(GridServicePO[SelectedRow, 4]);
                        DisplayHeaderTable(Convert.ToString(GridServicePO[SelectedRow, 1]));
                        DisplayDtTable(Convert.ToString((GridServicePO[SelectedRow, 1])));                    
                 
                        TbCtrlSuppPo.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        ChkWithSchedule.Enabled = true;
                        SW.SWFormButtonStatus(this, "Update");
                        GridServicePO.Col = 1;
                    }
                    else if (GridServicePO.ColSel == 9)
                    {

                        if ((SW.ChkReverseData("This Service Purchase Order Amendment No", "Tbl_ServicePOAmdHd", "AmendServicePoNo", Convert.ToString(GridServicePO[SelectedRow, 1]), "Status", "Approved", " Service Purchase Order Approval")) == false)
                        {
                            return;
                        }
                        //if (SW.ChkReverseData("This Purchase Order No", "Tbl_SupGrnHd", "PurchaseOrdNo", Convert.ToString(GridServicePO[SelectedRow,1]), "", "", "Supplier GRN"))
                        //{
                        //    if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSuppAmdHd", "PoNo", Convert.ToString(GridServicePO[SelectedRow,1]), "", "", "Purchase Order Amendment"))
                        //    {
                        SW.SetFunctionalrights("Purchase", "Service PO Amendment");
                        //if (MdlAuto.StrDelete == "1")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        string apprlevel = SW.SWGet_Name("apprlevel", "Tbl_ServicePOAmdHd", "AmendServicePoNo", Convert.ToString(GridServicePO[SelectedRow, 1]));
                        if (apprlevel != "1")
                        {
                            MessageBox.Show("This Service Purchase Order No '" + Convert.ToString(GridServicePO[SelectedRow, 1]) + "' Moved to Approval", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }


                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            //FrmPOSupplier_Activated("",e);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.POAmendServiceSelect("Delete", Convert.ToString(GridServicePO[SelectedRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "");
                            GridServicePO.Col = 1;
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSPoNo.Clear();
                                FillGrid();
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            if (GridServicePO.Rows.Count > 1)
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                            }
                            else
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = true;
                            }
                            //}
                            //}
                        }

                    }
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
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
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = BL.POAmendServiceSelect("FillGrid1", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        
        }

       

      
        private void FillData(DataTable dt)
        {
            GridServicePO.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["AmendServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["AmendServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["Status"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["EmployeeName"].ToString();
                }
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
            txtSLocationCode.Focus();
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            label5.Visible = true; 
        }

        private void GridService_DoubleClick(object sender, EventArgs e)
        {
            if (GridService.Rows.Count > 1)
            {
                if (GridService.ColSel == 4)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                        FrmV.ShowDialog(this);
                    }
                }
                if (GridService.ColSel == 8)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                        FrmV.ShowDialog(this);
                    }
                }
                SubTotal();
            }
        }

        private void groupBox7_Enter(object sender, EventArgs e)
        {
        }

        private void Edit_Click(object sender, EventArgs e)
        {
        }

        private void TxtFreight_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtFreight);
        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GridService_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GridService.Cols[6].Editor = this.textBox1;
            GridService.Cols[23].Editor = this.textBox2;
            GridService.Cols[10].Editor = this.textBox3;
            GridService.Cols[13].Editor = this.textBox4;
        }
        private void Stringcheck()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridService[i + 1, 6]) == "")
                {
                    GridService[i + 1, 6] = "0.00";
                }

                if (Convert.ToString(GridService[i + 1, 9]) == "")
                {
                    GridService[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 11]) == "")
                {
                    GridService[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 12]) == "")
                {
                    GridService[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 13]) == "")
                {
                    GridService[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 14]) == "")
                {
                    GridService[i + 1, 14] = "0.00";
                }

                if (Convert.ToString(GridService[i + 1, 15]) == "")
                {
                    GridService[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 16]) == "")
                {
                    GridService[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 17]) == "")
                {
                    GridService[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 18]) == "")
                {
                    GridService[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 19]) == "")
                {
                    GridService[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 20]) == "")
                {
                    GridService[i + 1, 20] = "0.00";
                }

                if (Convert.ToString(GridService[i + 1, 21]) == "")
                {
                    GridService[i + 1, 21] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 22]) == "")
                {
                    GridService[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 23]) == "")
                {
                    GridService[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 24]) == "")
                {
                    GridService[i + 1, 24] = "0.00";
                }


            }
        }

        private void GridService_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Approve")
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

        private void GridServicePO_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            
        }

        private void GridServicePO_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GridServicePO);
            GridServicePO.Select(1, 1);
        }
        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Service are" + " " + status + "" + Environment.NewLine;
            string PONo = Environment.NewLine + "PONO :" + " " + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "" + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "CY MYUTEC ANAND PVT. LTD.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "SERVICE PURCHASE ORDER APPROVAL ";
            mail.Body = Msg + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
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

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox4, e);
        }

        
        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            TxtfileUpload.Clear();
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
            if (result == DialogResult.OK) // Test result.
            {
                string file = openFileDialog1.FileName;
                String filename = DialogResult.ToString();
                TxtfileUpload.Text = file;
                FileExtension = Path.GetExtension(TxtfileUpload.Text);


            }
        }
        private void FileCopy1(string filepath)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    string com = TxtLocationCode.Text + TxtPOAmdNo.Text + "[" + TxtAccYr.Text + "]";
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());

                    string fileName = com;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\SupplierPo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\SupplierPo\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            if (sourceFile != destFile)
                            {
                                System.IO.File.Delete(ExsitFile);
                            }
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    if (sourceFile != destFile)
                    {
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

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            if (TxtfileUpload.Text != "")
            {
                try
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtfileUpload.Text));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("File Is Missing", SW.strCompanyName);
                    return;
                }
            }
        }

        private void TxtPaymentTerms_Enter(object sender, EventArgs e)
        {
            PaymentTerms();
        }

        private void txtPoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ServicePODetails");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
            FrmV.ShowDialog(this);    
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtEffDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");   
        }

        private void TxtSPurchaseorderNo_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("POSuppPono");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSPurchaseorderNo_Enter(object sender, EventArgs e)
        {
            if (TxtSPurchaseorderNo.Text == "Press F1 For Choose")
            {
                TxtSPurchaseorderNo.Text = "";
                TxtSPurchaseorderNo.ForeColor = Color.Black;
            }  
        }

        private void TxtSPurchaseorderNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("POSuppPono");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }

        }

        private void TxtSPurchaseorderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("POSuppPono");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAmendServiceGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void TxtSPurchaseorderNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPurchaseorderNo.Text.Length == 0)
            {
                TxtSPurchaseorderNo.Text = "Press F1 For Choose";
                TxtSPurchaseorderNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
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

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            textBox5.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy"); 
        }
            
    }
}