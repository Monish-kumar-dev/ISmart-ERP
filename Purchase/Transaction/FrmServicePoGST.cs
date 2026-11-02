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
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using ZXing;




namespace SWOT_MFG
{
    public partial class FrmServicePoGST : Form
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
        ReportDocument RptOut = new ReportDocument();
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";
        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();        
        int Count = 0;
        String StrAction, ErrorResult, Approveditem;
        int _intIncNo;
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtDataCom = new DataTable();
        DataTable DtAllocateCom = new DataTable();
        DataRow DRowCom = null;
        int PageSize = 10;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string Approve = "";
        String FilePath = "";
        String UplodeFile = "";
        string FileExtension = "";
        string po;
        public FrmServicePoGST(string PoNo = "")
        {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            lblApprovalRemarks.Visible = false;
            TxtApprovalRemarks.Visible = false;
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

            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
            lblAppStatus.Visible = false;
            CmbStatus.Visible = false;
            //lblAppBy.Visible = false;
            //TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(PoNo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                Approve = "1";
                string sp = (Convert.ToString(PoNo));
                string[] sps;
                TbCtrlSuppPo.TabPages.Remove(Edit);
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_ServicePOHd", "ServicePoNo", PoNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                sps = sp.Split("/".ToCharArray());
                txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                TxtAccYr.Text = sps[1];
                DisplayHeaderTable(PoNo);
                DisplayDtTable(PoNo);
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
                ChkPOClose.Enabled = false;
                lblApprovalRemarks.Visible = true;
                TxtApprovalRemarks.Visible = true;

                DtDataCom.Columns.Add(new DataColumn("ServicePoNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCode("Tbl_ServicePOHd", "Inc_No", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    txtPoNo.Text ="PODS"+ Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
        }
        private void check()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                if (ChkOpenPo.Checked == false)
                {
                    GridService.AllowEditing = true;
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
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "displayValue", "Service PO GST");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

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
                //for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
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
                DRow1["docType"] = "1112";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = TxtNetTotal.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1112");
                if (apprNotificationIDVal != "")
                {
                    DRow1["ID"] = apprNotificationIDVal;
                }
                DRow1["CC"] = "";
                // 1102 - as Service PO in C011 Param Details Table
                DRow1["C011_ID"] = "1112";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                //}
                SqlCommand cmd3;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                cmd3 = new SqlCommand("update Tbl_ServicePOHd set ApprovalRemarks='" + TxtApprovalRemarks.Text + "' where ServicePoNo='" + com1.ToString() + "'", con);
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
                        //frmMain_Load("", new EventArgs());
                    }

                    GridService.Rows.Count = 1;
                    GrdTax.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "Service PO GST");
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

                CmbStatus.Text = "Approved";
                InsertTable(StrAction);
            }
        }
        public void Callsearch(string _strOpt)
        {
      
                switch (_strOpt)
                {
                    case "POSupp":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOPOSUPP", "POSupp", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;

                   
                    case "SLocation":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;

                   
                    case "SSupplier":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    

                       case "Sup":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOSUP", "Sup", "", "", "", "", "", "", "", "", "");
                        break;
        
                       case "InspBy":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                        break;

                       case "UOM":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOUOM", "UOM", "", "", "", "", "", "", "", "", "");
                        break;
                       case "VendorItemMap":

                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOVENDORITEMMAP", "VendorItemMap", "", "", "", "", "", "", "", "", "");
                        break;
                       case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                       case "ExciseTax":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOEXCISETAX", "ExciseTax", "", "", "", "", "", "", "", "", "");
                        break;

                       case "ToLocation":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOTOLOCATION", "ToLocation", "", "", "", "", "", "", "", "", "");
                        break;

                       case "ItemCode":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOTOITEMCO", "ItemCode", "", "", "", "", "", "", "", "", "");
                        break;
                             case "Scpobudget":
                        String Month = Convert.ToDateTime(TxtPoDate.Text).ToString("MMM");
                        SW.SWComSearch("PurchaseCallSearch", "SCPOBUDGET", "Scpobudget", TxtDepartCode.Text, Month, "", "", "", "", "", "", "");
                        break;
                       case "Department":
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                        break;

 
                }
         
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            CmbStatus.Text = "Pending";
            if (Approve != "1")
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNocomp(GridService);
                SW.SWRowHeaderNocomp(GridServicePO);
                SW.SetFunctionalrights("Purchase", "Service PO GST");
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
                GridService.Cols[5].Editor = this.textBox1;
                GridService.Cols[12].Editor = this.textBox2;
                GridService.Cols[9].Editor = this.textBox3;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbStatus.Text = "Pending";
            }

            DtDataCom.Columns.Add(new DataColumn("ServicePoNo", typeof(string)));
            DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
            DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
            DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));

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
                 string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

                 DataRow DRow = null;
                 DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                 DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
                 DtData.Columns.Add(new DataColumn("ServicePoNo", typeof(string)));
                 DtData.Columns.Add(new DataColumn("ServiceCode", typeof(string)));

                 DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
                 DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                 DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
                 DtData.Columns.Add(new DataColumn("Amount", typeof(string)));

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
                 DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                 DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
                 DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
                 DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));

                 Approveditem = "";
                 for (int i = 1; i < GridService.Rows.Count; i++)
                 {
                     if (Convert.ToString(GridService[i, 1]) != "" || Convert.ToString(GridService[i, 3]) != "")
                     {
                         DRow = DtData.NewRow();
                         DRow["ItemCode"] = Convert.ToString(GridService[i, 1]);
                         DRow["ServicePoNo"] = Convert.ToString(com);
                         DRow["ServiceCode"] = Convert.ToString(GridService[i, 3]);
                         DRow["OrdQty"] = Convert.ToString(GridService[i, 5]);
                         DRow["UOM"] = Convert.ToString(GridService[i, 6]);
                         DRow["Rate"] = Convert.ToString(GridService[i, 7]);
                         DRow["Amount"] = Convert.ToString(GridService[i, 8]);

                         DRow["TaxPer"] = Convert.ToString(GridService[i, 12]);
                         DRow["CGSTPer"] = Convert.ToString(GridService[i, 13]);
                         DRow["CGSTAmount"] = Convert.ToString(GridService[i, 14]);
                         DRow["SGSTPer"] = Convert.ToString(GridService[i, 15]);
                         DRow["SGSTAmount"] = Convert.ToString(GridService[i, 16]);
                         DRow["IGSTPer"] = Convert.ToString(GridService[i, 17]);
                         DRow["IGSTAmount"] = Convert.ToString(GridService[i, 18]);
                         DRow["UTGSTPer"] = Convert.ToString(GridService[i, 19]);
                         DRow["UTGSTAmount"] = Convert.ToString(GridService[i, 20]);
                         DRow["NetAmount"] = Convert.ToString(GridService[i, 21]);

                         DRow["DiscountPer"] = Convert.ToString(GridService[i, 9]);
                         DRow["DiscountAmount"] = Convert.ToString(GridService[i, 10]);
                         DRow["TotalAmount"] = Convert.ToString(GridService[i, 11]);


                         DRow["Remarks"] = Convert.ToString(GridService[i, 22]);
                         DRow["SINO"] = Convert.ToInt32(i);
                         string ServiceName = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", Convert.ToString(GridService[i, 3]));
                         Approveditem = Approveditem + "Service " + " " + i + ":" + " " + Convert.ToString(GridService[i, 3]) + "  " + "----> " + ServiceName + Environment.NewLine;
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

                 DtAllocatesch = DtData1;
                 DtAllocateCom = DtDataCom;

                 DtInsert = BL.POServiceHd(com.ToString(), TxtAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text, TxtOurRefDt.Text,
                 sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text,
                 TxtSTPer.Text, TxtSTAmt.Text, CmbSTType.Text, TxtOtherCharges.Text, TxtPaymentTerms.Text, SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text,
                 TxtRoundAmt.Text, TxtRemarks.Text, txtPoNo.Text.Substring(4), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(), TxtInspBy.Text, TxtAppBy.Text,
                 TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text),
                 txtDeliveryCode.Text, CmbStatus.Text, TxtDiscountAmt.Text, TxtBudgetCode.Text, TxtDepartCode.Text, TxtBudjName.Text, TxtDurationofwrk.Text, textBox4.Text, textBox5.Text, DtAllocateCom);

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
                     if (MessageBox.Show("Do you want Print the Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                     {
                         FrmRptView frmrep1 = new FrmRptView("Reports//ServicePoTrans.rpt", ("({Tbl_ServicePOHd.ServicePoNo} = '") + com + "')", "Bt", "", "", 0, "");
                         frmrep1.Show();
                     }

                     if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Service PO GST", "", "", ""))
                     {
                         if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                         {
                             LoadReport();
                         }
                     }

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
                         SW.SetFunctionalrights("Purchase", "Service PO GST");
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
                     SW.SetFunctionalrights("Purchase", "Service PO GST");
                     SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                     StrAction = "Save";
                     SW.SWFormButtonStatus(this, "Save");
                     TxtLocationCode.Focus();
                     FillGrid();
                     CodeGen();
                     ChkWithSchedule.Enabled = true;
                     GridService.Rows.Count = 2;
                     GrdTax.Rows.Count = 1; 
                     GrdTax.Rows.Count = 2;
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

                    case "Department":
                        TxtDepartCode.Text = FrmViewNew.listvar;
                        TxtDepartName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Scpobudget":
                        TxtBudgetCode.Text = FrmViewNew.listvar;
                        TxtBudjName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SSupplier":
                        TxtSupCode.Text = FrmViewNew.listvar;
                        txtSSupplierName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "SLocation":
                        txtSLocationCode.Text = FrmViewNew.listvar;
                        txtSLocationName.Text = FrmViewNew.ListSubVar;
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

                        MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        
                        if (TxtSupCode.Text != "")
                        {

                          MdlAuto. VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSupCode.Text);
                        }
                        //txtSuppCode.Focus(); 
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
                        
                        TxtSupRefNo.Focus();
                        if (TxtLocationCode.Text != "")
                        {
                         MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (txtSuppCode.Text != "")
                            {
                                MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                            }
                         if (string.IsNullOrEmpty(MdlAuto.LState) || string.IsNullOrEmpty(MdlAuto.VState))
                         {
                              SWOT_MFG.FrmGSTPopUp FrmV = new SWOT_MFG.FrmGSTPopUp();
                              FrmV.ShowDialog(this);
                         }
                        
                        break;                   

                    case "VendorItemMap":                     

                        int RowCount = GridService.Rows.Count;                      
                        if ((GridService.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;                                

                                GridService[RowCount - 1,3] = FrmViewNew.listvar;
                               GridService[RowCount - 1,4]  = FrmViewNew.ListSubVar;                                                                   
                            }
                            else
                            {
                                MessageBox.Show("This ItemCode are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        else
                        {
                            int selectedRow = GridService.Row;
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;

                                GridService[selectedRow, 3] = FrmViewNew.listvar;
                                GridService[selectedRow, 4] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This ItemCode are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        break;

                    case "ItemCode":

                        int RowCountNew = GridService.Rows.Count;
                        if ((GridService.Row + 1) == RowCountNew)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;

                                GridService[RowCount - 1, 1] = FrmViewNew.listvar;
                                GridService[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This ItemCode are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        else
                        {
                            int selectedRow = GridService.Row;
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridService.Rows.Count;

                                GridService[selectedRow, 1] = FrmViewNew.listvar;
                                GridService[selectedRow, 2] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This ItemCode are Already Exist", SW.strCompanyName);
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
                        GridService[Selectrow,6] = FrmViewNew.listvar;
                        break;
                    case "AppBy":
                        TxtAppBy.Text = FrmViewNew.ListSubVar;
                        break;                   

                    case"ExciseTax":
                    txtExcisetaxCode.Text=FrmViewNew.listvar;
                    txtExciseTaxName.Text=FrmViewNew.ListSubVar;
                    DataTable dt = dt = BL.POServiceSelect("ExciseTaxValue", txtExcisetaxCode.Text, "", "", "", "", "", "", "", "");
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
                dt = BL.POServiceSelect("SelectHd", po, "", "","","","","","","");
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
                    txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                    txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                    txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                    txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                    CmbFreight.Text = SW.ComboboxEdit(dt.Rows[0]["FrieghtType"].ToString());
                    TxtDiscountAmt.Text = dt.Rows[0]["DiscountAmount"].ToString();
                    ChkWithSchedule.Enabled = false;
                    if (TxtLocationCode.Text != "")
                    {
                        MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtSuppCode.Text != "")
                    {
                        MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    }
                    TxtBudgetCode.Text = dt.Rows[0]["BudgetCode"].ToString();
                    TxtBudjName.Text = SW.SWGet_Name("AccName", "Tbl_BudgetProposalDt", "AccCode", dt.Rows[0]["BudgetCode"].ToString());
                    TxtDepartCode.Text = dt.Rows[0]["Department"].ToString();
                    TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                    TxtDurationofwrk.Text = dt.Rows[0]["DurationOfWork"].ToString();
                    if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                    {
                        textBox4.Text = "";
                    }
                    else
                    {
                        textBox4.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                    {
                        textBox5.Text = "";
                    }
                    else
                    {
                        textBox5.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                    }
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

            DataTable dt = BL.POServiceSelect("SelectDt", po, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridService.Rows.Add();
                    GridService[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GridService[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridService[i + 1, 1]));
                    GridService[i + 1, 3] = dt.Rows[i]["ServiceCode"].ToString();
                    GridService[i + 1, 4] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", Convert.ToString(GridService[i + 1, 3]));
                    GridService[i + 1, 5] = dt.Rows[i]["OrdQty"].ToString();
                    GridService[i + 1, 6] = dt.Rows[i]["UOM"].ToString();
                    GridService[i + 1, 7] = dt.Rows[i]["Rate"].ToString();
                    GridService[i + 1, 8] = dt.Rows[i]["Amount"].ToString();
                    GridService[i + 1, 9] = dt.Rows[i]["DiscountPer"].ToString();
                    GridService[i + 1, 10] = dt.Rows[i]["DiscountAmount"].ToString();
                    GridService[i + 1, 11] = dt.Rows[i]["TotalAmount"].ToString();


                    GridService[i + 1, 12] = dt.Rows[i]["TaxPer"].ToString();
                    GridService[i + 1, 13] = dt.Rows[i]["CGSTPer"].ToString();
                    GridService[i + 1, 14] = dt.Rows[i]["CGSTAmount"].ToString();
                    GridService[i + 1, 15] = dt.Rows[i]["SGSTPer"].ToString();
                    GridService[i + 1, 16] = dt.Rows[i]["SGSTAmount"].ToString();
                    GridService[i + 1, 17] = dt.Rows[i]["IGSTPer"].ToString();
                    GridService[i + 1, 18] = dt.Rows[i]["IGSTAmount"].ToString();
                    GridService[i + 1, 19] = dt.Rows[i]["UTGSTPer"].ToString();
                    GridService[i + 1, 20] = dt.Rows[i]["UTGSTAmount"].ToString();
                    GridService[i + 1, 21] = dt.Rows[i]["NetAmount"].ToString();

                    GridService[i + 1, 22] = dt.Rows[i]["Remarks"].ToString();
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) +
                    Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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

     

       

        private void SubTotal()
        {
            Stringcheck();
            //double _Qty, _Rate, _Amount, TotalAmt, AccessTotalAmt;
            //_Amount = 0; TotalAmt = 0; AccessTotalAmt = 0;
            //int selectedRow = GridService.Row;
            //for (int i = 0; i < GridService.Rows.Count - 1; i++)
            //{
            //    _Qty = Convert.ToDouble(GridService[i + 1, 3]);
            //    _Rate = Convert.ToDouble(GridService[i + 1, 5]);
            //    _Amount = Convert.ToDouble(_Qty * _Rate);
              
            //    TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
            //    GridService[i + 1, 6] = Convert.ToDouble(_Amount);
            //}
            //TxtAccessTot.Text = (AccessTotalAmt.ToString());
            //TxtGrandTotal.Text = (TotalAmt.ToString());
            //
            double _Qty, _Rate, _Amount, TotalAmt, AccessTotalAmt, _DisPer, __DisAmount, __TotDisAmount, GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0;
            _Tax = 0.00; _Net = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00; GST = 0.00; _TotTax = 0.00; GST1 = 0.00;
            int selectedRow = GridService.Row;
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GridService[i + 1, 5]);
                _Rate = Convert.ToDouble(GridService[i + 1, 7]);
                _DisPer = Convert.ToDouble(GridService[i + 1, 9]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                __DisAmount = _Amount * (_DisPer / 100);
                GridService[i + 1, 8] = Math.Round(_Amount, 2);
                GridService[i + 1, 10] = Math.Round(__DisAmount, 2);
                GridService[i + 1, 11] = Math.Round((_Amount - __DisAmount), 2);
                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                __TotDisAmount += __DisAmount;


                if (Convert.ToDouble(GridService[i + 1, 12]) > 0.00)
                {
                    if (MdlAuto.LState == MdlAuto.VState)
                    {
                        GST = Convert.ToDouble(GridService[i + 1, 12]) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST1 = Convert.ToDouble(GridService[i + 1, 12]);
                        GST = 0.00;
                    }
                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }
                GridService[i + 1, 13] = GST;
                GridService[i + 1, 15] = GST;
                GridService[i + 1, 17] = GST1;
                GridService[i + 1, 14] = ((_Amount - __DisAmount) * GST) / 100;
                GridService[i + 1, 16] = ((_Amount - __DisAmount) * GST) / 100;
                GridService[i + 1, 18] = ((_Amount - __DisAmount) * GST1) / 100;
                CGST = CGST + ((_Amount - __DisAmount) * GST) / 100;
                SGST = SGST + ((_Amount - __DisAmount) * GST) / 100;
                IGST = IGST + ((_Amount - __DisAmount) * GST1) / 100;
                UTGST = 0.00;

                _Tax = Convert.ToDouble(GridService[i + 1, 14]) + Convert.ToDouble(GridService[i + 1, 16]) + Convert.ToDouble(GridService[i + 1, 18]) + Convert.ToDouble(GridService[i + 1, 20]);
                _Net = Math.Round((_Amount), 2) + _Tax;
                GridService[i + 1, 21] = Math.Round(_Net, 2);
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
            GrdTax[0, 0] = "Sl No";
            SW.SWRowHeaderNocomp(GrdTax);
            TxtTaxTotal.Text = _TotTax.ToString();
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
                SW.SetFunctionalrights("Purchase", "Service PO GST");
               // SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");        
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                FrmV.ShowDialog(this);
        }

        
        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }           
        }
        private bool Budget()
        {
            bool ChkBudgetAmt = true;
            DataTable DS = new DataTable();
            String Month = Convert.ToDateTime(TxtPoDate.Text).ToString("MMM");
            DS = BL.SelectOpe(TxtBudgetCode.Text, "", "", Month, "", MdlAuto.StrAccYear, "BudgetCode", "", CurrentPageIndex.ToString(), CmbPageSize.Text, "");
            if (DS.Rows.Count > 0)
            {
                String BudgetAmt = ""; Double BudgetAmtS = 0;
                Double SubTotalCost = 0;
                SubTotalCost = Convert.ToDouble(TxtGrandTotal.Text);
                BudgetAmt = DS.Rows[0]["Amount"].ToString();
                BudgetAmtS = Convert.ToDouble(BudgetAmt);
                if (BudgetAmtS > 0)
                {
                    if (BudgetAmtS < SubTotalCost)
                    {

                        MessageBox.Show("ServicePO Amount Should not be greater Than BUDGET AMOUNT... " + "Available BUDGET Amount " + BudgetAmtS + " " + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                    if (StrAction == "Save")
                    {
                        //if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
                        //{
                            if (ChkOpenPo.Checked == true)
                            {
                                GridService.Tag = "OOSSOSOOOOOOOOOOOOOOOO";
                            }
                            else
                            {
                                GridService.Tag = "OOSSNSNNOONOOOOOOOOOOO";
                            }
                        //}
                    }
                    if (textBox4.Text == "")
                    {
                        MessageBox.Show("Valid Till should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        textBox4.Focus();
                        return ;
                    }
                    if (textBox5.Text == "")
                    {
                        MessageBox.Show("Effective Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                else
                {
                    StrAction = "Update";
                    if (StrAction == "Update")
                    {

                        if (ChkOpenPo.Checked == true)
                        {
                            GridService.Tag = "OOSSOSOOOOOOOOOOOOOOOO";
                        }
                        else
                        {
                            GridService.Tag = "OOSSNSNNOONOOOOOOOOOOO";
                        }
                    }
                }
                if (Budget() == false)
                {
                    return;
                }
                if (StrAction == "Approve")
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        return;
                    }
                }
               
                //if (txtSuppCode.Text == "")
                //{
                //    MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    txtSuppCode.Focus();
                //}
                //else
                //{
                    if (SW.SWFlxGridValidate(GridService))
                    {
                        //string Status = SW.SWGet_Name("Status", "Tbl_ServicePOHd", "ServicePoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                        //if (Status == "Approved")
                        //{
                        //    if (SW.ChkReverseData("This Service  Purchase Order ", "Tbl_ServicePOHd", "ServicePoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "Service Purchase Order   Approval"))
                        //    {
                        //        StrAction = "Update";
                        //    }
                        //    else
                        //    {
                        //        return;
                        //    }
                        //}
                        string Status = SW.SWGet_Name("isApproved", "Tbl_ServicePOHd", "ServicePoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                        if (Status == "Y")
                        {
                            if (SW.ChkReverseData("This Service Purchase Order", "Tbl_ServicePOHd", "ServicePoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "ServicePo Approval"))
                            {
                                StrAction = "Update";
                            }
                            else
                            {
                                return;
                            }
                        }
                        for (int i = 0; i < GridService.Rows.Count - 1; i++)
                            {
                                Count = 0;
                                for (int j = 0; j < GridService.Cols.Count; j++)
                                {
                                    if (Convert.ToString(GridService[i, j]) == "" || Convert.ToString(GridService[i, j]) == "" || Convert.ToString(GridService[i, j]) == "" || Convert.ToString(GridService[i, j]) == "")
                                    {
                                        Count++;
                                        if (GridService.Cols.Count == Count)
                                        {
                                            MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                            GridService.Focus();
                                           // GridPOSupplier.CurrentCell = GridPOSupplier.Rows[i].Cells[0];
                                            return;
                                        }

                                    }
                                //}
                            }

                            if (SW.ValidateForm(this))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }
                        //}
                    }
                }
           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Service PO GST");
                      StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GridService.Rows.Count = 1;   
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    CodeGen();
                    GrdTax.Rows.Count = 1;
                    GrdTax.Rows.Count = 2;
                    ChkWithSchedule.Enabled = true;
                    GridService.Rows.Count = 2;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                  
                   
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
           // GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POServiceSelect("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                GridServicePO.DataSource = dt;
                SW.SWRowHeaderNocomp(GridServicePO);
            }
            else
            {
                GridServicePO.DataSource = dt;
                GridServicePO.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridServicePO[i+1,1] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i+1, 2] = Convert.ToDateTime(dt.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["PartyName"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["LocationCode"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["LocationName"].ToString();
                }*/
            
            
        }

        private void FillGrid1()
        {
            //GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POServiceSelect("FillGrid1", "", "", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                GridServicePO.DataSource = dt;
                SW.SWRowHeaderNocomp(GridServicePO);
            }
            else
            {
                GridServicePO.DataSource = dt;
                GridServicePO.Refresh();
            }
                /*for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["PartyName"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["LocationCode"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["LocationName"].ToString();
                }*/
            
            
        }

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("POSupp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                       // TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                        FillGrid();
                        GridService.Rows.Count = 2;
                    }
                    else
                    {
                        //TxtPageNo.Text = "1";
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
                if (TxtOurRefDt.Text != "")
                {
                    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                    {
                        TxtOurRefDt.Text = "";
                        TxtOurRefDt.Focus();
                    }
                }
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
              //  Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                FrmV.ShowDialog(this);

        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                FrmV.ShowDialog(this);
          
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.ShowDialog(this);
                }            
        }

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.ShowDialog(this);

                }            
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.ShowDialog(this);             
          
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }             
          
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
            //GridServicePO.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.POServiceSelect("TextChanged", TxtSPoNo.Text, txtSLocationCode.Text, TxtSupCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear,"","","");
            if (dt.Rows.Count > 0)
            {
                GridServicePO.DataSource = dt;
                SW.SWRowHeaderNocomp(GridServicePO);
              /*  for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 4] = dt.Rows[i]["PartyName"].ToString();
                    GridServicePO[i + 1, 5] = dt.Rows[i]["LocationCode"].ToString();
                    GridServicePO[i + 1, 6] = dt.Rows[i]["LocationName"].ToString();
                }
                SW.SWRowHeaderNocomp(GridServicePO);
               * */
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


        }

        private void GridService_KeyDown(object sender, KeyEventArgs e)
       {
           if (ChkOpenPo.Checked == true)
           {
               GridService.Tag = "OOSSOSOOOOOOOOOOOOOOOO";
           }
           else
           {
               GridService.Tag = "OOSSNSNNOONOOOOOOOOOOO";
           }
            int selectedRow = GridService.Row;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    //SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridService.ColSel == 3)
                    {

                        {
                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (GridService.ColSel == 6)
                    {
                        {
                            Callsearch("UOM");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                            FrmV.ShowDialog(this);
                        }
                    }

                    else if (GridService.ColSel == 1)
                    {
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
            check();
            int selectedRow = GridService.Row;
            if (GridService.ColSel == 3)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        lblhelp1.Visible = true;
                    }
                }
            if (GridService.ColSel == 3 && Convert.ToString(GridService[selectedRow,3]) == "")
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
                check();
                lblhelp1.Visible = false;
                lblhelp2.Visible = false;
                lblRowIns.Visible = false;
                lblrowDelete.Visible = false;
                SubTotal();       
        }

        private void GridService_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (ChkOpenPo.Checked == true)
            {
                GridService.Tag = "OOSSOSOOOOOOOOOOOOOOOO";
            }
            else
            {
                GridService.Tag = "OOSSNSNNOONOOOOOOOOOOO";
            }
            if (GridService.ColSel == 3)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("VendorItemMap");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.Show(this);
                }
            }
            if (GridService.ColSel == 6)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                    FrmV.Show(this);
                }
            }
            if (GridService.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
            if (GridServicePO.MouseRow > 0)
            {
                int SelectedRow = GridServicePO.Row;
                if (Convert.ToString(GridServicePO[SelectedRow, 1]) != "")
                {
                    if (GridServicePO.ColSel == 7)
                    {
                        SW.SetFunctionalrights("Purchase", "Service PO GST");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GridServicePO[SelectedRow, 5]);
                        TxtLocationName.Text = Convert.ToString(GridServicePO[SelectedRow, 6]);
                        string sp = (Convert.ToString(GridServicePO[SelectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYr.Text = sps[1];
                        txtSuppCode.Text = Convert.ToString(GridServicePO[SelectedRow, 3]);
                        TxtSuppName.Text = Convert.ToString(GridServicePO[SelectedRow, 4]);
                        DisplayHeaderTable(Convert.ToString(GridServicePO[SelectedRow, 1]));
                        DisplayDtTable(Convert.ToString((GridServicePO[SelectedRow, 1])));
                        DisplayExcelTableCom(Convert.ToString((GridServicePO[SelectedRow, 1]))); 

                        TbCtrlSuppPo.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        ChkWithSchedule.Enabled = true;
                        SW.SWFormButtonStatus(this, "Update");
                        GridServicePO.Col = 1;
                    }
                    else if (GridServicePO.ColSel == 8)
                    {

                        if ((SW.ChkReverseData("This Service Purchase Order   No", "Tbl_ServicePOHd", "ServicePoNo", Convert.ToString(GridServicePO[SelectedRow, 1]), "Status", "Approved", " Service Purchase Order Approval")) == false)
                        {
                            return;
                        }
                        //if (SW.ChkReverseData("This Purchase Order No", "Tbl_SupGrnHd", "PurchaseOrdNo", Convert.ToString(GridServicePO[SelectedRow,1]), "", "", "Supplier GRN"))
                        //{
                        //    if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSuppAmdHd", "PoNo", Convert.ToString(GridServicePO[SelectedRow,1]), "", "", "Purchase Order Amendment"))
                        //    {
                        SW.SetFunctionalrights("Purchase", "Service PO GST");
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                //FrmPOSupplier_Activated("",e);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.POServiceSelect("Delete", Convert.ToString(GridServicePO[SelectedRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "");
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
            DataTable dt = BL.POServiceSelect("FillGrid1", "", "", "", "", "", MdlAuto.StrAccYear,"","","");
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
                    GridServicePO[i + 1, 1] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupCode"].ToString()); 
                    GridServicePO[i + 1, 5] = dt.Rows[i]["LocationCode"].ToString();
                    GridServicePO[i + 1, 6] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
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
                if (GridService.ColSel == 3)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                        FrmV.ShowDialog(this);
                    }
                }
                if (GridService.ColSel == 6)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                        FrmV.ShowDialog(this);
                    }
                }

                if (GridService.ColSel == 1)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
            GridService.Cols[5].Editor = this.textBox1;
            GridService.Cols[12].Editor = this.textBox2;
            GridService.Cols[9].Editor = this.textBox3;
        }
        private void Stringcheck()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridService[i + 1, 5]) == "")
                {
                    GridService[i + 1, 5] = "0.00";
                }

                if (Convert.ToString(GridService[i + 1, 7]) == "")
                {
                    GridService[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 8]) == "")
                {
                    GridService[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 9]) == "")
                {
                    GridService[i + 1, 9] = "0.00";
                }
                //if (Convert.ToString(GridService[i + 1, 8]) == "")
                //{
                //    GridService[i + 1, 8] = "0.00";
                //}
                //if (Convert.ToString(GridService[i + 1, 9]) == "")
                //{
                //    GridService[i + 1, 9] = "0.00";
                //}
            }
        }

        private void GridService_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
            int selectedRow = GridService.Row;
            if (GridService.ColSel == 12)
            {
                if (Convert.ToDouble(GridService[selectedRow, 12]) > 100)
                {
                    MessageBox.Show("Tax Percentage should not be greater then 100:", SW.strCompanyName);
                    GridService[selectedRow, 12] = "0.00";
                }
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

        private void GridServicePO_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            
        }

        private void GridServicePO_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GridServicePO);
            GridServicePO.Select(1, 1);
        }
        //private void LoadReport(string status)
        //{

        //    string ToEmail = "Balaji.g@swottech.in";
        //    string FromEmail = "Sivalingam.m@swottech.in";
        //    MailMessage mail = new MailMessage();
        //    SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
        //    string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Service are" + " " + status + "" + Environment.NewLine;
        //    string PONo = Environment.NewLine + "PONO :" + " " + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "" + Environment.NewLine;
        //    string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;
        //    string Msg1 = Environment.NewLine + Approveditem;
        //    string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
        //    mail = new MailMessage(FromEmail, ToEmail);
        //    mail.Subject = "SERVICE PURCHASE ORDER APPROVAL ";
        //    mail.Body = Msg + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
        //    if (PreparedByEmail != "")
        //    {
        //        mail.CC.Add(PreparedByEmail);
        //    }
        //    if (ApprovedByEmail != "")
        //    {
        //        mail.CC.Add(ApprovedByEmail);
        //    }
        //    if (RequstedByEmail != "")
        //    {
        //        mail.CC.Add(RequstedByEmail);
        //    }
        //    mail.CC.Add("Sivalingam.m@swottech.in");
        //    SmtpServer.Port = 587;
        //    SmtpServer.Credentials = new System.Net.NetworkCredential("Sivalingam.m@swottech.in", "lingamsiva");
        //    SmtpServer.EnableSsl = false;
        //    SmtpServer.Send(mail);
        //    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        //}

        private void GridService_EnterCell(object sender, EventArgs e)
        {
            check();
        }

        private void GridService_LeaveCell(object sender, EventArgs e)
        {
            check();
        }

        private void ChkOpenPo_CheckedChanged(object sender, EventArgs e)
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                if (ChkOpenPo.Checked == true)
                {
                    GridService[i + 1, 5] = "1.00";
                    GridService.Cols[5].AllowEditing = false;
                    GridService.Cols[7].AllowEditing = true;
                }
                else if (ChkOpenPo.Checked == false)
                {
                    GridService.AllowEditing = true;
                    GridService[i + 1, 5] = "0.00";
                }
            }
           
        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            } 
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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

        private void TxtBudgetCode_DoubleClick(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Scpobudget");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServicePoGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }      
        }
        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\ServicePoTrans.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_ServicePOHd.ServicePoNo} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Service PO GST", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Service PO GST";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));
                   
                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            textBox5.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            textBox4.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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
                    if ((DataTab.Rows[inti]["ServicePoNo"].ToString() == TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text))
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

        private void FlexCommonAttach_Click(object sender, EventArgs e)
        {
            //int selectedRow = FlexCommonAttach.Row;
            //if (FlexCommonAttach.ColSel == 2)
            //{

            //    DialogResult result = openFileDialog1.ShowDialog();
            //    if (result == DialogResult.OK)
            //    {
            //        string file = openFileDialog1.FileName;
            //        String filename = DialogResult.ToString();
            //        FlexCommonAttach[selectedRow, 4] = file;
            //        FileExtension = Path.GetExtension(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
            //    }
            //}


                  int selectedRow = FlexCommonAttach.Row;
                 
                  if (FlexCommonAttach.ColSel == 2)
                  {
                      using (OpenFileDialog openFileDialog = new OpenFileDialog())
                      {
                          openFileDialog.Title = "Select File";
                          openFileDialog.Filter = "All Files (*.*)|*.*";
                 
                          if (openFileDialog.ShowDialog() == DialogResult.OK)
                          {
                              string file = openFileDialog.FileName;
                 
                              FlexCommonAttach[selectedRow, 4] = file;
                              FileExtension = Path.GetExtension(file);
                          }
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
                            string File = Path.GetFileName(ExsitFile);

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
                            string File = Path.GetFileName(ExsitFile);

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
                        string File = Path.GetFileName(ExsitFile);

                        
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
                        if ((DtDataCom.Rows[j - 1]["PoNo"].ToString() == TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text))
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
                string item = txtSuppCode.Text + "-" + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "-" + Drawingno + "-" + i;
                FileCopy(Path, item);
                FlexCommonAttach[i, 4] = Convert.ToString(UplodeFile);
            }
            InnerDataDelEcxelCom(DtDataCom);
            for (int j = 1; j < FlexCommonAttach.Rows.Count; j++)
            {
                DRowCom = DtDataCom.NewRow();
                DRowCom["ServicePoNo"] = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                DRowCom["FielPath"] = Convert.ToString(FlexCommonAttach[j, 4]);
                DRowCom["DocNo"] = Convert.ToString(FlexCommonAttach[j, 1]);
                DRowCom["SINO"] = Convert.ToInt32(j);
                DtDataCom.Rows.Add(DRowCom);
                DtAllocateCom = DtDataCom;
            }
           
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
        
        }

        private void BtnComm_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
            FlexCommonAttach.Rows.Count = 1;
        }

        public void DisplayExcelTableCom(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexCommonAttach.Rows.Count = 1;
                //DtDataCom = BL.POSupplierSelect("SelectExcelCom", po, "", "", "", "", "", "", "", "", "", TxtSItemCode.Text);
                DtDataCom = BL.POServiceSelect("SelectExcelCom", po, "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

            
    }
}