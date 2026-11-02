using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
namespace SWOT_MFG
{
    public partial class FrmPOSupplier : Form
    {
        //Ismart Enterprise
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
        List<string> ItemList = new List<string>();
        int Count = 0;
        String StrAction, ErrorResult, TmpInc, ShowRecord, Approveditem;
        int _intIncNo;
       
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "";
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataRow DRow1 = null;
        // int PageSize = 10;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string Approve = "";
        string po;
        private int POClose = 15;
        public FrmPOSupplier(string PoNo = "")
        {
            InitializeComponent();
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
            lblAppBy.Visible = false;
            TxtApprovedBy.Visible = false;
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
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_POSupplierHd", "PoNo", PoNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                sps = sp.Split("/".ToCharArray());
                txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                TxtAccYr.Text = sps[1];
                DisplayHeaderTable(PoNo);
                DisplayDtTable(PoNo);
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                lblAppStatus.Visible = true;
                CmbStatus.Visible = true;
                lblAppBy.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                CmbPOType.Text = SW.SWGet_Name("POType", "Tbl_POSupplierHd", "PoNo", PoNo);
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "" && CmbPOType.Text != "Select")
                {
                    TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_POSupplierHd", "Inc_No", "LocationCode", TxtLocationCode.Text, "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "POType", CmbPOType.Text);

                    TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    if (CmbPOType.Text == "DOMESTIC")
                    {
                        txtPoNo.Text = "PODM" + TmpInc;
                    }
                    else if (CmbPOType.Text == "ASSET")
                    {
                        txtPoNo.Text = "POAS" + TmpInc;
                    }
                    if (CmbPOType.Text == "IMPORT")
                    {
                        txtPoNo.Text = "POIM" + TmpInc;
                        txtCurrencyCode.Focus();
                    }
                    TxtIncPO.Text = TmpInc;
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            if (TxtPreparedByCode.Text.Trim() == "")
            {
                TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
            }
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "POSupp":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPOSUPP", "POSupp", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text,TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text, "", "");
                    break;

                case "SLocation":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text,"", "");
                    break;
                case "SSupplier":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, txtSLocationCode.Text, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text, "", "");
                    break;
                case "Sup":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSUP", "Sup", "", "", "", "", "", "", "", "", "");
                    break;
                case "PurInd":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPURIND", "PurInd", "",txtSuppCode.Text, "", "", "", "", "", "", "");
                    break;
                case "InspBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "AppBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERAPPBY", "AppBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "VendorItemMap":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERVENDORITEMMAP", "VendorItemMap", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, "", "", "", "", "", "");

                    break;
                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "ExciseTax":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIEREXCISETAX", "ExciseTax", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToLocation":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTOLOCATION", "ToLocation", "", "", "", "", "", "", "", "", "");
                    break;

                case "SalesTax":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSALESTAX", "SalesTax", CmbSTType.Text, "", "", "", "", "", "", "", "");

                    break;
                case "Currency":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                    break;

                case "CommonItem":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERCOMMONITEM", "CommonItem", "", "", "", "", "", "", "", "", "");
                    break;
                case "Department":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                    break;
                case "RequestBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERRequestBy", "RequestBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMCODE", "Item", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, TxtSPoNo.Text, "", "", "");
                    break;
            }
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (Approve != "1")
            {

                SW.SWRowHeaderNo(GrdSchedule);
                SW.SWRowHeaderNocomp(GrdPOSupplier);
                SW.SWRowHeaderNocomp(GrdSupplierPO);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }

                SW.SetFunctionalrights("Purchase", "Purchase Order");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //TxtPageNo.Text = "1";
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             
                DTP5.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP6.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP5.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                DTP6.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                ChkPOClose.Visible = false;
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                Column checkboxCol = GrdPOSupplier.Cols[POClose];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                DefaultValue();
                GrdPOSupplier.Rows.Count = 2;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbPOType.SelectedIndex = 0;
                CmbSTType.SelectedIndex = 0;
                ChkPreClose.Visible = false;
                TxtLocationCode.Focus();
                GrdPOSupplier.Cols[9].Editor = this.textBox1;
                GrdPOSupplier.Cols[11].Editor = this.textBox2;
                GrdPOSupplier.Cols[13].Editor = this.textBox3;
                GrdPOSupplier.Cols[21].Editor = this.textBox4;
                GrdPOSupplier.Cols[18].Editor = this.TxtDis;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
                button1.Enabled = true;
      
               
            }

        }

        private void DefaultValue()
        {
            txtExcisetaxCode.Text = "001";
            txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
            txtSaleTaxCode.Text = "001";
            txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
            TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
        }

        private void InsertTable(string FlagType)
         {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            if (txtCurrencyCode.Text == "")
            {
                txtCurrencyCode.Text = "INR";
            }
            if (txtExcisetaxCode.Text == "")
            {
                txtExcisetaxCode.Text = "001";
            }
            if (txtSaleTaxCode.Text == "")
            {
                txtSaleTaxCode.Text = "001";
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CommonItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("POClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("POCloseDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            Approveditem = "";
            for (int i = 1; i < GrdPOSupplier.Rows.Count; i++)
            {
                String sPoClose = Convert.ToString(GrdPOSupplier[i, 11]);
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
                DRow["PoNo"] = Convert.ToString(com);
                DRow["PurIndNo"] = Convert.ToString(GrdPOSupplier[i, 1]);
                if (Convert.ToString(GrdPOSupplier[i, 2]) != "")
                {
                    DRow["PurIndDate"] = (Convert.ToDateTime(GrdPOSupplier[i, 2].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["PurIndDate"] = Convert.ToString(GrdPOSupplier[i, 2]);
                }
                DRow["ItemCode"] = Convert.ToString(GrdPOSupplier[i, 3]);
              
                DRow["CommonItemCode"] = Convert.ToString(GrdPOSupplier[i, 5]);
                DRow["Model"] = Convert.ToString(GrdPOSupplier[i, 7]);
                DRow["ReqQty"] = Convert.ToString(GrdPOSupplier[i, 8]);
                DRow["OrdQty"] = Convert.ToString(GrdPOSupplier[i, 9]);
                DRow["UOM"] = Convert.ToString(GrdPOSupplier[i, 10]);
                DRow["Rate"] = Convert.ToString(GrdPOSupplier[i, 11]);
                DRow["Amount"] = Convert.ToString(GrdPOSupplier[i, 12]);
                DRow["AccessibleRate"] = Convert.ToString(GrdPOSupplier[i, 13]);
                DRow["AccessibleAmount"] = Convert.ToString(GrdPOSupplier[i, 14]);
                DRow["POClose"] = Convert.ToString(chkPoclose);
                if (Convert.ToString(GrdPOSupplier[i, 16]) != "" && Convert.ToString(GrdPOSupplier[i, 16]) != "01/01/0001")
                {
                    DRow["POCloseDate"] = Convert.ToDateTime(GrdPOSupplier[i, 16]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow["POCloseDate"] = "";
                }
                DRow["Purpose"] = Convert.ToString(GrdPOSupplier[i, 17]);
                DRow["DiscountPer"] = Convert.ToString(GrdPOSupplier[i, 18]);
                DRow["DiscountAmount"] = Convert.ToString(GrdPOSupplier[i, 19]);
                DRow["TotalAmount"] = Convert.ToString(GrdPOSupplier[i, 20]);
                DRow["Remarks"] = Convert.ToString(GrdPOSupplier[i, 21]);
                DRow["SINO"] = Convert.ToInt32(i);
                Approveditem = Approveditem + "Item " + " " + i + ":" + " " + Convert.ToString(GrdPOSupplier[i, 3]) + "  " + "----> " + Convert.ToString(GrdPOSupplier[i, 4]) + Environment.NewLine;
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

            DtAllocatesch = DtData1;
            DtInsert = BL.POSupplierHd(com.ToString(), TxtAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text,
            TxtOurRefDt.Text, sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text,
            TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, TxtSTPer.Text, TxtSTAmt.Text, SW.Combobox(CmbSTType.Text), TxtOtherCharges.Text, TxtPaymentTerms.Text,
            SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text, TxtRoundAmt.Text, TxtRemarks.Text,
            TxtIncPO.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(),
            TxtPreparedByCode.Text, TxtAppBy.Text, TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text),
            txtDeliveryCode.Text, SW.Combobox(CmbPOType.Text), txtCurrencyCode.Text, CmbMatType.Text, txtCurrencyValue.Text, sChkScheduleFlag, TxtRem.Text, TxtDiscountAmt.Text, TxtDepartCode.Text, TxtReqByCode.Text,
            CmbStatus.Text, TxtApprovedBy.Text, TxtDeliveryTerms.Text, TxtEffectiveDt.Text);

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
                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode",MdlAuto.StrLoginEmployeeCode);
                }
               
                if (TxtReqByCode.Text != "")
                {
                    RequstedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                }

               
                MessageBox.Show("PO No" + " " + Convert.ToString(com) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView Report2 = new FrmRptView("Reports//SuppPoTrans3.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                    Report2.Show();
                }
                else
                {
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
                ClearData();
                SW.SetFunctionalrights("Purchase", "Purchase Order");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void ClearData()
        {
            GrdPOSupplier.Rows.Count = 1;
            GrdPOSupplier.Rows.Count = 2;
            GrdSchedule.Rows.Clear();
            DtData1.Rows.Clear();
            CmbFreight.SelectedIndex = 0;
            CmbModeOfDis.SelectedIndex = 0;
            CmbPOType.SelectedIndex = 0;
            CmbSTType.SelectedIndex = 0;
            CmbMatType.Items.Clear();
            SW.SWCntrlsClear(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtLocationCode.Focus();
            PnlSchedule.Visible = false;
            ChkPreClose.Checked = false;
            ChkPreClose.Visible = false;
            lblRem.Visible = false;
            TxtRem.Visible = false;
            /// FillGrid();
            TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            ChkWithSchedule.Enabled = true;
            CmbPOType.Enabled = true;
            ChkPOClose.Visible = false;
            DefaultValue();
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "POSupp":
                    TxtSPoNo.Text = FrmViewNew.listvar;
                    TxtSPoNo.ForeColor = Color.Black;
                    break;

                case "SSupplier":
                    txtSSupplierName.Text = FrmViewNew.listvar;
                    TxtSSuppCode.Text = FrmViewNew.ListSubVar;
                    txtSSupplierName.ForeColor = Color.Black;
                    break;

                case "SLocation":
                    txtSLocationCode.Text = FrmViewNew.listvar;
                    txtSLocationName.Text = FrmViewNew.ListSubVar;
                    txtSLocationCode.ForeColor = Color.Black;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    TxtDelivery.Text = FrmViewNew.ListSubVar;
                    ChkPOClose.Visible = false;

                    CmbPOType.Focus();
                    break;
                case "ToLocation":
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    TxtDelivery.Text = FrmViewNew.ListSubVar;
                    break;

                case "Currency":
                    txtCurrencyCode.Text = FrmViewNew.listvar;
                    txtCurrencyName.Text = FrmViewNew.ListSubVar;
                    txtCurrencyValue.Focus();
                    break;

                case "Department":
                    TxtDepartCode.Text = FrmViewNew.listvar;
                    TxtDepartName.Text = FrmViewNew.ListSubVar;
                    break;
                case "RequestBy":
                    TxtReqByCode.Text = FrmViewNew.listvar;
                    TxtRequestBy.Text = FrmViewNew.ListSubVar;

                    break;
                case "Sup":

                    //txtSuppCode.Text = FrmViewNew.listvar;
                    //TxtSuppName.Text = FrmViewNew.ListSubVar;


                    ////DataSet DS = new DataSet();
                    ////SqlDataAdapter SDA = new SqlDataAdapter();
                    ////SDA = new SqlDataAdapter("Select CreditDay,Ed,Cess,ShCess,TaxType,Tax from Tbl_SupplierHd where SuppCode='" + FrmViewNew.listvar + "'", con);
                    ////SDA.Fill(DS, "Tbl_SupplierHd");
                    ////int row = DS.Tables[0].Rows.Count-1;
                    ////if (DS.Tables[0].Rows.Count > 0)
                    ////{
                    ////    TxtPaymentTerms.Text = DS.Tables[0].Rows[row].ItemArray[0].ToString();
                    ////    txtEdPer.Text = DS.Tables[0].Rows[row].ItemArray[1].ToString();
                    ////    TxtCessPer.Text = DS.Tables[0].Rows[row].ItemArray[2].ToString();
                    ////    TxtShCessPer.Text = DS.Tables[0].Rows[row].ItemArray[3].ToString();
                    ////    CmbTaxType.Text = DS.Tables[0].Rows[row].ItemArray[4].ToString();
                    ////    TxtSTPer.Text = DS.Tables[0].Rows[row].ItemArray[5].ToString();
                    ////}     
                    //GrdPOSupplier.Rows.Count = 1;
                    //GrdPOSupplier.Rows.Count = 2;
                    //DtData1.Rows.Clear();
                    //TxtSupRefNo.Focus();
                    //button1.Enabled = true;
                    //break;
                    //  txtSuppCode.Text = FrmViewNew.listvar;
                    //string a = SW.SWGet_Name("ChkSinglePo", "Tbl_SettingScreenNew", "PONO", FrmViewNew.listvar);
                    //if (a == "1")
                    //{
                    //    MessageBox.Show("This Supplier Code Already Moved Single PO Update the SCAmdment");
                    //    button1.Enabled = false;
                    //    txtSuppCode.Clear();
                    //    TxtSuppName.Clear();
                    //    //return;
                       
                    //}
                    //else
                    //{
                    //    txtSuppCode.Text = FrmViewNew.listvar;
                    //    TxtSuppName.Text = FrmViewNew.ListSubVar;
                    //    GrdPOSupplier.Rows.Count = 1;
                    //    GrdPOSupplier.Rows.Count = 2;
                    //    DtData1.Rows.Clear();
                    //    TxtSupRefNo.Focus();
                    //    button1.Enabled = true;
                    //}

                    //break;
                      //txtSuppCode.Text = FrmViewNew.listvar;
                   // string a1 = SW.SWGet_Name("PartyType", "Tbl_VendorHd", "SupCode", txtSuppCode.Text);
                   
                    string a = SW.SWGet_Name("Flag", "Tbl_SettingScreen", "Type", "Single Po For Single Vendor Supplier/SubContractor");
                    if (a == "1")
                    {
                        DataTable dt1 = new DataTable();
                        txtSuppCode.Text = FrmViewNew.listvar;
                        dt1 = BL.POSupplierSelect("ChkSinglePo",TxtLocationCode.Text,"", txtSuppCode.Text, "", "", MdlAuto.StrAccYear, "", "", "", "","");
                        if (dt1.Rows.Count > 0)
                        {
                            MessageBox.Show("This Vendor Code Already Moved Single PO Please Update the SupplierPoAmd");
                            button1.Enabled = false;
                            txtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                        else
                        {
                            txtSuppCode.Text = FrmViewNew.listvar;
                            TxtSuppName.Text = FrmViewNew.ListSubVar;
                        }
                    }
                    else
                    {
                        txtSuppCode.Text = FrmViewNew.listvar;
                        TxtSuppName.Text = FrmViewNew.ListSubVar;
                        GrdPOSupplier.Rows.Count = 1;
                        GrdPOSupplier.Rows.Count = 2;
                        DtData1.Rows.Clear();
                        TxtSupRefNo.Focus();
                        button1.Enabled = true;
                    }
                        break;

                case "PurInd":

                    int RowCount = GrdPOSupplier.Rows.Count;
                    if ((GrdPOSupplier.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 3))
                        {
                            RowCount = GrdPOSupplier.Rows.Count;
                            GrdPOSupplier[RowCount - 1, 1] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 2] = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                            GrdPOSupplier[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[RowCount - 1, 6] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[RowCount - 1, 8] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[RowCount - 1, 9] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[RowCount - 1, 10] = SW.SWGet_Name("UOM", "Tbl_PurIndentDt", "Item_Code", FrmViewNew.ListSubVar1);
                            GrdPOSupplier[RowCount - 1, 11] = SW.SWGet_NameTwo("Rate", "Tbl_SupMat", "ItemCode", FrmViewNew.ListSubVar1, "SupplierCode", txtSuppCode.Text);

                            //TxtPaymentTerms.Text = FrmViewNew.ListSubVar3;

                            //GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }

                        else
                        {
                            MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdPOSupplier);
                    }
                    else
                    {
                        int selectedRow = GrdPOSupplier.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 3))
                        {

                            GrdPOSupplier[selectedRow, 1] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 2] = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                            GrdPOSupplier[selectedRow, 3] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 4] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[selectedRow, 5] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 6] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[selectedRow, 8] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[selectedRow, 9] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[selectedRow, 10] = SW.SWGet_Name("UOM", "Tbl_PurIndentDt", "Item_Code", FrmViewNew.ListSubVar1);
                            GrdPOSupplier[selectedRow, 11] = SW.SWGet_NameTwo("Rate", "Tbl_SupMat", "ItemCode", FrmViewNew.ListSubVar1, "SupplierCode", txtSuppCode.Text);

                            //  GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }
                        else
                        {
                            MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdPOSupplier);
                    }
                    break;

                case "VendorItemMap":
                    int MaxRevNO = SW.SWGetMaxCode("Tbl_SupMat", "RevNo", "", "SupplierCode", txtSuppCode.Text, "");
                    string ValidTill = "";
                    ValidTill = SW.SWGet_NameThree("ValidTill", "Tbl_SupMat", "ItemCode", FrmViewNew.listvar, "SupplierCode", txtSuppCode.Text, "RevNo", Convert.ToString(MaxRevNO - 1));
                    if (Convert.ToString(ValidTill) == "")
                    {
                        MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        if (Convert.ToDateTime(ValidTill) < Convert.ToDateTime(TxtPoDate.Text))
                        {
                            MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                            return;
                        }
                    }
                    RowCount = GrdPOSupplier.Rows.Count;
                    if ((GrdPOSupplier.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar, 3, 4))
                        {
                            RowCount = GrdPOSupplier.Rows.Count;
                            GrdPOSupplier[RowCount - 1, 3] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 4] = FrmViewNew.ListSubVar;
                            GrdPOSupplier[RowCount - 1, 5] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 6] = FrmViewNew.ListSubVar;
                            //string UOM = SW.SWGet_Name("PurchaseUom", "tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            //if (UOM != "")
                            //{
                            //    GrdPOSupplier[RowCount - 1, 10] = UOM;
                            //}
                            //else
                            //{
                            GrdPOSupplier[RowCount - 1, 10] = FrmViewNew.ListSubVar1;
                            //    }

                            GrdPOSupplier[RowCount - 1, 11] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier.Cols[11].AllowEditing = false;
                        }
                        else
                        {
                            MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        int selectedRow = GrdPOSupplier.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar, 3, 4))
                        {

                            GrdPOSupplier[selectedRow, 3] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 4] = FrmViewNew.ListSubVar;
                            GrdPOSupplier[selectedRow, 5] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 6] = FrmViewNew.ListSubVar;
                            //string UOM = SW.SWGet_Name("PurchaseUom", "tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            //if (UOM != "")
                            //{
                            //    GrdPOSupplier[RowCount - 1, 10] = UOM;
                            //}
                            //else
                            //{
                            GrdPOSupplier[RowCount - 1, 10] = FrmViewNew.ListSubVar1;
                            //}
                            //  GrdPOSupplier[selectedRow,10] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 11] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier.Cols[11].AllowEditing = false;
                            //SW.SWGet_NameTwo("Rate", "Tbl_SupMat", "ItemCode", FrmViewNew.listvar, "SupplierCode", txtSuppCode.Text);
                            //   GrdPOSupplier[selectedRow, 9] = true;
                            // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }
                        else
                        {
                            MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                        }
                    }
                    break;

                case "CommonItem":
                    int selectRow = GrdPOSupplier.Row;
                    GrdPOSupplier[selectRow, 5] = FrmViewNew.listvar;
                    GrdPOSupplier[selectRow, 6] = FrmViewNew.ListSubVar;
                    break;

                case "InspBy":
                    TxtInspBy.Text = FrmViewNew.ListSubVar;
                    TxtPreparedByCode.Text = FrmViewNew.listvar;
                    TxtAppBy.Focus();
                    break;
                case "Item":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    TxtSItemCode.ForeColor = Color.Black;
                    break;
                case "AppBy":
                    TxtAppBy.Text = FrmViewNew.ListSubVar;
                    break;

                case "SalesTax":
                    txtSaleTaxCode.Text = FrmViewNew.listvar;
                    txtSaleTaxName.Text = FrmViewNew.ListSubVar;

                    DataTable dt = BL.POSupplierSelect("ExciseTaxValue", txtSaleTaxCode.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeSaleTax.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameSaleTax.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "ExciseTax":
                    txtExcisetaxCode.Text = FrmViewNew.listvar;
                    txtExciseTaxName.Text = FrmViewNew.ListSubVar;
                    dt = BL.POSupplierSelect("ExciseTaxValue", txtExcisetaxCode.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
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
            int CurrentRow = GrdSupplierPO.Row;
            DataTable dt = new DataTable();
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSupplierPO[CurrentRow, 1]);
            }
            else
            {
                po = PoNo;
            }
            dt = BL.POSupplierSelect("SelectHd", po, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                TxtIncPO.Text = dt.Rows[0]["Inc_No"].ToString();
                TxtPoDate.Clear();
                if (Convert.ToString(dt.Rows[0]["PoDate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["PoDate"]).ToString("dd/MM/yyyy"));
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
                CmbSTType.Text = SW.ComboboxEdit(dt.Rows[0]["TaxType"].ToString());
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
                CmbFreight.Text = SW.ComboboxEdit(dt.Rows[0]["FrieghtType"].ToString());
                ChkWithSchedule.Enabled = false;

                CmbPOType.Text = dt.Rows[0]["POType"].ToString();
                CmbPOType.Enabled = false;
                txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", txtCurrencyCode.Text);
                CmbMatType.Text = dt.Rows[0]["MaterialType"].ToString();
                CmbMatType.Enabled = false;
                txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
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
                TxtRequestBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                TxtDepartCode.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
                if (dt.Rows[0]["Status"].ToString() == "")
                    CmbStatus.Text = "Pending";
                else
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtDeliveryTerms.Text = dt.Rows[0]["DeliveryTerms"].ToString();
                if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffectiveDt.Text = "";
                }
                else
                {
                    TxtEffectiveDt.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                }
            }
        }

        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = GrdSupplierPO.Row;
            GrdPOSupplier.Rows.Count = 1;
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSupplierPO[CurrentRow, 1]);
            }
            else
            {
                po = PoNo;
            }
            DataTable dt = BL.POSupplierSelect("SelectDt", po, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 1] = dt.Rows[i]["PurchaseIndentNo"].ToString();
                    if (Convert.ToString(dt.Rows[i]["PurchaseIndentDate"]) == "")
                    {
                        GrdPOSupplier[i + 1, 2] = "";
                    }
                    else
                    {
                        GrdPOSupplier[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPOSupplier[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = dt.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 5] = dt.Rows[i]["CommonItemCode"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["CommonItemCode"].ToString()))
                    {
                        GrdPOSupplier[i + 1, 6] = "";
                    }
                    else
                    {
                        DataTable dt1 = BL.POSupplierSelect("GetItemName", dt.Rows[i]["CommonItemCode"].ToString(), "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                        if (dt1.Rows.Count > 0)
                        {
                            GrdPOSupplier[i + 1, 6] = dt1.Rows[0]["ItemName"].ToString();
                        }
                        else
                        {
                            GrdPOSupplier[i + 1, 6] = "";
                        }
                    }
                    GrdPOSupplier[i + 1, 7] = dt.Rows[i]["Model"].ToString();
                    GrdPOSupplier[i + 1, 8] = dt.Rows[i]["ReqQty"].ToString();
                    GrdPOSupplier[i + 1, 9] = dt.Rows[i]["OrdQty"].ToString();
                    GrdPOSupplier[i + 1, 10] = dt.Rows[i]["UOM"].ToString();
                    GrdPOSupplier[i + 1, 11] = dt.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 12] = dt.Rows[i]["Amount"].ToString();
                    GrdPOSupplier[i + 1, 13] = dt.Rows[i]["AccessibleRate"].ToString();
                    GrdPOSupplier[i + 1, 14] = dt.Rows[i]["AccessibleAmount"].ToString();

                    if (Convert.ToString(dt.Rows[i]["POClose"]) == "1")
                    {
                        GrdPOSupplier[i + 1, 15] = true;
                    }
                    else
                    {
                        GrdPOSupplier[i + 1, 15] = false;
                    }
                    if (string.IsNullOrEmpty(dt.Rows[i]["POCloseDate"].ToString()))
                    {
                        GrdPOSupplier[i + 1, 16] = "";
                    }
                    else
                    {

                        GrdPOSupplier[i + 1, 16] = Convert.ToDateTime(dt.Rows[i]["POCloseDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPOSupplier[i + 1, 17] = dt.Rows[i]["Purpose"].ToString();
                    GrdPOSupplier[i + 1, 18] = dt.Rows[i]["DiscountPer"].ToString();
                    GrdPOSupplier[i + 1, 19] = dt.Rows[i]["DiscountAmount"].ToString();
                    GrdPOSupplier[i + 1, 20] = dt.Rows[i]["TotalAmount"].ToString();
                    GrdPOSupplier[i + 1, 21] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdPOSupplier);
               
                SubTotal();
            }

        }

        public void DisplayScheduleTable(string PoNo)
        {
            DtData1.Rows.Clear();
            DataTable Dt = new DataTable();

            Dt = BL.POSupplierSelect("SupSchedule", PoNo, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);

            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PoNo"] = Dt.Rows[i]["PoNo"].ToString();
                DRow1["PurIndNo"] = Dt.Rows[i]["PurIndNo"].ToString();
                DRow1["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                DRow1["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                DRow1["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                DRow1["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                DRow1["SINO"] = Dt.Rows[i]["SINO"].ToString();
                DtData1.Rows.Add(DRow1);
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }

        }

        private void GridPOSupplier_KeyDown(object sender, KeyEventArgs e)
        {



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
            if (TxtDiscountAmt.Text == "") TxtDiscountAmt.Text = "0.00";
        }

        private void GridPOSupplier_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            check();
            int selectedRow = GrdPOSupplier.Row;
            if (GrdPOSupplier.ColSel == 12)
            {
                if (StrAction == "Save")
                {
                    GrdPOSupplier[selectedRow, 13] = (GrdPOSupplier[selectedRow, 11].ToString());
                    SubTotal();
                    GrdPOSupplier[selectedRow, 14] = (GrdPOSupplier[selectedRow, 12]).ToString();
                }
                ChkOrdQty();
                SubTotal();
            }

            //if (GrdPOSupplier.ColSel == 9)
            //{
            //    if (StrAction == "Save")
            //    {
            //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
            //        {
            //            if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
            //            {

            //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
            //                GrdPOSupplier[selectedRow, 9] = "0.00";


            //            }
            //        }

            //    }
            //}

            if (GrdPOSupplier.ColSel == 12 || GrdPOSupplier.ColSel == 13)
            {
                ChkOrdQty();
                SubTotal();
            }
            lblhelp1.Visible = false;
            lblhelp2.Visible = false;
            lblRowIns.Visible = false;
            lblrowDelete.Visible = false;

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

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void ChkOrdQty()
        {
            //Double IndQty, OrdQty;
            //for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
            //{
            //    IndQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[9].Value);
            //    OrdQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[10].Value);
            //    if (OrdQty > IndQty)
            //    {
            //        MessageBox.Show("Order Qty should not be greater than Required Qty");
            //        GridPOSupplier.Rows[i].Cells[10].Value = 0;
            //    }
            //}
        }

        private void CalculateNetTotal()
        {
            Digit();
            check();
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
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }

                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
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
                TxtDiscountAmt.Text = "0.00";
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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

            SW.SWNumeric(TxtOtherCharges.Text, e);
            // CalculateNetTotal();

        }

        private void TxtPackFwdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtPackFwdAmt, e);
            //SW.SWNumeric(TxtPackFwdAmt.Text, e);
            //  CalculateNetTotal();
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

            TxtValidupto.Text = Convert.ToDateTime(DTP11.Text).ToString("dd/MM/yyyy");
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
            SW.NumberFormat(TxtOtherCharges);
            CalculateNetTotal();

        }

        private void txtSuppCode_Leave(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblF12.Visible = false;
            }

        }

        private void txtSuppCode_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblF12.Visible = true;
            }

        }


        private void TxtSupRefDt_Enter(object sender, EventArgs e)
        {

            SW.VisibleF1Hlp(DTP2, lbldate, 0);
            lbldate.Visible = true;

        }

        private void TxtSupRefDt_Leave(object sender, EventArgs e)
        {
            lbldate.Visible = false;
            if (TxtSupRefDt.Text != "")
            {
                if (TxtSupRefDt.TextLength < 10)
                {
                    SW.IsDate(TxtSupRefDt.Text);
                    TxtSupRefDt.Clear();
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

        private void TxtOurRefDt_Enter(object sender, EventArgs e)
        {

            SW.VisibleF1Hlp(DTP3, lblDate1, 0);
            lblDate1.Visible = true;

        }

        private void TxtOurRefDt_Leave(object sender, EventArgs e)
        {

            lblDate1.Visible = false;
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
                    if (SW.ValidateLeafYear(TxtSupRefDt) == false)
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

        private void TxtValidupto_Enter(object sender, EventArgs e)
        {

           
        }

        private void TxtValidupto_Leave(object sender, EventArgs e)
        {

            lbldate.Visible = false;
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
                    if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                    {
                        if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                        {
                            TxtValidupto.Text = "";
                            TxtValidupto.Focus();
                        }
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
            if (ChkOpenPo.Checked == true)
            {
                for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                {
                    GrdPOSupplier[i + 1, 9] = "0.00";
                    textBox1.ReadOnly = true;
                }
                SubTotal();
                ChkWithSchedule.Checked = true;
            }
            else
            {
                for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                {
                    textBox1.ReadOnly = false;
                }
                SubTotal();
                //ChkWithSchedule.Checked = false;
            }
        }

        private void SubTotal()
        {
            
            //GrdPOSupplier.Rows.Count = 1;
            check();
            double _Qty, _Rate, _Amount, TotalAmt, _accessibleAmt, _accessibleRate, AccessTotalAmt, _DisPer, __DisAmount, __TotDisAmount;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0;
            int selectedRow = GrdPOSupplier.Row;
            for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPOSupplier[i + 1, 9]);
                _Rate = Convert.ToDouble(GrdPOSupplier[i + 1, 11]);
                _DisPer = Convert.ToDouble(GrdPOSupplier[i + 1, 18]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                __DisAmount = _Amount * (_DisPer / 100);
                _accessibleRate = Convert.ToDouble(GrdPOSupplier[i + 1, 13]);
                _accessibleAmt = Convert.ToDouble(_Qty * _accessibleRate);
                GrdPOSupplier[i + 1, 12] = Math.Round(_Amount, 2);
                GrdPOSupplier[i + 1, 19] = Math.Round(__DisAmount, 2);
                GrdPOSupplier[i + 1, 20] = Math.Round((_Amount - __DisAmount), 2);
                GrdPOSupplier[i + 1, 14] = Math.Round(_accessibleAmt, 2);
                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                __TotDisAmount += __DisAmount;
                AccessTotalAmt = AccessTotalAmt + Convert.ToDouble(_accessibleAmt);
            }
            TxtAccessTot.Text = AccessTotalAmt.ToString("0.00");
            TxtGrandTotal.Text = TotalAmt.ToString("0.00");
            TxtDiscountAmt.Text = __TotDisAmount.ToString("0.00");
            CalculateNetTotal();
        }

        private void CmbTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = false;

        }

        private void TxtPackFwdAmt_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtPackFwdAmt);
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

        private void TxtPackFwdAmt_KeyDown(object sender, KeyEventArgs e)
        {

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

            SW.SWNumeric(TxtFreight.Text, e);
            CalculateNetTotal();

        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {

            CalculateNetTotal();

        }

        private void GridPOSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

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
            SW.SetFunctionalrights("Purchase", "Purchase Order");
            // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("InspBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);

        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
            int SelectedRow = GrdSupplierPO.Row;
            if (BtnSubmit.Text == "&Submit")
            {
                CmbStatus.Text = "Pending";
                StrAction = "Save";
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

            if (CmbPOType.Text == "IMPORT")
            {
                if (txtCurrencyCode.Text == "")
                {
                    MessageBox.Show("Currency Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtCurrencyCode.Focus();
                    return;
                }
                if (txtCurrencyValue.Text == "")
                {
                    MessageBox.Show("Currency Value should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtCurrencyCode.Focus();
                    return;
                }
            }

            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
                return;
            }
            if (CmbPOType.Text == "Select")
            {
                MessageBox.Show("Purchase Order Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbPOType.Focus();
                return;
            }
            if (txtSuppCode.Text == "")
            {
                MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtSuppCode.Focus();
                return;
            }
            

            if (ChkOpenPo.Checked == true && TxtValidupto.Text == "")
            {
                MessageBox.Show("Valid Till Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (TxtValidupto.Text == "")
            {
                MessageBox.Show("Valid Till Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtValidupto.Focus();
                return;
            }
            //if (TxtSuppName.Text == "")
            //{

            //    if (MessageBox.Show("Tax Description Not Specified Do You Want to Continue ? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //    {
            //        ChangeRecord(StrAction);

            //    }
            //    else
            //    {
            //        return;
            //    }

            //}
            string Status = SW.SWGet_Name("Status", "Tbl_PoSupplierHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
            if (Status == "Approved")
            {
                if (SW.ChkReverseData("This Supplier  Purchase Order", "Tbl_PoSupplierHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "Supplier Purchase Order  Approval"))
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
                if (StrAction == "Save")
                {
                    if (ChkOpenPo.Checked == true)
                    {
                        GrdPOSupplier.Tag = "OOSSOOOOOSNOOOOOOOOOOOO";
                    }
                    else
                    {
                        GrdPOSupplier.Tag = "OOSSOOOONSNNOOOOOOOOOOO";
                    }
                }
                else if (StrAction == "Update")
                {
                    if (ChkOpenPo.Checked == true)
                    {
                        GrdPOSupplier.Tag = "OOSSOOOOOSNOOOOOOOOOOOO";
                    }
                    else
                    {
                        GrdPOSupplier.Tag = "OOSSOOOONSNNOOOOOOOOOOO";
                    }
                }

                if (SW.SWFlxGridValidate(GrdPOSupplier))
                {
                    //if (ChkInnerQty() == false)
                    //{
                    //    return;
                    //}    
          
                    if (SW.ValidateForm(this))
                    {
                        if (txtSaleTaxName.Text == "")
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
                        if (txtSaleTaxName.Text != "")
                        {


                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        }
                        //if (StrAction == "Save")
                        //{
                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //    }
                        //}
                        else if (StrAction == "Update")
                        {

                            if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[SelectedRow, 1]), "", "", "Supplier GRN"))
                            {
                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[SelectedRow, 1]), "", "", "Purchase Order Amendment"))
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
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Purchase Order");
                StrAction = "Cancel";
                ShowRecord = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdPOSupplier.Rows.Count = 1;
                GrdPOSupplier.Rows.Count = 2;
                GrdSchedule.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                CmbMatType.Items.Clear();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbPOType.SelectedIndex = 0;
                CmbMatType.SelectedIndex = -1;
                CmbSTType.SelectedIndex = 0;
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                CmbPOType.Enabled = true;
                ChkPOClose.Visible = false;
                GrpItemSelect.Visible = false;
                DefaultValue();
                ShowRecord = "";
                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbMatType.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSPoNo.Clear();
            txtSLocationCode.Clear();
            txtSLocationName.Clear();
            txtSSupplierName.Clear();
            TxtSSuppCode.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            comboBox1.SelectedIndex = -1;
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

            TxtSItemCode.ForeColor = Color.Gray;
            TxtSItemCode.Text = "Press F1 For Choose";
            this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
            this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            //TxtFrom.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            txtSLocationCode.Focus();
            SFill("ShowAll");
        }

        private void FillGrid(string Type)
        {
            //SW.SWGetUserLocation(MdlAuto.StrUserName, txtSLocationCode, txtSLocationName);
            GrdSupplierPO.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type != "ShowAll")
            {
                dt = BL.POSupplierSelect("FillGrid", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "",TxtSItemCode.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "",TxtSItemCode.Text);
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdSupplierPO[i + 1, 1] = dt.Rows[i]["PoNo"].ToString();
                    GrdSupplierPO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdSupplierPO[i + 1, 3] = dt.Rows[i]["SupplierCode"].ToString();
                    GrdSupplierPO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    GrdSupplierPO[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                    GrdSupplierPO[i + 1, 6] = dt.Rows[i]["LocationCode"].ToString();
                    GrdSupplierPO[i + 1, 7] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdSupplierPO[i + 1, 8] = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", dt.Rows[i]["PoNo"].ToString());
                }
            }
            if (Type == "ShowAll")
            {
                SW.SWRowHeaderNocomp(GrdSupplierPO);
            }
        }


        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("POSupp");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPoNo.Text.Length == 0)
                {
                    TxtSPoNo.Text = "Press F1 For Choose";
                    TxtSPoNo.ForeColor = Color.Gray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
            {

                //StrAction = "Cancel";
                //SW.SWFormButtonStatus(this, "Cancel");
                //CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                //StrAction = "Save";

                if (GrdSupplierPO.Rows.Count > 1)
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
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                TxtPageNo.Text = TotalPage.ToString();
                TxtPageNo.Text = "1";
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";

                FillGrid("");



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
                SW.SWRowHeaderNocomp(GrdSupplierPO);
                txtSLocationCode.Focus();

                TxtSItemCode.ForeColor = Color.Gray;
                TxtSItemCode.Text = "Press F1 For Choose";
                this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
                this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    // SW.SWCntrlsClear(this);
                    CmbFreight.SelectedIndex = 0;
                    CmbModeOfDis.SelectedIndex = 0;
                    CmbPOType.SelectedIndex = 0;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    PnlSchedule.Visible = false;
                    // CodeGen();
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblF11.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblF11.Visible = false;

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
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {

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
        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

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
            int selectedRow = GrdPOSupplier.Row;

            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());

            if (Math.Round(Convert.ToDouble(TxtOrderQty.Text)) == Math.Round(Convert.ToDouble(TxtTotSchQty.Text)))
            {
                GrdSchedule.Tag = "ON";
                if (SW.SWGridValidate(GrdSchedule))
                {
                    InnerDataDel(DtData1);
                    //  GrdPOSupplier.Rows.Count = 1;
                    int i = 0;
                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                    for (i = 0; i < GrdSchedule.RowCount - 1; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["PoNo"] = Convert.ToString(com);
                        DRow1["PurIndNo"] = Convert.ToString(GrdPOSupplier[selectedRow, 1]);
                        DRow1["ItemCode"] = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                        DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                        DRow1["ScheduleQty"] = Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                        DRow1["RowNo"] = Convert.ToInt16(GrdPOSupplier.Row.ToString());
                        DRow1["SINO"] = Convert.ToInt32(i + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocatesch = DtData1;
                        GrdPOSupplier.Focus();
                        //GrdPOSupplier.ColSel = true;
                        // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];


                    }
                    PnlSchedule.SendToBack();
                    GrpHd.BringToFront();
                    GrbED.BringToFront();
                    GrbSalesTax.BringToFront();
                    GrbSubmit.BringToFront();
                    PnlSchedule.Visible = false;
                }
                else
                {
                    PnlSchedule.BringToFront();
                    GrpHd.SendToBack();
                    GrbED.SendToBack();
                    GrbSalesTax.SendToBack();
                    GrbSubmit.SendToBack();
                    PnlSchedule.Visible = true;
                }

            }
            else
            {
                MessageBox.Show("Schedule Quantity is MissMatch", SW.strCompanyName);
            }
        }


        private void InnerDataDel(DataTable DT1)
        {

            int selectedRow = GrdPOSupplier.Row;
            string InvNo = Convert.ToString(TxtLocationCode.Text + "" + txtPoNo.Text + "/" + TxtAccYr.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string PurIndNo = Convert.ToString(GrdPOSupplier[selectedRow, 1]);
                    string ItemCode = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                    if (PurIndNo != "")
                    {
                        if ((DtData1.Rows[j - 1]["PoNo"].ToString() == InvNo && DtData1.Rows[j - 1]["PurIndNo"].ToString() == PurIndNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                    }
                    else
                    {
                        if ((DtData1.Rows[j - 1]["PoNo"].ToString() == InvNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                    }
                    j -= 1;
                }
            }

        }


        private void GrdSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchedule.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchedule.CurrentRow.Cells[1].ReadOnly = true;
            }

            if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value)))
            {

                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                    {

                        if (SW.EntryDtChk("Our Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value), "Purchase Order Date") == false)
                        {
                            GrdSchedule.CurrentRow.Cells[0].Value = "";

                        }
                    }
                }
            }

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
            if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value)))
            {

                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                    {

                        if (SW.EntryDtChk("Our Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value), "Purchase Order Date") == false)
                        {
                            GrdSchedule.CurrentRow.Cells[0].Value = "";

                        }
                    }
                }
            }
            else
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
        }



        private void ScheduleCalc()
        {
            check();
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0.00;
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
            int selectedRow = GrdPOSupplier.Row;
            GrdPOSupplier[selectedRow, 9] = TxtTotSchQty.Text;
            GrdSchedule.Rows.Clear();
            PnlSchedule.SendToBack();
            GrpHd.BringToFront();
            GrbED.BringToFront();
            GrbSalesTax.BringToFront();
            GrbSubmit.BringToFront();
            PnlSchedule.Visible = false;
            CmbStatus.Text = "Pending";
            // GridPOSupplier.CurrentRow.Cells[9].Selected = true;
            // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];
        }

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("ExciseTax");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);


        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar.ToString() != "\r")
            {
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label3, LblF12, 0);
            }
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {


            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void CmbPOType_SelectedIndexChanged(object sender, EventArgs e)
        {

            //if (Approve != "1")
            //{
            if (CmbPOType.Text.ToUpper() == "IMPORT")
            {
                GrpCurrency.Visible = true;
                GrpCurrency.BringToFront();
                txtCurrencyCode.Clear();
            }
            else
            {
                GrpCurrency.Visible = false;
            }

            if (CmbPOType.Text == "DOMESTIC")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                if (dt45.Rows.Count > 0)
                {
                    CmbMatType.Items.Clear();
                    CmbMatType.Items.Add("Select");
                    for (int i = 0; i < dt45.Rows.Count; i++)
                    {
                        CmbMatType.Items.Add(dt45.Rows[i]["MainGroupName"].ToString());
                    }
                    //CmbMatType.Enabled = true;
                    CmbMatType.Text = "Select";                    
                }
            }

            if (CmbPOType.Text == "IMPORT")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                if (dt45.Rows.Count > 0)
                {
                    CmbMatType.Items.Clear();
                    CmbMatType.Items.Add("Select");
                    for (int i = 0; i < dt45.Rows.Count; i++)
                    {
                        CmbMatType.Items.Add(dt45.Rows[i]["MainGroupName"].ToString());
                    }
                    //CmbMatType.Enabled = true;
                    CmbMatType.Text = "Select";                   
                }
            }

            if (CmbPOType.Text == "ASSET")
            {
                CmbMatType.Refresh();
                CmbMatType.Items.Clear();
                CmbMatType.Items.Add("Select");
                CmbMatType.Items.Add("ASSETS");
                //CmbMatType.Enabled = true;
                CmbMatType.Text = "Select";                
            }
            // TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            // }
        }


        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Currency");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);
        }

        private void txtCurrencyCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(txtCurrencyCode, LblHlpCurrency, 0);
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Currency");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            LblHlpCurrency.Visible = false;
        }


        private void GrdSchedule_Validated(object sender, EventArgs e)
        {
            for (int i = 0; i < GrdSchedule.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                {
                    if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value.ToString()), "Purchase Order Date") == false)
                    {
                        GrdSchedule.Rows[i].Cells[0].Value = "";

                    }
                }
            }


        }

        private void CmbMatType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbPOType.Text == "DOMESTIC")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);

            }
        }

        private void CmbMatType_Enter(object sender, EventArgs e)
        {
            //ComboValidate();
        }

        private void CmbMatType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
            }

        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);

        }

        private void txtSSupplierName_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SSupplier");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);

        }

        private void txtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void txtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtSSuppCode.Text = "";
            txtSSupplierName.Text = "";
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill("");
            Emp1();
        }

        private void SFill(String Type)
        {


            GrdSupplierPO.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Type != "ShowAll")
            {
                dt = BL.POSupplierSelect("TextChanged", TxtSPoNo.Text, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "", "", comboBox1.Text,TxtSItemCode.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "", TxtSItemCode.Text);
            }


            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO[i + 1, 1] = dt.Rows[i]["PoNo"].ToString();
                    GrdSupplierPO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdSupplierPO[i + 1, 3] = dt.Rows[i]["SupplierCode"].ToString();
                    GrdSupplierPO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    GrdSupplierPO[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                    GrdSupplierPO[i + 1, 6] = dt.Rows[i]["LocationCode"].ToString();
                    GrdSupplierPO[i + 1, 7] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdSupplierPO[i + 1, 8] = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", dt.Rows[i]["PoNo"].ToString());
                }
            }
            SW.SWRowHeaderNocomp(GrdSupplierPO);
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
            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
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
            if (TxtSItemCode.Text == "")
            {
                TxtSItemCode.ForeColor = Color.Gray;
                TxtSItemCode.Text = "Press F1 For Choose";
                this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
                this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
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

        private void GrdPOSupplier_Click(object sender, EventArgs e)
        {
            if (GrdPOSupplier.ColSel == 12 || GrdPOSupplier.ColSel == 13)
            {
                ChkOrdQty();
                SubTotal();
            }
            if (GrdPOSupplier.ColSel == 13 || GrdPOSupplier.ColSel == 14)
            {
                ChkOrdQty();
                SubTotal();
            }

        }

        private void GrdPOSupplier_Enter(object sender, EventArgs e)
        {
            //GrdPOSupplier.Select(1,1); 
        }

        private void GrdPOSupplier_KeyDown(object sender, KeyEventArgs e)
        {
            if (ChkOpenPo.Checked == true)
            {
                GrdPOSupplier.Tag = "OOSSOOOOOSNOOOOOOOOOOOO";
            }
            else
            {
                GrdPOSupplier.Tag = "OOSSOOOONSNNOOOOOOOOOOO";
            }

            int selectedRow = GrdPOSupplier.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdPOSupplier, GrdPOSupplier.Cols.Count, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdPOSupplier.ColSel == 1)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (GrdPOSupplier.ColSel == 3)
                {
                    if (CmbPOType.Text != "" && txtSuppCode.Text != "")
                    {

                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Please Select Po Type and Supplier Code");
                    }

                }
                else if (GrdPOSupplier.ColSel == 6)
                {
                    //if (ChkOpenPo.Checked == false)

                    if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "")
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    InnerDataDel(DtData1);
                    SW.C1RowDelete(GrdPOSupplier);
                }
            }


            if (GrdPOSupplier.ColSel == 8 || GrdPOSupplier.ColSel == 7 || GrdPOSupplier.ColSel == 9 || GrdPOSupplier.ColSel == 10)
            {
                ChkOrdQty();
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdPOSupplier);

            }

            //if (GrdPOSupplier.ColSel == 9)
            //{
            //    if (StrAction == "Save")
            //    {

            //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
            //        {
            //            if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
            //            {

            //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
            //                GrdPOSupplier[selectedRow, 9] = "0.00";

            //            }
            //        }

            //    }
            //}
            //else
            //{
            //    if ((GrdPOSupplier.ColSel == 10) && e.KeyCode == Keys.Enter)
            //    {
            //        if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "" && Convert.ToString(GrdPOSupplier[selectedRow, 4]) != "" && Convert.ToString(GrdPOSupplier[selectedRow, 9]) != "" && Convert.ToDouble(GrdPOSupplier[selectedRow, 9]) > 0)
            //        {
            //            PnlSchedule.Visible = true;
            //            PnlSchedule.BringToFront();
            //            GrpHd.SendToBack();
            //            GrbED.SendToBack();
            //            GrbSalesTax.SendToBack();
            //            GrbSubmit.SendToBack();
            //            GrdSchedule.Focus();
            //            TxtItemcode.Text = (GrdPOSupplier[selectedRow, 3]).ToString();
            //            TxtItemName.Text = (GrdPOSupplier[selectedRow, 4]).ToString();
            //            TxtOrderQty.Text = (GrdPOSupplier[selectedRow, 9]).ToString();

            //            GrdSchedule.Rows.Clear();

            //            if (DtData1.Rows.Count >= 1)
            //            {
            //                GrdSchedule.Rows.Clear();
            //                int intCount = DtData1.Rows.Count;
            //                int intRow;
            //                intRow = 0;
            //                if (intCount > 0)
            //                {
            //                    //if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
            //                    //{
            //                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
            //                    for (int i = 0; i <= intCount - 1; i++)
            //                    {
            //                        if (Convert.ToString(GrdPOSupplier[selectedRow, 1]) != "")
            //                        {
            //                            if ((DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1].ToString())) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3])) && (DtData1.Rows[i]["PoNo"].ToString() == com))
            //                            {
            //                                GrdSchedule.Rows.Add();
            //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                                intRow++;
            //                            }
            //                        }
            //                        else
            //                        {
            //                            if ((DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow,3])) && (DtData1.Rows[i]["PoNo"].ToString() == com))
            //                            {
            //                                GrdSchedule.Rows.Add();
            //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                                intRow++;
            //                            }
            //                        }
            //                    }
            //                    ScheduleCalc();
            //                }
            //                //}
            //            }
            //        }
            //    }
            //}
            SW.SWRowHeaderNocomp(GrdPOSupplier);
            // SW.SWRowHeaderNo(GrdPOSupplier);
        }

        private void GrdPOSupplier_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
            lblhelp2.Visible = false;
            lblRowIns.Visible = false;
            lblrowDelete.Visible = false;
        }

        private void GrdPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {

            int selectedRows = GrdPOSupplier.Row;
            if (GrdPOSupplier.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("PurInd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                    FrmV.ShowDialog(this);
                }
            }
            if (GrdPOSupplier.ColSel == 3)
            {


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbPOType.Text != "" && txtSuppCode.Text != "")
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Please Select Po Type and Supplier Code");
                    }
                }
            }
            if (GrdPOSupplier.ColSel == 6)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (Convert.ToString(GrdPOSupplier[selectedRows, 3]) != "")
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            //if (GrdPOSupplier.ColSel== 9 && e.KeyChar != (int)Keys.Escape && e.KeyChar == (int)Keys.Enter)
            //{
            //    if ((Convert.ToString(GrdPOSupplier[selectedRows, 1]) != "" || Convert.ToString(GrdPOSupplier[selectedRows, 3]) != "") && Convert.ToDouble(GrdPOSupplier[selectedRows, 9]) > 0)
            //    {
            //        PnlSchedule.BringToFront();
            //        GrpHd.SendToBack();
            //        GrbED.SendToBack();
            //        GrbSalesTax.SendToBack();
            //        GrbSubmit.SendToBack();
            //        TxtItemcode.Text = (GrdPOSupplier[selectedRows, 3]).ToString();
            //        TxtItemName.Text = (GrdPOSupplier[selectedRows, 4]).ToString();
            //        TxtOrderQty.Text = (GrdPOSupplier[selectedRows, 9]).ToString();
            //    }
            //}

        }

        private void GrdPOSupplier_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            check();
            int selectedRow = GrdPOSupplier.Row;
            if (GrdPOSupplier.ColSel == 18)
            {
                if (Convert.ToDouble(GrdPOSupplier[selectedRow, 18]) > 100)
                {

                    MessageBox.Show("Discount Percentage should not be greater then 100:", SW.strCompanyName);
                    GrdPOSupplier[selectedRow, 18] = "0.00";
                }
            }

            if (GrdPOSupplier.ColSel == 9)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
                {

                    if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
                    {

                        MessageBox.Show("Required Quantity should not be greater then Order Quantity:", SW.strCompanyName);
                        GrdPOSupplier[selectedRow, 9] = "0.00";
                    }
                    //else
                    //{
                    //    TxtItemcode.Text = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                    //    TxtItemName.Text = Convert.ToString(GrdPOSupplier[selectedRow, 4]);
                    //    TxtOrderQty.Text = Convert.ToString(GrdPOSupplier[selectedRow, 9]);
                    //    PnlSchedule.Visible = true;
                    //    PnlSchedule.BringToFront();
                    //    GrpHd.SendToBack();
                    //    GrbED.SendToBack();
                    //    GrbSalesTax.SendToBack();
                    //    GrbSubmit.SendToBack();

                    //    GrdSchedule.Rows.Clear();
                    //    GrdSchedule.Focus();

                    //    if (DtData1.Rows.Count >= 1)
                    //    {
                    //        GrdSchedule.Rows.Clear();
                    //        int intCount = DtData1.Rows.Count;

                    //        int intRow;
                    //        intRow = 0;
                    //        if (intCount > 0)
                    //        {
                    //            ////if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
                    //            ////{
                    //            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                    //            for (int i = 0; i <= intCount - 1; i++)
                    //            {
                    //                if (DtData1.Rows[i]["PurIndNo"].ToString() != "")
                    //                {
                    //                    if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1])) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                    //                    {
                    //                        GrdSchedule.Rows.Add();
                    //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                    //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                    //                        intRow++;
                    //                    }
                    //                }
                    //                else
                    //                {
                    //                    if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                    //                    {
                    //                        GrdSchedule.Rows.Add();
                    //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                    //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                    //                        intRow++;
                    //                    }
                    //                }
                    //            }
                    //            ScheduleCalc();

                    //            ////}
                    //        }
                    //    }
                    //}
                }

                //else
                //{
                //    //if (GridPOSupplier.CurrentRow.Cells[0].Value != "" && GridPOSupplier.CurrentRow.Cells[1].Value != "" && GridPOSupplier.CurrentRow.Cells[0].Value != null && GridPOSupplier.CurrentRow.Cells[1].Value != null && (GridPOSupplier.CurrentCell.ColumnIndex == 4))
                //    if ((!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])) || !string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 3]))) && (GrdPOSupplier.ColSel == 9))
                //    {
                //        if (Convert.ToDouble(GrdPOSupplier[selectedRow, 9]) > 0)
                //        {
                //            PnlSchedule.Visible = true;
                //            PnlSchedule.BringToFront();
                //            GrpHd.SendToBack();
                //            GrbED.SendToBack();
                //            GrbSalesTax.SendToBack();
                //            GrbSubmit.SendToBack();
                //            TxtItemcode.Text = (GrdPOSupplier[selectedRow, 3]).ToString();
                //            TxtItemName.Text = (GrdPOSupplier[selectedRow, 4]).ToString();
                //            TxtOrderQty.Text = (GrdPOSupplier[selectedRow, 9]).ToString();

                //            GrdSchedule.Rows.Clear();
                //            GrdSchedule.Focus();

                //            if (DtData1.Rows.Count >= 1)
                //            {
                //                GrdSchedule.Rows.Clear();
                //                int intCount = DtData1.Rows.Count;

                //                int intRow;
                //                intRow = 0;
                //                if (intCount > 0)
                //                {
                //                    ////if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
                //                    ////{
                //                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                //                    for (int i = 0; i <= intCount - 1; i++)
                //                    {
                //                        if (DtData1.Rows[i]["PurIndNo"].ToString() != "")
                //                        {
                //                            if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1])) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                //                            {
                //                                GrdSchedule.Rows.Add();
                //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                                intRow++;
                //                            }
                //                        }
                //                        else
                //                        {
                //                            if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                //                            {
                //                                GrdSchedule.Rows.Add();
                //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                                intRow++;
                //                            }
                //                        }
                //                    }
                //                    ScheduleCalc();

                //                    ////}
                //                }
                //            }
                //        }
                //    }
                //}
            }
            SubTotal();
        }

        private void GrdPOSupplier_Validated(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            SW.SWGetUserLocation(MdlAuto.StrUserName, txtSLocationCode, txtSLocationName);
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

        private void BtnGo_Click(object sender, EventArgs e)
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
                MessageBox.Show("Page Number Should Not be Empty");
            }

        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSupplierPO.Rows.Count > 1)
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
            if (GrdSupplierPO.Rows.Count > 1)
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
            FillGrid("");
            TxtPageNo_Validated("", e);
            txtSLocationCode.Focus();
        }

        private void txtCurrencyValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(txtCurrencyValue.Text, e);
        }

        private void TxtSTPer_KeyPress_1(object sender, KeyPressEventArgs e)
        {

        }


        private void CmbMatType_MouseDown(object sender, MouseEventArgs e)
        {

            ComboValidate();
        }

        private void ComboValidate()
        {
            if (CmbPOType.Text == "Select")
            {
                CmbMatType.Items.Clear();
                CmbMatType.Refresh();
                MessageBox.Show("Select The Purchase Order Type");

            }

        }

        private void CmbMatType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape || e.KeyCode == Keys.ShiftKey || e.KeyCode == Keys.Tab)
            {
                e.Handled = true;

            }
            else
            {
                ComboValidate();
            }

        }

        private void GrdPOSupplier_EnterCell(object sender, EventArgs e)
        {
            int selectedRow = GrdPOSupplier.Row;
            if (selectedRow != -2)
            {
                if (ShowRecord != "Cancel")
                {
                    if (GrdPOSupplier.ColSel == 9)
                    {

                        //GrdPOSupplier[selectedRow, 13] = Convert.ToString(GrdPOSupplier[selectedRow, 11]);
                        //SubTotal();
                        //GrdPOSupplier[selectedRow, 14] = Convert.ToString(GrdPOSupplier[selectedRow, 12]);

                        ChkOrdQty();
                        SubTotal();
                    }
                    if (GrdPOSupplier.ColSel == 13 || GrdPOSupplier.ColSel == 14)
                    {
                        ChkOrdQty();
                        SubTotal();
                    }

                    if (GrdPOSupplier.ColSel == 1)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            lblhelp1.Visible = true;
                        }
                    }
                    if (GrdPOSupplier.ColSel == 6 && Convert.ToString(GrdPOSupplier[selectedRow, 6]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    if (GrdPOSupplier.ColSel == 1 && Convert.ToString(GrdPOSupplier[selectedRow, 1]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    if (GrdPOSupplier.ColSel == 3 && Convert.ToString(GrdPOSupplier[selectedRow, 3]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    lblRowIns.Visible = true;
                    if (GrdPOSupplier.Rows.Count > 1)
                    {
                        lblrowDelete.Visible = true;
                    }
                    else
                    {
                        lblrowDelete.Visible = false;
                    }

                }
            }
        }

        private void GrdPOSupplier_LeaveCell(object sender, EventArgs e)
        {
            int selectdRow = GrdPOSupplier.Row;

            if (selectdRow != -2)
            {
                if (ShowRecord != "Cancel")
                {
                    //if (GrdPOSupplier.ColSel == 11)
                    //{
                    //GrdPOSupplier[selectdRow, 13] = Convert.ToString(GrdPOSupplier[selectdRow, 11]);
                    //SubTotal();
                    //GrdPOSupplier[selectdRow, 14] = Convert.ToString(GrdPOSupplier[selectdRow, 12]);
                    //}

                    ChkOrdQty();
                    SubTotal();


                    //if (GrdPOSupplier.ColSel == 9)
                    //{
                    //    if (StrAction == "Save")
                    //    {
                    //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectdRow, 1])))
                    //        {
                    //            if ((Convert.ToDouble(GrdPOSupplier[selectdRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectdRow, 9])))
                    //            {

                    //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
                    //                GrdPOSupplier[selectdRow, 9] = "0.00";


                    //            }
                    //        }

                    //    }
                    //}

                    if (GrdPOSupplier.ColSel == 12 || GrdPOSupplier.ColSel == 13)
                    {
                        ChkOrdQty();
                        SubTotal();
                    }
                    lblhelp1.Visible = false;
                    lblhelp2.Visible = false;
                    lblRowIns.Visible = false;
                    lblrowDelete.Visible = false;
                }
            }

        }

        private void TxtDelivery_Enter_1(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void TxtDelivery_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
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

                for (int i = 1; i < GrdPOSupplier.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["PurchaseIndentNote"] = Convert.ToString(GrdPOSupplier[i, 1]);
                    DRow1["ItemCode"] = Convert.ToString(GrdPOSupplier[i, 3]);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdPOSupplier[i, 9]);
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
                            if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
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
                          where ((row.Field<string>("PurIndNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData1.AsEnumerable()
                              where ((row.Field<string>("PurIndNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                              group row by new { PurIndNo = row.Field<string>("PurIndNo"), ItemCode = row.Field<string>("ItemCode") } into grp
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

        private void GrdPOSupplier_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (GrdPOSupplier.MouseRow > 0 && GrdPOSupplier.MouseCol > 0)
            {
                if (GrdPOSupplier.ColSel == 6)
                {
                    int selectedRow = GrdPOSupplier.Row;

                    if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "")
                    {

                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
                if (GrdPOSupplier.ColSel == 3)
                {
                    int selectedRow = GrdPOSupplier.Row;
                    if (Convert.ToString(GrdPOSupplier[selectedRow, 1]) == "")
                    {
                        if (CmbPOType.Text != "Select" && txtSuppCode.Text != "")
                        {

                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select Po Type and Supplier Code");
                        }
                    }
                }
                if (GrdPOSupplier.ColSel == 1)
                {
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
            }

        }

        private void GrdSupplierPO_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdSupplierPO.Row;

            if (GrdSupplierPO.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdSupplierPO[CurrentRow, 1]) != "")
                    {
                        if (GrdSupplierPO.ColSel == 9)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtLocationCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 5]);
                            TxtLocationName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 6]);
                            string sp = (Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string[] sps;
                            ChkPOClose.Visible = true;
                            sps = sp.Split("/".ToCharArray());
                            txtPoNo.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 1]).Substring(sps[0].Length - 9, 9);
                            //txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            TxtAccYr.Text = sps[1];
                            txtSuppCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 3]);
                            TxtSuppName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 4]);
                            DisplayHeaderTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string s = TxtPackFwdAmt.Text;
                            string s1 = TxtOtherCharges.Text;
                            DisplayDtTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));

                            DisplayScheduleTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            ChkPreClose.Visible = true;
                            TbCtrlSuppPo.SelectedTab = Add;
                            TxtLocationCode.Focus();
                            TxtPackFwdAmt.Text = s;
                            TxtOtherCharges.Text = s1;
                            ChkWithSchedule.Enabled = true;
                            SW.SWFormButtonStatus(this, "Update");
                            GrdSupplierPO.Col = 1;
                        }
                        else if (GrdSupplierPO.ColSel == 10)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if ((SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "Status", "Approved", "Purchase Order Approval")) == false)
                            {
                                return;
                            }
                            if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Supplier GRN"))
                            {
                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Purchase Order Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        FrmPOSupplier_Activated("", e);
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.POSupplierSelect("Delete", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "", "",TxtSItemCode.Text);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        GrdSupplierPO.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            ClearData();
                                            TxtSPoNo.Clear();
                                            if (GrdSupplierPO.Rows.Count > 1)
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
                                            FillGrid("");
                                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    GrdSupplierPO.Col = 1;
                                }
                            }
                        }
                        //else if (GrdPOSupplier.ColSel == 1)
                        //{
                        //    SW.SWRowHeaderNocomp(GrdSupplierPO);
                        //}
                    }
                }
            }
        }

        private void GrdSupplierPO_Click(object sender, EventArgs e)
        {

        }

        private void GrdPOSupplier_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdPOSupplier.Cols[9].Editor = this.textBox1;
            GrdPOSupplier.Cols[11].Editor = this.textBox2;
            GrdPOSupplier.Cols[13].Editor = this.textBox3;
            GrdPOSupplier.Cols[21].Editor = this.textBox4;
            GrdPOSupplier.Cols[18].Editor = this.TxtDis;
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (GrdSupplierPO.Rows.Count > 1)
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

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }


        private void check()
        {
            for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdPOSupplier[i + 1, 9]) == "")
                {
                    GrdPOSupplier[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 11]) == "")
                {
                    GrdPOSupplier[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 13]) == "")
                {
                    GrdPOSupplier[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 18]) == "")
                {
                    GrdPOSupplier[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 19]) == "")
                {
                    GrdPOSupplier[i + 1, 19] = "0.00";
                }
            }

        }

        private void ChkPreClose_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPreClose.Checked == true)
            {
                string ISPOAmd = "";
                ISPOAmd = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                if (Convert.ToString(ISPOAmd) == "")
                {
                    lblRem.Visible = true;
                    TxtRem.Visible = true;
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.POSupplierSelect("PRECLOSEPO", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "", "", "", MdlAuto.StrUserName, "", "", "",TxtSItemCode.Text);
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

        private void TxtDis_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtDis, e);
        }

        private void TxtDis_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtDis);
        }

        private void GrbSubmit_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_Enter(object sender, EventArgs e)
        {
            label24.Visible = true;
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtDepartName_Leave(object sender, EventArgs e)
        {
            label24.Visible = false;
        }

        private void TxtRequestBy_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RequestBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);
        }

        private void TxtRequestBy_Enter(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void TxtRequestBy_KeyDown(object sender, KeyEventArgs e)
        {


            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtRequestBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtRequestBy_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text != "")
            {

            }
        }

        private void GrdSupplierPO_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSupplierPO);
            GrdSupplierPO.Select(1, 1);
        }

        private void button1_Click(object sender, EventArgs e)
        {

            InnerPanel.Visible = true;
            GrpItemSelect.Visible = true;
            InnerPanel.BringToFront();
            GrpItemSelect.BringToFront();
            GrpCurrency.Visible = false;

            c1FlexGridItem.Rows.Count = 1;
            c1FlexGridItem.Rows.Count = 2;

            c1FlexGridItem.Visible = true;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable dt = new DataTable();
            dt = BL.POSupplierSelect("ItemType","", "", txtSuppCode.Text, "", "", "", "", "", "", CmbPOType.Text,TxtSItemCode.Text);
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i,5]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 10] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 5] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemName"].ToString();
                }
            }
            GrpItemSelect.Visible = false;
            SW.SWRowHeaderNocomp(GrdPOSupplier);
        }
        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are" +" "+ status + "" + Environment.NewLine;
            string PONo = Environment.NewLine + "PONO :" + " " + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "" + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;

            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "PURCHASE ORDER APPROVAL ";
            mail.Body = Msg + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
            if (PreparedByEmail != "")
            {
                mail.CC.Add(PreparedByEmail);
            }
            if(ApprovedByEmail != "")
            {
                mail.CC.Add(ApprovedByEmail);
            }
            if(RequstedByEmail != "")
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

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
            FrmV.ShowDialog(this);
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplier");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_Enter(object sender, EventArgs e)
        {

            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
                TxtSItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text.Length == 0)
            {
                TxtSItemCode.Text = "Press F1 For Choose";
                TxtSItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSItemCode_Layout(object sender, LayoutEventArgs e)
        {

        }

        private void GrdSupplierPO_AfterSort_1(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSupplierPO);
            GrdSupplierPO.Select(1, 1);
        }

        private void GrdSupplierPO_MouseClick_1(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdSupplierPO.Row;

            if (GrdSupplierPO.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdSupplierPO[CurrentRow, 1]) != "")
                    {
                        if (GrdSupplierPO.ColSel == 9)                         
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";                        
                            TxtLocationCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 5]);
                            TxtLocationName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 6]);
                            string sp = (Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                           // txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            txtPoNo.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 1]).Substring(sps[0].Length - 9, 9);
                            TxtAccYr.Text = sps[1];
                            txtSuppCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 3]);
                            TxtSuppName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 4]);
                            DisplayHeaderTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string s = TxtPackFwdAmt.Text;
                            string s1 = TxtOtherCharges.Text;
                            DisplayDtTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            DisplayScheduleTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            ChkPreClose.Visible = true;
                            TbCtrlSuppPo.SelectedTab = Add;
                            TxtLocationCode.Focus();
                            TxtPackFwdAmt.Text = s;
                            TxtOtherCharges.Text = s1;
                            ChkWithSchedule.Enabled = true;
                            SW.SWFormButtonStatus(this, "Update");
                            GrdSupplierPO.Col = 1;
                        }
                        else if (GrdSupplierPO.ColSel == 10)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if ((SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "Status", "Approved", "Purchase Order Approval")) == false)
                            {
                                return;
                            }
                            if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Supplier GRN"))
                            {
                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Purchase Order Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        FrmPOSupplier_Activated("", e);
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.POSupplierSelect("Delete", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "", "","");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        GrdSupplierPO.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            ClearData();
                                            TxtSPoNo.Clear();
                                            if (GrdSupplierPO.Rows.Count > 1)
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
                                            FillGrid("");
                                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    GrdSupplierPO.Col = 1;
                                }
                            }
                        }
                        //else if (GrdPOSupplier.ColSel == 1)
                        //{
                        //    SW.SWRowHeaderNocomp(GrdSupplierPO);
                        //}
                    }
                }
            }
        }

        private void BtnOk_Click_1(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i, 5]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 10] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 5] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemName"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdPOSupplier);
        }

        private void textBox5_Enter(object sender, EventArgs e)
        {

            SW.VisibleF1Hlp(DTP3, lblDate1, 0);
            lblDate1.Visible = true;
        }

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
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

        private void textBox5_Leave(object sender, EventArgs e)
        {

            lblDate1.Visible = false;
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
                    if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                    {
                        // if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtEffecDt.Text), "Purchase Order Date") == false)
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEffectiveDt.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void BtnOk_Click_2(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i, 5]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 10] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 5] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemName"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdPOSupplier);
        }

        private void GrpHd_Enter(object sender, EventArgs e)
        {

        }

        private void DTP11_ValueChanged(object sender, EventArgs e)
        {
            TxtValidupto.Text = Convert.ToDateTime(DTP11.Text).ToString("dd/MM/yyyy");
        }
    }
}