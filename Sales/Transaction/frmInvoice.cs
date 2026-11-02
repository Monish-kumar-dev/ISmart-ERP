using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmInvoice : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        BarcodeGenerator BG = new BarcodeGenerator();
        Blayer BL = new Blayer();
        int _intIncNo, Incno;
        String ShowRecord = "";
        bool flag;
        String StrAction, ErrorResult, TmpInc;
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtTax = new DataTable();
        DataTable DtAccountDet = new DataTable();
        DataTable DtTaxAllocate = new DataTable();
        DataRow DRow1, DRow2,DRow8;
        String Invoice = "Invoice";
        DataTable dt = new DataTable();
        DataSet Ds = new DataSet();

        String PrintDetail = "";
        

        private ReportDocument RptOut;
        String CustOrdNo, CustOrdDate, TariffNo = "";
        int i;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String PopUp = "";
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

        public frmInvoice(String Invoice1 = "")
        {

            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(Invoice1))
            {
                TbCtrlInvoice.TabPages.Remove(Edit);
                StrAction = "Update";
                BtnSubmit.Text = "&Update";
                ChkCancel.Visible = true;
                string sp = (Invoice1);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtInvNo.Text = Invoice1.Substring(sps[0].Length - 1, 7);

                DisplayHeaderTable(Invoice1);
                DisplayDtTable(Invoice1);
                DisplayPack(Invoice1, "SelectPack");
                DisplayJobCard1(Invoice1, "SelectJobCard");
                TbCtrlInvoice.SelectedTab = Add;
                CboInvType.Focus();

                TxtCustCode.Enabled = false;
                PopUp = "11";

            }
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;
            Btn1Cancel.Enabled = false;

        }
       
        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CboInvType.Text == "Purchase Return")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmInvoice_Load(object sender, EventArgs e)
        {
            try
            {

                if (PopUp == "")
                {
                    //CodeGen();
                    SW.SWRowHeaderNocomp(GrdType);
                    SW.SWRowHeaderNocomp(GridInvoice);
                    SW.SWGridColor(GrdPack1);
                    SW.SWRowHeaderNo(GrdPack1);
                    SW.SWGridColor(GrdBatch1);
                    SW.SWRowHeaderNo(GrdBatch1);
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                    LblFromToDate.Visible = false;
                    GridInvoice.Enabled = true;
                    SW.SetFunctionalrights("Marketing", "Invoice");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtCustCode.Focus();
                    TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                    WaterMark();
                    new FormBorderizer(this.Controls);
                    txtTCSPer.Text = "0.00";
                    CboType.Text = "Regular";

                    //CmbPageSize.SelectedIndex = 0;
                    //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";

                    GridInvoice.Cols[13].Editor = this.textBox11;
                    GridInvoice.Cols[19].Editor = this.textBox3;
                    GridInvoice.Cols[21].Editor = this.textBox1;
                    GridInvoice.Cols[24].Editor = this.textBox2;
                    GridInvoice.Cols[26].Editor = this.textBox14;
                    GridInvoice.Cols[30].Editor = this.textBox16;
                    GridInvoice.Cols[32].Editor = this.textBox4;
                    GridInvoice.Cols[28].Editor = this.textBox5;

                    DtData1.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("DCNo", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("PONo", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("NoPack", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("Pack", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
                    DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                    DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                    DtData1.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("DCNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("PONo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("PartCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                    DtData2.Columns.Add(new DataColumn("CSMNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("Rowno", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                    TxtLocationCode.Focus();

                    DtTax.Columns.Add(new DataColumn("TaxCode", typeof(string)));
                    DtTax.Columns.Add(new DataColumn("TaxDescription", typeof(string)));
                    DtTax.Columns.Add(new DataColumn("TaxAmount", typeof(string)));

                    DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                    DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));
                    ChkRound.Checked = true;
                    TxtLocationCode.Focus();
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode1("viwinvcodegen", "IncNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "LocationCode", TxtLocationCode.Text);
                if (CboInvType.Text == "Labour" || CboInvType.Text == "Service")
                {
                    TxtInvNo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
                }
                else
                {
                    TxtInvNo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
                }
                TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                SqlConnection con;
                con = SW.SwotConnection();

                if (CboInvType.Text == "Labour" || CboInvType.Text == "Service")
                {
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_InvoiceHd1 where  InvoiceType in ('Labour','Service') and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and LocationCode='" + TxtLocationCode.Text + "' ", con);
                    SDA.Fill(DS, "Tbl_InvoiceHd1");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                        {
                            Incno = 1;
                        }
                        else
                        {
                            Incno = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                        }
                    }
                    TmpInc = Convert.ToString(string.Format("{0:D4}", Incno));
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtInvNo.Text = "LA2" + TmpInc;
                }
                else
                {
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from viwinvcodegen where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and LocationCode='" + TxtLocationCode.Text + "' ", con);
                    SDA.Fill(DS, "viwinvcodegen");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                        {
                            Incno = 1;
                        }
                        else
                        {
                            Incno = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                        }
                    }
                    if (MdlAuto.ini_ReportPreFix == null)
                    {
                        TxtInvNo.Text = "M/" + Convert.ToString(string.Format("{0:D5}", Incno));
                    }
                    else
                    {
                        TxtInvNo.Text = MdlAuto.ini_ReportPreFix + "/" + Convert.ToString(string.Format("{0:D5}", Incno));

                    }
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
            else if (StrAction == "Delete")
            {
                StrFlagtype = "Delete";
                InsertTable(StrFlagtype);
            }
        }

        private void Digit()
        {
            if (TxtDiscount.Text == "") TxtDiscount.Text = "0.00";
            if (TxtEdAmt.Text == "") TxtEdAmt.Text = "0.00";
            if (TxtTaxAmt.Text == "") TxtTaxAmt.Text = "0.00";
            if (TxtAmoramt.Text == "") TxtAmoramt.Text = "0.00";
            if (TxtPackAmt.Text == "") TxtPackAmt.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
            if (TxtSubTot.Text == "") TxtSubTot.Text = "0.00";
            if (TxtGrand.Text == "") TxtGrand.Text = "0.00";
            if (TxtAssValue.Text == "") TxtAssValue.Text = "0.00";
            if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.00";
            if (TxtSerTaxAmt.Text == "") TxtSerTaxAmt.Text = "0.00";
            if (TxtAssValue.Text == "") TxtAssValue.Text = "0.00";
            if (txtTCSPer.Text == "") txtTCSPer.Text = "0.00";
            if (txtTcsAmount.Text == "") txtTcsAmount.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
            if (TxtKKCessPer.Text == "") TxtKKCessPer.Text = "0.00";
            if (TxtKKCessAmount.Text == "") TxtKKCessAmount.Text = "0.00";
        }

        public void DisplayHeaderTable(String InvoiceNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Invoiceselect1(InvoiceNo, "SelectHd", "", "", "", "", "", "", "", "", "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {

                    if (DS.Tables[0].Rows[0]["InvoiceType"].ToString() == "Labour" || DS.Tables[0].Rows[0]["InvoiceType"].ToString() == "Service")
                    {
                        string[] sps;
                        sps = InvoiceNo.Split("/".ToCharArray());
                        TxtInvNo.Text = Convert.ToString(InvoiceNo.Substring(sps[0].Length - 7, 7));
                    }
                    else
                    {
                        string[] sps;
                        sps = InvoiceNo.Split("/".ToCharArray());
                        TxtInvNo.Text = Convert.ToString(InvoiceNo.Substring(sps[0].Length - 1, 7));
                    }

                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["InvoiceDate"]) == "")
                    {
                        TxtInvDt.Text = "";
                    }
                    else
                    {
                        TxtInvDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["InvoiceDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                    TxtCustWoNo.Text = DS.Tables[0].Rows[0]["CustomerPoNo"].ToString();
                    TxtCustWoDt.Text = DS.Tables[0].Rows[0]["CustomerPoDate"].ToString();
                    TxtRefNo.Text = DS.Tables[0].Rows[0]["ReferenceNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ReferenceDate"]) == "")
                    {
                        txtRefDate.Text = "";
                    }
                    else
                    {
                        txtRefDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ReferenceDate"]).ToString("dd/MM/yyyy"));
                    }
                    CboInvType.Text = DS.Tables[0].Rows[0]["InvoiceType"].ToString();
                    TxtPreparation.Text = DS.Tables[0].Rows[0]["DatePrepare"].ToString();
                    TxtRemovalTime.Text = DS.Tables[0].Rows[0]["DateRemoval"].ToString();
                    TxtVehNo.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    TxtCredit.Text = DS.Tables[0].Rows[0]["CreditDays"].ToString();
                    TxtTariffNo.Text = DS.Tables[0].Rows[0]["TariffNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Payment"]) == "")
                    {
                        TxtPayment.Text = "";
                    }
                    else
                    {
                        TxtPayment.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["Payment"]).ToString("dd/MM/yyyy"));
                    }
                    TxtAgainst.Text = DS.Tables[0].Rows[0]["AgainstForm"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtDescripe.Text = DS.Tables[0].Rows[0]["Description"].ToString();
                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DiscountPer"].ToString();
                    TxtDisAmt.Text = DS.Tables[0].Rows[0]["DiscountAmt"].ToString();
                    TxtPackAmt.Text = DS.Tables[0].Rows[0]["PackingAmt"].ToString();
                    TxtEdAmt.Text = DS.Tables[0].Rows[0]["EDAmt"].ToString();
                    TxtTaxAmt.Text = DS.Tables[0].Rows[0]["TaxAmt"].ToString();
                    TxtSerTaxAmt.Text = DS.Tables[0].Rows[0]["ServiceTaxAmt"].ToString();
                    TxtSubTot.Text = DS.Tables[0].Rows[0]["SubTotal"].ToString();
                    TxtAssValue.Text = DS.Tables[0].Rows[0]["AssValue"].ToString();
                    TxtNetTot.Text = DS.Tables[0].Rows[0]["NetAmount"].ToString();
                    TxtRndAmt.Text = DS.Tables[0].Rows[0]["RoundAmount"].ToString();
                    TxtAmoramt.Text = DS.Tables[0].Rows[0]["AmorAmount"].ToString();
                    TxtGrand.Text = DS.Tables[0].Rows[0]["GrandTotal"].ToString();
                    TxtKKCessPer.Text = DS.Tables[0].Rows[0]["KKCessPer"].ToString();
                    TxtKKCessAmount.Text = DS.Tables[0].Rows[0]["KKCessAmount"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[0]["FromDt"]) == "")
                    {
                        TxtFromDt.Text = "";
                    }
                    else
                    {
                        TxtFromDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["FromDt"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ToDate"]) == "")
                    {
                        TxtToDt.Text = "";
                    }
                    else
                    {
                        TxtToDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtPaymentTerms.Text = DS.Tables[0].Rows[0]["PaymentTerms"].ToString();
                    TxtModeOfTransport.Text = DS.Tables[0].Rows[0]["ModeOfTransport"].ToString();
                    CboType.Text = DS.Tables[0].Rows[0]["Type"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtTaxTotal.Text = DS.Tables[0].Rows[0]["TotalAmount"].ToString();
                    txtDeliveryLocation.Text = DS.Tables[0].Rows[0]["DeliveryLocation"].ToString();
                    txtTCSPer.Text = DS.Tables[0].Rows[0]["TCSPer"].ToString();
                    txtTcsAmount.Text = DS.Tables[0].Rows[0]["TCSAmount"].ToString();
                    TxtSBcessAmount.Text = DS.Tables[0].Rows[0]["SBCessTotal"].ToString();
                    if (txtDeliveryLocation.Text != "")
                    {
                        ChkDelivery.Checked = true;
                    }
                    else
                    {
                        ChkDelivery.Checked = false;
                    }
                    if (DS.Tables[0].Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                        LblReason.Visible = true;
                        TxtReason.Visible = true;
                        ChkCancel.Enabled = false;
                        TxtReason.Enabled = false;
                    }
                    else
                    {
                        LblReason.Visible = false;
                        TxtReason.Visible = false;
                        ChkCancel.Checked = false;
                        ChkCancel.Enabled = true;
                        TxtReason.Enabled = true;
                    }
                    TxtReason.Text = DS.Tables[0].Rows[0]["Reason"].ToString();
                    TxtOtherCharges.Text = DS.Tables[0].Rows[0]["OtherCharges"].ToString();

                    if (DS.Tables[0].Rows[0]["SemiFinished"].ToString() == "1")
                    {
                        ChkSemiFinished.Checked = true;
                    }
                    else
                    {
                        ChkSemiFinished.Checked = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InvoiceNo)
        {
            try
            {
                DataSet DS = new DataSet();
                GridInvoice.Rows.Count = 1;
                DS = BL.Invoiceselect1(InvoiceNo, "SelectDt", "", "", "", "", "", "", "", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {

                    for (int i = 0; i < row; i++)
                    {
                        GridInvoice.Rows.Add();
                        GridInvoice[i + 1, 1] = DS.Tables[0].Rows[i]["DCNo"].ToString();
                        String DcDate;
                        DcDate = Convert.ToString(DS.Tables[0].Rows[i]["DCDate"].ToString());
                        if (DcDate.ToString() == "")
                        {
                            GridInvoice[i + 1, 2] = "";
                        }
                        else
                        {
                            GridInvoice[i + 1, 2] = Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                        }
                        GridInvoice[i + 1, 3] = DS.Tables[0].Rows[i]["PlanNo"].ToString();
                        String PlanDate;
                        PlanDate = Convert.ToString(DS.Tables[0].Rows[i]["PlanDate"].ToString());
                        if (PlanDate.ToString() == "")
                        {
                            GridInvoice[i + 1, 4] = "";
                        }
                        else
                        {
                            GridInvoice[i + 1, 4] = Convert.ToDateTime(PlanDate).ToString("dd/MM/yyyy");
                        }
                        GridInvoice[i + 1, 5] = DS.Tables[0].Rows[i]["SchNo"].ToString();
                        String SchDate;
                        SchDate = Convert.ToString(DS.Tables[0].Rows[i]["SchDate"].ToString());
                        if (SchDate.ToString() == "")
                        {
                            GridInvoice[i + 1, 6] = "";
                        }
                        else
                        {
                            GridInvoice[i + 1, 6] = Convert.ToDateTime(SchDate).ToString("dd/MM/yyyy");
                        }
                        GridInvoice[i + 1, 7] = DS.Tables[0].Rows[i]["PONo"].ToString();
                        String PoDate;
                        PoDate = Convert.ToString(DS.Tables[0].Rows[i]["PODate"].ToString());
                        if (PoDate.ToString() == "")
                        {
                            GridInvoice[i + 1, 8] = "";
                        }
                        else
                        {
                            GridInvoice[i + 1, 8] = Convert.ToDateTime(PoDate).ToString("dd/MM/yyyy");
                        }
                        GridInvoice[i + 1, 9] = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GridInvoice[i + 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                        GridInvoice[i + 1, 11] = DS.Tables[0].Rows[i]["PrintPartName"].ToString();
                        GridInvoice[i + 1, 36] = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GridInvoice[i + 1, 37] = DS.Tables[0].Rows[i]["DrawingNo"].ToString();
                        GridInvoice[i + 1, 38] = DS.Tables[0].Rows[i]["SalesType"].ToString();
                        GridInvoice[i + 1, 39] = DS.Tables[0].Rows[i]["ContractType"].ToString();
                        DataSet Dt = new DataSet();
                        Dt = BL.Invoiceselect1(InvoiceNo, "SelectPackAmt", DS.Tables[0].Rows[i]["PartCode"].ToString(), DS.Tables[0].Rows[i]["PONo"].ToString(), "", "", "", "", "", "", "", "", "");
                        if (Dt.Tables[0].Rows.Count > 0)
                        {
                            GridInvoice[i + 1, 12] = Dt.Tables[0].Rows[0]["Qty"].ToString();
                        }

                        GridInvoice[i + 1, 13] = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GridInvoice[i + 1, 14] = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GridInvoice[i + 1, 16] = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GridInvoice[i + 1, 17] = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GridInvoice[i + 1, 18] = DS.Tables[0].Rows[i]["AmorQty"].ToString();
                        GridInvoice[i + 1, 19] = DS.Tables[0].Rows[i]["AmorRate"].ToString();
                        GridInvoice[i + 1, 20] = DS.Tables[0].Rows[i]["AmorAmount"].ToString();
                        GridInvoice[i + 1, 21] = DS.Tables[0].Rows[i]["EDPer"].ToString();
                        GridInvoice[i + 1, 22] = DS.Tables[0].Rows[i]["EDAmt"].ToString();
                        GridInvoice[i + 1, 23] = DS.Tables[0].Rows[i]["TaxType"].ToString();
                        GridInvoice[i + 1, 24] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                        GridInvoice[i + 1, 25] = DS.Tables[0].Rows[i]["TaxAmt"].ToString();
                        GridInvoice[i + 1, 26] = DS.Tables[0].Rows[i]["SerTaxPer"].ToString();
                        GridInvoice[i + 1, 27] = DS.Tables[0].Rows[i]["SerTaxAmt"].ToString();
                        GridInvoice[i + 1, 28] = DS.Tables[0].Rows[i]["SBCessPer"].ToString();
                        GridInvoice[i + 1, 29] = DS.Tables[0].Rows[i]["SBCessAmount"].ToString();
                        GridInvoice[i + 1, 30] = DS.Tables[0].Rows[i]["PackPer"].ToString();
                        GridInvoice[i + 1, 31] = DS.Tables[0].Rows[i]["PackAmt"].ToString();
                        GridInvoice[i + 1, 32] = DS.Tables[0].Rows[i]["ForwardingPer"].ToString();
                        GridInvoice[i + 1, 33] = DS.Tables[0].Rows[i]["ForwardingAmt"].ToString();
                        GridInvoice[i + 1, 34] = DS.Tables[0].Rows[i]["TotalAmount"].ToString();

                        GridInvoice[i + 1, 40] = DS.Tables[0].Rows[i]["EdTaxCode"].ToString();
                        GridInvoice[i + 1, 41] = DS.Tables[0].Rows[i]["SalesTaxCode"].ToString();
                        GridInvoice[i + 1, 42] = DS.Tables[0].Rows[i]["ServiceTaxCode"].ToString();
                        GridInvoice[i + 1, 43] = DS.Tables[0].Rows[i]["SBTaxCode"].ToString();
                        GridInvoice[i + 1, 44] = DS.Tables[0].Rows[i]["Description"].ToString();
                      

                    }
                    CalTotal();
                    SubTotal();
                    TaxTotal();
                    CallAccountDetails();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPack(String InvoiceNo, String Type)
        {
            try
            {
                Type = "SelectPack";
                string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                DtData1 = BL.DeleteInvoice1(com, Type, "", "", "", "", "", "", "", "", "", "", "");
                // FillInnerGrid(DtData1, "DtData1");
                // QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayJobCard(String InvoiceNo, String Type)
        {
            try
            {
                DataTable Dt = new DataTable();
                Type = "SelectJobCard";
                String com1 = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                Dt = BL.DeleteInvoice1(InvoiceNo, Type, "", "", "", "", "", "", "", "", "", "", "");

                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["InvoiceNo"] = Convert.ToString(Dt.Rows[i]["InvoiceNo"].ToString());
                    DRow2["DCNo"] = Convert.ToString(Dt.Rows[i]["DCNo"].ToString());
                    DRow2["PONo"] = Convert.ToString(Dt.Rows[i]["PONo"].ToString());
                    DRow2["PartCode"] = Convert.ToString(Dt.Rows[i]["PartCode"].ToString());
                    DRow2["JobCardNo"] = Convert.ToString(Dt.Rows[i]["JobCardNo"].ToString());
                    DRow2["Qty"] = Convert.ToDouble(Dt.Rows[i]["Qty"]);
                    DRow2["CSMNo"] = Convert.ToString(Dt.Rows[i]["CSMNo"].ToString());
                    DRow2["SINO"] = Convert.ToInt32(Dt.Rows[i]["SINO"]);
                    DRow2["Rowno"] = Convert.ToInt32(Dt.Rows[i]["Rowno"]);
                    DRow2["PlanNo"] = Convert.ToString(Dt.Rows[i]["PlanNo"].ToString());
                    DtData2.Rows.Add(DRow2);
                }

                FillInnerGrid1(DtData2, "DtData2");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplayJobCard1(String InvoiceNo, String Type)
        {
            try
            {

                DtData2.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PONo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData2.Columns.Add(new DataColumn("CSMNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("Rowno", typeof(int)));
                DtData2.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DataTable Dt = new DataTable();
                Type = "SelectJobCard";
                String com1 = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                Dt = BL.DeleteInvoice1(InvoiceNo, Type, "", "", "", "", "", "", "", "", "", "", "");
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["InvoiceNo"] = Convert.ToString(Dt.Rows[i]["InvoiceNo"].ToString());
                    DRow2["DCNo"] = Convert.ToString(Dt.Rows[i]["DCNo"].ToString());
                    DRow2["PONo"] = Convert.ToString(Dt.Rows[i]["PONo"].ToString());
                    DRow2["PartCode"] = Convert.ToString(Dt.Rows[i]["PartCode"].ToString());
                    DRow2["JobCardNo"] = Convert.ToString(Dt.Rows[i]["JobCardNo"].ToString());
                    DRow2["Qty"] = Convert.ToDouble(Dt.Rows[i]["Qty"]);
                    DRow2["CSMNo"] = Convert.ToString(Dt.Rows[i]["CSMNo"].ToString());
                    DRow2["SINO"] = Convert.ToInt32(Dt.Rows[i]["SINO"]);
                    DRow2["Rowno"] = Convert.ToInt32(Dt.Rows[i]["Rowno"]);
                    DRow2["PlanNo"] = Convert.ToString(Dt.Rows[i]["PlanNo"].ToString());
                    DtData2.Rows.Add(DRow2);
                }
                FillInnerGrid1(DtData2, "DtData2");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void QuantityCal()
        {
            int CurrentRow = GridInvoice.Row;
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdPack1.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value);
                _Rate = Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdPack1.Rows[i].Cells[2].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdPack1.Rows[i].Cells[2].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal1.Text = _TotAmt.ToString();
                GridInvoice[i + 1, 12] = Convert.ToDouble(_TotAmt);
            }
            Double _AmountJob, _GridAmountJob, _TotAmtJob;
            _TotAmtJob = 0;
            for (int i = 0; i < GrdBatch1.RowCount - 1; i++)
            {
                _AmountJob = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                GrdBatch1.Rows[i].Cells[1].Value = Convert.ToDouble(_AmountJob);
                _GridAmountJob = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                _TotAmtJob = _TotAmtJob + _GridAmountJob;
                TxtJobTotal1.Text = _TotAmtJob.ToString();
            }
        }

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }


            if (CboInvType.Text != "Scrap" && CboInvType.Text != "Purchase Return" && CboInvType.Text != "Supplementry")
            {
                if (ChkInnerStockCheck() == false)
                {
                    MessageBox.Show("Jobcard Quantity mismatch", MdlAuto.StrComputerName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DCNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DCDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SchNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SchDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PONo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PODate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AmorRate", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AmorAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EDPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EDAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TaxType", typeof(String)));
            DtData.Columns.Add(new DataColumn("TaxPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TaxAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SerTaxPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SerTaxAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PackPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PackAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ForwardingPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ForwardingAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("AmorQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PrintPartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawingNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SBCessPer", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SBCessAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SalesType", typeof(String)));
            DtData.Columns.Add(new DataColumn("ContractType", typeof(String)));
            DtData.Columns.Add(new DataColumn("EDTaxCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SalesTaxCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ServiceTaxCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SBTaxCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));

            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InvoiceNo"] = Convert.ToString(com);
                DRow["DCNo"] = Convert.ToString(GridInvoice[i + 1, 1]);
                DRow["DCDate"] = Convert.ToString(GridInvoice[i + 1, 2]);
                DRow["PlanNo"] = Convert.ToString(GridInvoice[i + 1, 3]);
                DRow["PlanDate"] = Convert.ToString(GridInvoice[i + 1, 4]);
                DRow["SchNo"] = Convert.ToString(GridInvoice[i + 1, 5]);
                DRow["SchDate"] = Convert.ToString(GridInvoice[i + 1, 6]);
                DRow["PONo"] = Convert.ToString(GridInvoice[i + 1, 7]);
                DRow["PODate"] = Convert.ToString(GridInvoice[i + 1, 8]);
                DRow["PartCode"] = Convert.ToString(GridInvoice[i + 1, 9]);
                DRow["PartName"] = Convert.ToString(GridInvoice[i + 1, 36]);
                DRow["PrintPartName"] = Convert.ToString(GridInvoice[i + 1, 11]);
                DRow["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 13]);
                DRow["Uom"] = Convert.ToString(GridInvoice[i + 1, 14]);
                DRow["Rate"] = Convert.ToDouble(GridInvoice[i + 1, 16]);
                DRow["Amount"] = Convert.ToDouble(GridInvoice[i + 1, 17]);
                DRow["AmorQty"] = Convert.ToDouble(GridInvoice[i + 1, 18]);
                DRow["AmorRate"] = Convert.ToDouble(GridInvoice[i + 1, 19]);
                DRow["AmorAmount"] = Convert.ToDouble(GridInvoice[i + 1, 20]);
                DRow["EDPer"] = Convert.ToDouble(GridInvoice[i + 1, 21]);
                DRow["EDAmt"] = Convert.ToDouble(GridInvoice[i + 1, 22]);
                DRow["TaxType"] = Convert.ToString(GridInvoice[i + 1, 23]);
                DRow["TaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 24]);
                DRow["TaxAmt"] = Convert.ToDouble(GridInvoice[i + 1, 25]);
                DRow["SerTaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 26]);
                DRow["SerTaxAmt"] = Convert.ToDouble(GridInvoice[i + 1, 27]);
                DRow["SBCessPer"] = Convert.ToDouble(GridInvoice[i + 1, 28]);
                DRow["SBCessAmount"] = Convert.ToDouble(GridInvoice[i + 1, 29]);
                DRow["PackPer"] = Convert.ToDouble(GridInvoice[i + 1, 30]);
                DRow["PackAmt"] = Convert.ToDouble(GridInvoice[i + 1, 31]);
                DRow["ForwardingPer"] = Convert.ToDouble(GridInvoice[i + 1, 32]);
                DRow["ForwardingAmt"] = Convert.ToDouble(GridInvoice[i + 1, 33]);
                DRow["TotalAmount"] = Convert.ToDouble(GridInvoice[i + 1, 34]);
                DRow["DrawingNo"] = Convert.ToString(GridInvoice[i + 1, 37]);
                DRow["SalesType"] = Convert.ToString(GridInvoice[i + 1, 38]);
                DRow["ContractType"] = Convert.ToString(GridInvoice[i + 1, 39]);
                DRow["SINO"] = Convert.ToInt32(i + 1);

                DRow["EDTaxCode"] = Convert.ToString(GridInvoice[i + 1, 40]);
                DRow["SalesTaxCode"] = Convert.ToString(GridInvoice[i + 1, 41]);
                DRow["ServiceTaxCode"] = Convert.ToString(GridInvoice[i + 1, 42]);
                DRow["SBTaxCode"] = Convert.ToString(GridInvoice[i + 1, 43]);
                DRow["Description"] = Convert.ToString(GridInvoice[i + 1, 44]);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                PrintDetail = PrintDetail + "TD" + TxtCustWoNo.Text + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "Itemcode", Convert.ToString(GridInvoice[i + 1, 9])) + "\r\n" +//Shopcode+PO+Customer partno
                    com.ToString() + "\t" +//Invoiceno
                    TxtInvDt.Text.Replace("/", "") + Convert.ToString(GridInvoice[i + 1, 13]) + "\t" +//InvoiceDate+Qty
                    Convert.ToString(GridInvoice[i + 1, 34]) + "\t" +//Total Invoice Value
                    SW.SWGet_Name("TariffNo", "Tbl_Itemhd", "Itemcode", Convert.ToString(GridInvoice[i + 1, 9])) + Convert.ToString(GridInvoice[i + 1, 22]) + "\t" + //Tariff+ED
                    "0" + "\t" + Convert.ToString(GridInvoice[i + 1, 29]) + "\t" + //Cess+Ecess
                   Convert.ToString(GridInvoice[i + 1, 25]) + "\t" +//VAT or CST
                   Convert.ToString(GridInvoice[i + 1, 16]) + "\t" + //Unit Rate
                   Convert.ToString(GridInvoice[i + 1, 17]) + "\t" +//Sub Total
                   Convert.ToString(GridInvoice[i + 1, 29]) + "\t" +//cess
                   "0" + "\t" +//ecess
                   "0" + "\t" +
                   Convert.ToString(GridInvoice[i + 1, 25]) + "\t" + //VAT or CST
                   "0" + "\r\n";


            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;

            

            string EDAmtWord = "", NetAmtWord = "", RndAmtWord = "", TaxAmtWord = "", SerTaxAmtWord = "", TotTaxAmt = "";

            if (TxtEdAmt.Text != "0.00")
            {
                EDAmtWord = SW.SWAmtToWord(TxtEdAmt.Text);
            }
            if (TxtNetTot.Text != "0.00")
            {
                NetAmtWord = SW.SWAmtToWord(TxtNetTot.Text);
            }
            if (TxtTaxAmt.Text != "0.00")
            {
                TaxAmtWord = SW.SWAmtToWord(TxtTaxAmt.Text);
            }
            if (TxtSerTaxAmt.Text != "0.00")
            {
                SerTaxAmtWord = SW.SWAmtToWord(TxtSerTaxAmt.Text);
            }
            if (TxtRndAmt.Text != "0.00")
            {
                RndAmtWord = SW.SWAmtToWord(TxtRndAmt.Text);
            }

            String IncNo;
            if (CboInvType.Text == "Labour" || CboInvType.Text == "Service")
            {
                IncNo = TxtInvNo.Text.Substring(3, 4);
            }
            else
            {
                IncNo = TxtInvNo.Text.Substring(2, 5);
            }
            string Cncel;
            if (ChkCancel.Checked == true)
            {
                Cncel = "1";
            }
            else
            {
                Cncel = "0";
            }

            String Semi = "0";
            if (ChkSemiFinished.Checked == true)
            {
                Semi = "1";
            }
            else
            {
                Semi = "0";
            }
            DataTable DtAllocate4 = new DataTable();
            DataTable DtData4 = new DataTable();
            DataRow DRow4, DRow7;

            DtData4.Columns.Add(new DataColumn("TaxCode", typeof(String)));
            DtData4.Columns.Add(new DataColumn("TaxDescription", typeof(String)));
            DtData4.Columns.Add(new DataColumn("TaxAmount", typeof(String)));
            DtData4.Columns.Add(new DataColumn("SlNo", typeof(String)));
            for (int j = 1; j < GrdTaxDetails.Rows.Count; j++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["TaxCode"] = Convert.ToString(GrdTaxDetails[j, 1]);
                DRow4["TaxDescription"] = Convert.ToString(GrdTaxDetails[j, 2]);
                DRow4["TaxAmount"] = Convert.ToDouble(GrdTaxDetails[j, 3]);
                DRow4["SlNo"] = Convert.ToInt32(j);
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }
            DataTable dtaccount = new DataTable();


            dtaccount.Columns.Add(new DataColumn("ByTo", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccCode", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccName", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Debit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Credit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("SlNo", typeof(string)));


            for (int k = 1; k < GrdAccount.Rows.Count; k++)
            {
                DRow7 = dtaccount.NewRow();
                DRow7["ByTo"] = Convert.ToString(GrdAccount[k, 1]);
                DRow7["AccCode"] = Convert.ToString(GrdAccount[k, 2]);
                DRow7["AccName"] = Convert.ToString(GrdAccount[k, 3]);
                DRow7["Debit"] = Convert.ToString(GrdAccount[k, 4]);
                DRow7["Credit"] = Convert.ToString(GrdAccount[k, 5]);
                DRow7["SlNo"] = (k).ToString();
                dtaccount.Rows.Add(DRow7);
            }
            CboType.SelectedIndex = 0;


            DtInsert = BL.Invoice1(com.ToString(), TxtInvDt.Text, IncNo, TxtAccYear.Text, TxtCustCode.Text, TxtCustName.Text, TxtCustWoNo.Text, TxtCustWoDt.Text, TxtRefNo.Text,
            txtRefDate.Text, CboInvType.Text, TxtPreparation.Text, TxtRemovalTime.Text, TxtVehNo.Text, TxtCredit.Text, TxtTariffNo.Text, TxtPayment.Text, TxtAgainst.Text,
            TxtRemarks.Text, TxtDescripe.Text, TxtDiscount.Text, TxtDisAmt.Text, TxtPackAmt.Text, TxtEdAmt.Text, TxtTaxAmt.Text, TxtSerTaxAmt.Text, TxtSubTot.Text,
            TxtAssValue.Text, TxtNetTot.Text, TxtRndAmt.Text, TxtAmoramt.Text, TxtGrand.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtFromDt.Text, TxtToDt.Text, EDAmtWord.ToString(), NetAmtWord.ToString(), TaxAmtWord.ToString(),
            SerTaxAmtWord.ToString(), TotTaxAmt.ToString(), Type, DtAllocate, DtAllocate1, DtAllocate2, TxtPaymentTerms.Text, TxtModeOfTransport.Text, RndAmtWord.ToString(),
            CboType.Text, TxtLocationCode.Text, TxtTaxTotal.Text, txtDeliveryLocation.Text, txtTCSPer.Text, txtTcsAmount.Text, Cncel, TxtReason.Text, TxtSBcessAmount.Text,
            TxtOtherCharges.Text, TxtKKCessPer.Text, TxtKKCessAmount.Text, BG.Encode(PrintDetail, picEncodedBarCode.Height, picEncodedBarCode.Width, "QR", picEncodedBarCode), DtAllocate4, dtaccount,Semi);

            DataSet Deletedt = BL.Invoiceselect1(com.ToString(), "Del1", "", "", "", "", "", "", "", "", "", "", "");

            if (Convert.ToDouble(TxtRndAmt.Text) > 0 && ChkCancel.Checked == false)
            {
                string CreditAccount = "0";
                string DebitAccount = "0";
                string DebitAccountName = "";
                string CreditAccountName = "";

                for (int i = 1; i < GrdAccount.Rows.Count; i++)
                {
                    string ByTo = GrdAccount.Rows[i][1].ToString();
                    string AccCode = GrdAccount.Rows[i][2].ToString();
                    string Debit = GrdAccount.Rows[i][4].ToString();
                    string Credit = GrdAccount.Rows[i][5].ToString();

                    for (int j = 1; j <= GrdAccount.Rows.Count - 1; j++)
                    {
                        if (CreditAccount == "0")
                        {
                            if (GrdAccount.Rows[j][1].ToString() == "TO")
                            {
                                CreditAccount = GrdAccount.Rows[j][2].ToString();
                                CreditAccountName = GrdAccount.Rows[j][3].ToString();
                            }
                        }
                    }
                    for (int j = 1; j <= GrdAccount.Rows.Count - 1; j++)
                    {
                        if (DebitAccount == "0")
                        {
                            if (GrdAccount.Rows[j][1].ToString() == "BY")
                            {
                                DebitAccount = GrdAccount.Rows[j][2].ToString();
                                DebitAccountName = GrdAccount.Rows[j][3].ToString();
                            }
                        }
                    }

                    string AccountCode = GrdAccount.Rows[i][2].ToString();
                    Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i][4].ToString());
                    String salHead = "", Narration;
                    if (i == 1)
                    {
                        salHead = AccountCode;
                    }
                    Narration = "Invoice";
                    DataTable dtTrans = new DataTable();

                    if (ByTo == "TO")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtInvDt.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GS", "BY", MdlAuto.StrAccYear, "", TxtInvDt.Text, "0", DebitAccount, "", "", "Insert", "");
                    }
                    if (ByTo == "BY")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtInvDt.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GS", "BY", MdlAuto.StrAccYear, "", TxtInvDt.Text, "0", CreditAccount, "", "", "Insert", "");
                    }
                }
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    string strFormula = "({Tbl_InvoiceHd1.InvoiceNo} = '" + com.ToString() + "')";
                    if (CboType.Text == "Regular")
                    {
                        FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                        frmrep1.Show();
                    }
                    else
                    {
                        FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "");
                        frmrep2.Show();
                    }
                }

                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdPack1.Rows.Clear();
                GrdBatch1.Rows.Clear();
                SW.SWCntrlsClear(this);
                TxtboxClear();
                SW.SetFunctionalrights("Marketing", "Invoice");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ShowRecord = "Cancel";
                GridInvoice.Rows.Count = 1;
                GridInvoice.Rows.Count = 2;
                CboType.Text = "Regular";
                TxtLocationCode.Focus();
                TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                ChkCancel.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                GridInvoice.AllowEditing = true;
                TxtCustCode.Enabled = true;
                ChkRound.Checked = true;
                //CmbPayMode.SelectedIndex = -1;
                //ChkDirectDelivery.Checked = false;
                //ChkDirectDelivery.Visible = false;
                //ChkDirectDelivery.Enabled = true;
                //chkBillableDc.Checked = false;
                //chkBillableDc.Visible = false;
                //chkBillableDc.Enabled = true;
                //chkBillableDc.Visible = false;
                //CodeGen();
            }
            else
            {
                DataSet Deletedt1 = new DataSet();
                Deletedt1 = BL.Invoiceselect1(com.ToString(), "Del1", "", "", "", "", "", "", "", "", "", "", "");
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "EDTaxCode":
                        GridInvoice[GridInvoice.RowSel, 21] = FrmViewNew.ListSubVar1;
                        GridInvoice[GridInvoice.RowSel, 40] = FrmViewNew.listvar;
                        TaxTotal();
                        CallAccountDetails();
                        break;
                    case "SalesTaxCode":
                        GridInvoice[GridInvoice.RowSel, 24] = FrmViewNew.ListSubVar1;
                        GridInvoice[GridInvoice.RowSel, 41] = FrmViewNew.listvar;
                        TaxTotal();
                        CallAccountDetails();
                        break;
                    case "ServiceTaxCode":
                        GridInvoice[GridInvoice.RowSel, 26] = FrmViewNew.ListSubVar1;
                        GridInvoice[GridInvoice.RowSel, 42] = FrmViewNew.listvar;
                        TaxTotal();
                        CallAccountDetails();
                        break;
                    case "SBCode":
                        GridInvoice[GridInvoice.RowSel, 28] = FrmViewNew.ListSubVar1;
                        GridInvoice[GridInvoice.RowSel, 43] = FrmViewNew.listvar;
                        TaxTotal();
                        CallAccountDetails();
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        CboInvType.Text = ""; TxtCustCode.Text = ""; TxtCustName.Text = "";
                        CboInvType.Focus();
                        TxtInvNo.Text = "";
                        TxtInvDt.Text = "";
                        GrdBatch1.Rows.Clear();
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        break;
                    case "Invoice":
                        TxtSInvoice.Text = FrmViewNew.listvar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtCredit.Text = SW.SWGet_Name("CreditLimit", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        DateTime Date = Convert.ToDateTime(SW.SWDateNow());
                        double Creditdays = 0.00;
                        double.TryParse(TxtCredit.Text, out Creditdays);
                        Date = Date.AddDays(Creditdays);
                        TxtPayment.Text = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtTariffNo.Clear();
                        GridInvoice.Rows.Count = 1;
                        GridInvoice.Rows.Count = GridInvoice.Rows.Count + 1;
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdPack1.Rows.Clear();
                        GrdBatch1.Rows.Clear();
                        TxtRefNo.Focus();
                        break;

                    case "Plan":
                        int RowCount = GridInvoice.RowSel;

                        ////if (GridInvoice.Rows.Count > 2)
                        ////{
                        ////    string PrevType = Convert.ToString(GridInvoice[RowCount- 1, 38]);
                        ////    String Salestype = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                        ////    if (PrevType!= Salestype)
                        ////    {
                        ////        MessageBox.Show("Sales Types is different", SW.strCompanyName);
                        ////        return;
                        ////    }
                        ////}

                        if (SW.SWGridCheckReaptedFour(GridInvoice, FrmViewNew.listvar, 3, FrmViewNew.ListSubVar1, 5, FrmViewNew.ListSubVar, 7, FrmViewNew.ListSubVar2, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice[RowCount - 1, 3] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 4] = Convert.ToDateTime(SW.SWGet_Name("PlanDate", "ViwPlanInvBal", "PlanNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 6] = "";
                            if (FrmViewNew.ListSubVar1 != "")
                            {
                                GridInvoice[RowCount - 1, 6] = Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "ViwPlanInvBal", "ScheduleNo", FrmViewNew.ListSubVar1)).ToString("dd/MM/yyyy");
                            }
                            GridInvoice[RowCount - 1, 7] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 8] = Convert.ToDateTime(SW.SWGet_Name("OrderDate", "ViwPlanInvBal", "OrderNo", FrmViewNew.ListSubVar)).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.ListSubVar2;
                            String Item = SW.SWGet_Name("ItemCode", "Tbl_FlowprocessDt", "RetItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar4;
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount - 1, 14] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount - 1, 16] = "0.00";
                            GridInvoice[RowCount - 1, 17] = "0.00";
                            GridInvoice[RowCount - 1, 19] = "0.00";
                            GridInvoice[RowCount - 1, 20] = "0.00";
                            GridInvoice[RowCount - 1, 38] = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            GridInvoice[RowCount - 1, 39] = SW.SWGet_Name("ContractType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            String CustomerOrdDate = SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            if (!string.IsNullOrEmpty(CustomerOrdDate))
                            {
                                CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                CustOrdDate = "";
                            }
                            AddCustOrd();
                            AddTariff();
                            CalTotal();

                            DataSet DS = new DataSet();
                            DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectRate", "", "", "");
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                GridInvoice[RowCount - 1, 16] = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                            }

                            GridInvoice.Cols[16].AllowEditing = false;


                            DataSet DS1 = new DataSet();
                            DS1 = BL.SelectInv1("", Convert.ToString(Item), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                            if (DS1.Tables[0].Rows.Count > 0)
                            {
                                if (Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()) >= Convert.ToDouble(GridInvoice[RowCount - 1, 13]))
                                {
                                    GridInvoice[RowCount - 1, 18] = Convert.ToDouble(GridInvoice[RowCount - 1, 13]);
                                }
                                else
                                {
                                    GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                                }
                                GridInvoice[RowCount - 1, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());

                                //  GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                            }

                            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                            _TotAmt = 0;
                            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                            {
                                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                                _TotAmt = _TotAmt + _GridAmount;
                            }
                          //  TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
                            TxtSubTot.Text = _TotAmt.ToString();
                            CalculateNetTotal();

                            String TmpVar;
                            TmpVar = "";
                            TmpVar = SW.SWGet_Name("WoNo", "Tbl_WoAmdHd", "WoNo", FrmViewNew.ListSubVar);
                            if (TmpVar != "")
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectTmp1", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                    GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                    GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();
                                    GridInvoice[RowCount - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[RowCount - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                    GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                }
                            }
                            else
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectTmp2", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["ExciseDutyPer"].ToString();
                                    GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["SalesTaxType"].ToString();
                                    GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["SalesTaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["ServiceTaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PackPerQty"].ToString();
                                    GridInvoice[RowCount - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[RowCount - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                    GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                }
                            }
                            CalTotal();
                            TaxTotal();
                            CallAccountDetails();
                        }
                        else
                        {
                            MessageBox.Show("This Plan No and Part No are Already Exist", SW.strCompanyName);
                        }

                        SW.SWRowHeaderNocomp(GridInvoice);
                        break;

                    case "SemiPlan":
                        int RowCount1 = GridInvoice.RowSel;

                        ////if (GridInvoice.Rows.Count > 2)
                        ////{
                        ////    string PrevType = Convert.ToString(GridInvoice[RowCount- 1, 38]);
                        ////    String Salestype = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                        ////    if (PrevType!= Salestype)
                        ////    {
                        ////        MessageBox.Show("Sales Types is different", SW.strCompanyName);
                        ////        return;
                        ////    }
                        ////}

                        if (SW.SWGridCheckReaptedFour(GridInvoice, FrmViewNew.listvar, 3, FrmViewNew.ListSubVar1, 5, FrmViewNew.ListSubVar, 7, FrmViewNew.ListSubVar2, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice[RowCount1 - 1, 3] = FrmViewNew.listvar;
                            GridInvoice[RowCount1 - 1, 4] = Convert.ToDateTime(SW.SWGet_Name("PlanDate", "ViwPlanInvBal", "PlanNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount1 - 1, 5] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount1 - 1, 6] = "";
                            if (FrmViewNew.ListSubVar1 != "")
                            {
                                GridInvoice[RowCount1 - 1, 6] = Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "ViwPlanInvBal", "ScheduleNo", FrmViewNew.ListSubVar1)).ToString("dd/MM/yyyy");
                            }
                            GridInvoice[RowCount1 - 1, 7] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount1 - 1, 8] = Convert.ToDateTime(SW.SWGet_Name("OrderDate", "ViwPlanInvBal", "OrderNo", FrmViewNew.ListSubVar)).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount1 - 1, 9] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount1 - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount1 - 1, 11] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount1 - 1, 36] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount1 - 1, 13] = FrmViewNew.ListSubVar4;
                            GridInvoice[RowCount1 - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount1 - 1, 14] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            GridInvoice[RowCount1 - 1, 16] = "0.00";
                            GridInvoice[RowCount1 - 1, 17] = "0.00";
                            GridInvoice[RowCount1 - 1, 19] = "0.00";
                            GridInvoice[RowCount1 - 1, 20] = "0.00";
                            GridInvoice[RowCount1 - 1, 38] = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            GridInvoice[RowCount1 - 1, 39] = SW.SWGet_Name("ContractType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                            CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            String CustomerOrdDate = SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar);
                            if (!string.IsNullOrEmpty(CustomerOrdDate))
                            {
                                CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                CustOrdDate = "";
                            }
                            AddCustOrd();
                            AddTariff();
                            CalTotal();

                            DataSet DS = new DataSet();
                            DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectRate", "", "", "");
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                GridInvoice[RowCount1 - 1, 16] = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                            }

                            GridInvoice.Cols[16].AllowEditing = false;


                            DataSet DS1 = new DataSet();
                            DS1 = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                            if (DS1.Tables[0].Rows.Count > 0)
                            {
                                if (Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()) >= Convert.ToDouble(GridInvoice[RowCount - 1, 13]))
                                {
                                    GridInvoice[RowCount1 - 1, 18] = Convert.ToDouble(GridInvoice[RowCount - 1, 13]);
                                }
                                else
                                {
                                    GridInvoice[RowCount1 - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                                }
                                GridInvoice[RowCount1 - 1, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());

                                //  GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                            }

                            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                            _TotAmt = 0;
                            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                            {
                                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                                _TotAmt = _TotAmt + _GridAmount;
                            }
                            //  TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
                            TxtSubTot.Text = _TotAmt.ToString();
                            CalculateNetTotal();

                            String TmpVar;
                            TmpVar = "";
                            TmpVar = SW.SWGet_Name("WoNo", "Tbl_WoAmdHd", "WoNo", FrmViewNew.ListSubVar);
                            if (TmpVar != "")
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", FrmViewNew.ListSubVar2, Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectTmp1", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                    GridInvoice[RowCount1 - 1, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();
                                             
                                    GridInvoice[RowCount1 - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                }
                            }
                            else
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", FrmViewNew.ListSubVar2, Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectTmp2", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 21] = DS.Tables[0].Rows[0]["ExciseDutyPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 23] = DS.Tables[0].Rows[0]["SalesTaxType"].ToString();
                                    GridInvoice[RowCount1 - 1, 24] = DS.Tables[0].Rows[0]["SalesTaxPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 26] = DS.Tables[0].Rows[0]["ServiceTaxPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 30] = DS.Tables[0].Rows[0]["PackPerQty"].ToString();
                                    GridInvoice[RowCount1 - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[RowCount1 - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();
                                               
                                    GridInvoice[RowCount1 - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount1 - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                }
                            }
                            CalTotal();
                            TaxTotal();
                            CallAccountDetails();
                        }
                        else
                        {
                            MessageBox.Show("This Plan No and Part No are Already Exist", SW.strCompanyName);
                        }

                        SW.SWRowHeaderNocomp(GridInvoice);
                        break;

                    case "Supplier":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtCustWoNo.Focus();
                        break;

                    case "ScrapPart":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 13] = "0.0";
                            GridInvoice[RowCount - 1, 14] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 16] = "0.0";
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "PurchaseRet":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReaptedTwo(GridInvoice, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice.Rows.Add();
                            GridInvoice[RowCount - 1, 1] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 2] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount - 1, 14] = FrmViewNew.ListSubVar4;
                        }
                        else
                        {
                            MessageBox.Show("DC No & Material Code Already Exists", SW.strCompanyName);
                        }
                        if (CboInvType.Text == "Purchase Return")
                        {
                            DataTable dt1 = new DataTable();
                            if (GridInvoice.Rows.Count - 1 == 1)
                            {
                                dt1 = BL.GetSupplierEdInvoice1("Ed", TxtCustCode.Text, FrmViewNew.ListSubVar1);
                            }
                            else
                            {
                                TxtDiscount.Text = "0.00";
                            }
                        }
                        break;
                    case "PurchaseReturnPart":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar3;
                            GridInvoice[RowCount - 1, 14] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 16] = "0.0";
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "DC":
                        string sp = FrmViewNew.ListSubVar3;
                        string[] sps;
                        sps = sp.Split("-".ToCharArray());
                        RowCount = GridInvoice.RowSel;
                        String Salestype1 = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar1);
                        if (SW.SWFlexGridCheckReapted(GridInvoice, Salestype1, 38))
                        {
                            if (SW.SWGridCheckReaptedFour(GridInvoice, FrmViewNew.listvar, 1, FrmViewNew.ListSubVar, 3, FrmViewNew.ListSubVar1, 7, FrmViewNew.ListSubVar2, 9))
                            {
                                RowCount = GridInvoice.Rows.Count;
                                GridInvoice[RowCount - 1, 1] = FrmViewNew.listvar;
                                GridInvoice[RowCount - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("DcDt", "ViwDcInvBal", "DcNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                                GridInvoice[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                                GridInvoice[RowCount - 1, 4] = Convert.ToDateTime(SW.SWGet_Name("PlanDate", "ViwDcInvBal", "PlanNo", FrmViewNew.ListSubVar)).ToString("dd/MM/yyyy");
                                GridInvoice[RowCount - 1, 5] = SW.SWGet_NameThree("ScheduleNo", "Tbl_DespatchPlanDt", "PlanNo", FrmViewNew.ListSubVar, "WoNo", FrmViewNew.ListSubVar1, "", "");
                                GridInvoice[RowCount - 1, 38] = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar1);
                                GridInvoice[RowCount - 1, 39] = SW.SWGet_Name("ContractType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar1);
                                String a = SW.SWGet_NameThree("ScheduleDate", "Tbl_DespatchPlanDt", "PlanNo", FrmViewNew.ListSubVar, "WoNo", FrmViewNew.ListSubVar1, "", "");
                                if (a == "" || a == null)
                                {
                                    GridInvoice[RowCount - 1, 6] = "";
                                }
                                else
                                {
                                    GridInvoice[RowCount - 1, 6] = Convert.ToDateTime(a).ToString("dd/MM/yyyy");
                                }
                                GridInvoice[RowCount - 1, 7] = FrmViewNew.ListSubVar1;
                                GridInvoice[RowCount - 1, 8] = Convert.ToDateTime(SW.SWGet_NameThree("WoDate", "Tbl_DespatchPlanDt", "PlanNo", FrmViewNew.ListSubVar, "WoNo", FrmViewNew.ListSubVar1, "", "")).ToString("dd/MM/yyyy");
                                GridInvoice[RowCount - 1, 9] = FrmViewNew.ListSubVar2;
                                GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                                GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar3;
                                GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar3;
                                GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                                GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar4;
                                GridInvoice[RowCount - 1, 14] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                                GridInvoice[RowCount - 1, 16] = "0.00";
                                GridInvoice[RowCount - 1, 17] = "0.00";
                                GridInvoice[RowCount - 1, 19] = "0.00";
                                GridInvoice[RowCount - 1, 20] = "0.00";
                                TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                                CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar1);
                                CustOrdDate = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.ListSubVar1)).ToString("dd/MM/yyyy");
                                AddCustOrd();
                                AddTariff();
                                CalTotal();

                                DataSet DS = new DataSet();
                                DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar1), "", "", "", "", "", "", "SelectRate", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    GridInvoice[RowCount - 1, 16] = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                                }

                                DataSet DS1 = new DataSet();
                                DS1 = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                                if (DS1.Tables[0].Rows.Count > 0)
                                {
                                    if (Convert.ToDouble(GridInvoice[RowCount - 1, 13]) >= Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()))
                                    {
                                        GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                                    }
                                    else
                                    {
                                        GridInvoice[RowCount - 1, 18] = Convert.ToDouble(GridInvoice[RowCount - 1, 13]);
                                    }
                                    GridInvoice[RowCount - 1, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());

                                    //  GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS.Tables[0].Rows[0]["AmorQty"].ToString());
                                }

                                Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                                _TotAmt = 0;
                                for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                                {
                                    _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                    _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                    _Amount = Convert.ToDouble(_Qty * _Rate);
                                    GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                    _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                    _TotAmt = _TotAmt + _GridAmount;
                                }
                                TxtSubTot.Text = _TotAmt.ToString("0.00");
                                CalculateNetTotal();

                                String TmpVar;
                                TmpVar = "";
                                TmpVar = SW.SWGet_Name("WoNo", "Tbl_WoAmdHd", "WoNo", FrmViewNew.ListSubVar1);
                                if (TmpVar != "")
                                {
                                    DS = new DataSet();
                                    DS = BL.SelectInv1("", "", Convert.ToString(FrmViewNew.ListSubVar1), "", "", "", "", "", "", "SelectTmp1", "", "", "");
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {
                                        TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                        GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                        GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                        GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                        GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                        GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();
                                        GridInvoice[RowCount - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                        GridInvoice[RowCount - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                        GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                    }
                                }
                                else
                                {
                                    DS = new DataSet();
                                    DS = BL.SelectInv1("", "", Convert.ToString(FrmViewNew.ListSubVar1), "", "", "", "", "", "","SelectTmp2", "", "", "");
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {
                                        TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                        GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["ExciseDutyPer"].ToString();
                                        GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["SalesTaxType"].ToString();
                                        GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["SalesTaxPer"].ToString();
                                        GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["ServiceTaxPer"].ToString();
                                        GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PackPerQty"].ToString();
                                        GridInvoice[RowCount - 1, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                        GridInvoice[RowCount - 1, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                        GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                        GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                    }
                                }
                                CalTotal();
                                CalculateNetTotal();
                                TaxTotal();
                                CallAccountDetails();
                            }
                            else
                            {
                                MessageBox.Show("This DC No and Part No are Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Sales Type is Different", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GridInvoice);
                        break;


                    case "PO":
                        string sp1 = FrmViewNew.ListSubVar1;
                        string[] sps1;
                        sps1 = sp1.Split("-".ToCharArray());
                        RowCount = GridInvoice.RowSel;

                        if (SW.SWFlexGridCheckReaptedTwo(GridInvoice, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 5, 7))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice.Rows.Add();
                            GridInvoice[RowCount - 1, 7] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 8] = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                            GridInvoice[RowCount - 1, 5] = SW.SWGetTblFld("MonthSchNo", "ScheduleMonth", "WoNo", FrmViewNew.listvar, "CustomerCode", TxtCustCode.Text, "", "");
                            String a = SW.SWGetTblFld("ScheduleDate", "ScheduleMonth", "WoNo", FrmViewNew.listvar, "CustomerCode", TxtCustCode.Text, "", "");
                            if (a == "" || a == null)
                            {
                                GridInvoice[RowCount - 1, 6] = "";
                            }
                            else
                            {
                                GridInvoice[RowCount - 1, 6] = Convert.ToDateTime(SW.SWGetTblFld("ScheduleDate", "ScheduleMonth", "WoNo", FrmViewNew.listvar, "CustomerCode", TxtCustCode.Text, "", "")).ToString("dd/MM/yyyy");
                            }
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar2;
                            GridInvoice[RowCount - 1, 14] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", sps1[0]);
                            GridInvoice[RowCount - 1, 16] = "0.0";
                            GridInvoice[RowCount - 1, 17] = "0.0";
                            TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", sps1[0]);
                            CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                            CustOrdDate = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                            AddCustOrd();
                            AddTariff();

                            DataSet DS = new DataSet();
                            DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar1), Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectRate", "", "", "");
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                GridInvoice[RowCount - 1, 16] = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                            }

                            DataSet DS1 = new DataSet();
                            DS1 = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar2), Convert.ToString(FrmViewNew.ListSubVar), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                            if (DS1.Tables[0].Rows.Count > 0)
                            {

                                if (Convert.ToDouble(GridInvoice[RowCount - 1, 13]) >= Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()))
                                {
                                    GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                                }
                                else
                                {
                                    GridInvoice[RowCount - 1, 18] = Convert.ToDouble(GridInvoice[RowCount - 1, 13]);
                                }
                                GridInvoice[RowCount - 1, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());

                                //GridInvoice[RowCount - 1, 18] = Convert.ToDouble(DS.Tables[0].Rows[0]["AmorQty"].ToString());
                            }

                            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                            _TotAmt = 0;
                            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                            {
                                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                                _TotAmt = _TotAmt + _GridAmount;
                            }
                            TxtSubTot.Text = _TotAmt.ToString("0.00");
                            CalculateNetTotal();

                            String TmpVar;
                            TmpVar = "";
                            TmpVar = SW.SWGet_Name("WoNo", "Tbl_SchAmdDt", "WoNo", FrmViewNew.listvar);
                            if (TmpVar != "")
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", "", Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectTmp2", "", "", "");

                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                    GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                    GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();

                                    GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();
                                }
                            }
                            else
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", "", Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectTmp1", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[RowCount - 1, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                    GridInvoice[RowCount - 1, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                    GridInvoice[RowCount - 1, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                    GridInvoice[RowCount - 1, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();

                                    GridInvoice[RowCount - 1, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[RowCount - 1, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();

                                }
                            }
                            TaxTotal();
                            CallAccountDetails();
                        }
                        else
                        {
                            MessageBox.Show("This PO No and Part No are Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "Mat":
                        int CurrentRow = GridInvoice.Rows.Count;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            GridInvoice[CurrentRow, 9] = FrmViewNew.listvar;
                            GridInvoice[CurrentRow, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[CurrentRow, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[CurrentRow, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[CurrentRow, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[CurrentRow, 14] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("This Part No is Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "WoNo":
                        CurrentRow = GridInvoice.Rows.Count;
                        if (SW.SWFlexGridCheckReaptedTwo(GridInvoice, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 7, 9))
                        {
                            GridInvoice[GridInvoice.RowSel, 7] = FrmViewNew.listvar;
                            GridInvoice[GridInvoice.RowSel, 8] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                            GridInvoice[GridInvoice.RowSel, 9] = FrmViewNew.ListSubVar1;
                            GridInvoice[GridInvoice.RowSel, 10] = FrmViewNew.ListSubVar2;
                            GridInvoice[GridInvoice.RowSel, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            GridInvoice[GridInvoice.RowSel, 11] = FrmViewNew.ListSubVar2;
                            GridInvoice[GridInvoice.RowSel, 10] = FrmViewNew.ListSubVar3;
                            GridInvoice[GridInvoice.RowSel, 13] = FrmViewNew.ListSubVar4;
                            GridInvoice[GridInvoice.RowSel, 36] = FrmViewNew.ListSubVar2;
                            GridInvoice[GridInvoice.RowSel, 14] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                            String CustomerOrdDate = SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                            if (!string.IsNullOrEmpty(CustomerOrdDate))
                            {
                                CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                CustOrdDate = "";
                            }
                            AddCustOrd();
                            AddTariff();

                            DataSet DS = new DataSet();
                            DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar1), Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectRate", "", "", "");
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                GridInvoice[GridInvoice.RowSel, 16] = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                            }

                            DataSet DS1 = new DataSet();
                            DS1 = BL.SelectInv1("", Convert.ToString(FrmViewNew.ListSubVar1), Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                            if (DS1.Tables[0].Rows.Count > 0)
                            {
                                if (Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]) >= Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()))
                                {
                                    GridInvoice[GridInvoice.RowSel, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                                }
                                else
                                {
                                    GridInvoice[GridInvoice.RowSel, 18] = Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]);
                                }
                                GridInvoice[GridInvoice.RowSel, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());
                            }

                            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                            _TotAmt = 0;
                            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                            {
                                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                                _TotAmt = _TotAmt + _GridAmount;
                            }
                            TxtSubTot.Text = _TotAmt.ToString("0.00");
                            CalculateNetTotal();

                            String TmpVar;
                            TmpVar = "";
                            TmpVar = SW.SWGet_Name("WoNo", "Tbl_WoAmdHd", "WoNo", FrmViewNew.listvar);
                            if (TmpVar != "")
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", FrmViewNew.ListSubVar1, Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectTmp1", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 21] = DS.Tables[0].Rows[0]["EDPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 23] = DS.Tables[0].Rows[0]["TaxType"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 24] = DS.Tables[0].Rows[0]["TaxPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 26] = DS.Tables[0].Rows[0]["SerTaxPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 30] = DS.Tables[0].Rows[0]["PFPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                    GridInvoice[GridInvoice.RowSel, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();

                                }
                            }
                            else
                            {
                                DS = new DataSet();
                                DS = BL.SelectInv1("", FrmViewNew.ListSubVar1, Convert.ToString(FrmViewNew.listvar), "", "", "", "", "", "", "SelectTmp2", "", "", "");
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    TxtDiscount.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 21] = DS.Tables[0].Rows[0]["ExciseDutyPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 23] = DS.Tables[0].Rows[0]["SalesTaxType"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 24] = DS.Tables[0].Rows[0]["SalesTaxPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 26] = DS.Tables[0].Rows[0]["ServiceTaxPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 30] = DS.Tables[0].Rows[0]["PackPerQty"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 32] = DS.Tables[0].Rows[0]["ForwardingPer"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 28] = DS.Tables[0].Rows[0]["SBCessPer"].ToString();

                                    GridInvoice[GridInvoice.RowSel, 40] = DS.Tables[0].Rows[0]["EdTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 41] = DS.Tables[0].Rows[0]["SalesTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 42] = DS.Tables[0].Rows[0]["ServiceTaxCode"].ToString();
                                    GridInvoice[GridInvoice.RowSel, 43] = DS.Tables[0].Rows[0]["SBTaxCode"].ToString();

                                }
                            }
                            CalTotal();
                        }
                        else
                        {
                            MessageBox.Show("This WoNo & Part No is Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "Part": //Supp
                        int CurrRow = GridInvoice.Rows.Count;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            GridInvoice[CurrRow - 1, 9] = FrmViewNew.listvar;
                            GridInvoice[CurrRow - 1, 10] = FrmViewNew.ListSubVar2;
                            GridInvoice[CurrRow - 1, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[CurrRow - 1, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[CurrRow - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[CurrRow - 1, 14] = FrmViewNew.ListSubVar1;
                            GridInvoice[CurrRow - 1, 13] = "0.0";

                            DataSet DS = new DataSet();
                            DS = BL.SelectInv1("", Convert.ToString(FrmViewNew.listvar), "", TxtCustCode.Text, Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy"), "", "", "", "SelectSum", "", "", "");
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                if (DS.Tables[0].Rows[0]["Qty"].ToString() != "")
                                {
                                    GridInvoice[CurrRow - 1, 13] = DS.Tables[0].Rows[0]["Qty"].ToString();
                                }
                                else
                                {
                                    GridInvoice[CurrRow - 1, 13] = "0";
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("This Part No is Already Exist", SW.strCompanyName);
                        }
                        break;



                    case "Jobcard":
                        RowCount = GrdBatch1.RowCount;
                        if ((GrdBatch1.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdBatch1, FrmViewNew.listvar, FrmViewNew.ListSubVar2, 0, 2))
                            {
                                RowCount = GrdBatch1.RowCount;
                                GrdBatch1.Rows.Add();
                                GrdBatch1.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdBatch1.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar1;
                                GrdBatch1.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar2;

                            }
                            else
                            {
                                MessageBox.Show("This Jobcard No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdBatch1, FrmViewNew.listvar, FrmViewNew.ListSubVar2, 0, 2))
                            {
                                RowCount = GrdBatch1.RowCount;
                                GrdBatch1.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdBatch1.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar1;
                                GrdBatch1.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar2;
                            }
                            else
                            {
                                MessageBox.Show("This Jobcard No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "General":
                        RowCount = GridInvoice.RowSel;
                        if (SW.SWFlexGridCheckReapted(GridInvoice, FrmViewNew.listvar, 9))
                        {
                            RowCount = GridInvoice.Rows.Count;
                            GridInvoice.Rows.Add();
                            GridInvoice[RowCount - 1, 9] = FrmViewNew.listvar;
                            GridInvoice[RowCount - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 37] = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GridInvoice[RowCount - 1, 11] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 36] = FrmViewNew.ListSubVar;
                            GridInvoice[RowCount - 1, 12] = FrmViewNew.ListSubVar1;
                            GridInvoice[RowCount - 1, 13] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Filter1":
                        TxtSInvoice.Text = FrmViewNew.listvar;
                        TxtSInvoice.ForeColor = Color.Black;
                        break;

                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtSCustCode.ForeColor = Color.Black;
                        break;

                    case "Filter3":
                        TxtSPartNo.Text = FrmViewNew.listvar;
                        TxtSPartNo.ForeColor = Color.Black;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                int CurrentRow = GridInvoice.Row;
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Customer":
                        SW.SWComSearch("MarketingCallsearch", "INVCUST", "Customer", "", "", "", "", "", "", "", "", "");
                        break;
                    case "PO":
                        SW.SWComSearch("MarketingCallsearch", "INVWO", "PO", CboInvType.Text, TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "DC":
                        SW.SWComSearch("MarketingCallsearch", "INVDC", "DC", CboInvType.Text, TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Plan":
                        SW.SWComSearch("MarketingCallsearch", "INVPLAN", "Plan", CboInvType.Text, TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "SemiPlan":
                        SW.SWComSearch("MarketingCallsearch", "INVSEMIPLAN", "Plan", CboInvType.Text, TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "ScrapPart":
                        SW.SWComSearch("MarketingCallsearch", "ScrapPart", "ScrapPart", CboInvType.Text, TxtCustCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Jobcard":
                        if (CboInvType.Text == "Labour")
                        {
                            /// SW.SWComSearch("MarketingCallsearch", "INVJOBCARDLAB", "Jobcard", TxtCustCode.Text, Convert.ToString(GridInvoice[CurrentRow, 9]), "", "", "", "", "", "", "");
                            SW.SWComSearch("MarketingCallsearch", "INVJOBCARD", "Jobcard", TxtCustCode.Text, Convert.ToString(GridInvoice[CurrentRow, 9]), "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("MarketingCallsearch", "INVJOBCARD", "Jobcard", TxtCustCode.Text, Convert.ToString(GridInvoice[CurrentRow, 9]), "", "", "", "", "", "", "");
                        }
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "INVFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "INVFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSInvoice.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter3":
                        SW.SWComSearch("MarketingCallsearch", "INVFILTER3", "Filter3", MdlAuto.StrAccYear, TxtSInvoice.Text, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Supplier":
                        if (CboInvType.Text == "Purchase Return")
                        {
                            SW.SWComSearch("MarketingCallsearch", "INVSUP", "Supplier", "", "", "", "", "", "", "", "", "");
                        }
                        break;
                    case "PurchaseReturnPart":
                        SW.SWComSearch("MarketingCallsearch", "PurchaseReturnPart", "PurchaseReturnPart", CboInvType.Text, TxtCustCode.Text, TxtLocationCode.Text, "", "", "", "", "", "");
                        break;

                    case "WoNo":
                        SW.SWComSearch("MarketingCallsearch", "ServiceWoNo", "WoNo", TxtLocationCode.Text, TxtCustCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "");
                        break;
                    case "Part":
                        SW.SWComSearch("MarketingCallsearch", "SupPart", "Part", MdlAuto.StrAccYear, TxtCustCode.Text, "", TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;


                    case "EDTaxCode":
                        SW.SWComSearch("MarketingCallsearch", "WOTaxCode", "EDTaxCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SalesTaxCode":
                        SW.SWComSearch("MarketingCallsearch", "WOTaxCode", "SalesTaxCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ServiceTaxCode":
                        SW.SWComSearch("MarketingCallsearch", "WOTaxCode", "ServiceTaxCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SBCode":
                        SW.SWComSearch("MarketingCallsearch", "WOTaxCode", "SBCode", "", "", "", "", "", "", "", "", "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtboxClear()
        {
            TxtEdAmt.Text = "";
            TxtSerTaxAmt.Text = "";
            TxtTaxAmt.Text = "";
        }

        private void GridInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                bool saas = GridInvoice.AllowEditing;
                if (e.KeyCode == Keys.Space)
                {
                    try
                    {
                        if (GridInvoice.RowSel >= 1)
                        {
                            int CurrentRow = GridInvoice.RowSel;
                            if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 9])))
                            {
                                if (GridInvoice.ColSel == 12)
                                {
                                    TxtPartNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                    TxtPartName1.Text = Convert.ToString(GridInvoice[CurrentRow, 11]);

                                    if (CboInvType.Text == "General")
                                    {
                                        GrpJobCard.Visible = false;
                                        GrpPack.Visible = false;
                                    }
                                    else
                                    {
                                        TxtPDcNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                        TxtPDcDate1.Text = Convert.ToString(GridInvoice[CurrentRow, 2]);
                                        GrpPack.Visible = true;
                                        groupBox1.Visible = false;
                                        groupBox2.Visible = false;
                                        GrpJobCard.Visible = false;
                                        GridInvoice.Visible = false;
                                        LblDelRow.Visible = false;
                                        LblInsRow.Visible = false;
                                        GrpPack.Width = 550;
                                        GrpPack.Height = 320;
                                        GrpPack.Left = (this.Width / 2) - (GrpPack.Width / 2);
                                        GrpPack.Top = (this.Height / 2) - (GrpPack.Height / 2);
                                    }
                                    if (StrAction == "Save")
                                    {
                                        if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 1])))
                                        {
                                            String DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                            String PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                                            String PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                                            String PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                            if (DtData1.Rows.Count >= 1)
                                            {
                                                FillInnerGrid(DtData1, "DtData1");
                                            }
                                            SqlConnection con;
                                            con = SW.SwotConnection();
                                            DataSet DS = new DataSet();
                                            SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_DcPack where DCNo='" + DCNo + "' and PlanNo='" + PlanNo + "' and PONo='" + PoNo + "' and PartCode='" + PartNo + "' order by SINo", con);
                                            SDA.Fill(DS, "Tbl_DcPack");
                                            DS = BL.SelectInv1("", PartNo, PoNo, "", "", "", DCNo, PlanNo, "", "SelectDC", "", "", "");
                                            int row = DS.Tables[0].Rows.Count;
                                            if (row > 0)
                                            {
                                                GrdPack1.Rows.Clear();
                                                for (int i = 0; i < row; i++)
                                                {
                                                    GrdPack1.Rows.Add();
                                                    GrdPack1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["NoPack"].ToString();
                                                    GrdPack1.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Pack"].ToString();
                                                    GrdPack1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                                }
                                            }
                                            TotalPackQty();
                                        }
                                    }
                                    else if (StrAction == "Update")
                                    {
                                        if (DtData1.Rows.Count >= 1)
                                        {
                                            FillInnerGrid(DtData1, "DtData1");
                                        }
                                    }
                                    MainVisibleStatus("Disable", this);
                                    GridInvoice.ColSel = 13;
                                }
                                else if (GridInvoice.ColSel == 15 & Convert.ToDouble(GridInvoice[CurrentRow, 13]) > 0)
                                {
                                    if (CboInvType.Text == "General")
                                    {
                                        GrpJobCard.Visible = false;
                                        GrpPack.Visible = false;
                                    }
                                    else
                                    {
                                        TxtJobPartNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                        TxtJobPartName1.Text = Convert.ToString(GridInvoice[CurrentRow, 11]);
                                        TxtJobDcNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                        TxtJobQty1.Text = Convert.ToString(GridInvoice[CurrentRow, 13]);
                                        TxtJobDcDate1.Text = Convert.ToString(GridInvoice[CurrentRow, 2]);
                                        GrpJobCard.Visible = true;
                                        GrpPack.Visible = false;
                                        GridInvoice.Visible = false;
                                        groupBox1.Visible = false;
                                        groupBox2.Visible = false;
                                        LblDelRow.Visible = false;
                                        LblInsRow.Visible = false;
                                        GrpJobCard.Width = 550;
                                        GrpJobCard.Height = 320;
                                        GrpJobCard.Left = (this.Width / 2) - (GrpJobCard.Width / 2);
                                        GrpJobCard.Top = (this.Height / 2) - (GrpJobCard.Height / 2);
                                    }
                                    if (StrAction == "Save")
                                    {
                                        if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 3])))
                                        {
                                            String DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                            String PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                                            String PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                                            String PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                            SqlConnection con;
                                            con = SW.SwotConnection();
                                            DataSet DS = new DataSet();
                                            SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_DcJobCard where DCNo='" + DCNo + "' and PlanNo='" + PlanNo + "' and PONo='" + PoNo + "' and PartCode='" + PartNo + "' order by SINo", con);
                                            SDA.Fill(DS, "Tbl_DcJobCard");
                                            DS = BL.SelectInv1("", PartNo, PoNo, "", "", "", DCNo, PlanNo, "", "SelectJob", "", "", "");
                                            int row = DS.Tables[0].Rows.Count;
                                            if (row > 0)
                                            {
                                                GrdBatch1.Rows.Clear();
                                                for (int i = 0; i < row; i++)
                                                {
                                                    GrdBatch1.Rows.Add();
                                                    GrdBatch1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                                    GrdBatch1.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                                }
                                            }
                                            if (DtData2.Rows.Count >= 1)
                                            {
                                                FillInnerGrid1(DtData2, "DtData2");
                                            }
                                            TotalJobQty();
                                        }
                                    }
                                    else if (StrAction == "Update")
                                    {
                                        if (DtData2.Rows.Count >= 1)
                                        {
                                            FillInnerGrid1(DtData2, "DtData2");
                                        }
                                        TotalJobQty();
                                    }
                                    MainVisibleStatus("Disable", this);
                                    GridInvoice.ColSel = 16;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message.ToString());
                    }
                }

                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.MouseRow > 0)
                    {
                        if (e.KeyCode == Keys.Enter)
                        {
                            e.SuppressKeyPress = true;
                        }
                        if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                if (GridInvoice.ColSel == 1)
                                {
                                    Callsearch("DC");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                        if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour" || CboInvType.Text == "Trading")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                if (GridInvoice.ColSel == 3)
                                {
                                    if (ChkSemiFinished.Checked == false)
                                    {
                                        Callsearch("Plan");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        Callsearch("SemiPlan");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                }
                            }
                        }
                        if (CboInvType.Text == "Purchase Return")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                int CurrentRow = GridInvoice.Row;
                                if (Convert.ToString(GridInvoice[CurrentRow, 3]) == "")
                                {
                                    if (GridInvoice.ColSel == 7)
                                    {
                                        Callsearch("SupplierPO");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                }
                            }
                        }
                        else if (CboInvType.Text == "Scrap")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                if (GridInvoice.ColSel == 9)
                                {
                                    Callsearch("ScrapPart");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                        else if (CboInvType.Text == "General")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                if (GridInvoice.ColSel == 9)
                                {
                                    Callsearch("General");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                        else if (CboInvType.Text == "Supplementry")
                        {
                            if (e.KeyCode == Keys.F1)
                            {
                                if (GridInvoice.ColSel == 9)
                                {
                                    if (TxtFromDt.Text != "")
                                    {
                                        if (TxtToDt.Text != "")
                                        {
                                            Callsearch("Part");
                                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                            FrmV.Show(this);
                                        }
                                        else
                                        {
                                            MessageBox.Show("Enter To Date", SW.strCompanyName);
                                            TxtToDt.Focus();
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Enter From Date", SW.strCompanyName);
                                        TxtFromDt.Focus();
                                    }
                                }
                            }
                        }
                        else if (CboInvType.Text == "Service")
                        {
                            if (GridInvoice.ColSel == 7)
                            {
                                Callsearch("WoNo");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }

                        if (GridInvoice.ColSel == 13 || GridInvoice.ColSel == 14 || GridInvoice.ColSel == 15 || GridInvoice.ColSel == 16 || GridInvoice.ColSel == 17 || GridInvoice.ColSel == 18 || GridInvoice.ColSel == 19)
                        {
                            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
                            _TotAmt = 0;
                            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                            {
                                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                                _TotAmt = _TotAmt + _GridAmount;
                            }
                            TxtSubTot.Text = _TotAmt.ToString("0.00");
                            CalculateNetTotal();
                        }

                        if (e.KeyCode == Keys.F2)
                        {
                            if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                int selectedRow = GridInvoice.Row;
                                if (GridInvoice.Rows.Count > 1)
                                {
                                    String DcNo, PartCode, PoNo, PlanNo;
                                    DcNo = Convert.ToString(GridInvoice[selectedRow, 1]);
                                    PlanNo = Convert.ToString(GridInvoice[selectedRow, 3]);
                                    PoNo = Convert.ToString(GridInvoice[selectedRow, 7]);
                                    PartCode = Convert.ToString(GridInvoice[selectedRow, 9]);
                                    InnerDataDelF2(DtData1, DcNo, PartCode, PoNo, PlanNo);
                                    InnerDataDeleteF2(DtData2, DcNo, PartCode, PoNo, PlanNo);
                                    TxtCustWoNo.Clear();
                                    TxtCustWoDt.Clear();
                                    //for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                                    //{
                                    //    if (Convert.ToString(GridInvoice[selectedRow, 5]) != "")
                                    //    {
                                    //        PoNo = Convert.ToString(GridInvoice[selectedRow, 7]);
                                    //        string s = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridInvoice[selectedRow, 9]));
                                    //        if (s != "")
                                    //        {
                                    //            s = TariffNo;
                                    //        }
                                    //        else
                                    //        {
                                    //            TariffNo = "";
                                    //        }
                                    //        CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", PoNo);
                                    //        CustOrdDate = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", PoNo)).ToString("dd/MM/yyyy");
                                    //        AddCustOrd();
                                    //        AddTariff();
                                    //    }
                                    //}
                                    SW.C1RowDeleteNew(GridInvoice);
                                    SW.SWRowHeaderNocomp(GridInvoice);
                                }
                            }
                        }
                        for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                        {
                            if (Convert.ToString(GridInvoice[i + 1, 7]) != "")
                            {
                                string WoNo = Convert.ToString(GridInvoice[i + 1, 7]);
                                string s = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GridInvoice[i + 1, 9]));
                                if (s != "")
                                {
                                    s = TariffNo;
                                    TxtTariffNo.Clear();
                                }
                                else
                                {
                                    TariffNo = "";
                                    TxtTariffNo.Clear();
                                }
                                CustOrdNo = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", WoNo);
                                CustOrdDate = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", WoNo)).ToString("dd/MM/yyyy");
                                AddCustOrd();
                                AddTariff();
                            }
                        }
                        if (GridInvoice.ColSel == 21)
                        {
                            if (e.KeyCode == Keys.Delete)
                            {
                                int Row = GridInvoice.RowSel;
                                int Col = GridInvoice.ColSel;
                                GridInvoice.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        else if (e.KeyCode == Keys.F3)
                        {
                            SW.C1RowInsert(GridInvoice);
                            SW.SWRowHeaderNocomp(GridInvoice);
                        }
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(GridInvoice, GridInvoice.Cols.Count, 13);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDiscount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtDiscount.Text), e);
                if (TxtDiscount.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDiscount.Text)))
                    {
                        TxtDiscount.Text = "";
                        TxtDiscount.Text = "";
                        TxtDiscount.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CallAccountDetails()
        {

            if (DtAccountDet.Columns.Count == 0)
            {
                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));
            }

            if (TxtTaxTotal.Text == "")
            {
                TxtTaxTotal.Text = "0.00";
            }
            if (Convert.ToDouble(TxtTaxTotal.Text) > 0)
            {
                GrdAccount.Rows.Count = 1;
                DtAccountDet.Rows.Clear();
                double amount = 0;

                double NetAmt = 0.00, RndAmt = 0.00, RoundAmount = 0.00;
                string Flag = "";
                NetAmt = Convert.ToDouble(TxtNetTot.Text);
                RndAmt = Convert.ToDouble(TxtRndAmt.Text);

                if (NetAmt < RndAmt)
                {
                    RoundAmount = RndAmt - NetAmt;
                    Flag = "TO";
                }
                else if (NetAmt > RndAmt)
                {
                    RoundAmount = NetAmt - RndAmt;
                    Flag = "BY";
                }

                GrdAccount.Rows.Add();
                GrdAccount[GrdAccount.Rows.Count - 1, 1] = "BY";
                GrdAccount[GrdAccount.Rows.Count - 1, 2] = TxtCustCode.Text;
                GrdAccount[GrdAccount.Rows.Count - 1, 3] = TxtCustName.Text;
                GrdAccount[GrdAccount.Rows.Count - 1, 4] = Convert.ToDouble(TxtRndAmt.Text);
                GrdAccount[GrdAccount.Rows.Count - 1, 5] = "0.00";

                string Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00001", "AccYear", TxtAccYear.Text);
                //for (int i = 1; i < GridInvoice.Rows.Count; i++)
                //{
                //    if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[i, 9])))
                //    {
                //        amount += Convert.ToDouble(GridInvoice[i, 17]);
                //    }
                //}
                if (CboInvType.Text != "Service")
                {
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00001";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Math.Round(Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtFreight.Text), 2);
                }
                else
                {
                    //if (Convert.ToDouble(TxtPackAmt.Text) > 0)
                    //{
                    //    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00004", "AccYear", TxtAccYear.Text);
                    //    GrdAccount.Rows.Add();
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00004";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Convert.ToDouble(TxtPackAmt.Text);
                    //}

                    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00002", "AccYear", TxtAccYear.Text);
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00002";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Math.Round(Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtFreight.Text), 2);
                }

                if (RoundAmount > 0)
                {
                    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00025", "AccYear", TxtAccYear.Text);
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = Flag;
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00025";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    if (Flag == "BY")
                    {
                        GrdAccount[GrdAccount.Rows.Count - 1, 4] = RoundAmount.ToString("0.00");
                    }
                    else
                    {
                        GrdAccount[GrdAccount.Rows.Count - 1, 5] = RoundAmount.ToString("0.00");
                    }
                }

                for (int i = 1; i < GrdTaxDetails.Rows.Count; i++)
                {
                    string Acccode = SW.SWGet_Name("AccCode1", "tbl_Taxmaster", "TaxCode", Convert.ToString(GrdTaxDetails[i, 1]));
                    if (Acccode == "")
                    {
                        Acccode = " ";
                    }
                    DRow8 = DtAccountDet.NewRow();
                    DRow8["ProductCode"] = "";
                    DRow8["AccCode"] = Acccode;
                    DRow8["AccName"] = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", Acccode, "AccYear", TxtAccYear.Text);
                    DRow8["Value"] = Convert.ToDouble(GrdTaxDetails[i, 3]);
                    DtAccountDet.Rows.Add(DRow8);
                }


                var Results = from row in DtAccountDet.AsEnumerable()
                              select row;

                DataTable Found = new DataTable();
                if (Results.Any())
                {
                    Found = Results.CopyToDataTable();
                }

                if (Found.Rows.Count > 0)
                {
                    var newSort = from row in DtAccountDet.AsEnumerable()
                                  group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName") } into grp
                                  select new
                                  {
                                      AccCode = grp.Key.AccCode,
                                      AccName = grp.Key.AccName,
                                      Value = grp.Sum(r => r.Field<double>("Value"))
                                  };
                    foreach (var Account in newSort)
                    {
                        GrdAccount.Rows.Add();
                        GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                        GrdAccount[GrdAccount.Rows.Count - 1, 2] = Account.AccCode;
                        GrdAccount[GrdAccount.Rows.Count - 1, 3] = Account.AccName;
                        GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                        GrdAccount[GrdAccount.Rows.Count - 1, 5] = Account.Value;
                    }
                }

                Double TotalDebit = 0.00, TotalCredit = 0.00;
                for (int i = 1; i < GrdAccount.Rows.Count; i++)
                {
                    if (Convert.ToString(GrdAccount[i, 4]) == "")
                    {
                        GrdAccount[i, 4] = 0.00;
                    }
                    if (Convert.ToString(GrdAccount[i, 5]) == "")
                    {
                        GrdAccount[i, 5] = 0.00;
                    }
                    TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount[i, 4]);
                    TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount[i, 5]);
                }
                TxtTotalDebit.Text = TotalDebit.ToString();
                TxtTotalCredit.Text = TotalCredit.ToString();
                SW.SWRowHeaderNocomp(GrdAccount);
            }
        }
        private void TaxTotal()
        {
            try
            {
                GrdTaxDetails.Rows.Count = 1;
                DataRow DRTaxRow = null;
                DtTax.Clear();
                DtTaxAllocate.Clear();
                if (DtTax.Columns.Count == 0)
                {
                    DtTax.Columns.Add(new DataColumn("TaxCode", typeof(string)));
                    DtTax.Columns.Add(new DataColumn("TaxDescription", typeof(string)));
                    DtTax.Columns.Add(new DataColumn("TaxAmount", typeof(string)));
                }

                bool Ed = false, Sales = false, service = false;

                for (int i = 1; i < GridInvoice.Rows.Count; i++)
                {
                    if (Convert.ToString(GridInvoice[i, 9]) != "")
                    {
                        if (Convert.ToDouble(Convert.ToString(GridInvoice[i, 22])) > 0)
                        {
                            DRTaxRow = DtTax.NewRow();
                            DRTaxRow["TaxCode"] = Convert.ToString(GridInvoice[i, 40]);
                            DRTaxRow["TaxDescription"] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxCode", Convert.ToString(GridInvoice[i, 40]));
                            // DRTaxRow["TaxAmount"] = Convert.ToString(GridInvoice[i, 22]);
                            if (Ed == false)
                            {
                                Ed = true;
                                DRTaxRow["TaxAmount"] = Convert.ToDouble(TxtEdAmt.Text);
                            }
                            else
                            {
                                DRTaxRow["TaxAmount"] = 0;
                            }
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();
                        }
                        if (Convert.ToDouble(Convert.ToString(GridInvoice[i, 25])) > 0)
                        {
                            DRTaxRow = DtTax.NewRow();
                            DRTaxRow["TaxCode"] = Convert.ToString(GridInvoice[i, 41]);
                            DRTaxRow["TaxDescription"] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxCode", Convert.ToString(GridInvoice[i, 41]));
                            // DRTaxRow["TaxAmount"] = Convert.ToString(GridInvoice[i, 25]);
                            if (Sales == false)
                            {
                                Sales = true;
                                DRTaxRow["TaxAmount"] = Convert.ToDouble(TxtTaxAmt.Text);
                            }
                            else
                            {
                                DRTaxRow["TaxAmount"] = 0;
                            }
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();
                        }
                        if (Convert.ToDouble(Convert.ToString(GridInvoice[i, 27])) > 0)
                        {
                            DRTaxRow = DtTax.NewRow();
                            DRTaxRow["TaxCode"] = Convert.ToString(GridInvoice[i, 24]);
                            DRTaxRow["TaxDescription"] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxCode", Convert.ToString(GridInvoice[i, 42]));
                            //DRTaxRow["TaxAmount"] = Convert.ToString(GridInvoice[i, 27]);
                            if (service == false)
                            {
                                service = true;
                                DRTaxRow["TaxAmount"] = Convert.ToDouble(TxtSerTaxAmt.Text);
                            }
                            else
                            {
                                DRTaxRow["TaxAmount"] = 0;
                            }
                            DtTax.Rows.Add(DRTaxRow);
                            DRTaxRow = DtTax.NewRow();
                        }
                        DtTaxAllocate = DtTax;
                    }
                }

                if (Convert.ToDouble(TxtKKCessAmount.Text) > 0)
                {
                    DRTaxRow = DtTax.NewRow();
                    DRTaxRow["TaxCode"] = Convert.ToString(GridInvoice[i, 40]);
                    DRTaxRow["TaxDescription"] = SW.SWGet_Name("Description", "tbl_taxmaster", "TaxCode", Convert.ToString(GridInvoice[i, 40]));
                    DRTaxRow["TaxAmount"] = Convert.ToDouble(TxtKKCessAmount.Text);
                    DtTax.Rows.Add(DRTaxRow);
                    DRTaxRow = DtTax.NewRow();
                }

                if (DtTaxAllocate.Rows.Count > 0)
                {
                    DataTable DtDisplay = new DataTable();
                    DtDisplay = BL.ServiceInvoiceTax("", DtTaxAllocate);
                    if (DtDisplay.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDisplay.Rows.Count; i++)
                        {
                            GrdTaxDetails.Rows.Add();
                            GrdTaxDetails[i + 1, 1] = DtDisplay.Rows[i]["TaxCode"].ToString();
                            GrdTaxDetails[i + 1, 2] = DtDisplay.Rows[i]["TaxDescription"].ToString();
                            GrdTaxDetails[i + 1, 3] = DtDisplay.Rows[i]["TaxAmount"].ToString();
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdTaxDetails);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CalTotal()
        {
            try
            {
                Digit();
                Double _Qty, _AmorQty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                _SerTaxper, _SerTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00, _TotTaxAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00, CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt = 0.00;
                Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
                _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
                check();
                for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                    _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                    _TotAmt = _TotAmt + _GridAmount;
                    _AmorQty = Convert.ToDouble(GridInvoice[i + 1, 18]);
                    AmsRate = Convert.ToDouble(GridInvoice[i + 1, 19]);
                    AmsAmt = Convert.ToDouble(_AmorQty * AmsRate);
                    TotAmsAmt = TotAmsAmt + AmsAmt;
                    GridInvoice[i + 1, 20] = AmsAmt;

                    if (Convert.ToString(GridInvoice[i + 1, 30]) != null || Convert.ToString(GridInvoice[i + 1, 30]) != "")
                    {
                        _PFPer = Convert.ToDouble(GridInvoice[i + 1, 30]);
                        _PFAmt = _PFPer * (_Qty);
                        GridInvoice[i + 1, 31] = _PFAmt.ToString("0.00");
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 32]) != null || Convert.ToString(GridInvoice[i + 1, 32]) != "")
                    {
                        _PFPer = Convert.ToDouble(GridInvoice[i + 1, 32]);
                        _ForwardingAmt = _PFPer * (_Qty);
                        GridInvoice[i + 1, 33] = _ForwardingAmt.ToString("0.00");
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 21]) != null || Convert.ToString(GridInvoice[i + 1, 21]) != "")
                    {
                        _EdPer = Convert.ToDouble(GridInvoice[i + 1, 21]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 21] = "0.00";
                        }
                        else
                        {
                            _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            GridInvoice[i + 1, 22] = _EdAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 24]) != null || Convert.ToString(GridInvoice[i + 1, 24]) != "")
                    {
                        _TaxPer = Convert.ToDouble(GridInvoice[i + 1, 24]);
                        if (_TaxPer > 100)
                        {
                            MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 24] = "0.00";
                        }
                        else
                        {
                            _TaxAmt = _TaxPer * ((_Amount + AmsAmt + _EdAmt + _PFAmt) / 100);
                            GridInvoice[i + 1, 25] = _TaxAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 26]) != null || Convert.ToString(GridInvoice[i + 1, 26]) != "")
                    {
                        _SerTaxper = Convert.ToDouble(GridInvoice[i + 1, 26]);
                        if (_SerTaxper > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 26] = "0.00";
                        }
                        else
                        {
                            _SerTaxAmt = _SerTaxper * ((_Amount + AmsAmt) / 100);
                            GridInvoice[i + 1, 27] = _SerTaxAmt.ToString("0.00");
                        }
                    }
                    if (Convert.ToString(GridInvoice[i + 1, 28]) != null || Convert.ToString(GridInvoice[i + 1, 28]) != "")
                    {
                        CBCessPer = Convert.ToDouble(GridInvoice[i + 1, 28]);
                        if (CBCessPer > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            GridInvoice[i + 1, 28] = "0.00";
                        }
                        else
                        {
                            CBCessAmt = CBCessPer * ((_Amount + AmsAmt) / 100);
                            GridInvoice[i + 1, 29] = CBCessAmt.ToString("0.00");
                        }
                    }

                    _TotTaxAmt = _Amount + _EdAmt + _TaxAmt + _SerTaxAmt + _PFAmt + _ForwardingAmt + AmsAmt + CBCessAmt;
                    GridInvoice[i + 1, 34] = _TotTaxAmt.ToString("0.00");

                    TotEDAmt = TotEDAmt + _EdAmt;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    _TotalAmt = _TotalAmt + _Amount + AmsAmt;
                    OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    _OverForwardingAmt += _ForwardingAmt;
                    TotalCBCessAmt += CBCessAmt;
                }
                //TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
                TxtSubTot.Text = _TotAmt.ToString();
                TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
                AssVal = _TotAmt + TotAmsAmt;
                TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
                String a = _TotalAmt.ToString("0.00");
                TxtTaxTotal.Text = OverTaxAmt.ToString("0.00");
                TxtEdAmt.Text = TotEDAmt.ToString("0.00");
                TxtTaxAmt.Text = TotSalesTax.ToString("0.00");
                TxtSerTaxAmt.Text = TotSerTax.ToString("0.00");
                TxtPackAmt.Text = OverPackAmt.ToString("0.00");
                TxtFreight.Text = _OverForwardingAmt.ToString("0.00");
                TxtSBcessAmount.Text = TotalCBCessAmt.ToString("0.00");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateNetTotal()
        {
            try
            {
                Digit();
                if (GridInvoice.Rows.Count >= 1)
                {
                    int CurrentRow = GridInvoice.Row;
                    if (CurrentRow >= 1)
                    {

                        string PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                        string PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                        double Qty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);

                        if (TxtSubTot.Text != "0.00")
                        {
                            SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                            if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Scrap" || CboInvType.Text == "Purchase Return" || CboInvType.Text == "Supplementry" || CboInvType.Text == "Trading")
                            {
                                if (TxtDiscount.Text != "")
                                {
                                    Double DisPer = Convert.ToDouble(TxtDiscount.Text);
                                    Double DisAmt = DisPer * ((Convert.ToDouble(TxtSubTot.Text) + (Convert.ToDouble(TxtAmoramt.Text))) / 100.00);
                                    TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                                }
                                if (txtTCSPer.Text != "")
                                {
                                    Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                                    Double TcsAmt = TcsPer * ((Convert.ToDouble(TxtTaxTotal.Text)) / 100.00);
                                    txtTcsAmount.Text = STCOM.STRndFormatNo(TcsAmt, 2).ToString();
                                }

                                if (TxtSBcessAmount.Text == "")
                                {
                                    TxtSBcessAmount.Text = "0.0";
                                }

                                Double NetAmt;
                                NetAmt = (Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtAmoramt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtTaxAmt.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + -Convert.ToDouble(TxtDisAmt.Text) + Convert.ToDouble(txtTcsAmount.Text)) + Convert.ToDouble(TxtSBcessAmount.Text);
                                TxtNetTot.Text =NetAmt.ToString("0.00");
                                if (TxtKKCessAmount .Text !="")
                                {
                                    double kkcessamt = 0,rndamt =0;
                                    kkcessamt = Convert.ToDouble(TxtKKCessAmount .Text );
                                    rndamt = kkcessamt + Convert.ToDouble(TxtNetTot .Text);
                                    TxtNetTot.Text =rndamt.ToString("0.00");
                                }
                                else
                                {
                                TxtRndAmt.Text = Math.Round(NetAmt, 0).ToString("0.00");
                                }
                                TxtGrand.Text = Math.Round(NetAmt, 0).ToString("0.00");
                            }
                            if (CboInvType.Text == "Labour" || CboInvType.Text == "Service")
                            {
                                if (TxtDiscount.Text != "")
                                {
                                    Double DisPer = Convert.ToDouble(TxtDiscount.Text);
                                    Double DisAmt = DisPer * ((Convert.ToDouble(TxtSubTot.Text)) / 100);
                                    TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                                }

                                if (TxtSBcessAmount.Text == "")
                                {
                                    TxtSBcessAmount.Text = "0.0";
                                }

                          
                                //if (TxtKKCessAmount.Text != "")
                                //{

                                //    double rndamt1 = 0;
                                //    rndamt1 = Convert.ToDouble(TxtNetTot .Text) + Convert.ToDouble(TxtKKCessAmount.Text);
                                //    TxtRndAmt.Text = STCOM.STRndFormatNo(rndamt1, 0).ToString();


                                //}
                                //else
                                //{
                                //    double NetAmt1 = 0;
                                //    NetAmt1 = Convert.ToDouble(TxtNetTot.Text);
                                //    TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt1, 0).ToString();
                                //}
                                

                                Double NetAmt;
                                NetAmt = (Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtAmoramt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) - Convert.ToDouble(TxtDisAmt.Text)) + Convert.ToDouble(TxtSBcessAmount.Text) + Convert.ToDouble(TxtKKCessAmount.Text);
                                TxtNetTot.Text = NetAmt.ToString("0.00");
                                TxtRndAmt.Text = Math.Round(NetAmt, 0).ToString("0.00");
                                TxtGrand.Text = Math.Round(NetAmt, 0).ToString("0.00");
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

        private void TxtDiscount_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDiscount.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDiscount.Text)))
                    {
                        TxtDiscount.Text = "";
                        TxtDiscount.Text = "";
                        TxtDiscount.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_Validated(object sender, EventArgs e)
        {
            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
            check();
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                _TotAmt = _TotAmt + _GridAmount;
            }
            TxtSubTot.Text = _TotAmt.ToString();
            CalculateNetTotal();
        }

        private void GridInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.ColSel == 21)
                    {
                        Callsearch("EDTaxCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                    else if (GridInvoice.ColSel == 24)
                    {
                        Callsearch("SalesTaxCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                    else if (GridInvoice.ColSel == 26)
                    {
                        Callsearch("ServiceTaxCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                    else if (GridInvoice.ColSel == 28)
                    {
                        Callsearch("SBCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }

                    if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (GridInvoice.ColSel == 1)
                            {
                                Callsearch("DC");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                    }
                    if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour" || CboInvType.Text == "Trading")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (GridInvoice.ColSel == 3)
                            {
                                if (ChkSemiFinished.Checked == false)
                                {
                                    Callsearch("Plan");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    Callsearch("SemiPlan");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                    }
                    if (CboInvType.Text == "Purchase Return")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            int CurrentRow = GridInvoice.Row;
                            if (Convert.ToString(GridInvoice[CurrentRow, 3]) == "")
                            {
                                if (GridInvoice.ColSel == 7)
                                {
                                    Callsearch("SupplierPO");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                    }
                    else if (CboInvType.Text == "Scrap")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                Callsearch("ScrapPart");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else if (CboInvType.Text == "General")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                Callsearch("General");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else if (CboInvType.Text == "Supplementry")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                if (TxtFromDt.Text != "")
                                {
                                    if (TxtToDt.Text != "")
                                    {
                                        Callsearch("Part");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Enter To Date", SW.strCompanyName);
                                        TxtToDt.Focus();
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                                    TxtFromDt.Focus();
                                }
                            }
                        }
                    }
                    else if (CboInvType.Text == "Service")
                    {
                        if (GridInvoice.ColSel == 7)
                        {
                            Callsearch("WoNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrandTotal()
        {
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, _AmorQty, AmsRate, AmsAmt, TotAmsAmt, AssVal;
            _TotAmt = 0; AmsAmt = 0; _AmorQty = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                _TotAmt = _TotAmt + _GridAmount;
                _AmorQty = Convert.ToDouble(GridInvoice[i + 1, 18]);
                AmsRate = Convert.ToDouble(GridInvoice[i + 1, 19]);
                AmsAmt = Convert.ToDouble(_AmorQty * AmsRate);
                TotAmsAmt = TotAmsAmt + AmsAmt;
                GridInvoice[i + 1, 20] = AmsAmt;
            }
            //TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
            TxtSubTot.Text = _TotAmt.ToString();
            TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
            AssVal = _TotAmt + TotAmsAmt;
            TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
        }

        private void TxtInvDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtInvDt);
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

        private void TxtCustOrdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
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
                TxtInvDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtRefDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                GridInvoice.Cols[28].Visible = false;
                GridInvoice.Cols[29].Visible = false;
                if (BtnSubmit.Text == "&Submit")
                {
                    txtTCSPer.Visible = false;
                    txtTcsAmount.Visible = false;
                    TCS.Visible = false;
                    if (CboInvType.Text == "Labour")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[28].Visible = true;
                        GridInvoice.Cols[29].Visible = true;

                    }
                    if (CboInvType.Text == "Service")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        GridInvoice.Cols[15].Visible = false;
                        GridInvoice.Cols[28].Visible = true;
                        GridInvoice.Cols[29].Visible = true;
                    }
                    if (CboInvType.Text == "Manufacturing")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        ShowRecord = "Cancel";
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = false;
                    }
                    if (CboInvType.Text == "Trading")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        ShowRecord = "Cancel";
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = true;
                    }
                    if (CboInvType.Text == "Supplementry")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = true;
                        TxtToDt.Visible = true;
                        LblFromToDate.Visible = true;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = true;
                    }
                    if (CboInvType.Text == "Purchase Return")
                    {
                        LblCustCode.Text = "Supplier Code   :";
                        LblCustName.Text = "Supplier Name   :";
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        LblFromToDate.Visible = false;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        CodeGen();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = true;
                    }
                    else
                    {
                        LblCustCode.Text = "Customer Code :";
                        LblCustName.Text = "Customer Name :";
                        TxtCustCode.Clear();
                        TxtCustName.Clear();
                    }
                    if (CboInvType.Text == "Scrap")
                    {
                        txtTCSPer.Visible = true;
                        txtTcsAmount.Visible = true;
                        TCS.Visible = true;
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = false;
                        CboType.Visible = false;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustCode.Focus();
                        TxtCustWoDt.Clear();
                        //GridInvoice.Focus();
                        GridInvoice.Cols[16].AllowEditing = true;
                        GridInvoice.Cols[15].Visible = true;
                    }
                    if (CboInvType.Text == "General")
                    {
                        GrpJobCard.Visible = false;
                        GrpPack.Visible = false;
                        CodeGen();
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        ShowRecord = "Cancel";
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        GridInvoice.Enabled = false;
                        GridInvoice.Focus();
                        GridInvoice.Cols[15].Visible = true;

                    }
                }
                if (BtnSubmit.Text == "&Update")
                {
                    txtTCSPer.Visible = false;
                    txtTcsAmount.Visible = false;
                    TCS.Visible = false;
                    if (CboInvType.Text == "General")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        //this.GridInvoice.AllowEditing = false;
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = true;
                    }
                    if (CboInvType.Text == "Manufacturing")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        //   this.GridInvoice.AllowEditing = false;
                        ShowRecord = "Cancel";
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = true;
                    }
                    if (CboInvType.Text == "Trading")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        //this.GridInvoice.AllowEditing = false;
                        ShowRecord = "Cancel";
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = false;
                    }
                    if (CboInvType.Text == "Supplementry")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = true;
                        TxtToDt.Visible = true;
                        LblFromToDate.Visible = true;
                        lblType.Visible = false;
                        CboType.Visible = false;
                        //  this.GridInvoice.AllowEditing = false;
                        ShowRecord = "Cancel";
                        GridInvoice.Cols[15].Visible = true;
                    }
                    if (CboInvType.Text == "Purchase Return")
                    {
                        LblCustCode.Text = "Supplier Code   :";
                        LblCustName.Text = "Supplier Name   :";
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        //    this.GridInvoice.AllowEditing = false;
                        ShowRecord = "Cancel";
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[16].AllowEditing = true;
                    }
                    if (CboInvType.Text == "Scrap")
                    {
                        txtTCSPer.Visible = true;
                        txtTcsAmount.Visible = true;
                        TCS.Visible = true;
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = false;
                        CboType.Visible = false;
                        //  this.GridInvoice.AllowEditing = true;
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = true;
                    }
                    if (CboInvType.Text == "Service")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = false;
                        CboType.Visible = false;
                        ShowRecord = "Cancel";
                        TxtboxClear();
                        GridInvoice.Cols[15].Visible = false;
                        GridInvoice.Cols[28].Visible = true;
                        GridInvoice.Cols[29].Visible = true;
                    }
                    if (CboInvType.Text == "Labour")
                    {
                        GrpJobCard.Visible = true;
                        GrpPack.Visible = true;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                        LblFromToDate.Visible = false;
                        lblType.Visible = true;
                        CboType.Visible = true;
                        GridInvoice.Enabled = true;
                        TxtCustWoNo.Clear();
                        TxtCustWoDt.Clear();
                        TxtCustCode.Focus();
                        GridInvoice.Cols[15].Visible = true;
                        GridInvoice.Cols[28].Visible = true;
                        GridInvoice.Cols[29].Visible = true;
                    }
                }
                lblType.Visible = false;
                CboType.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSerTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRefDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtRefDate);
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

        private void CboInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInvNo.Text != "")
                {
                    if (StrAction == "Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_InvoiceHd", "InvoiceNo", TxtInvNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtInvNo.Text = "";
                            TxtInvNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (CboInvType.Text != "Purchase Return")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtInvNo.Text != "")
                {
                    String strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + Convert.ToString(TxtInvNo.Text + "/" + TxtAccYear.Text) + "')";
                    String StrRptName = "Reports\\Invoice.rpt";
                    FrmRptView frmrep = new FrmRptView(StrRptName, strFormula, "Bt", "", "", 0, "");
                    frmrep.Show();
                }
                else
                {
                    MessageBox.Show("Please select Invoice No", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls2, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label24, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInvDt.Text != "")
                {
                    if (TxtInvDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtInvDt.Text);
                        TxtInvDt.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRefDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRefDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (txtRefDate.Text != "")
                {
                    if (txtRefDate.Text.Length < 10)
                    {
                        SW.IsDate(txtRefDate.Text);
                        txtRefDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSerTaxAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtShCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboInvType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDt);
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

        private void TxtTodate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtToDt);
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

        private void cboTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremovaltime_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremovaltime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubTot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubTot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAssValue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAssValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRndAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRndAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmoramt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmoramt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrand_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrand_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShAmt1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cboTaxType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTodate_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDt.Text != "")
                {
                    if (TxtToDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDt.Text);
                        TxtToDt.Clear();
                    }
                    else if (TxtToDt.Text != "")
                    {
                        if (SW.EntryDtChk("TO Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxtToDt.Text), "From Date") == false)
                        {
                            TxtToDt.Text = "";
                        }
                    }
                    if (TxtToDt.Text != "")
                    {
                        if (SW.EntryDtChk("TO Date", Convert.ToDateTime(TxtInvDt.Text), Convert.ToDateTime(TxtToDt.Text), "Invoice Date") == false)
                        {
                            TxtToDt.Text = "";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxtFromDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDt.Text);
                        TxtFromDt.Clear();
                    }
                    else if (TxtFromDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtInvDt.Text), Convert.ToDateTime(TxtFromDt.Text), "Invoice Date") == false)
                        {
                            TxtFromDt.Text = "";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status, Form Frm)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
                LblDelRow.Visible = false;
                LblInsRow.Visible = false;
            }
        }

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdBatch1.RowCount; i++)
                {
                    if (Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == null)
                    {
                        if (Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value) > 0.00)
                        {
                            MessageBox.Show("JobCard Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalJobQty();
                int CurrentRow = GridInvoice.RowSel;
                double qty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdBatch1.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("JobCard No should not be empty", SW.strCompanyName);
                        GrdBatch1.Rows[i].Cells[1].Value = 0.00;
                        GrdBatch1.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }

                if (qty == a)
                {
                    InnerDataDel1(DtData2);

                    for (int i = 0; i < GrdBatch1.RowCount - 1; i++)
                    {
                        string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                        //DtData2.Rows.Clear();

                        DRow2 = DtData2.NewRow();
                        DRow2["InvoiceNo"] = Convert.ToString(com);
                        DRow2["DCNo"] = Convert.ToString(GridInvoice[CurrentRow, 1]);
                        DRow2["PONo"] = Convert.ToString(GridInvoice[CurrentRow, 7]);
                        DRow2["PartCode"] = Convert.ToString(GridInvoice[CurrentRow, 9]);
                        DRow2["JobCardNo"] = Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value);
                        DRow2["Qty"] = Convert.ToString(GrdBatch1.Rows[i].Cells[1].Value);
                        DRow2["CSMNo"] = Convert.ToString(GrdBatch1.Rows[i].Cells[2].Value);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DRow2["Rowno"] = Convert.ToInt32(GridInvoice.RowSel + 1);
                        DRow2["PlanNo"] = Convert.ToString(GridInvoice[CurrentRow, 3]);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }

                    GrpJobCard.Visible = false;
                    GridInvoice.Visible = true;
                    MainVisibleStatus("Enable", this);
                    LblDelRow.Visible = true;
                    LblInsRow.Visible = true;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    LblHelp1.Visible = false;

                    if (CboInvType.Text == "Supplementry")
                    {
                        LblFromToDate.Visible = true;
                        TxtFromDt.Visible = true;
                        TxtToDt.Visible = true;
                    }
                    else
                    {
                        LblFromToDate.Visible = false;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                    }
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with JobCard Quantity::" + qty, SW.strCompanyName);
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GridInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;

                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdPack1.RowCount; i++)
                {
                    if (Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value) == 0.00)
                        {
                            MessageBox.Show("Packing / Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalPackQty();
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdPack1.RowCount - 1; i++)
                {
                    string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    //DtData1.Rows.Clear();
                    int CurrentRow = GridInvoice.RowSel;
                    DRow1["InvoiceNo"] = Convert.ToString(com);
                    DRow1["DCNo"] = Convert.ToString(GridInvoice[CurrentRow, 1]);
                    DRow1["PONo"] = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    DRow1["PartCode"] = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    DRow1["NoPack"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value);
                    DRow1["Pack"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value);
                    DRow1["Qty"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[2].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = Convert.ToInt32(GridInvoice.RowSel + 1);
                    DRow1["PlanNo"] = Convert.ToString(GridInvoice[CurrentRow, 3]);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                    TxtTotal.Visible = true;
                }
                GrpPack.Visible = false;
                GridInvoice.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
                LblDelRow.Visible = false;
                LblInsRow.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;

                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpPack.Visible = false;
                GridInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
                ChkCancel.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                TxtCustCode.Enabled = true;
                CboType.Text = "Regular";
                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                string InvNo = Convert.ToString(TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                        string PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                        string PONo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                        string PartCode = Convert.ToString(GridInvoice[CurrentRow, 9]);

                        if ((DtData1.Rows[j - 1]["InvoiceNo"].ToString() == InvNo && DtData1.Rows[j - 1]["DCNo"].ToString() == DCNo & DtData1.Rows[j - 1]["PlanNo"].ToString() == PlanNo & DtData1.Rows[j - 1]["PONo"].ToString() == PONo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerDataDelF2(DataTable DT1, String DCNo, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntInvNo = Convert.ToString(TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntInvNo & (DtData1.Rows[j - 1][9].ToString() == PlanNo)) && (DtData1.Rows[j - 1][0].ToString() == VntInvNo & (DtData1.Rows[j - 1][2].ToString() == PONo)) && (DtData1.Rows[j - 1][0].ToString() == VntInvNo & (DtData1.Rows[j - 1][3].ToString() == PartCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                string InvNo = Convert.ToString(TxtInvNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                        string PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                        string PONo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                        string PartCode = Convert.ToString(GridInvoice[CurrentRow, 9]);
                        if ((DtData2.Rows[j - 1]["PlanNo"].ToString() == PlanNo & DtData2.Rows[j - 1]["PONo"].ToString() == PONo & DtData2.Rows[j - 1]["PartCode"].ToString() == PartCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void InnerDataDeleteF2(DataTable DT2, String DCNo, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntInvNo = Convert.ToString(TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntInvNo & (DtData2.Rows[j - 1][9].ToString() == PlanNo)) && (DtData2.Rows[j - 1][0].ToString() == VntInvNo & (DtData2.Rows[j - 1][2].ToString() == PONo)) && (DtData2.Rows[j - 1][0].ToString() == VntInvNo & (DtData2.Rows[j - 1][3].ToString() == PartCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void FillInnerGrid1(DataTable DataTab, string st)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                if (Convert.ToString(GridInvoice[CurrentRow, 8]) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdBatch1.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["InvoiceNo"].ToString() == TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["DCNo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 1])) & (DtData2.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 3])) & (DtData2.Rows[inti]["PONo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 7])) & (DtData2.Rows[inti]["PartCode"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 9])))
                            {
                                GrdBatch1.Rows.Add();
                                GrdBatch1.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdBatch1.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdBatch1.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["CSMNo"].ToString();
                                intr += 1;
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

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                if (Convert.ToString(GridInvoice[CurrentRow, 9]) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdPack1.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["InvoiceNo"].ToString() == TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["DCNo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 1])) & (DtData1.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 3])) & (DtData1.Rows[inti]["PONo"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 7])) & (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(GridInvoice[CurrentRow, 9])))
                            {
                                GrdPack1.Rows.Add();
                                GrdPack1.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["NoPack"].ToString();
                                GrdPack1.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Pack"].ToString();
                                GrdPack1.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                                intr += 1;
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

        private void TotalPackQty()
        {
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            int CurrentRow = GridInvoice.RowSel;
            for (int i = 0; i < GrdPack1.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value);
                _Rate = Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdPack1.Rows[i].Cells[2].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdPack1.Rows[i].Cells[2].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal1.Text = _TotAmt.ToString();
                GridInvoice[CurrentRow, 12] = Convert.ToDouble(_TotAmt);
            }
        }

        private void TotalJobQty()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdBatch1.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                GrdBatch1.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtJobTotal1.Text = _TotAmt.ToString();
            }
        }

        private void GrdBatch1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                if (GrdBatch1.CurrentCell.ColumnIndex == 0 || GrdBatch1.CurrentCell.ColumnIndex == 1)
                {
                    TotalJobQty();
                }
                if (GrdBatch1.RowCount > 1)
                {
                    LbljobDelRow.Visible = true;
                }
                else
                {
                    LbljobDelRow.Visible = false;
                }
                if (GrdBatch1.CurrentCell.ColumnIndex == 0)
                {
                    LblJobHelp.Visible = true;
                }
                if (TxtJobDcNo1.Text == "")
                {
                    if (Convert.ToString(GridInvoice[CurrentRow, 1]) == "" || GridInvoice[CurrentRow, 1] == null)
                    {
                        if (flag == true)
                        {
                            ChkInnerStockQty();
                        }
                    }
                }
                if (Convert.ToString(GrdBatch1.CurrentRow.Cells[0].Value) != "")
                {
                    GrdBatch1.CurrentRow.Cells[0].ReadOnly = true;
                    GrdBatch1.CurrentRow.Cells[1].ReadOnly = false;
                }
                else
                {
                    GrdBatch1.CurrentRow.Cells[1].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int CurrentRow = GridInvoice.RowSel;
                if (GrdBatch1.CurrentCell.ColumnIndex == 0 || GrdBatch1.CurrentCell.ColumnIndex == 1)
                {
                    TotalJobQty();
                }
                if (GrdBatch1.RowCount > 1)
                {
                    LbljobDelRow.Visible = true;
                }
                else
                {
                    LbljobDelRow.Visible = false;
                }
                if (GrdBatch1.CurrentCell.ColumnIndex == 0)
                {
                    LblJobHelp.Visible = false;
                }
                if (TxtJobDcNo1.Text == "")
                {
                    if (Convert.ToString(GridInvoice[CurrentRow, 1]) == "" || GridInvoice[CurrentRow, 1] == null)
                    {
                        if (flag == true)
                        {
                            ChkInnerStockQty();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBatch1, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdBatch1.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    int CurrentRow = GridInvoice.RowSel;
                    String PartCode, PoNo, DcNo, PlanNo;
                    DcNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                    PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                    PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    PartCode = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    SW.STRowDelete(GrdBatch1);
                    InnerDataDeleteF2(DtData2, DcNo, PartCode, PoNo, PlanNo);
                }
                SW.SWRowHeaderNo(GrdBatch1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_Validated(object sender, EventArgs e)
        {
            try
            {
                TotalJobQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPack1.CurrentCell.ColumnIndex == 0 || GrdPack1.CurrentCell.ColumnIndex == 1 || GrdPack1.CurrentCell.ColumnIndex == 2)
                {
                    TotalPackQty();
                }
                if (GrdPack1.RowCount > 1)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
                if (Convert.ToString(GrdPack1.CurrentRow.Cells[0].Value) != "")
                {
                    GrdPack1.CurrentRow.Cells[0].ReadOnly = false;
                    GrdPack1.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPack1.CurrentRow.Cells[2].ReadOnly = false;
                }
                else
                {
                    GrdPack1.CurrentRow.Cells[1].ReadOnly = true;
                    GrdPack1.CurrentRow.Cells[2].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPack1.CurrentCell.ColumnIndex == 0 || GrdPack1.CurrentCell.ColumnIndex == 1 || GrdPack1.CurrentCell.ColumnIndex == 2)
                {
                    TotalPackQty();
                }
                if (GrdPack1.RowCount > 1)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {
                    int CurrentRow = GridInvoice.RowSel;
                    String PartCode, PoNo, DcNo, PlanNo;
                    DcNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                    PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                    PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    PartCode = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    SW.STRowDelete(GrdPack1);
                    InnerDataDelF2(DtData1, DcNo, PartCode, PoNo, PlanNo);
                }
                SW.SWRowHeaderNo(GrdPack1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_Validated(object sender, EventArgs e)
        {
            try
            {
                TotalPackQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcDate1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcDate1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartName1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobPartName1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobTotal1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobTotal1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcDate1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPDcDate1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartName1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartName1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddTariff()
        {
            if (TxtTariffNo.Text == "")
            {
                TxtTariffNo.Text = SW.DuplicateFilter(TariffNo);
            }
            else
            {
                String TariffHeading;
                TariffHeading = TxtTariffNo.Text + ',' + TariffNo.ToString();
                TxtTariffNo.Text = SW.DuplicateFilter(TariffHeading);
            }
        }

        private void AddCustOrd()
        {
            if (TxtCustWoNo.Text == "")
            {
                TxtCustWoNo.Text = SW.DuplicateFilter(CustOrdNo);
            }
            else
            {
                String CustOrd;
                CustOrd = TxtCustWoNo.Text + ',' + CustOrdNo.ToString();
                TxtCustWoNo.Text = SW.DuplicateFilter(CustOrd);
            }
            if (TxtCustWoDt.Text == "")
            {
                TxtCustWoDt.Text = SW.DuplicateFilter(CustOrdDate);
            }
            else
            {
                String CustDt;
                CustDt = TxtCustWoDt.Text + ',' + CustOrdDate.ToString();
                TxtCustWoDt.Text = SW.DuplicateFilter(CustDt);
            }
        }

        private void GrdBatch1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBatch1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GridInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmInvoice_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Invoice");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkInvoiceQty()
        {
            int CurrentRow = GridInvoice.RowSel;
            String PartNo, PONo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 1]) == "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    PONo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    IssQty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);

                    DataSet DS = new DataSet();
                    DS = BL.SelectInv1("", PartNo, PONo, "", "", "", "", "", "", "Selectviwpo", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    DS = new DataSet();

                    String Invno = (TxtInvNo.Text + "/" + TxtAccYear.Text);
                    DS = new DataSet();
                    DS = BL.SelectInv1(Invno, PartNo, PONo, "", "", "", "", "", "", "selectqty", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Invoice Quantity should not be greater than Work Order Quantity ::" + StkQty);
                        GridInvoice[i + 1, 12] = "0.0";
                    }
                }
            }
        }

        private void ChkMaterialQty()
        {
            String MaterialCode;
            Double IssQty, StkQty;
            StkQty = 0; IssQty = 0;
            int CurrentRow = GridInvoice.RowSel;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 2]) == "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    MaterialCode = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    IssQty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);

                    DataSet DS = new DataSet();
                    DS = BL.SelectInv1("", MaterialCode, "", "", "", "", "", "", "", "selectmatqty", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty)
                    {
                        MessageBox.Show("Invoice Quantity should not be greater than Stock Quantity ::" + StkQty);
                        GridInvoice[i + 1, 13] = "0.0";
                    }
                }
            }
        }

        private void ChkInvQty()
        {
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 7]) != "")
                {
                    double RejQty = Convert.ToDouble(SW.SWGetTblFld("RejQty", "TBL_SUPPINSPHD", "SuppCode", TxtCustCode.Text, "ItemCode", Convert.ToString(GridInvoice[i + 1, 9]), "", ""));
                    double Qty = Convert.ToDouble(GridInvoice[i + 1, 12]);
                    if (Qty > RejQty)
                    {
                        MessageBox.Show("Quantity should not be greater than Rejected Quantity", SW.strCompanyName);
                        GridInvoice[i + 1, 12] = 0.00;
                    }
                }
            }
        }

        private bool ChkWoInvPnd()
        {
            bool Chk = true;
            double WoQty = 0.0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 7]) != "")
                {
                    string WoNo = Convert.ToString(GridInvoice[i + 1, 7]);
                    string OrderType = SW.SWGet_Name("WoOpen", "Tbl_CustPo1Hd", "WoNo", WoNo);
                    string ItemCode = Convert.ToString(GridInvoice[i + 1, 9]);
                    if (ChkSemiFinished.Checked == true)
                    {
                        string Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", ItemCode);
                         WoQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "ViwWoInvPnd", "WoNo", WoNo, "PartNo", Item, "", ""));
                    }
                    else
                    {
                         WoQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "ViwWoInvPnd", "WoNo", WoNo, "PartNo", ItemCode, "", ""));
                    }
                    double OldQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PONo", WoNo, "PartCode", ItemCode));
                    double InvQty = Convert.ToDouble(GridInvoice[i + 1, 13]);

                    if (OrderType == "0")
                    {
                        if (StrAction == "Save")
                        {
                            if (InvQty > WoQty)
                            {
                                MessageBox.Show("Invoice Qty should not be greater than PO Qty", SW.strCompanyName);
                                Chk = false;
                                return false;
                            }
                        }
                        else
                        {
                            if (InvQty > WoQty + OldQty)
                            {
                                MessageBox.Show("Invoice Qty should not be greater than PO Qty", SW.strCompanyName);
                                Chk = false;
                                return false;
                            }
                        }
                    }
                }
            }
            return Chk;
        }

        private void ChkStockQty()
        {
            String PartNo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 1]) == "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    PartNo = Convert.ToString(GridInvoice[i + 1, 9]);
                    IssQty = Convert.ToDouble(GridInvoice[i + 1, 13]);

                    DataSet DS = new DataSet();
                    DS = BL.SelectInv1("", PartNo, "", "", "", "", "", "", "", "selectsumqty", "", "", "");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }

                    }

                    String Invno = (TxtInvNo.Text + "/" + TxtAccYear.Text);
                    DS = new DataSet();
                    DS = BL.SelectInv1(Invno, PartNo, "", "", "", "", "", "", "", "selectqtydt", "", "", "");

                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Available Stock Qty is ::" + StkQty);
                        GridInvoice[i + 1, 12] = "0.0";
                    }
                }
            }
        }

        private void ChkInnerStockQty()
        {
            int CurrentRow = GridInvoice.RowSel;
            String PartNo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GrdBatch1.RowCount - 1; i++)
            {
                SqlConnection con;
                con = SW.SwotConnection();
                PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                IssQty = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);

                DataSet DS = new DataSet();
                DS = BL.SelectInv1("", PartNo, "", "", "", "", "", "", Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value), "selectjobqty", "", "", "");

                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                    {
                        StkQty = 0;
                    }
                    else
                    {
                        StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                    }
                }
                string Com = TxtInvNo.Text + "/" + TxtAccYear.Text;

                DS = new DataSet();
                DS = BL.SelectInv1(Com, PartNo, "", "", "", "", "", "", Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value), "selectInvjobqty", "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                    {
                        OldQty = 0;
                    }
                    else
                    {
                        OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                    }
                }
                if (IssQty > StkQty + OldQty)
                {
                    MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty, SW.strCompanyName);
                    GrdBatch1.Rows[i].Cells[1].Value = "0.0";
                }
            }
        }

        private void txtremovaltime_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtRemovalTime.Text = Convert.ToString(SW.SWDateNow());
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpreparation_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtPreparation.Text == "")
                {
                    TxtPreparation.Text = Convert.ToString(SW.SWDateNow());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ConfigureCrystalReports1(string repPath, String strBillNo, String TitleName)
        {
            SW.Readinifile();
            RptOut = new ReportDocument();
            string reportPath = String.Format("{0}\\" + repPath, Path.GetDirectoryName(Application.ExecutablePath));
            RptOut.Load(reportPath);
            if (TitleName != "")
            {
                RptOut.DataDefinition.FormulaFields[0].Text = "'" + TitleName + "' ";
            }
            else
            {
                RptOut.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
            }
            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
            connectionInfo.UserID = SW.ini_USERID.Trim();
            connectionInfo.Password = SW.ini_PASSWORD.Trim();
            SetDBLogonForReport(connectionInfo, RptOut);
            String strFormula;
            strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + strBillNo + "')";
            SetDBLogonForReport(connectionInfo, RptOut);
            RptOut.RecordSelectionFormula = strFormula;
            RptOut.PrintToPrinter(1, true, 0, 0);
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    if (ChkCancel.Checked == true)
                    {
                        if (TxtReason.Text == "")
                        {
                            MessageBox.Show("Enter the Reason");
                            return;
                        }
                    }
                    String S = SW.SWGet_Name("Cancel", "Tbl_InvoiceHd1", "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text);
                    if (S == "1")
                    {
                        MessageBox.Show("This Invoice  Already cancelled");
                        return;
                    }
                    if (SW.ChkReverseData("Invoice No", "Tbl_GateOutwardDt", "TransNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, "Type", Invoice, "Gate OutWard") == false)
                    {
                        return;
                    }
                }
                CboType.SelectedIndex = 0;
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtPreparation.Text == "")
                {
                    TxtPreparation.Text = Convert.ToString(SW.SWDateNow());
                }
                if (TxtRemovalTime.Text == "")
                {
                    TxtRemovalTime.Text = Convert.ToString(SW.SWDateNow());
                }
                if (SW.ValidateForm(this))
                {
                    if (CboInvType.Text == "Scrap" || CboInvType.Text == "Purchase Return" || CboInvType.Text == "Supplementry")
                    {
                        GrdBatch1.Tag = "OOO";
                        GridInvoice.Tag = "OOOOOOOOSOSONSONNOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                    }
                    else
                    {
                        GridInvoice.Tag = "OOOOOOOOSOSONSONNOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                    }
                    if (CboInvType.Text == "Trading")
                    {
                        GrdBatch1.Tag = "OOO";
                    }
                    if (SW.SWFlxGridValidate(GridInvoice))
                    {
                        bool AccFlag = false;
                        for (int k = 1; k < GrdAccount.Rows.Count; k++)
                        {
                            if (Convert.ToString(GrdAccount[k, 2]).Trim() == "")
                            {
                                AccFlag = true;
                                break;
                            }
                        }
                      

                        if (TxtTotalDebit.Text == "") { TxtTotalDebit.Text = "0.00"; }
                        if (TxtTotalCredit.Text == "") { TxtTotalCredit.Text = "0.00"; }
                        CalTotal();

                        if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour"  || CboInvType.Text == "General")
                        {
                            if (ChkInnerQty() == false)
                            {
                                return;
                            }
                        }
                        if (ChkStockCheck() == false)
                        {
                            return;
                        }
                        if (CboInvType.Text != "Service")
                        {
                            if (ChkWoInvPnd() == false)
                            {
                                return;
                            }
                        }
                        if (TxtCustCode.Text == "")
                        {
                            MessageBox.Show("CustomerCode should not be empty", SW.strCompanyName);
                            return;
                        }
                        if (ChkDelivery.Checked == true)
                        {
                            if (txtDeliveryLocation.Text == "")
                            {
                                MessageBox.Show("Please enter the Delivery Location", SW.strCompanyName);
                                return;
                            }
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            if (BtnSubmit.Text == "&Update")
                            {
                                CboInvType.Enabled = false;
                            }
                            else
                            {
                                CboInvType.Enabled = true;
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

        private void TxtSInvoice_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_Enter(object sender, EventArgs e)
        {
            if (TxtSInvoice.Text == "Press F1 For Choose")
            {
                TxtSInvoice.Text = "";
                TxtSInvoice.ForeColor = Color.Black;
            }
        }

        private void TxtSInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_Leave(object sender, EventArgs e)
        {
            if (TxtSInvoice.Text.Length == 0)
            {
                TxtSInvoice.Text = "Press F1 For Choose";
                TxtSInvoice.ForeColor = Color.LightGray;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                try
                {
                    FillGrid("FillGrid");
                    SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                    dateTimePicker2.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    WaterMark();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmInvoice_Activated(object sender, EventArgs e)
        {
            //try
            //{
            //    MdlAuto.StrUpate = "1";
            //    MdlAuto.StrDelete = "1";
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    if (CboInvType.Text != "Purchase Return")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (GrdBatch1.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlInvoice_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    CboInvType.Enabled = false;
                }
                else
                {
                    CboInvType.Enabled = true;
                }
                if (TbCtrlInvoice.SelectedTab.Text == "Edit")
                {
                    if (GrdType.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdPack1.Rows.Clear();
                        GrdBatch1.Rows.Clear();
                        ShowRecord = "Cancel";
                        TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
                        FillGrid("FillGrid1");
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                       
                        //  TxtInvDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        GridInvoice.Rows.Count = 2;
                        int currenrow = GridInvoice.Row;
                        if (GrdType.Rows.Count > 10)
                        {
                            BtnFirst.Visible = true;
                            BtnLast.Visible = true;
                            BtnPrevious.Visible = true;
                            BtnNext.Visible = true;
                        }
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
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
                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        ShowRecord = "Cancel";
                        GridInvoice.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GridInvoice.Rows.Count = 2;
                        TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustCode.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Invoice");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdPack1.Rows.Clear();
                    GrdBatch1.Rows.Clear();
                    ShowRecord = "Cancel";
                    GridInvoice.Rows.Count = 1;
                    GridInvoice.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    CboInvType.Enabled = true;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    this.GridInvoice.AllowEditing = true;
                    //CodeGen();
                    //FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBatch1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Jobcard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBatch1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GridInvoice.Cols[13].Editor = this.textBox11;
            GridInvoice.Cols[19].Editor = this.textBox3;
            GridInvoice.Cols[21].Editor = this.textBox1;
            GridInvoice.Cols[24].Editor = this.textBox2;
            GridInvoice.Cols[26].Editor = this.textBox14;
            GridInvoice.Cols[30].Editor = this.textBox16;
            GridInvoice.Cols[32].Editor = this.textBox4;
            GridInvoice.Cols[28].Editor = this.textBox5;
        }

        private void GridInvoice_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.MouseRow > 0)
                    {
                        if (GridInvoice.ColSel == 21)
                        {
                            Callsearch("EDTaxCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                        }
                        else if (GridInvoice.ColSel == 24)
                        {
                            Callsearch("SalesTaxCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                        }
                        else if (GridInvoice.ColSel == 26)
                        {
                            Callsearch("ServiceTaxCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                        }
                        else if (GridInvoice.ColSel == 28)
                        {
                            Callsearch("SBCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                            FrmV.Show(this);
                        }

                        if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
                        {
                            if (GridInvoice.ColSel == 1)
                            {
                                Callsearch("DC");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                        if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour" || CboInvType.Text == "Trading")
                        {
                            i = GridInvoice.RowSel;
                            if (Convert.ToString(GridInvoice[i, 3]) == "")
                            {
                                if (GridInvoice.ColSel == 3)
                                {
                                    if (ChkSemiFinished.Checked == false)
                                    {
                                        Callsearch("Plan");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        Callsearch("SemiPlan");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                }
                            }
                        }
                        else if (CboInvType.Text == "Scrap")
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                Callsearch("ScrapPart");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                        else if (CboInvType.Text == "General")
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                Callsearch("General");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
                            }
                        }
                        //else if (CboInvType.Text == "Purchase Return")
                        //{
                        //    i = GridInvoice.RowSel;
                        //    if (Convert.ToString(GridInvoice[i, 3]) == "")
                        //    {
                        //        if (GridInvoice.ColSel == 7)
                        //        {
                        //            Callsearch("SupplierPO");
                        //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                        //            FrmV.Show(this);
                        //        }
                        //    }
                        //}
                        else if (CboInvType.Text == "Purchase Return")
                        {
                            i = GridInvoice.RowSel;
                            if (Convert.ToString(GridInvoice[i, 3]) == "")
                            {
                                if (GridInvoice.ColSel == 9)
                                {
                                    Callsearch("PurchaseReturnPart");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                    FrmV.Show(this);
                                }
                            }
                        }
                        else if (CboInvType.Text == "Supplementry")
                        {
                            if (GridInvoice.ColSel == 9)
                            {
                                if (TxtFromDt.Text != "")
                                {
                                    if (TxtToDt.Text != "")
                                    {
                                        Callsearch("Part");
                                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Enter To Date", SW.strCompanyName);
                                        TxtToDt.Focus();
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                                    TxtFromDt.Focus();
                                }
                            }
                        }
                        else if (CboInvType.Text == "Service")
                        {
                            if (GridInvoice.ColSel == 7)
                            {
                                Callsearch("WoNo");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                                FrmV.Show(this);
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

        private void GridInvoice_EnterCell(object sender, EventArgs e)
        {
            try
            {
                check();
                CalTotal();
                if (GridInvoice.ColSel == 13 || GridInvoice.ColSel == 14 || GridInvoice.ColSel == 15)
                {
                    if (CboInvType.Text == "Purchase Return")
                    {
                        ChkInvQty();
                    }
                }
                if (GridInvoice.ColSel == 3)
                {
                    LblHelp1.Visible = true;
                }
                else if (GridInvoice.ColSel == 7)
                {
                    if (Convert.ToString(GridInvoice[i, 2]) == "")
                    {
                        if (CboInvType.Text == "Purchase Return")
                        {
                            LblHelp1.Visible = true;
                        }
                    }
                }
                else if (GridInvoice.ColSel == 8)
                {
                    if ((Convert.ToString(GridInvoice[i, 1]) == "") && (Convert.ToString(GridInvoice[i, 3]) == ""))
                    {
                        if (CboInvType.Text == "Supplementry")
                        {
                            LblHelp1.Visible = true;
                        }
                    }
                }
                else if (GridInvoice.ColSel == 9)
                {
                    if (CboInvType.Text == "Scrap" || CboInvType.Text == "General")
                    {
                        LblHelp1.Visible = true;
                    }
                }
                if (GridInvoice.ColSel == 13 || GridInvoice.ColSel == 14 || GridInvoice.ColSel == 15 || GridInvoice.ColSel == 16 || GridInvoice.ColSel == 17 || GridInvoice.ColSel == 18 || GridInvoice.ColSel == 19 || GridInvoice.ColSel == 20)
                {
                    Double _Qty, _AmorQty, _Rate, _Amount, _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
                    _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
                    for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                    {
                        _Qty = Convert.ToDouble(GridInvoice[i + 1, 13]);
                        _Rate = Convert.ToDouble(GridInvoice[i + 1, 16]);
                        _Amount = Convert.ToDouble(_Qty * _Rate);
                        GridInvoice[i + 1, 17] = Convert.ToDouble(_Amount);
                        _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 17]);
                        _TotAmt = _TotAmt + _GridAmount;
                        _AmorQty = Convert.ToDouble(GridInvoice[i + 1, 18]);
                        AmsRate = Convert.ToDouble(GridInvoice[i + 1, 19]);
                        AmsAmt = Convert.ToDouble(_AmorQty * AmsRate);
                        TotAmsAmt = TotAmsAmt + AmsAmt;
                        GridInvoice[i + 1, 20] = AmsAmt;
                    }
                   // TxtSubTot.Text = Math.Round(_TotAmt, 0).ToString("0.00");
                    TxtSubTot.Text = _TotAmt.ToString();
                    TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
                    AssVal = _TotAmt + TotAmsAmt;
                    TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
                    CalculateNetTotal();
                }
                if (GridInvoice.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                int j = GridInvoice.RowSel;
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridInvoice_LeaveCell(object sender, EventArgs e)
        {
            if (GridInvoice.ColSel == 13)
            {
                if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_finalstock", "ItemCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            MessageBox.Show("Available Stock Qty : " + Qty, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                    else
                    {
                        double InvoiceQty = 0.00;
                        DataSet DS1 = new DataSet();
                        DS1 = BL.Invoiceselect1(TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, "UpdateStockQty", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 7]), "", "", "", Convert.ToString(GridInvoice[GridInvoice.RowSel, 1]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 3]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 5]), "", "", MdlAuto.StrAccYear);
                        if (DS1.Tables[0].Rows.Count > 0)
                        {
                            InvoiceQty = Convert.ToDouble(DS1.Tables[0].Rows[0]["Qty"]);
                        }

                        //  double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            double qtdw = InvoiceQty + Qty;
                            MessageBox.Show(" Available Stock Qty is : " + qtdw, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                }
                if (CboInvType.Text == "Service")
                {
                    string Open = SW.SWGet_Name("WoOpen", "Tbl_CustPo1Hd", "WoNo", Convert.ToString(GridInvoice[GridInvoice.RowSel, 7]));
                    if (Open == "0")
                    {
                        double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "ViwServiceInvoicePnd", "PartNo", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "WoNo", Convert.ToString(GridInvoice[GridInvoice.RowSel, 7])));
                        if (StrAction == "Save")
                        {
                            if (Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                            {
                                MessageBox.Show("Available Pending Qty : " + Qty, SW.strCompanyName);
                                GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                                GridInvoice[GridInvoice.RowSel, 18] = 0.00;
                            }
                        }
                        else
                        {
                            double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                            if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                            {
                                double qtdw = InvoiceQty + Qty;
                                MessageBox.Show(" Available Pnd Qty is : " + qtdw, SW.strCompanyName);
                                GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                                GridInvoice[GridInvoice.RowSel, 18] = 0.00;
                            }
                        }
                    }
                }
                if (CboInvType.Text == "Trading")
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            MessageBox.Show("Available Stock Qty : " + Qty, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                    else
                    {
                        double InvoiceQty = 0.00;
                        DataSet DS1 = new DataSet();
                        DS1 = BL.Invoiceselect1(TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, "UpdateStockQty", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 7]), "", "", "", Convert.ToString(GridInvoice[GridInvoice.RowSel, 1]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 3]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 5]), "", "", MdlAuto.StrAccYear);
                        if (DS1.Tables[0].Rows.Count > 0)
                        {
                            InvoiceQty = Convert.ToDouble(DS1.Tables[0].Rows[0]["Qty"]);
                        }
                        //  double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            double qtdw = InvoiceQty + Qty;
                            MessageBox.Show(" Available Stock Qty is : " + qtdw, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                }
                if (CboInvType.Text == "Scrap")
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ScrapStock", "ItemCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            MessageBox.Show("Available Stock Qty : " + Qty, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]))
                        {
                            double qtdw = InvoiceQty + Qty;
                            MessageBox.Show("Available Stock Qty is : " + qtdw, SW.strCompanyName);
                            GridInvoice[GridInvoice.RowSel, 13] = 0.00;
                        }
                    }
                }
            }
        }

        private void GridInvoice_Click(object sender, EventArgs e)
        {
            try
            {
                //CalTotal();
                if (GridInvoice.RowSel >= 1)
                {
                    if (GridInvoice.MouseRow > 0)
                    {
                        int CurrentRow = GridInvoice.RowSel;
                        if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 9])))
                        {
                            if (GridInvoice.ColSel == 12)
                            {
                                TxtPartNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                TxtPartName1.Text = Convert.ToString(GridInvoice[CurrentRow, 11]);

                                if (CboInvType.Text == "General")
                                {
                                    GrpJobCard.Visible = false;
                                    GrpPack.Visible = false;
                                }
                                else
                                {
                                    TxtPDcNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                    TxtPDcDate1.Text = Convert.ToString(GridInvoice[CurrentRow, 2]);
                                    GrpPack.Visible = true;
                                    groupBox1.Visible = false;
                                    groupBox2.Visible = false;
                                    GrpJobCard.Visible = false;
                                    GridInvoice.Visible = false;
                                    LblDelRow.Visible = false;
                                    LblInsRow.Visible = false;
                                    GrpPack.Width = 550;
                                    GrpPack.Height = 320;
                                    GrpPack.Left = (this.Width / 2) - (GrpPack.Width / 2);
                                    GrpPack.Top = (this.Height / 2) - (GrpPack.Height / 2);
                                }
                                if (StrAction == "Save")
                                {
                                    if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 3])))
                                    {
                                        String DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                        String PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                                        String PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                                        String PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                        if (DtData1.Rows.Count >= 1)
                                        {
                                            FillInnerGrid(DtData1, "DtData1");
                                        }
                                        //SqlConnection con;
                                        //con = SW.SwotConnection();
                                        //DataSet DS = new DataSet();
                                        //SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_DcPack where DCNo='" + DCNo + "' and PlanNo='" + PlanNo + "' and PONo='" + PoNo + "' and PartCode='" + PartNo + "' order by SINo", con);
                                        //SDA.Fill(DS, "Tbl_DcPack");
                                        //DS = BL.SelectInv1("", PartNo, PoNo, "", "", "", DCNo, PlanNo, "", "SelectDC", "", "", "");
                                        //int row = DS.Tables[0].Rows.Count;
                                        //if (row > 0)
                                        //{
                                        //    GrdPack1.Rows.Clear();
                                        //    for (int i = 0; i < row; i++)
                                        //    {
                                        //        GrdPack1.Rows.Add();
                                        //        GrdPack1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["NoPack"].ToString();
                                        //        GrdPack1.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Pack"].ToString();
                                        //        GrdPack1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                        //    }
                                        //}
                                        //TotalPackQty();
                                    }
                                }
                                else if (StrAction == "Update")
                                {
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData1, "DtData1");
                                    }
                                }
                                MainVisibleStatus("Disable", this);
                            }
                            else if (GridInvoice.ColSel == 15 & Convert.ToDouble(GridInvoice[CurrentRow, 13]) > 0)
                            {
                                if (CboInvType.Text == "General")
                                {
                                    GrpJobCard.Visible = false;
                                    GrpPack.Visible = false;
                                }
                                else
                                {
                                    TxtJobPartNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                    TxtJobPartName1.Text = Convert.ToString(GridInvoice[CurrentRow, 11]);
                                    TxtJobDcNo1.Text = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                    TxtJobQty1.Text = Convert.ToString(GridInvoice[CurrentRow, 13]);
                                    TxtJobDcDate1.Text = Convert.ToString(GridInvoice[CurrentRow, 2]);
                                    GrpJobCard.Visible = true;
                                    GrdBatch1.Visible = true;
                                    GrpPack.Visible = false;
                                    GridInvoice.Visible = false;
                                    groupBox1.Visible = false;
                                    groupBox2.Visible = false;
                                    LblDelRow.Visible = false;
                                    LblInsRow.Visible = false;
                                    GrpJobCard.Width = 550;
                                    GrpJobCard.Height = 320;
                                    GrpJobCard.Left = (this.Width / 2) - (GrpJobCard.Width / 2);
                                    GrpJobCard.Top = (this.Height / 2) - (GrpJobCard.Height / 2);
                                }
                                if (StrAction == "Save")
                                {
                                    if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[CurrentRow, 3])))
                                    {
                                        //String DCNo = Convert.ToString(GridInvoice[CurrentRow, 1]);
                                        //String PlanNo = Convert.ToString(GridInvoice[CurrentRow, 3]);
                                        //String PoNo = Convert.ToString(GridInvoice[CurrentRow, 7]);
                                        //String PartNo = Convert.ToString(GridInvoice[CurrentRow, 9]);
                                        //SqlConnection con;
                                        //con = SW.SwotConnection();
                                        //DataSet DS = new DataSet();
                                        //SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_DcJobCard where DCNo='" + DCNo + "' and PlanNo='" + PlanNo + "' and PONo='" + PoNo + "' and PartCode='" + PartNo + "' order by SINo", con);
                                        //SDA.Fill(DS, "Tbl_DcJobCard");
                                        //DS = BL.SelectInv1("", PartNo, PoNo, "", "", "", DCNo, PlanNo, "", "SelectJob", "", "", "");
                                        //int row = DS.Tables[0].Rows.Count;
                                        //if (row > 0)
                                        //{
                                        //    GrdBatch1.Rows.Clear();
                                        //    for (int i = 0; i < row; i++)
                                        //    {
                                        //        GrdBatch1.Rows.Add();
                                        //        GrdBatch1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                        //        GrdBatch1.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                        //    }
                                        //}
                                        if (DtData2.Rows.Count >= 1)
                                        {
                                            FillInnerGrid1(DtData2, "DtData2");
                                        }
                                        TotalJobQty();
                                    }
                                }
                                else if (StrAction == "Update")
                                {
                                    if (DtData2.Rows.Count >= 1)
                                    {
                                        FillInnerGrid1(DtData2, "DtData2");
                                    }
                                    TotalJobQty();
                                }
                                MainVisibleStatus("Disable", this);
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

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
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

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.Invoiceselect1("", "FillGrid12", "", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            int rowCount = Convert.ToInt32(dt.Tables[0].Rows[0]["InvoiceNo"]);
          //  int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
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

        private void dateTimePicker1_Validated(object sender, EventArgs e)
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void Emp()
        {
            if (TxtSInvoice.Text == "Press F1 For Choose")
            {
                TxtSInvoice.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
        }

        private void FillGrid(string Event)
        {
            GrdType.Rows.Count = 1;
            if (Event == "FillGrid")
            {
                Ds = BL.Invoiceselect1(TxtInvNo.Text, "FillGrid", "", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            }
            if (Event == "Get")
            {
                Ds = BL.Invoiceselect1(TxtSInvoice.Text, "Get", TxtSPartNo.Text, "", TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", MdlAuto.StrAccYear);
            }
            else if (Event == "FillGrid1")
            {
                Ds = BL.Invoiceselect1(TxtSInvoice.Text, "FillGrid1", TxtSPartNo.Text, "", TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text, MdlAuto.StrAccYear);
            }
            FillData(Ds, Event);
        }

        private void FillData(DataSet Ds, String Event)
        {
            try
            {
                GrdType.Rows.Count = 1;
                int row = Ds.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdType.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            GrdType[i + 1, 0] = Ds.Tables[0].Rows[i]["RowNumber"].ToString();
                        }
                        GrdType[i + 1, 1] = Ds.Tables[0].Rows[i]["InvoiceNo"].ToString();
                        GrdType[i + 1, 2] = Convert.ToDateTime(Ds.Tables[0].Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdType[i + 1, 3] = Ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                        GrdType[i + 1, 4] = Ds.Tables[0].Rows[i]["CustomerName"].ToString();
                        GrdType[i + 1, 5] = Ds.Tables[0].Rows[i]["partcode"].ToString();
                        GrdType[i + 1, 6] = Ds.Tables[0].Rows[i]["PartName"].ToString();
                    }
                }
                if (Event != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void WaterMark()
        {
            if (TxtSInvoice.Text == "")
            {
                TxtSInvoice.ForeColor = Color.LightGray;
                TxtSInvoice.Text = "Press F1 For Choose";
                this.TxtSInvoice.Leave += new System.EventHandler(this.TxtSInvoice_Leave);
                this.TxtSInvoice.Enter += new System.EventHandler(this.TxtSInvoice_Enter);
            }
            if (TxtSPartNo.Text == "")
            {
                TxtSPartNo.ForeColor = Color.LightGray;
                TxtSPartNo.Text = "Press F1 For Choose";
                this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
                this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            }
            if (TxtSCustCode.Text == "")
            {
                TxtSCustCode.ForeColor = Color.LightGray;
                TxtSCustCode.Text = "Press F1 For Choose";
                this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
                this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
            }
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
                TxtSCustCode.ForeColor = Color.Black;
            }
        }

        private void TxtSCustCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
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
                TxtSPartNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter3");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
            FrmV.ShowDialog(this);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            WaterMark();
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int Selectedrow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (Convert.ToString(GrdType[Selectedrow, 1]) != "")
                    {
                        if (GrdType.ColSel == 7)
                        {
                            SW.SetFunctionalrights("Marketing", "Invoice");
                            //  frmInvoice_Activated("", e);
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            ChkCancel.Visible = true;
                            string sp = (Convert.ToString(GrdType[Selectedrow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtInvNo.Text = Convert.ToString(GrdType[Selectedrow, 1]).Substring(sps[0].Length - 1, 7);

                            DisplayHeaderTable(Convert.ToString(GrdType[Selectedrow, 1]));
                            DisplayDtTable(Convert.ToString(GrdType[Selectedrow, 1]));
                            DisplayPack(Convert.ToString(GrdType[Selectedrow, 1]), "SelectPack");
                            DisplayJobCard(Convert.ToString(GrdType[Selectedrow, 1]), "SelectJobCard");
                            TbCtrlInvoice.SelectedTab = Add;
                            CboInvType.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            TxtCustCode.Enabled = false;
                        }
                        else if (GrdType.ColSel == 8)
                        {
                            SW.SetFunctionalrights("Marketing", "Invoice");
                            // frmInvoice_Activated("", e);
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;
                            }

                            if (SW.ChkReverseData("Invoice No", "Tbl_GateOutwardDt", "TransNo", Convert.ToString(GrdType[Selectedrow, 1]), "Type", Invoice, "Gate OutWard") == false)
                            {
                                return;
                            }
                            String S1 = SW.SWGet_Name("Cancel", "Tbl_InvoiceHd1", "InvoiceNo", Convert.ToString(GrdType[Selectedrow, 1]));
                            if (S1 == "1")
                            {
                                MessageBox.Show("This Invoice  Already cancelled");
                                return;
                            }
                         


                            string InvoiceNo = Convert.ToString(GrdType[Selectedrow, 1]);
                            string TblInvoiceNo = SW.SWGet_Name("InvoiceNo", "Tbl_InvoiceHd1", "InvoiceNo", InvoiceNo);
                            if (InvoiceNo == TblInvoiceNo)
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteInvoice1(Convert.ToString(GrdType[Selectedrow, 1]), "Delete", "", "", "", "", "", "", "", "", "", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    TxtSInvoice.Clear();
                                    DtData1.Rows.Clear();
                                    DtData2.Rows.Clear();
                                    GrdPack1.Rows.Clear();
                                    GrdBatch1.Rows.Clear();
                                    ShowRecord = "Cancel";
                                    GridInvoice.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    TxtboxClear();
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid("FillGrid1");
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                this.CurrentPageIndex = 1;
                                TxtPageNo.Text = CurrentPageIndex.ToString();
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                FillGrid("FillGrid1");
                                if (GrdType.Rows.Count > 1)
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
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void check()
        {
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 19]) == "")
                {
                    GridInvoice[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 18]) == "")
                {
                    GridInvoice[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 30]) == "")
                {
                    GridInvoice[i + 1, 30] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 32]) == "")
                {
                    GridInvoice[i + 1, 32] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 24]) == "")
                {
                    GridInvoice[i + 1, 24] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 26]) == "")
                {
                    GridInvoice[i + 1, 26] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 21]) == "")
                {
                    GridInvoice[i + 1, 21] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 28]) == "")
                {
                    GridInvoice[i + 1, 28] = "0.00";
                }
            }
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Invoice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox4, e);
        }

        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private bool ChkInnerQty()
        {
            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataRow DRow1;
            try
            {
                DTMain.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PONo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("InvoiceQty", typeof(double)));

                for (int i = 1; i < GridInvoice.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["DCNo"] = Convert.ToString(GridInvoice[i, 1]);
                    DRow1["PONo"] = Convert.ToString(GridInvoice[i, 7]);
                    DRow1["PlanNo"] = Convert.ToString(GridInvoice[i, 3]);
                    DRow1["PartNo"] = Convert.ToString(GridInvoice[i, 9]);
                    DRow1["InvoiceQty"] = Convert.ToDouble(GridInvoice[i, 13]);
                    DTMain.Rows.Add(DRow1);
                }
                if (DtData2.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                        {
                            return false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Jobcard No and Jobcard qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
            var Results = from row in DtData2.AsEnumerable()
                          where ((row.Field<string>("DCNo") == DTMain.Rows[i]["DCNo"].ToString()) && (row.Field<string>("PONo") == DTMain.Rows[i]["PONo"].ToString()) && (row.Field<string>("PlanNo") == DTMain.Rows[i]["PlanNo"].ToString()) && (row.Field<string>("PartCode") == DTMain.Rows[i]["PartNo"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData2.AsEnumerable()
                              where ((row.Field<string>("DCNo") == DTMain.Rows[i]["DCNo"].ToString()) && (row.Field<string>("PONo") == DTMain.Rows[i]["PONo"].ToString()) && (row.Field<string>("PlanNo") == DTMain.Rows[i]["PlanNo"].ToString()) && (row.Field<string>("PartCode") == DTMain.Rows[i]["PartNo"].ToString()))
                              group row by new { DCNo = row.Field<string>("DCNo"), PONo = row.Field<string>("PONo"), PlanNo = row.Field<string>("PlanNo"), PartCode = row.Field<string>("PartCode") } into grp
                              select new
                              {
                                  DCNo = grp.Key.DCNo,
                                  PONo = grp.Key.PONo,
                                  PlanNo = grp.Key.PlanNo,
                                  PartCode = grp.Key.PartCode,
                                  JobcardQty = grp.Sum(r => r.Field<double>("Qty"))
                              };

                using (DataTable dt = new DataTable())
                {
                    dt.Columns.Add("DCNo", typeof(string));
                    dt.Columns.Add("PONo", typeof(string));
                    dt.Columns.Add("PlanNo", typeof(string));
                    dt.Columns.Add("PartCode", typeof(string));
                    dt.Columns.Add("JobcardQty", typeof(double));

                    foreach (var item in newSort)
                    {
                        dt.Rows.Add(item.DCNo, item.PONo, item.PlanNo, item.PartCode, item.JobcardQty);
                    }

                    if (Convert.ToDouble(DTMain.Rows[i]["InvoiceQty"].ToString()) != Convert.ToDouble(dt.Rows[0]["JobcardQty"].ToString()))
                    {
                        int k = i + 1;
                        MessageBox.Show("Jobcard qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkQty = false;
                        return false;
                    }
                }
            }
            else
            {
                int k = i + 1;
                MessageBox.Show("Jobcard No and Jobcard qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;
        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox11, e);
        }

        private void textBox11_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox11);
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

        private void textBox14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox14, e);
        }

        private void textBox14_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox14);
        }

        private void textBox16_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox16, e);
        }

        private void textBox16_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox16);
        }

        private bool ChkInnerStockCheck()
        {
            bool Chk = true;
            DataTable FinalJob = new DataTable();
            DataRow DRow;
            FinalJob.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("FirNo", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("Qty", typeof(Double)));

            for (int i = 0; i < DtData2.Rows.Count; i++)
            {
                DRow = FinalJob.NewRow();
                DRow["JobcardNo"] = Convert.ToString(DtData2.Rows[i]["JobcardNo"].ToString());
                DRow["LocationCode"] = TxtLocationCode.Text;
                DRow["ItemCode"] = Convert.ToString(DtData2.Rows[i]["PartCode"].ToString());
                DRow["FirNo"] = Convert.ToString(DtData2.Rows[i]["CSMNo"].ToString());
                DRow["Qty"] = Convert.ToDouble(DtData2.Rows[i]["Qty"].ToString());
                FinalJob.Rows.Add(DRow);
            }
            DataTable Dt = new DataTable();
            Dt = BL.DataTableCheck("InvoiceCheckStock", StrAction, TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text, FinalJob);
            string TagValue = "False";
            bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("Flag").Equals(TagValue)).Count() > 0;
            if (exists)
            {
                Chk = false;
                return false;
            }


            //    if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
            //    {
            //        for (int i = 1; i < GridInvoice.Rows.Count; i++)
            //        {
            //            double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_finalstock", "ItemCode", Convert.ToString(GridInvoice[i, 9]), "LocationCode", TxtLocationCode.Text));
            //            if (StrAction == "Save")
            //            {
            //                if (Qty < Convert.ToDouble(GridInvoice[i, 13]))
            //                {
            //                    MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
            //                    Chk = false;
            //                    return false;
            //                }
            //            }
            //            else
            //            {
            //                double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[i, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
            //                if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[i, 13]))
            //                {
            //                    MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
            //                    Chk = false;
            //                    return false;
            //                }
            //            }
            //        }
            //    }
            return Chk;
        }

        private bool ChkStockCheck()
        {
            bool Chk = true;
            if (CboInvType.Text == "Manufacturing" || CboInvType.Text == "Labour")
            {
                for (int i = 1; i < GridInvoice.Rows.Count; i++)
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_finalstock", "ItemCode", Convert.ToString(GridInvoice[i, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[i, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                }
            }

            if (CboInvType.Text == "Trading")
            {
                for (int i = 1; i < GridInvoice.Rows.Count; i++)
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", Convert.ToString(GridInvoice[i, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[i, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                }
            }

            if (CboInvType.Text == "Scrap")
            {
                for (int i = 1; i < GridInvoice.Rows.Count; i++)
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ScrapStock", "ItemCode", Convert.ToString(GridInvoice[i, 9]), "LocationCode", TxtLocationCode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_InvoiceDt1", "PartCode", Convert.ToString(GridInvoice[i, 9]), "InvoiceNo", TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GridInvoice[i, 13]))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GridInvoice[i, 9]) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                }
            }

            return Chk;
        }

        private void ChkDelivery_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkDelivery.Checked == true)
            {
                txtDeliveryLocation.Visible = true;
                label12.Visible = true;
            }
            else
            {
                txtDeliveryLocation.Visible = false;
                label12.Visible = false;
                txtDeliveryLocation.Clear();
            }
        }

        private void txtTCSPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTCSPer.Text), e);

        }

        private void txtTCSPer_TextChanged(object sender, EventArgs e)
        {
            Digit();
            CalculateNetTotal();
        }

        private void txtTCSPer_Validated(object sender, EventArgs e)
        {
            if (txtTCSPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtTCSPer.Text)))
                {
                    txtTCSPer.Text = "0.00";
                    txtTCSPer.Text = "0.00";
                    txtTCSPer.Focus();
                }
            }
        }

        private void GrdType_Click(object sender, EventArgs e)
        {

        }

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCancel.Checked == true)
            {
                BtnSubmit.Enabled = true;
                LblReason.Visible = true;
                TxtReason.Visible = true;
            }
            else
            {
                LblReason.Visible = false;
                TxtReason.Visible = false;
            }
        }

        private void GridInvoice_AfterEdit(object sender, RowColEventArgs e)
        {
            if (GridInvoice.ColSel == 13)
            {
                DataSet DS1 = new DataSet();
                DS1 = BL.SelectInv1("", Convert.ToString(GridInvoice[GridInvoice.RowSel, 9]), Convert.ToString(GridInvoice[GridInvoice.RowSel, 7]), "", "", "", "", "", "", "SelectAmorQty", "", "", "");
                if (DS1.Tables[0].Rows.Count > 0)
                {
                    if (Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]) >= Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString()))
                    {
                        GridInvoice[GridInvoice.RowSel, 18] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorQty"].ToString());
                    }
                    else
                    {
                        GridInvoice[GridInvoice.RowSel, 18] = Convert.ToDouble(GridInvoice[GridInvoice.RowSel, 13]);
                    }
                    GridInvoice[GridInvoice.RowSel, 19] = Convert.ToDouble(DS1.Tables[0].Rows[0]["AmorRate"].ToString());
                }
            }
        }

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox5, e);
        }

        private void textBox5_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox5);
        }

        private void TxtOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtOtherCharges.Text, e);
        }

        private void TxtOtherCharges_Validated(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtKKCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtKKCessPer.Text), e);
                if (TxtKKCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtKKCessPer.Text)))
                    {
                        TxtKKCessPer.Text = "";
                        TxtKKCessPer.Text = "";
                        TxtKKCessPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtKKCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtKKCessPer.Text != "")
                {
                    double rndamt = 0, kkcessamt = 0, kkper = 0, rndamt1 = 0;
                    kkper = Convert.ToDouble(TxtKKCessPer.Text);
                    rndamt = Convert.ToDouble(TxtRndAmt .Text);
                    kkcessamt = rndamt * kkper / 100;
                    TxtKKCessAmount.Text = kkcessamt.ToString();
                    rndamt1 = Convert.ToDouble(TxtNetTot .Text) + kkcessamt;
                    TxtRndAmt.Text = rndamt1.ToString();
                    //if (SW.SWPercentChk(Convert.ToDouble(TxtKKCessPer.Text)))
                    //{
                        //TxtKKCessPer.Text = "";
                        //TxtKKCessPer.Text = "";
                        //TxtKKCessPer.Focus();
                    //}
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRound_Click(object sender, EventArgs e)
        {
            if (ChkRound.Checked == true)
            {
                double net = 0, rnd = 0;
                net = Convert.ToDouble(TxtNetTot.Text);
                rnd = SW.STRndFormatNo(net, 2);
                TxtRndAmt.Text =Math.Round( rnd).ToString("0.00");
            }
            else
            {
                TxtRndAmt.Text = TxtNetTot.Text;
            }
        }

        private void Tbl_Account_SelectedIndexChanged(object sender, EventArgs e)
        {
            TaxTotal();
            CallAccountDetails();
        }

        private void BtnpacDet_Click(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdPack1.RowCount; i++)
                {
                    if (Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value) == 0.00)
                        {
                            MessageBox.Show("Packing / Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalPackQty();
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdPack1.RowCount - 1; i++)
                {
                    string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    //DtData1.Rows.Clear();
                    int CurrentRow = GridInvoice.RowSel;
                    DRow1["InvoiceNo"] = Convert.ToString(com);
                    DRow1["DCNo"] = Convert.ToString(GridInvoice[CurrentRow, 1]);
                    DRow1["PONo"] = Convert.ToString(GridInvoice[CurrentRow, 7]);
                    DRow1["PartCode"] = Convert.ToString(GridInvoice[CurrentRow, 9]);
                    DRow1["NoPack"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[0].Value);
                    DRow1["Pack"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[1].Value);
                    DRow1["Qty"] = Convert.ToDouble(GrdPack1.Rows[i].Cells[2].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = Convert.ToInt32(GridInvoice.RowSel + 1);
                    DRow1["PlanNo"] = Convert.ToString(GridInvoice[CurrentRow, 3]);

                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                    TxtTotal.Visible = true;
                }
                GrpPack.Visible = false;
                GridInvoice.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
                LblDelRow.Visible = false;
                LblInsRow.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;

                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPacCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpPack.Visible = false;
                GridInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
                ChkCancel.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                TxtCustCode.Enabled = true;
                CboType.Text = "Regular";
                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrpPack_Enter(object sender, EventArgs e)
        {

        }

       

        private void BtnOk11_Click(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdBatch1.RowCount; i++)
                {
                    if (Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == null)
                    {
                        if (Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value) > 0.00)
                        {
                            MessageBox.Show("JobCard Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalJobQty();
                int CurrentRow = GridInvoice.RowSel;
                double qty = Convert.ToDouble(GridInvoice[CurrentRow, 13]);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdBatch1.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("JobCard No should not be empty", SW.strCompanyName);
                        GrdBatch1.Rows[i].Cells[1].Value = 0.00;
                        GrdBatch1.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdBatch1.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }

                if (qty == a)
                {
                    InnerDataDel1(DtData2);

                    for (int i = 0; i < GrdBatch1.RowCount - 1; i++)
                    {
                        string com = TxtLocationCode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text;
                        //DtData2.Rows.Clear();

                        DRow2 = DtData2.NewRow();
                        DRow2["InvoiceNo"] = Convert.ToString(com);
                        DRow2["DCNo"] = Convert.ToString(GridInvoice[CurrentRow, 1]);
                        DRow2["PONo"] = Convert.ToString(GridInvoice[CurrentRow, 7]);
                        DRow2["PartCode"] = Convert.ToString(GridInvoice[CurrentRow, 9]);
                        DRow2["JobCardNo"] = Convert.ToString(GrdBatch1.Rows[i].Cells[0].Value);
                        DRow2["Qty"] = Convert.ToString(GrdBatch1.Rows[i].Cells[1].Value);
                        DRow2["CSMNo"] = Convert.ToString(GrdBatch1.Rows[i].Cells[2].Value);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DRow2["Rowno"] = Convert.ToInt32(GridInvoice.RowSel + 1);
                        DRow2["PlanNo"] = Convert.ToString(GridInvoice[CurrentRow, 3]);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }

                    GrpJobCard.Visible = false;
                    GridInvoice.Visible = true;
                    MainVisibleStatus("Enable", this);
                    LblDelRow.Visible = true;
                    LblInsRow.Visible = true;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    LblHelp1.Visible = false;

                    if (CboInvType.Text == "Supplementry")
                    {
                        LblFromToDate.Visible = true;
                        TxtFromDt.Visible = true;
                        TxtToDt.Visible = true;
                    }
                    else
                    {
                        LblFromToDate.Visible = false;
                        TxtFromDt.Visible = false;
                        TxtToDt.Visible = false;
                    }
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with JobCard Quantity::" + qty, SW.strCompanyName);
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel11_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GridInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;

                if (CboInvType.Text == "Supplementry")
                {
                    LblFromToDate.Visible = true;
                    TxtFromDt.Visible = true;
                    TxtToDt.Visible = true;
                }
                else
                {
                    LblFromToDate.Visible = false;
                    TxtFromDt.Visible = false;
                    TxtToDt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSemiFinished_CheckedChanged(object sender, EventArgs e)
        {
            TxtCustCode.Clear();
            TxtCustName.Clear();
            GridInvoice.Rows.Count = 1;
            GridInvoice.Rows.Count = 2;
        }


    }
}

