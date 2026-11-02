using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmVatArrival : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
        //SqlDataAdapter 
        //   SqlDataReader dr;
        string strSql = "";
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        SqlCommand cmd;
        
        // SqlConnection Con;

        public FrmVatArrival()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmValArrival_Load(object sender, EventArgs e)
        {
            try
            {
               
                TxtFromDt .Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxttoDate .Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxttoDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxttoDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                SW.SWFormColor(this);
                SW.SWGridColor(Grdvat);
                SW.SWRowHeaderNo(Grdvat);
                SW.SetFunctionalrights("Excise", "VAT Arrival");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP1.Enabled = true;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                FillGrid();


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

            DtData.Columns.Add(new DataColumn("VatNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChequeNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Bank", typeof(string)));
            DtData.Columns.Add(new DataColumn("BankCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //IncNo = SW.SWGetMaxCode("Tbl_VatArrivalHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                IncNo = SW.SWGetMaxCode("Tbl_VatArrivalHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtSlNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccyear.Text = MdlAuto.StrAccYear;
            }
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
                DeleteTable();
                InsertTable(Type);

            }
        }

        private void FrmValArrival_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnNew_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnNew.Text == "&New")
                {
                    StrAction = "New";
                    CodeGen();
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWTxtLockedFalse(this);
                    TxtFromDt.Focus();
                    TxtBoxReadOnlyFalse();
                    SW.SWButtonImg(BtnNew, BtnEdit, BtnView, BtnExit);
                    BtnPayment.Enabled = true;
                }

                else
                {
                    StrAction = "ADD";
                    if (SW.ValidateForm(this))
                    {

                        if (SW.ChkRepeatData("Tbl_VatArrivalHd", "VatNo", txtSlNo.Text + "/" + TxtAccyear.Text))
                        {
                            if (MessageBox.Show("Do You Want To Save The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord("ADD");
                                if (ErrorResult == "No Error")
                                {
                                    StrAction = "New";
                                    MessageBox.Show("Saved Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    GrdPay.Rows.Clear();
                                    SW.SWCntrlsClear(this);
                                    Digit();
                                    CodeGen();
                                    TxtFromDt.Focus();
                                    txtVatLessreverseCr.Text = "0.00";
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

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnEdit.Text == "&Edit")
                {
                    StrAction = "Edit";
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWTxtLockedFalse(this);
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
                    txtSlNo.ReadOnly = true;
                    TxtBoxReadOnlyFalse();
                    SW.SWButtonImg(BtnNew, BtnEdit, BtnView, BtnExit);
                    BtnPayment.Enabled = true;
                    txtSlNo.Focus();
                }

                else
                {
                    StrAction = "UPDATE";
                    if (txtSlNo.Text == "")
                    {
                        MessageBox.Show("Sl No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtSlNo.Focus();
                    }
                    else
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to Update the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord("UPDATE");
                                if (ErrorResult == "No Error")
                                {
                                    MessageBox.Show("Updated Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    GrdPay.Rows.Clear();
                                    SW.SWCntrlsClear(this);
                                    Digit();
                                    txtSlNo.Focus();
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

        private void BtnView_Click(object sender, EventArgs e)
        {

            try
            {
                if (BtnView.Text == "&View")
                {
                    StrAction = "View";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWTxtBoxReadonlyTrue(this);
                    SW.SWTxtLockedFalse(this);
                    txtSlNo.Focus();
                    SW.SWButtonImg(BtnNew, BtnEdit, BtnView, BtnExit);
                    BtnPayment.Enabled = false;
                }

                else
                {
                    StrAction = "DELETE";
                   
                    if (txtSlNo.Text == "")
                    {
                        MessageBox.Show("Sl No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtSlNo.Focus();
                    }

                    else
                    {
                        if (MessageBox.Show("Do You Want To Delete The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord("DELETE");
                            MessageBox.Show("Deleted Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            GrdPay.Rows.Clear();
                            SW.SWCntrlsClear(this);
                            Digit();
                            txtSlNo.Focus();
                        }
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExit_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "EXIT";
                if (BtnExit.Text == "E&xit")
                {
                    StrAction = "Exit";
                    SW.SWFormButtonStatus(this, StrAction);
                }

                else
                {
                    StrAction = "CANCEL";
                    if (SW.SWCallSave(this, StrAction))
                    {
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, StrAction);
                        GrdPay.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        SW.SWTxtBoxReadonlyTrue(this);
                        SW.SWTxtLockedTrue(this);
                        SW.SWButtonImg(BtnNew, BtnEdit, BtnView, BtnExit);
                        Digit();
                        txtVatLessreverseCr.Text = "0.00";
                    }
                    else
                    {
                        if (BtnNew.Text == "&Save")
                        {
                            StrAction = "ADD";
                        }
                        else if (BtnEdit.Text == "&Update")
                        {
                            StrAction = "UPDATE";
                        }
                        else if (BtnView.Text == "&View")
                        {
                            StrAction = "View";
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
            LblHelp.Visible = false;
            //LblDelRow.Visible = false;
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

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
                DTP3.Visible = false;
            }

            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
                DTP3.Visible = true;
            }
        }

        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();

            string com = TxtLocationCode.Text + "" + txtSlNo.Text + "/" + TxtAccyear.Text;

            DtAllocate = DtData;

            DtInsert = BL.VatArrival(com.ToString(), TxtDate.Text, TxtAccyear.Text, TxtFromDt.Text, TxttoDate.Text, txtTaxcreditforward.Text, txtPurTurnoversec12.Text, TxtPurGTax1.Text, txtVatGTax1.Text, txtPurGTax4.Text, txtVatGTax4.Text, txtPurGTax5.Text, txtVatGTax5.Text, TxtPurGTax12.Text, txtVatGTax12.Text, TxtPurUndersec12.Text, TxtVatundersec12.Text,
            txtPurGTax14.Text, txtVatGTax14.Text, TxtPurTotalValue.Text, TxtVatTotalValue.Text, TxtpurLessReverseCr.Text, txtVatLessreverseCr.Text, txtPurTotalNET.Text, txtVatTotalNET.Text, txtPurGExempted.Text, txtVatGExempted.Text, TxtLSales1.Text, TxtLVatDue1.Text, TxtLSales4.Text, TxtLVatDue4.Text,
            txtLSales5.Text, TxtLVatDue5.Text, TxtLVatDue12.Text, TxtLVatDue12.Text, txtLSales14.Text, TxtLVatDue14.Text, TxtLsalesTotal.Text, TxtLVatDueTotal.Text, txtLessSalesRet.Text, TxtLessVatSalesRet.Text, TxtSalesTotalF.Text, TxtSalesVatTotalF.Text, TxtPurCapPrvMth.Text, txtCapVatPrvMth.Text, txtCappurDuringMth.Text,
            TxtCapVatDuringMth.Text, TxtCapPurTotal.Text, txtCapVatTotal.Text, TxtCapPurLessRevCr.Text, txtCapVatLessRevCr.Text, TxtCapPurTotalNETd.Text, TxtCapVatTotalNETd.Text, TxtTotalTaxCrdE.Text, TxtCSTTurnover.Text, TxtCSTLocalReturn.Text, TxtCSTLocalSales.Text, TxtCSTTotalSales.Text, TxtZeroRatesales.Text, TxtLessCstReturn.Text, TxtCSTSales.Text,
            txtCSTTaxValue.Text, TxtZeroRatesales.Text, txtAdjAdvanceTax.Text, TxtEntryTaxPaid.Text, TxtLessTotalSales.Text, TxtNetTaxPayable.Text, TxtTotalSales.Text, TxtExemptedSales.Text, TxtLessSalesReturn.Text, TxtSalesTotal.Text, TxtSalesUnderSec.Text, TxtSalesUnderSec10.Text, TxtAdjofAdvainceTax1.Text, TxtEntryTaxPaid1.Text,
            TxtLessTotalSales.Text, TxtTotalTurnover.Text, TxtNetTaxPayableT4.Text, txtTotal.Text, txtAmtinwords.Text, txtAmtInputCredit.Text, txtrefundclaimed.Text, txtPayCSTAmt.Text, txtTotal1.Text, txtInputtaxcreditFwMon.Text, IncNo,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtData,TxtLocationCode.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Excise", "VAT Arrival");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP1.Enabled = true;
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void DeleteTable()
        {
            try
            {
                string SlNo = txtSlNo.Text + "/" + TxtAccyear.Text;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("USPS_VatArrival", con);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@Type", "Delete");
                cmd.Parameters.AddWithValue("@VatNo", SlNo);
                cmd.Parameters.AddWithValue("@AccYear", MdlAuto.StrAccYear);
                cmd.Parameters.AddWithValue("@FromDt", "");
                cmd.Parameters.AddWithValue("@ToDt", "");

                SqlDataReader TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Arrive":
                    SW.SWComSearch("select distinct VatNo,VatDate from Tbl_VatArrivalHd where AccYear='" + MdlAuto.StrAccYear + "'", "Arrive", "VatNo", "VatDate", this, "where", "Vat No", "Vat Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Location":
                    SW.SWComSearch("select distinct b.LocationCode,b.LocationName from Tbl_Location b", "Location", "b.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Arrive":
                    TxtEntryNo.Text = FrmView.listvar;
                    
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
            }
        }



        private void BtnPayment_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Disable");
           
            GrpInner.BringToFront();
            GrpInner.Visible = true;
            FillInnerDetails();
           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Enable");
            Grp1.Visible = true;
            GrpTax.Visible = true;
            groupBox3.Visible = true;
            GrpInner.Visible = false;
            DTP1.Visible = true;
            DTP2.Visible = true;
            LblDate.Visible = false;
            DTP1.Enabled = true;
        }


        public void DisplayHeaderTable(String Type, String VatNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectVatArrival(VatNo, "SelectHd",MdlAuto.StrAccYear,TxtFromDt .Text ,TxttoDate .Text );
            if (dt.Rows.Count > 0)
            {
                
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    TxtAccyear.Text = dt.Rows[i]["Accyear"].ToString();

                    if (Convert.ToString(dt.Rows[i]["FromDate"]) == "")
                    {
                        TxtFromDt.Text = "";
                    }
                    else
                    {
                        TxtFromDt.Text = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(dt.Rows[i]["ToDate"]) == "")
                    {
                        TxttoDate.Text = "";
                    }
                    else
                    {
                        TxttoDate.Text = Convert.ToDateTime(dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                    }

                    txtTaxcreditforward.Text = dt.Rows[i]["InputTaxCreditForward"].ToString();
                    txtPurTurnoversec12.Text = dt.Rows[i]["PurchaseTurnOver12"].ToString();
                    TxtPurGTax1.Text = dt.Rows[i]["PurGoodTaxable1"].ToString();
                    txtVatGTax1.Text = dt.Rows[i]["VatPaidGoodTaxable1"].ToString();
                    txtPurGTax4.Text = dt.Rows[i]["PurGoodTaxable4"].ToString();
                    txtVatGTax4.Text = dt.Rows[i]["VatPaidGoodTaxable4"].ToString();
                    txtPurGTax5.Text = dt.Rows[i]["PurGoodTaxable5"].ToString();
                    txtVatGTax5.Text = dt.Rows[i]["VatPaidGoodTaxable5"].ToString();
                    TxtPurGTax12.Text = dt.Rows[i]["PurGoodTaxable12"].ToString();
                    txtVatGTax12.Text = dt.Rows[i]["VatPaidGoodTaxable12"].ToString();
                    TxtPurUndersec12.Text = dt.Rows[i]["PurunderSec12"].ToString();
                    TxtVatundersec12.Text = dt.Rows[i]["VatPaidunderSec12"].ToString();
                    txtPurGTax14.Text = dt.Rows[i]["PurGoodTaxable145"].ToString();
                    txtVatGTax14.Text = dt.Rows[i]["VatPaidGoodTaxable145"].ToString();
                    TxtPurTotalValue.Text = dt.Rows[i]["TotalPurGoodTaxable"].ToString();
                    TxtVatTotalValue.Text = dt.Rows[i]["TotalVatpaidGoodTaxable"].ToString();
                    TxtpurLessReverseCr.Text = dt.Rows[i]["PurLessReverseCredit"].ToString();
                    txtVatLessreverseCr.Text = dt.Rows[i]["VatPaidLessReverseCredit"].ToString();
                    txtPurTotalNET.Text = dt.Rows[i]["PurTotalNet"].ToString();
                    txtVatTotalNET.Text = dt.Rows[i]["VatPaidTotalNet"].ToString();
                    txtPurGExempted.Text = dt.Rows[i]["PurGoodExempted"].ToString();
                    txtVatGExempted.Text = dt.Rows[i]["VatPaidGoodExempted"].ToString();
                    TxtLSales1.Text = dt.Rows[i]["LocalSales1"].ToString();
                    TxtLVatDue1.Text = dt.Rows[i]["VatDueSales1"].ToString();
                    TxtLSales4.Text = dt.Rows[i]["LocalSales4"].ToString();
                    TxtLVatDue4.Text = dt.Rows[i]["VatDueSales4"].ToString();
                    txtLSales5.Text = dt.Rows[i]["LocalSales5"].ToString();
                    TxtLVatDue5.Text = dt.Rows[i]["VatDueSales5"].ToString();
                    TxtLSales12.Text = dt.Rows[i]["LocalSales125"].ToString();
                    TxtLVatDue12.Text = dt.Rows[i]["VatDueSales125"].ToString();
                    txtLSales14.Text = dt.Rows[i]["LocalSales145"].ToString();
                    TxtLVatDue14.Text = dt.Rows[i]["VatDueSales145"].ToString();
                    TxtLsalesTotal.Text = dt.Rows[i]["TotalSalesTurnover"].ToString();
                    TxtLVatDueTotal.Text = dt.Rows[i]["VatDueTurnover"].ToString();
                    txtLessSalesRet.Text = dt.Rows[i]["LessSalesreturn"].ToString();
                    TxtLessVatSalesRet.Text = dt.Rows[i]["VatDueSalesReturn"].ToString();
                    TxtSalesTotalF.Text = dt.Rows[i]["TotalSalesF"].ToString();
                    TxtSalesVatTotalF.Text = dt.Rows[i]["VatDueTotalSalesF"].ToString();
                    TxtPurCapPrvMth.Text = dt.Rows[i]["CapPreviousMonth"].ToString();
                    txtCapVatPrvMth.Text = dt.Rows[i]["CapPreviousMonth1"].ToString();
                    txtCappurDuringMth.Text = dt.Rows[i]["CapDuringMonth"].ToString();
                    TxtCapVatDuringMth.Text = dt.Rows[i]["CapDuringMonth1"].ToString();
                    TxtCapPurTotal.Text = dt.Rows[i]["TotalCapitalGood"].ToString();
                    txtCapVatTotal.Text = dt.Rows[i]["TotalCapitalGood1"].ToString();
                    TxtCapPurLessRevCr.Text = dt.Rows[i]["CapLessReverseCredit"].ToString();
                    txtCapVatLessRevCr.Text = dt.Rows[i]["CapLessReverseCredit1"].ToString();
                    TxtCapPurTotalNETd.Text = dt.Rows[i]["CapTotalNET"].ToString();
                    TxtCapVatTotalNETd.Text = dt.Rows[i]["CapTotalNET1"].ToString();
                    TxtTotalTaxCrdE.Text = dt.Rows[i]["TotalInputTaxCreditE"].ToString();
                    TxtCSTTurnover.Text = dt.Rows[i]["CSTTotalTurnover"].ToString();
                    TxtCSTLocalReturn.Text = dt.Rows[i]["CSTLocalReturn"].ToString();
                    TxtCSTLocalSales.Text = dt.Rows[i]["CSTLocalSales"].ToString();
                    TxtCSTTotalSales.Text = dt.Rows[i]["CSTTotalSales"].ToString();
                    TxtZeroRatesales.Text = dt.Rows[i]["PurZeroRateSales"].ToString();
                    TxtLessCstReturn.Text = dt.Rows[i]["PurLessCSTReturn"].ToString();
                    TxtCSTSales.Text = dt.Rows[i]["PurCSTSales"].ToString();
                    txtCSTTaxValue.Text = dt.Rows[i]["PurCSTTaxValue"].ToString();
                    txtSalesZeroRate.Text = dt.Rows[i]["SalesZeroRate"].ToString();
                    txtAdjAdvanceTax.Text = dt.Rows[i]["AdjAdvancedTax"].ToString();
                    TxtEntryTaxPaid.Text = dt.Rows[i]["EntryTaxPaid"].ToString();
                    TxtLessTotalSales.Text = dt.Rows[i]["SLessTotal"].ToString();
                    TxtNetTaxPayable.Text = dt.Rows[i]["SNetTaxPayable"].ToString();
                    TxtTotalSales.Text = dt.Rows[i]["STotal"].ToString();
                    TxtExemptedSales.Text = dt.Rows[i]["OutExempted"].ToString();
                    TxtLessSalesReturn.Text = dt.Rows[i]["OutSalesReturn"].ToString();
                    TxtSalesTotal.Text = dt.Rows[i]["OutTotal"].ToString();
                    TxtSalesUnderSec10.Text = dt.Rows[i]["OutSalesUnderSec10S"].ToString();
                    TxtSalesUnderSec.Text = dt.Rows[i]["OutSalesUnderSec10S1"].ToString();
                    TxtAdjofAdvainceTax1.Text = dt.Rows[i]["OutAdjAdvancedTax1"].ToString();
                    TxtEntryTaxPaid1.Text = dt.Rows[i]["OutEntryTaxPaid1"].ToString();
                    TxtSalesTotalLess.Text = dt.Rows[i]["OutLessTotal"].ToString();
                    TxtTotalTurnover.Text = dt.Rows[i]["TotalTurnOver"].ToString();
                    TxtNetTaxPayableT4.Text = dt.Rows[i]["NetTaxPayableT4"].ToString();
                    txtTotal.Text = dt.Rows[i]["PayTotal"].ToString();
                    txtAmtinwords.Text = dt.Rows[i]["PayAmtInWords"].ToString();
                    txtAmtInputCredit.Text = dt.Rows[i]["PayAmountExcess"].ToString();
                    txtrefundclaimed.Text = dt.Rows[i]["PayRefundAmount"].ToString();
                    txtPayCSTAmt.Text = dt.Rows[i]["TaxPayableCSTAmount"].ToString();
                    txtTotal1.Text = dt.Rows[i]["PayTotalAmount"].ToString();
                    txtInputtaxcreditFwMon.Text = dt.Rows[i]["InputTaxcreditnxtmon"].ToString();
                    TxtLocationCode.Text = dt.Rows[i]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString(), "", "", "", "");
                }
            }
        }


        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}



        public void DisplayDtTable(String Type, String VatNo)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("USPS_VatArrival", con);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@Type", "SelectDt");
                cmd.Parameters.AddWithValue("@VatNo", VatNo);
                SqlDataReader TheReader = cmd.ExecuteReader();
                int row = 0;

                if (TheReader.HasRows)
                {
                    GrdPay.Rows.Clear();

                    while (TheReader.Read())
                    {
                        GrdPay.Rows.Add();


                        GrdPay.Rows[row].Cells[0].Value = TheReader["Amount"].ToString();
                        GrdPay.Rows[row].Cells[1].Value = TheReader["ChequeNo"].ToString();
                        string dt;
                        dt = Convert.ToString(TheReader["SDate"].ToString());
                        if (dt.ToString() == "")
                        {
                            GrdPay.Rows[row].Cells[2].Value = "";
                        }
                        else
                        {
                            GrdPay.Rows[row].Cells[2].Value = Convert.ToDateTime(dt).ToString("dd/MM/yyyy");
                        }
                        GrdPay.Rows[row].Cells[3].Value = TheReader["Bank"].ToString();
                        GrdPay.Rows[row].Cells[4].Value = TheReader["BankCode"].ToString();
                        row += 1;
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData);

                for (int i = 0; i < GrdPay.RowCount - 1; i++)
                {
                    DRow1 = DtData.NewRow();
                    DRow1["VatNo"] = Convert.ToString(txtSlNo.Text) + "/" + (TxtAccyear.Text);
                    DRow1["Amount"] = Convert.ToString(GrdPay.CurrentRow.Cells[0].Value);
                    DRow1["ChequeNo"] = Convert.ToString(GrdPay.CurrentRow.Cells[1].Value);
                    if (Convert.ToString(GrdPay.Rows[i].Cells[2].Value) != "")
                    {
                        DRow1["SDate"] = (Convert.ToString(GrdPay.Rows[i].Cells[2].Value).ToString()).Substring(0, 10);
                    }
                    else
                    {
                        DRow1["SDate"] = Convert.ToString(GrdPay.Rows[i].Cells[2].Value);
                    }
                    DRow1["Bank"] = Convert.ToString(GrdPay.Rows[i].Cells[3].Value);
                    DRow1["BankCode"] = Convert.ToString(GrdPay.Rows[i].Cells[4].Value);
                    DRow1["SINO"] = Convert.ToInt16(i + 1);
                    DtData.Rows.Add(DRow1);
                    DtAllocate = DtData;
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
                string VntSchNo;
                VntSchNo = Convert.ToString(txtSlNo.Text) + "/" + Convert.ToString(TxtAccyear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartNo = Convert.ToString(GrdPay.CurrentRow.Cells[0].Value);
                        if ((DtData.Rows[j - 1][0].ToString() == VntSchNo))
                        {
                            DtData.Rows.Remove(DtData.Rows[j - 1]);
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
        private void InnerDataDelF2(DataTable DT1, String PartNo)
        {
            try
            {
                string VntSchNo = Convert.ToString(txtSlNo.Text) + "/" + Convert.ToString(TxtAccyear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData.Rows[j - 1][0].ToString() == VntSchNo))
                        {
                            DtData.Rows.Remove(DtData.Rows[j - 1]);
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


        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (StrAction == "New" || StrAction == "ADD" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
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
        }

        private void TxttoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (StrAction == "New" || StrAction == "ADD" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);

                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxttoDate);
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
        }

        private void txtSlNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction == "DELETE")
            {
                int KeyDown = (int)Keys.F1;

                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("VAT");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VATArrival");
                    FrmV.Show(this);
                }

                else
                {
                    e.SuppressKeyPress = false;
                }
            }

            {
                e.Handled = true;
            }
        }

        private void txtSlNo_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction == "DELETE")
            {
                Callsearch("VAT");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VATArrival");
                FrmV.Show(this);
            }
        }

        private void txtSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if ((StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction == "DELETE") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("VAT");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VATArrival");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtSlNo_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction == "DELETE")
            {
                SW.VisibleF1Hlp(LblS1, LblHelp, 0);
            }
        }

        private void txtSlNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void txtSlNo_Validated(object sender, EventArgs e)
        {
            if (txtSlNo.Text != "" && StrAction == "New")
            {
                if (SW.ChkRepeatData("Tbl_VatArrivalHd", "VatNo", txtSlNo.Text + "/" + TxtAccyear.Text) == false)
                {
                    txtSlNo.Text = "";
                    txtSlNo.Focus();
                }
            }
        }

        private void Btnok_Click(object sender, EventArgs e)
        {
           
            DataTable_Read();
            MainVisibleStatus("Enable");
           
            GrpInner.Visible = false;
         
        }

        private void txtTaxcreditforward_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTaxcreditforward.Text), e);
        }

        private void txtPurTurnoversec12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPurTurnoversec12.Text), e);
        }

        private void TxtPurGTax1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPurGTax1.Text), e);
        }

        private void txtVatGTax1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGTax1.Text), e);
        }

        private void txtPurGTax4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPurGTax4.Text), e);
        }

        private void txtVatGTax4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGTax4.Text), e);
        }

        private void txtPurGTax5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPurGTax5.Text), e);
        }

        private void txtVatGTax5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGTax5.Text), e);
        }

        private void TxtPurGTax12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPurGTax12.Text), e);
        }

        private void txtVatGTax12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGTax12.Text), e);
        }

        private void TxtPurUndersec12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPurUndersec12.Text), e);
        }

        private void TxtVatundersec12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtVatundersec12.Text), e);
        }

        private void txtPurGTax14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPurGTax14.Text), e);
        }

        private void txtVatGTax14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGTax14.Text), e);
        }

        private void TxtPurTotalValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtPurTotalValue.Text), e);
            e.Handled = true;
        }

        private void TxtVatTotalValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtVatTotalValue.Text), e);
            e.Handled = true;
        }

        private void TxtpurLessReverseCr_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtpurLessReverseCr.Text), e);
        }

        private void txtVatLessreverseCr_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatLessreverseCr.Text), e);
        }

        private void txtPurTotalNET_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtPurTotalNET.Text), e);
            e.Handled = true;
        }

        private void txtVatTotalNET_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtVatTotalNET.Text), e);
            e.Handled = true;
        }

        private void txtPurGExempted_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPurGExempted.Text), e);
        }

        private void txtVatGExempted_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtVatGExempted.Text), e);
        }

        private void TxtAccyear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            if (StrAction == "New" || StrAction == "ADD" || StrAction == "UPDATE" || StrAction == "DELETE")
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
        }

        private void TxtBoxReadOnlyFalse()
        {
            TxtInnFromDt.ReadOnly = false;
            txtInnTodate.ReadOnly = false;
            TxtT4ERs.ReadOnly = false;
            txtAmountPaid.ReadOnly = false;
            txtTotal.ReadOnly = false;
            txtAmtInputCredit.ReadOnly = false;
            txtrefundclaimed.ReadOnly = false;
            txtPayCSTAmt.ReadOnly = false;
            txtTotal1.ReadOnly = false;
            txtInputtaxcreditFwMon.ReadOnly = false;
        }

        private void txtTotal_Leave(object sender, EventArgs e)
        {
            if (txtTotal.Text == "") txtTotal.Text = "0.00";
            String InvAmtwords;
            InvAmtwords = SW.SWAmtToWord(Convert.ToString(txtTotal.Text));
            txtAmtinwords.Text = InvAmtwords.ToString();
        }

        private void TxtPurCapPrvMth_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPurCapPrvMth.Text), e);
        }

        private void txtCapVatPrvMth_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtCapVatPrvMth.Text), e);
        }

        private void txtCappurDuringMth_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtCappurDuringMth.Text), e);
        }

        private void TxtCapVatDuringMth_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCapVatDuringMth.Text), e);
        }

        private void TxtCapPurTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtCapPurTotal.Text), e);
            e.Handled = true;
        }

        private void txtCapVatTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtCapVatTotal.Text), e);
            e.Handled = true;
        }

        private void TxtCapPurLessRevCr_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCapPurLessRevCr.Text), e);
        }

        private void txtCapVatLessRevCr_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtCapVatLessRevCr.Text), e);
        }

        private void TxtCapPurTotalNETd_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtCapPurTotalNETd.Text), e);
            e.Handled = true;
        }

        private void TxtCapVatTotalNETd_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtCapVatTotalNETd.Text), e);
            e.Handled = true;
        }

        private void TxtTotalTaxCrdE_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtTotalTaxCrdE.Text), e);
            e.Handled = true;
        }

        private void TxtZeroRatesales_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtZeroRatesales.Text), e);
        }

        private void TxtLessCstReturn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLessCstReturn.Text), e);
        }

        private void TxtCSTSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCSTSales.Text), e);
        }

        private void txtCSTTaxValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtCSTTaxValue.Text), e);
        }

        private void TxtCSTTurnover_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCSTTurnover.Text), e);
        }

        private void TxtCSTLocalReturn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCSTLocalReturn.Text), e);
        }

        private void TxtCSTLocalSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCSTLocalSales.Text), e);
        }

        private void TxtCSTTotalSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCSTTotalSales.Text), e);
        }

        private void TxtLSales1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLSales1.Text), e);
        }

        private void TxtLVatDue1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLVatDue1.Text), e);
        }

        private void TxtLSales4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLSales4.Text), e);
        }

        private void TxtLVatDue4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLVatDue4.Text), e);
        }

        private void txtLSales5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtLSales5.Text), e);
        }

        private void TxtLVatDue5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLVatDue5.Text), e);
        }

        private void TxtLSales12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLSales12.Text), e);
        }

        private void TxtLVatDue12_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLVatDue12.Text), e);
        }

        private void txtLSales14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtLSales14.Text), e);
        }

        private void TxtLVatDue14_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLVatDue14.Text), e);
        }

        private void TxtLsalesTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtLsalesTotal.Text), e);
            e.Handled = true;
        }

        private void TxtLVatDueTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtLVatDueTotal.Text), e);
            e.Handled = true;
        }

        private void txtLessSalesRet_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtLessSalesRet.Text), e);
        }

        private void TxtLessVatSalesRet_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLessVatSalesRet.Text), e);
        }

        private void TxtSalesTotalF_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtSalesTotalF.Text), e);
            e.Handled = true;
        }

        private void TxtSalesVatTotalF_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtSalesVatTotalF.Text), e);
            e.Handled = true;
        }

        private void txtSalesZeroRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtSalesZeroRate.Text), e);
        }

        private void txtAdjAdvanceTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtAdjAdvanceTax.Text), e);
        }

        private void TxtEntryTaxPaid_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtEntryTaxPaid.Text), e);
        }

        private void TxtLessTotalSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtLessTotalSales.Text), e);
            e.Handled = true;
        }

        private void TxtNetTaxPayable_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtNetTaxPayable.Text), e);
            e.Handled = true;
        }

        private void TxtTotalSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtTotalSales.Text), e);
            e.Handled = true;
        }

        private void TxtExemptedSales_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtExemptedSales.Text), e);
        }

        private void TxtLessSalesReturn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLessSalesReturn.Text), e);
        }

        private void TxtSalesTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtSalesTotal.Text), e);
            e.Handled = true;
        }

        private void TxtSalesUnderSec10_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtSalesUnderSec10.Text), e);
        }

        private void TxtSalesUnderSec_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtSalesUnderSec.Text), e);
        }

        private void TxtAdjofAdvainceTax1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtAdjofAdvainceTax1.Text), e);
        }

        private void TxtEntryTaxPaid1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtEntryTaxPaid1.Text), e);
        }

        private void TxtSalesTotalLess_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtSalesTotalLess.Text), e);
            e.Handled = true;
        }

        private void TxtTotalTurnover_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtTotalTurnover.Text), e);
            e.Handled = true;
        }

        private void TxtNetTaxPayableT4_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtNetTaxPayableT4.Text), e);
            e.Handled = true;
        }

        private void TxtT4ERs_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtT4ERs.Text), e);
            e.Handled = true;
        }

        private void txtAmountPaid_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtAmountPaid.Text), e);
            e.Handled = true;
        }

        private void txtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtTotal.Text), e);
            e.Handled = true;
        }

        private void txtAmtInputCredit_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtAmtInputCredit.Text), e);
            e.Handled = true;
        }

        private void txtrefundclaimed_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtrefundclaimed.Text), e);
        }

        private void txtPayCSTAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtPayCSTAmt.Text), e);
        }

        private void txtTotal1_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(txtTotal1.Text), e);
            e.Handled = true;
        }

        private void txtInputtaxcreditFwMon_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtInputtaxcreditFwMon.Text), e);
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDt.Text = Convert.ToDateTime(DTP2.Value).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxttoDate.Text = Convert.ToDateTime(DTP3.Value).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

        private void Digit()
        {
            try
            {
                if (TxtPurGTax1.Text == "") TxtPurGTax1.Text = "0.00";
                if (txtVatGTax1.Text == "") txtVatGTax1.Text = "0.00";
                if (txtPurGTax4.Text == "") txtPurGTax4.Text = "0.00";
                if (txtVatGTax4.Text == "") txtVatGTax4.Text = "0.00";
                if (txtPurGTax5.Text == "") txtPurGTax5.Text = "0.00";
                if (txtVatGTax5.Text == "") txtVatGTax5.Text = "0.00";
                if (TxtPurGTax12.Text == "") TxtPurGTax12.Text = "0.00";
                if (txtVatGTax12.Text == "") txtVatGTax12.Text = "0.00";
                if (txtPurGTax14.Text == "") txtPurGTax14.Text = "0.00";
                if (txtVatGTax14.Text == "") txtVatGTax14.Text = "0.00";
                if (TxtLSales1.Text == "") TxtLSales1.Text = "0.00";
                if (TxtLVatDue1.Text == "") TxtLVatDue1.Text = "0.00";
                if (TxtLSales4.Text == "") TxtLSales4.Text = "0.00";
                if (TxtLVatDue4.Text == "") TxtLVatDue4.Text = "0.00";
                if (txtLSales5.Text == "") txtLSales5.Text = "0.00";
                if (TxtLVatDue5.Text == "") TxtLVatDue5.Text = "0.00";
                if (TxtLSales12.Text == "") TxtLSales12.Text = "0.00";
                if (TxtLVatDue12.Text == "") TxtLVatDue12.Text = "0.00";
                if (txtLSales14.Text == "") txtLSales14.Text = "0.00";
                if (TxtLVatDue14.Text == "") TxtLVatDue14.Text = "0.00";
                if (TxtPurTotalValue.Text == "") TxtPurTotalValue.Text = "0.00";
                if (TxtVatTotalValue.Text == "") TxtVatTotalValue.Text = "0.00";
                if (txtPurTotalNET.Text == "") txtPurTotalNET.Text = "0.00";
                if (txtVatTotalNET.Text == "") txtVatTotalNET.Text = "0.00";
                if (TxtpurLessReverseCr.Text == "") TxtpurLessReverseCr.Text = "0.00";
                if (txtVatLessreverseCr.Text == "") txtVatLessreverseCr.Text = "0.00";
                if (txtPurGExempted.Text == "") txtPurGExempted.Text = "0.00";
                if (txtVatGExempted.Text == "") txtVatGExempted.Text = "0.00";
                if (TxtPurCapPrvMth.Text == "") TxtPurCapPrvMth.Text = "0.00";
                if (txtCapVatPrvMth.Text == "") txtCapVatPrvMth.Text = "0.00";
                if (txtCappurDuringMth.Text == "") txtCappurDuringMth.Text = "0.00";
                if (TxtCapVatDuringMth.Text == "") TxtCapVatDuringMth.Text = "0.00";
                if (TxtCapPurTotal.Text == "") TxtCapPurTotal.Text = "0.00";
                if (txtCapVatTotal.Text == "") txtCapVatTotal.Text = "0.00";
                if (TxtCapPurLessRevCr.Text == "") TxtCapPurLessRevCr.Text = "0.00";
                if (txtCapVatLessRevCr.Text == "") txtCapVatLessRevCr.Text = "0.00";
                if (TxtCapPurTotalNETd.Text == "") TxtCapPurTotalNETd.Text = "0.00";
                if (TxtCapVatTotalNETd.Text == "") TxtCapVatTotalNETd.Text = "0.00";
                if (TxtTotalTaxCrdE.Text == "") TxtTotalTaxCrdE.Text = "0.00";
                if (TxtCSTTurnover.Text == "") TxtCSTTurnover.Text = "0.00";
                if (TxtCSTLocalReturn.Text == "") TxtCSTLocalReturn.Text = "0.00";
                if (TxtCSTLocalSales.Text == "") TxtCSTLocalSales.Text = "0.00";
                if (TxtCSTTotalSales.Text == "") TxtCSTTotalSales.Text = "0.00";
                if (TxtZeroRatesales.Text == "") TxtZeroRatesales.Text = "0.00";
                if (TxtLessCstReturn.Text == "") TxtLessCstReturn.Text = "0.00";
                if (TxtCSTSales.Text == "") TxtCSTSales.Text = "0.00";
                if (txtCSTTaxValue.Text == "") txtCSTTaxValue.Text = "0.00";
                if (txtLessSalesRet.Text == "") txtLessSalesRet.Text = "0.00";
                if (TxtLessVatSalesRet.Text == "") TxtLessVatSalesRet.Text = "0.00";
                if (TxtSalesTotalF.Text == "") TxtSalesTotalF.Text = "0.00";
                if (TxtSalesVatTotalF.Text == "") TxtSalesVatTotalF.Text = "0.00";
                if (txtSalesZeroRate.Text == "") txtSalesZeroRate.Text = "0.00";
                if (txtAdjAdvanceTax.Text == "") txtAdjAdvanceTax.Text = "0.00";
                if (TxtEntryTaxPaid.Text == "") TxtEntryTaxPaid.Text = "0.00";
                if (TxtLessTotalSales.Text == "") TxtLessTotalSales.Text = "0.00";
                if (TxtNetTaxPayable.Text == "") TxtNetTaxPayable.Text = "0.00";
                if (TxtTotalSales.Text == "") TxtTotalSales.Text = "0.00";
                if (TxtExemptedSales.Text == "") TxtExemptedSales.Text = "0.00";
                if (TxtLessSalesReturn.Text == "") TxtLessSalesReturn.Text = "0.00";
                if (TxtSalesTotal.Text == "") TxtSalesTotal.Text = "0.00";
                if (TxtSalesUnderSec10.Text == "") TxtSalesUnderSec10.Text = "0.00";
                if (TxtSalesUnderSec.Text == "") TxtSalesUnderSec.Text = "0.00";
                if (TxtAdjofAdvainceTax1.Text == "") TxtAdjofAdvainceTax1.Text = "0.00";
                if (TxtEntryTaxPaid1.Text == "") TxtEntryTaxPaid1.Text = "0.00";
                if (TxtTotalTurnover.Text == "") TxtTotalTurnover.Text = "0.00";
                if (TxtNetTaxPayableT4.Text == "") TxtNetTaxPayableT4.Text = "0.00";
                if (TxtLsalesTotal.Text == "") TxtLsalesTotal.Text = "0.00";
                if (TxtLVatDueTotal.Text == "") TxtLVatDueTotal.Text = "0.00";
                if (txtPurTotalNET.Text == "") txtPurTotalNET.Text = "0.00";
                if (txtVatTotalNET.Text == "") txtVatTotalNET.Text = "0.00";
                if (txtTaxcreditforward.Text == "") txtTaxcreditforward.Text = "0.00";
                if (txtPurTurnoversec12.Text == "") txtPurTurnoversec12.Text = "0.00";
                if (TxtPurUndersec12.Text == "") TxtPurUndersec12.Text = "0.00";
                if (TxtVatundersec12.Text == "") TxtVatundersec12.Text = "0.00";

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void Calculation()
        {
            try
            {
                Digit();
                Double TotalPurTax, TotalPurNET, TotCreE, TotalVatTax, TotalVatNET, PurCapPrvMth, VatCapPrvMth, TotCapNET, TotCapVatNET;
                TotalVatTax = 0;
                /* Purchase & VAT*/
                TotCreE = Convert.ToDouble(txtTaxcreditforward.Text);
                TxtTotalTaxCrdE.Text = TotCreE.ToString();
                TotalPurTax = Convert.ToDouble(TxtPurGTax1.Text) + Convert.ToDouble(txtPurGTax4.Text) + Convert.ToDouble(txtPurGTax5.Text) + Convert.ToDouble(TxtPurGTax12.Text) + Convert.ToDouble(txtPurGTax14.Text) + Convert.ToDouble(TxtPurUndersec12.Text);
                TxtPurTotalValue.Text = TotalPurTax.ToString();
                txtPurTotalNET.Text = TotalPurTax.ToString();
                TotalPurNET = Convert.ToDouble(txtPurTotalNET.Text) - Convert.ToDouble(TxtpurLessReverseCr.Text);
                txtPurTotalNET.Text = TotalPurNET.ToString();

                TotalVatTax = Convert.ToDouble(txtVatGTax1.Text) + Convert.ToDouble(txtVatGTax4.Text) + Convert.ToDouble(txtVatGTax5.Text) + Convert.ToDouble(txtVatGTax12.Text) + Convert.ToDouble(txtVatGTax14.Text) + Convert.ToDouble(TxtVatundersec12.Text);
                TxtVatTotalValue.Text = TotalVatTax.ToString();
                txtVatTotalNET.Text = TotalVatTax.ToString();
                TotalVatNET = Convert.ToDouble(txtVatTotalNET.Text) - Convert.ToDouble(txtVatLessreverseCr.Text);
                txtVatTotalNET.Text = TotalVatNET.ToString();

                PurCapPrvMth = Convert.ToDouble(TxtPurCapPrvMth.Text) + Convert.ToDouble(txtCappurDuringMth.Text);
                TxtCapPurTotal.Text = PurCapPrvMth.ToString();
                TxtCapPurTotalNETd.Text = PurCapPrvMth.ToString();
                TotCapNET = Convert.ToDouble(TxtCapPurTotal.Text) - Convert.ToDouble(TxtCapPurLessRevCr.Text);
                TxtCapPurTotalNETd.Text = TotCapNET.ToString();

                VatCapPrvMth = Convert.ToDouble(txtCapVatPrvMth.Text) + Convert.ToDouble(TxtCapVatDuringMth.Text);
                txtCapVatTotal.Text = VatCapPrvMth.ToString();
                TxtCapVatTotalNETd.Text = VatCapPrvMth.ToString();
                TotCapVatNET = Convert.ToDouble(txtCapVatTotal.Text) - Convert.ToDouble(txtCapVatLessRevCr.Text);
                TxtCapVatTotalNETd.Text = TotCapVatNET.ToString();

                TotCreE = Convert.ToDouble(txtTaxcreditforward.Text) + Convert.ToDouble(txtVatTotalNET.Text) + Convert.ToDouble(TxtCapVatTotalNETd.Text);
                TxtTotalTaxCrdE.Text = TotCreE.ToString();

                /* Sales * VAT */
                Double PurTurnover, TotalSalesTax, TotSalesF, TotalSalesVat, TotVatSalesF, Totsales, NetPay, LessTot, LessNetPay, LessTotpay, TotTurnOver, Outsalestot, LessSalesRet, NetsalesuU, adjAdvTaxLess, OutlessTot;
                PurTurnover = Convert.ToDouble(txtPurTurnoversec12.Text);
                TxtTotalSales.Text = PurTurnover.ToString();
                TxtNetTaxPayableT4.Text = PurTurnover.ToString();
                TotalSalesTax = Convert.ToDouble(TxtLSales1.Text) + Convert.ToDouble(TxtLSales4.Text) + Convert.ToDouble(txtLSales5.Text) + Convert.ToDouble(TxtLSales12.Text) + Convert.ToDouble(txtLSales14.Text);
                TxtLsalesTotal.Text = TotalSalesTax.ToString();
                TxtSalesTotalF.Text = TotalSalesTax.ToString();
                TxtTotalTurnover.Text = TotalSalesTax.ToString();
                TotSalesF = Convert.ToDouble(TxtSalesTotalF.Text) - Convert.ToDouble(txtLessSalesRet.Text);
                TxtSalesTotalF.Text = TotSalesF.ToString();
                TxtTotalTurnover.Text = TotSalesF.ToString();

                TotalSalesVat = Convert.ToDouble(TxtLVatDue1.Text) + Convert.ToDouble(TxtLVatDue4.Text) + Convert.ToDouble(TxtLVatDue5.Text) + Convert.ToDouble(TxtLVatDue12.Text) + Convert.ToDouble(TxtLVatDue14.Text);
                TxtLVatDueTotal.Text = TotalSalesVat.ToString();
                TxtSalesVatTotalF.Text = TotalSalesVat.ToString();
                TotVatSalesF = Convert.ToDouble(TxtSalesVatTotalF.Text) - Convert.ToDouble(TxtLessVatSalesRet.Text);
                TxtSalesVatTotalF.Text = TotVatSalesF.ToString();
                NetPay = Convert.ToDouble(TxtSalesVatTotalF.Text);
                TxtNetTaxPayable.Text = NetPay.ToString();
                Totsales = Convert.ToDouble(TxtTotalSales.Text) + Convert.ToDouble(TxtNetTaxPayable.Text);
                TxtTotalSales.Text = Totsales.ToString();
                LessTot = Convert.ToDouble(txtAdjAdvanceTax.Text) + Convert.ToDouble(TxtEntryTaxPaid.Text);
                TxtLessTotalSales.Text = LessTot.ToString();
                LessNetPay = Convert.ToDouble(TxtNetTaxPayable.Text) - Convert.ToDouble(TxtLessTotalSales.Text);
                TxtNetTaxPayable.Text = LessNetPay.ToString();
                LessTotpay = Convert.ToDouble(TxtTotalSales.Text) - Convert.ToDouble(TxtLessTotalSales.Text);
                TxtTotalSales.Text = LessTotpay.ToString();
                TxtNetTaxPayableT4.Text = LessTotpay.ToString();

                Outsalestot = Convert.ToDouble(TxtExemptedSales.Text);
                TxtSalesTotal.Text = Outsalestot.ToString();
                TotTurnOver = Convert.ToDouble(TxtTotalTurnover.Text) + Convert.ToDouble(TxtExemptedSales.Text);
                TxtTotalTurnover.Text = TotTurnOver.ToString();
                LessSalesRet = Convert.ToDouble(TxtExemptedSales.Text) - Convert.ToDouble(TxtLessSalesReturn.Text);
                TxtSalesTotal.Text = LessSalesRet.ToString();
                TotTurnOver = (Convert.ToDouble(TxtTotalTurnover.Text) - Convert.ToDouble(TxtLessSalesReturn.Text)) + Convert.ToDouble(TxtSalesUnderSec10.Text);
                TxtTotalTurnover.Text = TotTurnOver.ToString();

                NetsalesuU = Convert.ToDouble(TxtNetTaxPayableT4.Text) + Convert.ToDouble(TxtSalesUnderSec.Text);
                TxtNetTaxPayableT4.Text = NetsalesuU.ToString();

                adjAdvTaxLess = Convert.ToDouble(TxtAdjofAdvainceTax1.Text) + Convert.ToDouble(TxtEntryTaxPaid1.Text);
                TxtSalesTotalLess.Text = adjAdvTaxLess.ToString();

                OutlessTot = Convert.ToDouble(TxtNetTaxPayableT4.Text) - Convert.ToDouble(TxtSalesTotalLess.Text);
                TxtNetTaxPayableT4.Text = OutlessTot.ToString();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxttoDate.Text != "")
                //{
                //if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                //{
                //    TxttoDate.Text = "";
                //    TxttoDate.Focus();
                //}
                //else
                //{
                //    FillDetails();
                //}
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurGTax1_TextChanged(object sender, EventArgs e)
        {
            //if (TxtPurGTax1.Text != "0.00")
            //{
            //    Calculation();
            //}
        }

      

        private void FillInnerDetails()
        {
            //String com;
            DataTable dst = new DataTable();
            SqlConnection con1;
            con1 = SW.SwotConnection();
            con1.Open();
            TxtInnFromDt.Text = TxtFromDt.Text;
            txtInnTodate.Text = TxttoDate.Text;
            if (TxtNetTaxPayableT4.Text == "") TxtNetTaxPayableT4.Text = "0.00";
            if (TxtTotalTaxCrdE.Text == "") TxtTotalTaxCrdE.Text = "0.00";
            TxtT4ERs.Text = SW.STRndFormatNo((Convert.ToDouble(TxtNetTaxPayableT4.Text) - Convert.ToDouble(TxtTotalTaxCrdE.Text)), 0).ToString();
            txtAmountPaid.Text = (Convert.ToDouble(TxtNetTaxPayableT4.Text) - Convert.ToDouble(TxtTotalTaxCrdE.Text)).ToString();
            if (SW.STRndFormatNo((Convert.ToDouble(TxtNetTaxPayableT4.Text) - Convert.ToDouble(TxtTotalTaxCrdE.Text)), 0) < 0)
            {
                txtAmtInputCredit.Text = SW.STRndFormatNo((Convert.ToDouble(TxtTotalTaxCrdE.Text) - Convert.ToDouble(TxtNetTaxPayableT4.Text)), 0).ToString();
            }
            else
            {
                txtAmtInputCredit.Text = "0.00";
            }
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("Select * from Tbl_VatArrivalHd where VatNo='" + txtSlNo.Text + "'", con1);
            SqlDataReader TheReader = cmd.ExecuteReader();
            while (TheReader.Read())
            {
                //TxtT4ERs.Text = TheReader["NetTaxPayableT4"].ToString();
                ////txtAmountPaid.Text = TheReader["Cess"].ToString();
                ////txtrefundclaimed.Text = TheReader["Cess1"].ToString();
                //txtInputtaxcreditFwMon.Text = TheReader["InputTaxCreditForward"].ToString();
            }
            TheReader.Close();
            con1.Close();
            con1.Open();
            cmd = new SqlCommand("Select * from Tbl_VatArrivalDt where VatNo='" + txtSlNo.Text + "'order by SINO", con1);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                GrdPay.Rows.Clear();

                while (TheReader.Read())
                {
                    GrdPay.Rows.Add();
                    GrdPay.Rows[row].Cells[0].Value = TheReader["Amount"].ToString();
                    GrdPay.Rows[row].Cells[1].Value = TheReader["ChequeNo"].ToString();
                    GrdPay.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["SDate"]).ToString("dd/MM/yyyy");
                    GrdPay.Rows[row].Cells[3].Value = TheReader["Bank"].ToString();
                    GrdPay.Rows[row].Cells[4].Value = TheReader["BankCode"].ToString();
                }

            }
            TheReader.Close();
            con1.Close();
        }

        private void TxtPurGTax1_Validated(object sender, EventArgs e)
        {
            if (TxtPurGTax1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtPurGTax4_Validated(object sender, EventArgs e)
        {
            if (txtPurGTax4.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtPurGTax5_Validated(object sender, EventArgs e)
        {
            if (txtPurGTax5.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtPurGTax12_Validated(object sender, EventArgs e)
        {
            if (TxtPurGTax12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtPurUndersec12_Validated(object sender, EventArgs e)
        {
            if (TxtPurUndersec12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtPurGTax14_Validated(object sender, EventArgs e)
        {
            if (txtPurGTax14.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtpurLessReverseCr_Validated(object sender, EventArgs e)
        {
            if (TxtpurLessReverseCr.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatGTax1_Validated(object sender, EventArgs e)
        {
            if (txtVatGTax1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatGTax4_Validated(object sender, EventArgs e)
        {
            if (txtVatGTax4.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatGTax5_Validated(object sender, EventArgs e)
        {
            if (txtVatGTax5.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatGTax12_Validated(object sender, EventArgs e)
        {
            if (txtVatGTax12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtVatundersec12_Validated(object sender, EventArgs e)
        {
            if (TxtVatundersec12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatGTax14_Validated(object sender, EventArgs e)
        {
            if (txtVatGTax14.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtVatTotalValue_Validated(object sender, EventArgs e)
        {
            if (TxtVatTotalValue.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatLessreverseCr_Validated(object sender, EventArgs e)
        {
            if (txtVatLessreverseCr.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtVatTotalNET_Validated(object sender, EventArgs e)
        {
            if (txtVatTotalNET.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtPurCapPrvMth_Validated(object sender, EventArgs e)
        {
            if (TxtPurCapPrvMth.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtCappurDuringMth_Validated(object sender, EventArgs e)
        {
            if (txtCappurDuringMth.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtCapPurLessRevCr_Validated(object sender, EventArgs e)
        {
            if (TxtCapPurLessRevCr.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtCapVatPrvMth_Validated(object sender, EventArgs e)
        {
            if (txtCapVatPrvMth.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtCapVatDuringMth_Validated(object sender, EventArgs e)
        {
            if (TxtCapVatDuringMth.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtCapVatTotalNETd_Validated(object sender, EventArgs e)
        {
            if (TxtCapVatTotalNETd.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtPurTurnoversec12_Validated(object sender, EventArgs e)
        {
            if (txtPurTurnoversec12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLSales1_Validated(object sender, EventArgs e)
        {
            if (TxtLSales1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLSales4_Validated(object sender, EventArgs e)
        {
            if (TxtLSales4.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtLSales5_Validated(object sender, EventArgs e)
        {
            if (txtLSales5.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLSales12_Validated(object sender, EventArgs e)
        {
            if (TxtLSales12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtLSales14_Validated(object sender, EventArgs e)
        {
            if (txtLSales14.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtLessSalesRet_Validated(object sender, EventArgs e)
        {
            if (txtLessSalesRet.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtAdjAdvanceTax_Validated(object sender, EventArgs e)
        {
            if (txtAdjAdvanceTax.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLVatDue1_Validated(object sender, EventArgs e)
        {
            if (TxtLVatDue1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLVatDue4_Validated(object sender, EventArgs e)
        {
            if (TxtLVatDue4.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLVatDue5_Validated(object sender, EventArgs e)
        {
            if (TxtLVatDue5.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLVatDue12_Validated(object sender, EventArgs e)
        {
            if (TxtLVatDue12.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLVatDue14_Validated(object sender, EventArgs e)
        {
            if (TxtLVatDue14.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLessVatSalesRet_Validated(object sender, EventArgs e)
        {
            if (TxtLessVatSalesRet.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtEntryTaxPaid_Validated(object sender, EventArgs e)
        {
            if (TxtEntryTaxPaid.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtExemptedSales_Validated(object sender, EventArgs e)
        {
            if (TxtExemptedSales.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtLessSalesReturn_Validated(object sender, EventArgs e)
        {
            if (TxtLessSalesReturn.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtSalesUnderSec10_Validated(object sender, EventArgs e)
        {
            if (TxtSalesUnderSec10.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtSalesUnderSec_Validated(object sender, EventArgs e)
        {
            if (TxtSalesUnderSec.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtAdjofAdvainceTax1_Validated(object sender, EventArgs e)
        {
            if (TxtAdjofAdvainceTax1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void TxtEntryTaxPaid1_Validated(object sender, EventArgs e)
        {
            if (TxtEntryTaxPaid1.Text != "0.00")
            {
                Calculation();
            }
        }

        private void txtTaxcreditforward_Validated(object sender, EventArgs e)
        {
            if (txtTaxcreditforward.Text != "0.00")
            {
                Calculation();
            }

        }

        private void txtCapVatLessRevCr_Validated(object sender, EventArgs e)
        {
            if (txtCapVatLessRevCr.Text != "0.00")
            {
                Calculation();
            }
        }

        private void FrmVatArrival_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Excise", "VAT Arrival");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        ////private void TxtInnFromDt_KeyDown(object sender, KeyEventArgs e)
        ////{
        ////    e.Handled = true;
        ////}

        //private void TxtInnFromDt_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    e.Handled = true;
        //}

        private void txtInnTodate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInnTodate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtT4ERs_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAmountPaid_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPurTotalValue_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtVatTotalValue_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPurTotalNET_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtVatTotalNET_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCapPurTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtCapVatTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCapPurTotalNETd_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCapVatTotalNETd_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotalTaxCrdE_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLsalesTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLVatDueTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalesTotalF_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalesVatTotalF_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLessTotalSales_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetTaxPayable_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotalSales_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalesTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalesTotalLess_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotalTurnover_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetTaxPayableT4_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {
            TxttoDate.Clear();
        }

        private void TxttoDate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (TxttoDate.Text != "")
            {
                if (TxttoDate.Text.Length < 10)
                {
                    SW.IsDate(TxttoDate.Text);
                    TxttoDate.Clear();
                    TxttoDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                    {
                        TxttoDate.Text = "";
                        TxttoDate.Focus();
                    }
                }
            }
        }

        private void txtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAmtinwords_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAmtinwords_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAmtInputCredit_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtTotal1_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

       

        private void GrdPay_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "DELETE")
            {
                if (GrdPay.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                Calculate();
            }
        }

        private void GrdPay_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPay, 0, 13);
                }

                if (StrAction == "New" || StrAction == "ADD" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        //if (Convert.ToBoolean(GrdGRN.CurrentRow.Cells[0].Value) == false)
                        //{
                        //    if (GrdGRN.CurrentCell.ColumnIndex == 1)
                        //    {
                        //        Callsearch("Part");
                        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Enquiry");
                        //        FrmV.Show(this);
                        //    }
                        //    else
                        //    {
                        //        e.SuppressKeyPress = false;
                        //    }
                        //}
                        //else if (Convert.ToBoolean(GrdGRN.CurrentRow.Cells[0].Value) == true)
                        //{
                        //    if (GrdGRN.CurrentCell.ColumnIndex == 5)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Enquiry");
                        //        FrmV.Show(this);
                        //    }
                        //    else
                        //    {
                        //        e.SuppressKeyPress = false;
                        //    }
                        //}
                    }

                    if (e.KeyCode == Keys.F2)
                    {
                        if (GrdPay.RowCount > 1)
                        {
                            if (Convert.ToString(GrdPay.CurrentRow.Cells[0].Value) == "" || GrdPay.CurrentRow.Cells[0].Value == null)
                            {
                                SW.STRowDelete(GrdPay);
                            }
                        }
                    }
                    //if (e.KeyCode == Keys.F3)
                    //{
                    //    DataGridViewRow DataGrid = new DataGridViewRow();
                    //    GrdPLA.Rows.Insert(GrdPLA.CurrentRow.Index, DataGrid);
                    //}
                }
                SW.SWRowHeaderNo(GrdPay);
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPay_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPay);
        }

       

        private void txtrefundclaimed_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtrefundclaimed.Text == "") txtrefundclaimed.Text = "0.00";
                if (txtPayCSTAmt.Text == "") txtPayCSTAmt.Text = "0.00";
                txtTotal1.Text = (Convert.ToDouble(txtrefundclaimed.Text) - Convert.ToDouble(txtPayCSTAmt.Text)).ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPayCSTAmt_Validated(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (txtSlNo.Text == "")
                {
                    MessageBox.Show("Sl No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtSlNo.Focus();
                }
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            StrAction = "Save";
                            MessageBox.Show("Saved Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            SW.SWCntrlsClear(this);
                            Digit();
                         
                        }
                    //}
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

        private void BtnCan_Click(object sender, EventArgs e)
        {

            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Excise", "VAT Arrival");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CodeGen();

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

        private void Grdvat_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(Grdvat.CurrentRow.Cells[0].Value) != "")
                {
                    if (Grdvat.CurrentCell.ColumnIndex == 2)
                    {
                        FrmVatArrival_Activated("", e);
                        SW.SetFunctionalrights("Excise", "VAT Arrival");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string SlNo = Convert.ToString(Grdvat.CurrentRow.Cells[0].Value);
                        string[] Vocher;
                        Vocher = SlNo.Split("/".ToCharArray());
                        txtSlNo.Text = SlNo.ToString().Substring(9, 5);
                        //txtSlNo.Text = Convert.ToString(Grdvat.CurrentRow.Cells[0].Value);
                        TxtDate.Text = Convert.ToString(Grdvat.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable("SelectHd", Convert.ToString(Grdvat.CurrentRow.Cells[0].Value));
                        TbctrlVat.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (Grdvat.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Excise", "VAT Arrival");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectVatArrival(Convert.ToString(Grdvat.CurrentRow.Cells[0].Value), "Delete","","","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                    }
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
        private void FillGrid()
        {
            Grdvat.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectVatArrival("", "FillGrid",MdlAuto .StrAccYear ,"","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    Grdvat.Rows.Add();
                    Grdvat.Rows[i].Cells[0].Value = dt.Rows[i]["VatNo"].ToString();
                    Grdvat.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VatDate"]).ToString("dd/MM/yyyy");  
                }
            }
        }

        private void Btnshow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtEntryNo.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
          
        }

        private void TxtEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtEntryNo.Text != "")
                {
                    Grdvat.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectVatArrival("", "FillGrid",MdlAuto .StrAccYear ,"","");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            Grdvat.Rows.Add();
                            Grdvat.Rows[i].Cells[0].Value = dt.Rows[i]["VatNo"].ToString();
                            Grdvat.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VatDate"]).ToString("dd/MM/yyyy");
                        }
                    }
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
        //public void ShowRecords(SWOT_MFG.FrmView Frm)
        //{
        //    switch (SWOT_MFG.MdlAuto.Tmpfield)
        //    {
        //        case "VAT":
        //            TxtEntryNo.Text = FrmView.listvar;
        //            break;
        //    }
        //}

        private void TxtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Arrive");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtEntryNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Arrive");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Arrive");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
                    FrmV.ShowDialog(this);

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Grdvat_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(Grdvat);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Grdvat_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(Grdvat);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxttoDate.Text != "")
                //{
                //if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                //{
                //    TxttoDate.Text = "";
                //    TxttoDate.Focus();
                //}
                //else
                //{
                //    FillDetails();
                //}
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmVatArrival_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "VAT ARRIVAL", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "VAT ARRIVAL", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VatArrival");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void Calculate()
        {
            try
            {
                Double Amount = 0.00;
                for (int i = 0; i < GrdPay.RowCount - 1; i++)
                {
                    Amount = Amount + Convert.ToDouble(GrdPay.Rows[i].Cells[0].Value);
                }
                txtTotal.Text = Amount.ToString();
                if (txtTotal.Text == "") txtTotal.Text = "0.00";
                String InvAmtwords;
                InvAmtwords = SW.SWAmtToWord(Convert.ToString(txtTotal.Text));
                txtAmtinwords.Text = InvAmtwords.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPay_CellLeave_1(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdPay.RowCount > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
            Calculate();

        }

        private void GrdPay_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdPay.RowCount > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
            Calculate();

        }

        private void GrdPay_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                   if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPay, 0, 13);
                }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (GrdPay.RowCount > 1)
                        {
                            if (Convert.ToString(GrdPay.CurrentRow.Cells[0].Value) == "" || GrdPay.CurrentRow.Cells[0].Value == null)
                            {
                                SW.STRowDelete(GrdPay);
                            }
                        }
                    }
                  
               
                SW.SWRowHeaderNo(GrdPay);
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPay_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPay);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTotal_Leave_1(object sender, EventArgs e)
        {
            try
            {
                String InvAmtwords;
                InvAmtwords = SW.SWAmtToWord(Convert.ToString(txtTotal.Text));
                txtAmtinwords.Text = InvAmtwords.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAmtInputCredit_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtAmtInputCredit.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtrefundclaimed_Validated_1(object sender, EventArgs e)
        {
            try
            {
                if (txtrefundclaimed.Text == "") txtrefundclaimed.Text = "0.00";
                if (txtPayCSTAmt.Text == "") txtPayCSTAmt.Text = "0.00";
                txtTotal1.Text = (Convert.ToDouble(txtrefundclaimed.Text) - Convert.ToDouble(txtPayCSTAmt.Text)).ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtrefundclaimed_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtrefundclaimed.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPayCSTAmt_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtPayCSTAmt.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTotal1_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtTotal1.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtInputtaxcreditFwMon_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtInputtaxcreditFwMon.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtT4ERs_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtT4ERs.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAmountPaid_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(txtAmountPaid.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtYear.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillDetails();

        }
        private void FillDetails()
        {
            try
            {
                Double PurTax1, VatTax1, PurTax4, VatTax4, PurTax5, VatTax5, PurTax12, VatTax12, PurTax14, VatTax14, PurPrvMonth, VatPreMonth;
                Double PurSales1, VatSales1, PurSales4, VatSales4, PurSales5, VatSales5, PurSales12, VatSales12, PurSales14, VatSales14, ZeroRateSales;
                PurTax1 = 0; VatTax1 = 0; PurTax4 = 0; VatTax4 = 0; PurTax5 = 0; VatTax5 = 0; PurTax12 = 0; VatTax12 = 0; PurTax14 = 0; VatTax14 = 0; PurPrvMonth = 0; VatPreMonth = 0;
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {


                        //if (ChkAnnexureProcess.Checked == false)
                        //{
                        DataTable dst = new DataTable();
                        dst = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "1", "AnnexureFalse");
                        // String a1 = dst.Rows[0]["AssValue"].ToString();

                        if ((dst.Rows[0]["Salesvalue"].ToString() == null || dst.Rows[0]["vatcstpaid"].ToString() == "") && (dst.Rows[0]["Salesvalue"].ToString() == null || dst.Rows[0]["vatcstpaid"].ToString() == ""))
                        {
                            TxtPurGTax1.Text = "0.00";
                            txtVatGTax1.Text = "0.00";
                        }
                        else
                        {
                            PurTax1 = Convert.ToDouble(dst.Rows[0]["Salesvalue"].ToString());
                            VatTax1 = Convert.ToDouble(dst.Rows[0]["vatcstpaid"].ToString());
                            TxtPurGTax1.Text = PurTax1.ToString();
                            txtVatGTax1.Text = VatTax1.ToString();
                        }



                        DataTable ds1 = new DataTable();
                        ds1 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "4", "AnnexureFalse");
                        if ((ds1.Rows[0]["Salesvalue"].ToString() == null || ds1.Rows[0]["vatcstpaid"].ToString() == "") && (ds1.Rows[0]["Salesvalue"].ToString() == null || ds1.Rows[0]["vatcstpaid"].ToString() == ""))
                        {
                            txtPurGTax4.Text = "0.00";
                            txtVatGTax4.Text = "0.00";
                        }
                        else
                        {
                            PurTax4 = Convert.ToDouble(ds1.Rows[0]["Salesvalue"].ToString());
                            VatTax4 = Convert.ToDouble(ds1.Rows[0]["vatcstpaid"].ToString());
                            txtPurGTax4.Text = PurTax4.ToString();
                            txtVatGTax4.Text = VatTax4.ToString();
                        }

                        //DataTable ds12 = new DataTable();
                        //ds12 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "2", "AnnexureFalse");
                        //if ((ds12.Rows[0]["Salesvalue"].ToString() == null || ds12.Rows[0]["vatcstpaid"].ToString() == "") && (ds12.Rows[0]["Salesvalue"].ToString() == null || ds12.Rows[0]["vatcstpaid"].ToString() == ""))
                        //{
                        //    txtPurGTax5.Text = "0.00";
                        //    txtVatGTax5.Text = "0.00";
                        //}
                        //else
                        //{
                        //    PurTax5 = Convert.ToDouble(ds12.Rows[0]["Salesvalue"].ToString());
                        //    VatTax5 = Convert.ToDouble(ds12.Rows[0]["vatcstpaid"].ToString());
                        //    txtPurGTax5.Text = PurTax5.ToString();
                        //    txtVatGTax5.Text = VatTax5.ToString();
                        //}

                        DataTable ds2 = new DataTable();
                        ds2 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "5", "AnnexureFalse");

                        if ((ds2.Rows[0]["Salesvalue"].ToString() == null || ds2.Rows[0]["vatcstpaid"].ToString() == "") && (ds2.Rows[0]["Salesvalue"].ToString() == null || ds2.Rows[0]["vatcstpaid"].ToString() == ""))
                        {
                            txtPurGTax5.Text = "0.00";
                            txtVatGTax5.Text = "0.00";
                        }
                        else
                        {
                            PurTax5 = Convert.ToDouble(ds2.Rows[0]["Salesvalue"].ToString());
                            VatTax5 = Convert.ToDouble(ds2.Rows[0]["vatcstpaid"].ToString());
                            txtPurGTax5.Text = PurTax5.ToString();
                            txtVatGTax5.Text = VatTax5.ToString();
                        }


                        DataTable ds3 = new DataTable();
                        ds3 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "12.50", "AnnexureFalse");
                        if ((ds3.Rows[0]["Salesvalue"].ToString() == null || ds3.Rows[0]["vatcstpaid"].ToString() == "") && (ds3.Rows[0]["Salesvalue"].ToString() == null || ds3.Rows[0]["vatcstpaid"].ToString() == ""))
                        {
                            TxtPurGTax12.Text = "0.00";
                            txtVatGTax12.Text = "0.00";
                        }
                        else
                        {
                            PurTax12 = Convert.ToDouble(ds3.Rows[0]["Salesvalue"].ToString());
                            VatTax12 = Convert.ToDouble(ds3.Rows[0]["vatcstpaid"].ToString());
                            TxtPurGTax12.Text = PurTax12.ToString();
                            txtVatGTax12.Text = VatTax12.ToString();
                        }



                        DataTable ds4 = new DataTable();
                        ds4 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "14.50", "AnnexureFalse");

                        if ((ds4.Rows[0]["Salesvalue"].ToString() == null || ds4.Rows[0]["vatcstpaid"].ToString() == "") && (ds4.Rows[0]["Salesvalue"].ToString() == null || ds4.Rows[0]["vatcstpaid"].ToString() == ""))
                        {
                            txtPurGTax14.Text = "0.00";
                            txtVatGTax14.Text = "0.00";
                        }
                        else
                        {
                            PurTax14 = Convert.ToDouble(ds4.Rows[0]["Salesvalue"].ToString());
                            VatTax14 = Convert.ToDouble(ds4.Rows[0]["vatcstpaid"].ToString());
                            txtPurGTax14.Text = PurTax14.ToString();
                            txtVatGTax14.Text = VatTax14.ToString();
                        }
                        /* Capital */


                        DataTable ds5 = new DataTable();
                        ds5 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "14.50", "Capital");

                        if(ds5.Rows .Count ==0)
                      //  if ((ds5.Rows[0]["SubTotal"].ToString() == null || ds5.Rows[0]["TaxableValue"].ToString() == "") && (ds5.Rows[0]["SubTotal"].ToString() == null || ds5.Rows[0]["TaxableValue"].ToString() == ""))
                        {
                            TxtPurCapPrvMth.Text = "0.00";
                            txtCapVatPrvMth.Text = "0.00";
                        }
                        else
                        {
                            //  PurPrvMonth = Convert.ToDouble(TheReader["AssValue"].ToString()) + Convert.ToDouble(TheReader["cess1"].ToString()) + Convert.ToDouble(TheReader["cess2"].ToString());
                            PurPrvMonth = Convert.ToDouble(ds5.Rows[0]["SubTotal"].ToString());
                            VatPreMonth = Convert.ToDouble(ds5.Rows[0]["TaxableValue"].ToString());
                            TxtPurCapPrvMth.Text = PurPrvMonth.ToString();
                            txtCapVatPrvMth.Text = VatPreMonth.ToString();
                        }

                        /* Invoice */

                        DataTable ds6 = new DataTable();
                        ds6 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "1.00", "AnnexureTrue");
                        if ((ds6.Rows[0]["AssValue"].ToString() == null || ds6.Rows[0]["AssValue"].ToString() == "") && (ds6.Rows[0]["vatamt"].ToString() == null || ds6.Rows[0]["vatamt"].ToString() == ""))
                        {
                            TxtLSales1.Text = "0.00";
                            TxtLVatDue1.Text = "0.00";
                        }
                        else
                        {
                            PurSales1 = Convert.ToDouble(ds6.Rows[0]["AssValue"].ToString());
                            VatSales1 = Convert.ToDouble(ds6.Rows[0]["vatamt"].ToString());
                            TxtLSales1.Text = PurSales1.ToString();
                            TxtLVatDue1.Text = VatSales1.ToString();
                        }

                        DataTable ds7 = new DataTable();
                        ds7 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "4.00", "AnnexureTrue");

                        if ((ds7.Rows[0]["AssValue"].ToString() == null || ds7.Rows[0]["AssValue"].ToString() == "") && (ds7.Rows[0]["vatamt"].ToString() == null || ds7.Rows[0]["vatamt"].ToString() == ""))
                        {
                            TxtLSales4.Text = "0.00";
                            TxtLVatDue4.Text = "0.00";
                        }
                        else
                        {
                            PurSales4 = Convert.ToDouble(ds7.Rows[0]["AssValue"].ToString());
                            VatSales4 = Convert.ToDouble(ds7.Rows[0]["vatamt"].ToString());
                            TxtLSales4.Text = PurSales4.ToString();
                            TxtLVatDue4.Text = VatSales4.ToString();
                        }

                        DataTable ds8 = new DataTable();
                        ds8 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "5.00", "AnnexureTrue");

                        if ((ds8.Rows[0]["AssValue"].ToString() == null || ds8.Rows[0]["AssValue"].ToString() == "") && (ds8.Rows[0]["vatamt"].ToString() == null || ds8.Rows[0]["vatamt"].ToString() == ""))
                        {
                            txtLSales5.Text = "0.00";
                            TxtLVatDue5.Text = "0.00";
                        }
                        else
                        {
                            PurSales5 = Convert.ToDouble(ds8.Rows[0]["AssValue"].ToString());
                            VatSales5 = Convert.ToDouble(ds8.Rows[0]["vatamt"].ToString());
                            txtLSales5.Text = PurSales5.ToString();
                            TxtLVatDue5.Text = VatSales5.ToString();
                        }

                        DataTable ds9 = new DataTable();
                        ds9 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "12.50", "AnnexureTrue");

                        if ((ds9.Rows[0]["AssValue"].ToString() == null || ds9.Rows[0]["AssValue"].ToString() == "") && (ds9.Rows[0]["vatamt"].ToString() == null || ds9.Rows[0]["vatamt"].ToString() == ""))
                        {
                            TxtLSales12.Text = "0.00";
                            TxtLVatDue12.Text = "0.00";
                        }
                        else
                        {
                            PurSales12 = Convert.ToDouble(ds9.Rows[0]["AssValue"].ToString());
                            VatSales12 = Convert.ToDouble(ds9.Rows[0]["vatamt"].ToString());
                            TxtLSales12.Text = PurSales12.ToString();
                            TxtLVatDue12.Text = VatSales12.ToString();
                        }

                        DataTable ds10 = new DataTable();
                        ds10 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "14.50", "AnnexureTrue");

                        if ((ds10.Rows[0]["AssValue"].ToString() == null || ds10.Rows[0]["AssValue"].ToString() == "") && (ds10.Rows[0]["vatamt"].ToString() == null || ds10.Rows[0]["vatamt"].ToString() == ""))
                        {
                            txtLSales14.Text = "0.00";
                            TxtLVatDue14.Text = "0.00";
                        }
                        else
                        {
                            PurSales14 = Convert.ToDouble(ds10.Rows[0]["AssValue"].ToString());
                            VatSales14 = Convert.ToDouble(ds10.Rows[0]["vatamt"].ToString());
                            txtLSales14.Text = PurSales14.ToString();
                            TxtLVatDue14.Text = VatSales14.ToString();
                        }


                        DataTable ds11 = new DataTable();
                        ds11 = BL.SelectAnnexureProcess(TxtFromDt.Text, TxttoDate.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, "0.00", "AnnexureTrue");


                        if ((ds11.Rows[0]["AssValue"].ToString() == null || ds11.Rows[0]["AssValue"].ToString() == "") && (ds11.Rows[0]["vatamt"].ToString() == null || ds11.Rows[0]["vatamt"].ToString() == ""))
                        {
                            TxtZeroRatesales.Text = "0.00";
                        }
                        else
                        {

                            ZeroRateSales = Convert.ToDouble(ds11.Rows[0]["AssValue"].ToString());
                            TxtZeroRatesales.Text = ZeroRateSales.ToString();
                        }
                       

                    }
                    //}
                    Calculation();
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
        
       
        
        
            
            
            
        

        
        
        
    

