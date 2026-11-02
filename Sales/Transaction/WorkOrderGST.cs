using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;

namespace SWOT_MFG
{
    public partial class WorkOrderGST : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc, TmpIncsch;
        DataTable dt = new DataTable();
        DataTable DS = new DataTable();
        DataTable DtAllocateUpload = new DataTable();
        DataTable DtDataUpload = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        String data = "0";
       
        DataTable DtAllocateSch = new DataTable();
        DataRow DRow1;

        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataRow DRow4 = null;
        int _intIncNo, _RevIncNo, _intIncNosch, Rev;
        String TmprevInc;
        String LState = "", VState = ""; String CurrencyValue = "";
            String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private static string CostEstimationNo, RefWoNo = "";
        string PreparedByEmail, Approveditem, ApprovedByEmail = "";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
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

        public WorkOrderGST(string WoNo = "")
        {
            InitializeComponent();
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
         
            DtData1.Columns.Add(new DataColumn("MonthSchNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SchQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            //CmbOrderType.Enabled = true;
            label17.Visible = false;
            CmbStatus.Visible = false;
            label44.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(WoNo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                string sp = (Convert.ToString(WoNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                txtWoNo.Text = Convert.ToString(WoNo).Substring(sps[0].Length - 5, 5);
                DisplayHeaderTable(WoNo);
                DisplayDtTable(WoNo);
                DisplayDtAdditionalTable(WoNo);
                DisplayDtCertificateTable(WoNo);
                DisplayDtTermsTable(WoNo);
                DisplayDtTestingTable(WoNo);
                DisplayDtUploadTable(WoNo);
                DisplayDtSpecTable(WoNo);
                DisplayDocTable(WoNo);
                DisplayInner("", TxtLocationCode.Text + TmpIncsch + '/' + txtAccYear.Text);
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                //label17.Visible = true;
                //CmbStatus.Visible = true;
                label44.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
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
                    lblApprovalStatus.Visible = true;
                    cmbApprovalStatus.Visible = true;
                }
                data = "1";
            }
            label36.Visible = true;
            TxtPOValidtill.Visible = true;
            dateTimePicker2.Visible = true;
            label35.Visible = true;
        }
        protected void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_CustPo1Hd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            txtWoNo.Text = TmpInc + "/" + txtAccYear.Text;
            TxtWoDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtIncMat.Text = TmpInc;
            string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
            if (Sch == "1")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    CodeGenSchedule();
                }
            }
        }
        private void RevGen()
        {
            _RevIncNo = SW.SWGetMaxCode("Tbl_CustPo1Hd", "RevIncNo", "RevWoNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtRevWoNo.Text);
            TmprevInc = Convert.ToString(string.Format("{0:D5}", _RevIncNo));
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            TxtRevisionNo.Text = Convert.ToString(_RevIncNo);
            TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            txtWoNo.Text = "REV" + TmprevInc + "/" + txtAccYear.Text;
        }
        private void digit()
        {
            if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.00";
            if (TxtDisPer.Text == "") TxtDisPer.Text = "0.00";
            if (txtPackForAmt.Text == "") txtPackForAmt.Text = "0.00";
            if (txtedamt.Text == "") txtedamt.Text = "0.00";
            if (txtTaxAmt.Text == "") txtTaxAmt.Text = "0.00";
            if (txtFreight.Text == "") txtFreight.Text = "0.00";
            if (TxtAmorTotal.Text == "") TxtAmorTotal.Text = "0.00";
            if (txtgrandtotal.Text == "") txtgrandtotal.Text = "0.00";
            if (txtNetAmt.Text == "") txtNetAmt.Text = "0.00";
            if (txtRndAmt.Text == "") txtRndAmt.Text = "0.00";
            if (TxtSerTaxAmt.Text == "") TxtSerTaxAmt.Text = "0.00";
            if (TxtAdvanceAmount.Text == "") TxtAdvanceAmount.Text = "0.00";
            if (TxtBalanceAmount.Text == "") TxtBalanceAmount.Text = "0.00";
            if (TxtAgainstForm.Text == "") TxtAgainstForm.Text = "0.00";
            if (TxtSBCessAmt.Text == "") TxtSBCessAmt.Text = "0.00";
            if (TxtKKCessPer.Text == "") TxtKKCessPer.Text = "0.00";
            if (TxtKKCessAmount.Text == "") TxtKKCessAmount.Text = "0.00";
            if (TxtAdditionalCharges.Text == "") TxtAdditionalCharges.Text = "0.00";
        }
        private void TxtboxClear()
        {
            txtTaxAmt.Clear();
            txtedamt.Clear();
            TxtSerTaxAmt.Clear();
            TxtAmorTotal.Clear();
            txtgrandtotal.Clear();
            txtRndAmt.Clear();
            txtNetAmt.Clear();
            txtPackForAmt.Clear();
            TxtDisAmt.Clear();
            TxtDisPer.Clear();
            TxtAgainstForm.Clear();
            TxtBalanceAmount.Clear();
            TxtAdvanceAmount.Clear();
            TxtSBCessAmt.Clear();
        }
        private void TxtboxReadonlyT()
        {
            
        TxtQuotNo.ReadOnly=true;
        txtRemarks.ReadOnly=true;
        CmbBussiness.Enabled=false;
        CmbQap.Enabled=false;
        CmbdrwAp.Enabled=false;
        CmbSalesType.Enabled=false;
        CmbContractType.Enabled=false;
        ChkSchedule.Enabled=false;
        ChkOpen.Enabled=false;
        TxtQuotNo.ReadOnly=true;
        TxtCustOrderDt.ReadOnly=true;
        TxtPOValidtill.ReadOnly=true;
        DTP3.Enabled=false;
        dateTimePicker2.Enabled=false;
        txtPayTerm.ReadOnly=true;
        TxtDisPer.ReadOnly=true;
        TxtAdvanceAmount.ReadOnly=true;
        TxtBalanceAmount.ReadOnly=true;
        txtPackForAmt.ReadOnly=true;
        txtFreight.ReadOnly=true;
        TxtApprovedBy.ReadOnly = true;
        tabControl1.Enabled = false;
        GrdTax.Enabled=false;
        }
        private void TxtboxReadonlyF()
        {

            TxtQuotNo.ReadOnly = false;
            txtRemarks.ReadOnly = false;
            CmbBussiness.Enabled = true;
            CmbQap.Enabled = true;
            CmbdrwAp.Enabled = true;
            CmbSalesType.Enabled = true;
            CmbContractType.Enabled = true;
            ChkSchedule.Enabled = true;
            ChkOpen.Enabled = true;
            TxtQuotNo.ReadOnly = false;
            TxtCustOrderDt.ReadOnly = false;
            TxtPOValidtill.ReadOnly = false;
            DTP3.Enabled = true;
            dateTimePicker2.Enabled = true;
            txtPayTerm.ReadOnly = false;
            TxtDisPer.ReadOnly = false;
            TxtAdvanceAmount.ReadOnly = false;
            TxtBalanceAmount.ReadOnly = false;
            txtPackForAmt.ReadOnly = false;
            txtFreight.ReadOnly = false;
            TxtApprovedBy.ReadOnly = false;
            tabControl1.Enabled = true;
            GrdTax.Enabled = true;
        }
        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 4]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 6]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 6] = "0.000";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 9]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 10]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 10] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 11]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 14]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 14] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 16]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 18]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 20]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 22]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 23]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 24]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 24] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 25]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 25] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 26]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 26] = "0.00";
                }
            }
            for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
            {
                for (int k = 4; k < FlexAdditionalCharges.Cols.Count - 1; k++)
                {
                    if (k != 5 && k != 23 && k != 24)
                    {
                        if (Convert.ToString(FlexAdditionalCharges[i + 1, k]) == "")
                        {
                            FlexAdditionalCharges[i + 1, k] = "0.00";
                        }
                    }
                }
            }
        }
        private void CalTotal()
        {
            try
            {
                digit();
                Stringcheck();
                Double _Qty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, TotSBTaxAmt, _DisPer, __DisAmount, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                _SerTaxper, _SBTaxPer, _SerTaxAmt = 0.00, _SBTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _TotTaxAmt = 0.00,
                _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00; TotSBTaxAmt = 0.00;
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00, _AmorAmt = 0.00, DisAmount=0.00;
                Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00; __DisAmount = 0.00;


                Double _Qty1, TotEDAmt1, TotSalesTax1, TotSerTax1, _Rate1, _Amount1 = 0.00, _TotalAmt1,
        _EdPer1, _EdAmt1 = 0.00, _TaxAmt1 = 0.00, _SerTaxAmt1 = 0.00, _PFAmt1 = 0.00,
        _TotTaxAmt1 = 0.00, OtherCost1 = 0.00, TotalOtherCost1 = 0.00;
                _TotalAmt1 = 0;
                Double OverTaxAmt1 = 0.00, OverPackAmt1 = 0.00;
                TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double
                _ForwardingAmt1 = 0.00, _OverForwardingAmt1 = 0.00;
                _TotalAmt1 = 0; TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double CBCessAmt1 = 0.00, TotalCBCessAmt1 = 0.00, DisAmount1 = 0.00;
                Double _GridAmount1, _TotAmt1, AmsAmt1;
                _TotAmt1 = 0; AmsAmt1 = 0;
                Double GST11 = 0.00, GST12 = 0.00, _Tax1 = 0.00, CGST1 = 0.00, SGST1 = 0.00, IGST1 = 0.00, UTGST1 = 0.00, GSTTOT1 = 0.00;


                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                    _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    FlexGrdCustEnquiry[i + 1, 7] = Convert.ToDouble((_Amount));
                    _DisPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 11]);
                    _AmorAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);



                    if (Convert.ToDouble(TxtDisPer.Text) > 0)
                    {
                        if (Convert.ToDouble(TxtDisAmt.Text) > 0)
                        {
                            DisAmount = Convert.ToDouble(TxtDisPer.Text) * ((_Amount) / 100);
                        }
                        else
                        {
                            DisAmount = 0;

                        }
                    }
                    else
                    {


                        DisAmount = _Amount * (_DisPer / 100);
                        FlexGrdCustEnquiry[i + 1, 12] = Math.Round(DisAmount, 2);
                    }



                    if (Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]) >= 0)
                    {
                        if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 22]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 22]) != "")
                        {
                            _PFPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]);
                            _PFAmt = _PFPer * _Qty;
                            FlexGrdCustEnquiry[i + 1, 23] = Convert.ToString(Math.Round(_PFAmt, 2));

                        }
                    }
                    else
                    {

                        _PFAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 23]);

                    }


                    if (Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]) >= 0)
                    {
                        if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 24]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 24]) != "")
                        {
                            _PFPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]);

                            _ForwardingAmt = _PFPer * _Qty;
                            FlexGrdCustEnquiry[i + 1, 25] = Convert.ToString(Math.Round(_ForwardingAmt, 2));

                        }
                    }
                    else
                    {

                        _ForwardingAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 25]);

                    }


                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]) != "")
                    {
                        _EdPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 13]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                            FlexGrdCustEnquiry[i + 1, 13] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 13]) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 13]);
                            }

                        }
                   
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = 0.00;
                    }
                    FlexGrdCustEnquiry[i + 1, 14] =  Math.Round(GST,2);
                    FlexGrdCustEnquiry[i + 1, 16] =  Math.Round(GST,2);
                    FlexGrdCustEnquiry[i + 1, 18] =  Math.Round(GST1,2);
                    FlexGrdCustEnquiry[i + 1, 15] = Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST) / 100, 2);
                    FlexGrdCustEnquiry[i + 1, 17] = Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST) / 100, 2);
                    FlexGrdCustEnquiry[i + 1, 19] = Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST1) / 100, 2);
                    CGST = CGST + Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST) / 100, 2);
                    SGST = SGST + Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST) / 100, 2);
                    IGST = IGST + Math.Round((((_Amount - DisAmount) + _AmorAmt + _PFAmt + _ForwardingAmt) * GST1) / 100, 2);
                    UTGST = 0.00;

                    _Tax = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 15]) + Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 17]) + Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 19]) + Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 21]);
                   
                    //if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 24]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 24]) != "")
                    //{
                    //    _PFPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]);
                        
                    //    _ForwardingAmt = _PFPer * _Qty;
                    //    FlexGrdCustEnquiry[i + 1, 25] = Convert.ToString( Math.Round(_ForwardingAmt,2));
                    
                    //}

                    _TotTaxAmt = (_Amount - DisAmount) + _EdAmt + _TaxAmt + _SerTaxAmt + _SBTaxAmt + _PFAmt + _ForwardingAmt + _AmorAmt + _Tax;
                    FlexGrdCustEnquiry[i + 1, 26] = Convert.ToString(_TotTaxAmt);

                    FlexGrdCustEnquiry[i + 1, 7] =(Convert.ToDouble(_Amount));

                    TotEDAmt = TotEDAmt + _EdAmt;
                    _TotTax = _TotTax + _Tax;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    TotSBTaxAmt = TotSBTaxAmt + _SBTaxAmt;
                    __DisAmount = __DisAmount + DisAmount;
                 
                    _TotalAmt = _TotalAmt + _Amount;
                    OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    _OverForwardingAmt += _ForwardingAmt;
                }

                for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
                {
                    _Qty1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 4]);
                    _Rate1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 6]);
                    OtherCost1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 8]);
                    TotalOtherCost1 = TotalOtherCost1 + OtherCost1;
                    _Amount1 = Convert.ToDouble(_Qty1 * _Rate1);
                    FlexAdditionalCharges[i + 1, 7] = Convert.ToDouble(_Amount1);
                    _GridAmount1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 7]);
                    _TotAmt1 = _TotAmt1 + _GridAmount1;


                    if (Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != null || Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != "")
                    {
                        _EdPer1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                        if (_EdPer1 > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            FlexAdditionalCharges[i + 1, 9] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST12 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]) / 2;
                                GST11 = 0.00;
                            }
                            else
                            {
                                GST12 = 0.00;
                                GST11 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                            }

                            // _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt) / 100);
                            //FlexAdditionalCharges[i + 1, 22] = _EdAmt.ToString("0.00");
                        }
                    }
                    else
                    {
                        GST12 = 0.00;
                        GST11 = 0.00;
                    }


                    FlexAdditionalCharges[i + 1, 10] = GST12;
                    FlexAdditionalCharges[i + 1, 12] = GST12;
                    FlexAdditionalCharges[i + 1, 14] = GST11;
                    FlexAdditionalCharges[i + 1, 11] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 13] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 15] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100).ToString("0.00");
                    CGST1 = CGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    SGST1 = SGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    IGST1 = IGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100;
                    UTGST1 = 0.00;

                    _Tax1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 11]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 13]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 15]);


                    _TotTaxAmt1 = (_Amount1 - DisAmount1) + _EdAmt1 + _TaxAmt1 + _SerTaxAmt1 + _PFAmt1 + _ForwardingAmt1 + AmsAmt1 + CBCessAmt1 + _Tax1 + OtherCost1;
                    FlexAdditionalCharges[i + 1, 18] = _TotTaxAmt1.ToString("0.00");
                    GSTTOT1 = GSTTOT1 + _Tax1;
                    TotEDAmt1 = TotEDAmt1 + _EdAmt1;
                    TotSalesTax1 = TotSalesTax1 + _TaxAmt1;
                    TotSerTax1 = TotSerTax1 + _SerTaxAmt1;
                    _TotalAmt1 = _TotalAmt1 + _Amount1 + AmsAmt1;
                    OverTaxAmt1 = OverTaxAmt1 + _TotTaxAmt1;
                    OverPackAmt1 = OverPackAmt1 + _PFAmt1;

                    _OverForwardingAmt1 += _ForwardingAmt1;
                    TotalCBCessAmt1 += CBCessAmt1;

                }


                GrdTax.Rows.Count = 1;
                if (CGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(CGST + CGST1)).ToString("0.00");
                }
                if (SGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(SGST + SGST1)).ToString("0.00");
                }
                if (IGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(IGST + IGST1)).ToString("0.00");
                }
                if (UTGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(UTGST + UTGST1)).ToString("0.00");
                }
                SW.SWRowHeaderNocomp(GrdTax);

                TxtGstTotal.Text = Convert.ToDouble(_TotTax+_Tax1).ToString("0.00");
                String a = _TotalAmt.ToString();
                txtgrandtotal.Text = _TotalAmt.ToString("0.00");
                TxtDisAmt.Text = __DisAmount.ToString("0.00");
                TxtSubtotalNew.Text = Convert.ToString(_TotalAmt - __DisAmount);
                TxtTaxTotal.Text = Convert.ToDouble(OverTaxAmt+OverTaxAmt1).ToString("0.00");
                txtedamt.Text = TotEDAmt.ToString("0.00");
                txtTaxAmt.Text = TotSalesTax.ToString("0.00");
                TxtSerTaxAmt.Text = TotSerTax.ToString("0.00");
                TxtSBCessAmt.Text = TotSBTaxAmt.ToString("0.00");
                txtPackForAmt.Text = OverPackAmt.ToString("0.00");
                txtFreight.Text = _OverForwardingAmt.ToString("0.00");
                OverTotAmt = _TotalAmt + OverTaxAmt + OverPackAmt;
                TxtAdditionalCharges.Text = Math.Round((_TotAmt1), 0).ToString("0.00");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void CalculateNetTotal()
        {
            digit();
            check();
            if (Convert.ToDouble(txtgrandtotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (CmbOrderType.Text == "Manufacturing" || CmbOrderType.Text == "RM Sales")
                {
                    //if (TxtDisPer.Text != "")
                    //{
                    //    Double DisPer = Convert.ToDouble(TxtDisPer.Text);
                    //   // Double DisAmt = DisPer * (((Convert.ToDouble(txtgrandtotal.Text)) + (Convert.ToDouble(TxtAmorTotal.Text))) / 100);
                    //    Double DisAmt = DisPer * ((Convert.ToDouble(txtgrandtotal.Text))/ 100);
                    //    TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                    //}
               
                    Double NetAmt; double assevalue, BalanceAmount;
                    //NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(txtedamt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtHCessAmt.Text) + Convert.ToDouble(txtTaxAmt.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    NetAmt = (Convert.ToDouble(TxtTaxTotal.Text) );
                    txtNetAmt.Text = NetAmt.ToString();

                    assevalue = (Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(TxtAmorTotal.Text)) - Convert.ToDouble(TxtDisAmt.Text);
                    TxtAsseValue.Text = assevalue.ToString();
                    //BalanceAmount = (Convert.ToDouble(txtNetAmt.Text)) - Convert.ToDouble(txtgrandtotal.Text);
                    //TxtBalanceAmount.Text = BalanceAmount.ToString();
                    if (TxtKKCessAmount.Text  != "")
                    {

                        double rndamt1 = 0;
                        rndamt1 = Convert.ToDouble(txtNetAmt.Text) + Convert .ToDouble (TxtKKCessAmount .Text );
                        txtNetAmt.Text = rndamt1.ToString();
                        txtRndAmt.Text = STCOM.STRndFormatNo(rndamt1,0).ToString ();
                        

                    }
                    else
                    {
                        txtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    }
                    if (NetAmt > 0)
                    {
                        TxtAmountInWord.Text = SW.SWAmtToWord(txtRndAmt.Text).ToString();
                    }
                }
                if (CmbOrderType.Text == "Labour" || CmbOrderType.Text == "Service")
                {
                    if (TxtDisPer.Text != "")
                    {
                        Double DisPer = Convert.ToDouble(TxtDisPer.Text);
                        Double DisAmt = DisPer * ((Convert.ToDouble(txtgrandtotal.Text)) / 100);
                        TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                    }
                    if (TxtKKCessPer.Text != "")
                    {
                        Double KKCessPer = Convert.ToDouble(TxtKKCessPer.Text);
                        Double KKCessAmount = KKCessPer * ((Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text)) / 100);
                        TxtKKCessAmount.Text = STCOM.STRndFormatNo(KKCessAmount, 2).ToString();
                    }
                    
                    Double NetAmt, assevalue, BalanceAmount;
                    //NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt1.Text) + Convert.ToDouble(TxtShAmt1.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    NetAmt = (Convert.ToDouble(TxtTaxTotal.Text));
                    if (TxtKKCessAmount.Text != "")
                    {

                         NetAmt= Convert.ToDouble(TxtKKCessAmount.Text) + Convert.ToDouble(TxtTaxTotal.Text);
                         txtNetAmt.Text = NetAmt.ToString();
                    }
                    else
                    {
                        txtNetAmt.Text = NetAmt.ToString();
                    }
                    
                    assevalue = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text)) - Convert.ToDouble(TxtDisAmt.Text) + Convert.ToDouble(TxtKKCessAmount.Text);
                    TxtAsseValue.Text = assevalue.ToString();
                    txtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    if (NetAmt > 0)
                    {
                        TxtAmountInWord.Text = SW.SWAmtToWord(txtRndAmt.Text).ToString();
                    }
                }
            }
            else
            {
            
                TxtDisAmt.Text = "0.00";
                txtPackForAmt.Text = "0.00";
                //TxtHCessAmt.Text = "0.00";
                txtTaxAmt.Text = "0.00";
                //TxtCessAmt1.Text = "0.00";
                txtedamt.Text = "0.00";
                TxtSerTaxAmt.Text = "0.00";
                //TxtShAmt1.Text = "0.00";
                TxtAmorTotal.Text = "0.00";
                txtgrandtotal.Text = "0.00";
                txtNetAmt.Text = "0.00";
                txtRndAmt.Text = "0.00";
            }
        }

        private void txtPackFor_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != 13)
            //    {
            //        if (CmbOrderType.Text != "")
            //        {
            //            if (txtPackFor.Text != "")
            //            {
            //                if (SW.SWPercentChk(Convert.ToDouble(txtPackFor.Text)))
            //                {
            //                    txtPackFor.Text = "";
            //                    txtPackFor.Focus();
            //                }
            //            }
            //            CalculateNetTotal();
            //            SW.SWNumeric(Convert.ToString(txtPackFor.Text), e);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //            MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //            CmbOrderType.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtFreight.Text, e);
                CalculateNetTotal();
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
                CalTotal();
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPackForAmt_Validated(object sender, EventArgs e)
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

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (CmbOrderType.Text != "")
                //{
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                    FrmV.Show(this);
                }
                //}
                //else
                //{
                //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                //    CmbOrderType.Focus();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    //if (CmbOrderType.Text != "")
                    //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        FrmV.Show(this);
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                    //    CmbOrderType.Focus();
                    //    e.SuppressKeyPress = false;
                    //    e.Handled = true;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdCustEnquiry_Validated(object sender, EventArgs e)
        {
            try
            {


                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code == "SEZ")
                {


                }

                else
                {
                    SubTotal();
                }


               // SubTotal();
                //int currow1 = FlexGrdCustEnquiry.RowSel;
                //if (FlexGrdCustEnquiry.ColSel == 28)
                //{
                //    if (currow1 > 1)
                //    {
                //        if (SW.SWFlexGridCheckReaptedTwo(FlexGrdCustEnquiry, Convert.ToString(FlexGrdCustEnquiry[currow1, 1]), Convert.ToString(FlexGrdCustEnquiry[currow1, 28]), 1, 28))
                //        {

                //        }
                //        else
                //        {
                //            MessageBox.Show("This Part Already Exist", SW.strCompanyName);
                //            if ((FlexGrdCustEnquiry.Rows.Count - FlexGrdCustEnquiry.Rows.Fixed) == 1)
                //            {
                //                FlexGrdCustEnquiry.Rows.Count = FlexGrdCustEnquiry.Rows.Fixed;
                //                FlexGrdCustEnquiry.Rows.Count = 2;
                //            }
                //        }
                //    }
                //}
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void SubTotal()
        {
            check();
            Double _Rate, _Amount, _GridAmount, _TotAmt, _AmorQty, _AmorRate, _AmorAmount, _GridAmorAmount, _TotAmorAmount, _EDAmt, _GridEDAmt, _SalesTaxAmt,
            _GridSalesTaxAmt, _SerTaxAmt, _GridSerTaxAmt, _PackAmount, _GridPackAmt, TotEDAmt, TotSalesTaxAmt, TotSerTaxAmt, TotPackAmt, TotAmt, GridTotAmt;
            _EDAmt = 0; _GridEDAmt = 0; _SalesTaxAmt = 0; _GridSalesTaxAmt = 0; _SerTaxAmt = 0; _GridSerTaxAmt = 0; _PackAmount = 0; _GridPackAmt = 0;
            _TotAmt = 0;
            _TotAmorAmount = 0; TotEDAmt = 0; TotSalesTaxAmt = 0; TotSerTaxAmt = 0; TotPackAmt = 0; GridTotAmt = 0; TotAmt = 0; GridTotAmt = 0;
            Double _Qty = 0;
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                _AmorQty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 8]);
                _AmorRate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 9]);

                _Amount = Convert.ToDouble(_Qty * _Rate);
                FlexGrdCustEnquiry[i + 1, 7] =(Convert.ToDouble(_Amount));
                _GridAmount = (Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 7]));
                _TotAmt = _TotAmt + _GridAmount;

                _AmorAmount = Convert.ToDouble(_AmorQty * _AmorRate);
                FlexGrdCustEnquiry[i + 1, 10] = Convert.ToDouble(_AmorAmount);
                _GridAmorAmount = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);
                _TotAmorAmount = _TotAmorAmount + _GridAmorAmount;

           
            }
         
            TxtAmorTotal.Text = _TotAmorAmount.ToString();
            txtgrandtotal.Text = _TotAmt.ToString();
            CalculateNetTotal();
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

        private void FlexGrdCustEnquiry_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                //if ((FlexGrdCustEnquiry.MouseCol > 0) && (FlexGrdCustEnquiry.MouseRow > 0))
                //{
                //    if (FlexGrdCustEnquiry.ColSel == 34)
                //    {

                //        Callsearch("Category");
                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                //        FrmV.Show(this);
                        
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisPer_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                if (TxtDisPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDisPer.Text)))
                    {
                        TxtDisPer.Text = "";
                        TxtDisPer.Focus();
                    }
                }
                CalTotal();
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPackFor_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (txtPackFor.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(txtPackFor.Text)))
            //        {
            //            txtPackFor.Text = "";
            //            txtPackFor.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtEd_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (txtEd.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(txtEd.Text)))
            //        {
            //            txtEd.Text = "";
            //            txtEd.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCess_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (TxtCess.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(TxtCess.Text)))
            //        {
            //            TxtCess.Text = "";
            //            TxtCess.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtHCessPer_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (TxtHCessPer.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(TxtHCessPer.Text)))
            //        {
            //            TxtHCessPer.Text = "";
            //            TxtHCessPer.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtTax_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (txtTax.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(txtTax.Text)))
            //        {
            //            txtTax.Text = "";
            //            txtTax.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtFreight_Validating(object sender, CancelEventArgs e)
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

        private void TxtWoDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtWoDt);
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

        private void TxtCustOrderDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCustOrderDt);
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

        private void FlexGrdCustEnquiry_EnterCell(object sender, EventArgs e)
        {
            try
            {
                //if (FlexGrdCustEnquiry.ColSel == 3 || FlexGrdCustEnquiry.ColSel == 5 || FlexGrdCustEnquiry.ColSel == 6 || FlexGrdCustEnquiry.ColSel == 8)
                //{
                //SubTotal();
                //}

                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code == "SEZ")
                {
                    Double _Rate, _Amount, _Qty;
                    for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                    {
                        _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                        _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);


                        _Amount = Convert.ToDouble(_Qty * _Rate);
                        FlexGrdCustEnquiry[i + 1, 7] = (Convert.ToDouble(_Amount));



                        txtgrandtotal.Text = _Amount.ToString("0.00");

                        TxtSubtotalNew.Text = (Convert.ToString(_Amount));

                        TxtDisAmt.Text = "0.00";

                        TxtAmorTotal.Text = "0.00";

                        TxtAdditionalCharges.Text = "0.00";

                        TxtGstTotal.Text = "0.00";

                        TxtTaxTotal.Text = "0.00";

                        txtRndAmt.Text = "0.00";

                        TxtDisPer.Text = "0.00";
                        TxtAdvanceAmount.Text = "0.00";

                        txtPackForAmt.Text = "0.00";

                        txtFreight.Text = "0.00";

                        TxtBalanceAmount.Text = "0.00";
                    }

                }

                else
                {
                    SubTotal();
                }

                if (FlexGrdCustEnquiry.ColSel == 1)
                {
                    lblhelp1.Visible = true;
                }
                LblInsRow.Visible = true;
                if (FlexGrdCustEnquiry.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }


                
               // CalTotal();

                String Code1 = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code1 == "SEZ")
                {


                }

                else
                {
                    CalTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdCustEnquiry_BeforeEdit(object sender, RowColEventArgs e)
        {
        //    int CurRow = FlexGrdCustEnquiry.RowSel;

        //    for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count; i++)
        //    {
        //        if (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "")
        //        {
        //            if (e.Row == i & e.Col == 4)
        //            {
        //                e.Cancel = true;
        //            }
        //            if (e.Row == i & e.Col == 6)
        //            {
        //                e.Cancel = true;
        //            }
        //        }
        //        else
        //        {
        //            if (e.Row == i & e.Col == 7)
        //            {
        //                e.Cancel = true;
        //            }
        //            if (e.Row == i & e.Col == 10)
        //            {
        //                e.Cancel = true;
        //            }
        //            if (e.Row == i & e.Col == 12)
        //            {
        //                e.Cancel = true;
        //            }
        //            //if (e.Row == i & e.Col == 12)
        //            //{
        //            //    e.Cancel = true;
        //            //}
        //        }
        //        if (ChkOpen.Checked == true)
        //        {
        //            if (e.Row == i & e.Col == 4)
        //            {
        //                e.Cancel = true;
        //                //FlexGrdCustEnquiry[i, 4] = Color.LightGray;
        //                C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
        //                cc.BackColor = Color.LightGray;
        //                this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];

        //            }
        //        }
        //        else
        //        {
        //            if (e.Row == i & e.Col == 4)
        //            {
        //                e.Cancel = false;
        //                //FlexGrdCustEnquiry[i, 4] = Color.White;
        //                C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
        //                cc.BackColor = Color.White;
        //                this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];
        //            }
        //        }
        //        if (e.Row == i & e.Col == 7)
        //        {
        //            e.Cancel = true;
        //            //FlexGrdCustEnquiry[i, 4] = Color.LightGray;
        //            C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
        //            cc.BackColor = Color.LightGray;
        //            this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];
        //        }
        //    }
        }


        private void TxtDisPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != 13)
                {
                    if (CmbOrderType.Text != "")
                    {
                        if (TxtDisPer.Text != "")
                        {
                            if (SW.SWPercentChk(Convert.ToDouble(TxtDisPer.Text)))
                            {
                                TxtDisPer.Text = "";
                                TxtDisPer.Focus();
                            }
                        }
                        CalTotal();
                        CalculateNetTotal();
                        SW.SWNumeric(Convert.ToString(TxtDisPer.Text), e);
                    }
                    else
                    {
                        e.Handled = true;
                        MessageBox.Show("Select the PO Type", SW.strCompanyName);
                        CmbOrderType.Focus();
                    }
                }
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

        private void txtPackForAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtEd_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != 13)
            //    {
            //        if (CmbOrderType.Text != "")
            //        {
            //            if (txtEd.Text != "")
            //            {
            //                if (SW.SWPercentChk(Convert.ToDouble(txtEd.Text)))
            //                {
            //                    txtEd.Text = "";
            //                    txtEd.Focus();
            //                }
            //            }
            //            CalculateNetTotal();
            //            SW.SWNumeric(Convert.ToString(txtEd.Text), e);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //            MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //            CmbOrderType.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtedamt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCess_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != 13)
            //    {
            //        if (CmbOrderType.Text != "")
            //        {
            //            if (TxtCess.Text != "")
            //            {
            //                if (SW.SWPercentChk(Convert.ToDouble(TxtCess.Text)))
            //                {
            //                    TxtCess.Text = "";
            //                    TxtCess.Focus();
            //                }
            //            }
            //            CalculateNetTotal();
            //            SW.SWNumeric(Convert.ToString(TxtCess.Text), e);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //            MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //            CmbOrderType.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtHCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtHCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != 13)
            //    {
            //        if (CmbOrderType.Text != "")
            //        {
            //            if (TxtHCessPer.Text != "")
            //            {
            //                if (SW.SWPercentChk(Convert.ToDouble(TxtHCessPer.Text)))
            //                {
            //                    TxtHCessPer.Text = "";
            //                    TxtHCessPer.Focus();
            //                }
            //            }
            //            CalculateNetTotal();
            //            SW.SWNumeric(Convert.ToString(TxtHCessPer.Text), e);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //            MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //            CmbOrderType.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != 13)
            //    {
            //        if (CmbOrderType.Text != "")
            //        {
            //            if (cboTaxType.Text != "")
            //            {
            //                if (txtTax.Text != "")
            //                {
            //                    if (SW.SWPercentChk(Convert.ToDouble(txtTax.Text)))
            //                    {
            //                        txtTax.Text = "";
            //                        txtTax.Focus();
            //                    }
            //                }
            //                CalculateNetTotal();
            //                SW.SWNumeric(Convert.ToString(txtTax.Text), e);
            //            }
            //            else
            //            {
            //                e.Handled = true;
            //                MessageBox.Show("Select the Tax Type", SW.strCompanyName);
            //                cboTaxType.Focus();
            //            }
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //            MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //            CmbOrderType.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtWoDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
        private void CodeGenSchedule()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNosch = SW.SWGetMaxCode("Tbl_SchMonthHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TmpIncsch = Convert.ToString(String.Format("{0:D5}", _intIncNosch));
            
            }

        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1106");
            if (Approval != "")
            {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert1 = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com1 = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;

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
            //for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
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
            DRow1["docType"] = "1106";
            DRow1["docNo"] = com1.ToString();
            DRow1["docValue"] = txtNetAmt.Text;
            DRow1["reqDateTime"] = "";
            DRow1["remarks"] = "";
            DRow1["isApproved"] = ChkApproved;
            DRow1["apprDateTime"] = "";
            DRow1["markAsNextLevelApproval"] = "";
            string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1106");
            DRow1["ID"] = apprNotificationIDVal;
            DRow1["CC"] = "";
            // 1102 - as Supplier PO in C011 Param Details Table
            DRow1["C011_ID"] = "1106";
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

                //DtData.Rows.Clear();
                FlexGrdCustEnquiry.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer WorkOrder GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbOrderType.Focus();
                //ChkSchedule.Checked = true;
                //ChkSchedule.Enabled = false;
                ChkSchedule.Enabled = true;
                ChkRev.Visible = false;
                TxtboxClear();
                FillGrid("FillGrid");
                FlexGrdCustEnquiry.Rows.Count = 2;
                TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //label36.Visible = false;
                //TxtPOValidtill.Visible = false;
                //dateTimePicker2.Visible = false;
                //label35.Visible = false;
                ChkCancel.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                CmbSalesType.SelectedIndex = -1;
                CmbContractType.SelectedIndex = -1;
                CmbOrderType.Enabled = true;
                CmbBussiness.SelectedIndex = -1;

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
            }
            else
            {
                 StrAction = "Update";
                 //DataTable MainPart = new DataTable();
                 //// 1002 is C011_ParamDetails - C010_ParamId - Approval Status
                 //MainPart = BL.SelectAppSetup("", "Load2", 1002);
                 //if (MainPart.Rows.Count > 0)
                 //{
                 //    cmbApprovalStatus.DataSource = MainPart;
                 //    cmbApprovalStatus.ValueMember = "paramDtlID";
                 //    cmbApprovalStatus.DisplayMember = "displayValue";
                 //}
                 CmbStatus.Text = "Approved";
                InsertTable(StrAction);
            }
        }

        private void InsertTable(string Type)
        {

            if (StrAction == "Save")
            {
                CodeGen();
            }
            string com;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataTable DtAllocateAdditional = new DataTable();
            DataTable DtDataAdditional = new DataTable();

            DataTable DtAllocateTerms = new DataTable();
            DataTable DtDataTerms = new DataTable();
            DataTable DtDataSch = new DataTable();


            DataTable DtAllocateCertificate = new DataTable();
            DataTable DtDataCertificate = new DataTable();

            DataTable DtAllocateTesting = new DataTable();
            DataTable DtDataTesting = new DataTable();

            DataTable DtAllocateDoc = new DataTable();
            DataTable DtDataDoc = new DataTable();

            com = TxtLocationCode.Text + txtWoNo.Text;
            if (StrAction == "Update")
            {
                if (ChkRev.Checked == true)
                {
                    RevGen();
                }
                else
                {
                    com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                }
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("ExciseDutyPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("ExciseDutyAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("SalesTaxType", typeof(string)));
            DtData.Columns.Add(new DataColumn("SalesTaxPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("SalesTaxAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("ServiceTaxPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("ServiceTaxAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("TaxTotal", typeof(double)));
            DtData.Columns.Add(new DataColumn("PackPerQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("PackAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("ForwardingPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("ForwardingAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("TariffCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
            DtData.Columns.Add(new DataColumn("SBCessPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("SBCessAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("CustomerRevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustQuotPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SalesType", typeof(string)));

            Approveditem = "";
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                FlexGrdCustEnquiry[i + 1, 31] = Convert.ToString(com);
                DRow["WoNo"] = FlexGrdCustEnquiry[i + 1, 31];
                DRow["PartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                DRow["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
                DRow["CustPartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 3]);
                DRow["Qty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                DRow["UOM"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]);
                DRow["Rate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                DRow["Amount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 7]);
                DRow["AmorQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 8]);
                DRow["AmorRate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 9]);
                DRow["AmorAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);

                DRow["DiscountPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 11]);
                DRow["DiscountAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 12]);

                DRow["ExciseDutyPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 14]);
                DRow["ExciseDutyAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 15]);
                DRow["SalesTaxType"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]);

                DRow["SalesTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 16]);
                DRow["SalesTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 17]);
                DRow["ServiceTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 18]);
                DRow["ServiceTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 19]);
                DRow["SBCessPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 20]);
                DRow["SBCessAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 21]);
                DRow["PackPerQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]);
                DRow["PackAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 23]);
                DRow["ForwardingPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]);
                DRow["ForwardingAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 25]);
                DRow["TaxTotal"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 26]);
                DRow["TariffCode"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 27]);
                DRow["CustomerRevNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 28]);
                DRow["Remarks"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 29]);
                DRow["PoLineNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 30]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 33]);
                DRow["Category"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 34]);
                DRow["Type"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 35]);
                DRow["CustQuotPartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 38]);
                DRow["SalesType"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 39]);
                DRow["EntryDatetime"] = SW.SWDateNow();
                Approveditem = Approveditem + "Item " + " " + Convert.ToInt16(i + 1) + ":" + " " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]) + "  " + "----> " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DataRow DRowAdditional = null;
            DtDataAdditional.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtDataAdditional.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtDataAdditional.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("TaxPer", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("CGSTPer", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
            DtDataAdditional.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("SGSTAmount", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("IGSTAmount", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("TotalAmount", typeof(double)));
            DtDataAdditional.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtDataAdditional.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtDataAdditional.Columns.Add(new DataColumn("UserId", typeof(string)));

            for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
            {
                DRowAdditional = DtDataAdditional.NewRow();
                DRowAdditional["PartNo"] = Convert.ToString(FlexAdditionalCharges[i + 1, 2]);
                DRowAdditional["Qty"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 4]);
                DRowAdditional["UOM"] = Convert.ToString(FlexAdditionalCharges[i + 1, 5]);
                DRowAdditional["Rate"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 6]);
                DRowAdditional["Amount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 7]);
                DRowAdditional["TaxPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                DRowAdditional["CGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 10]);
                DRowAdditional["CGSTAmount"] = Convert.ToString(FlexAdditionalCharges[i + 1, 11]);
                DRowAdditional["SGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 12]);
                DRowAdditional["SGSTAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 13]);
                DRowAdditional["IGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 14]);
                DRowAdditional["IGSTAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 15]);
                DRowAdditional["TotalAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 18]);
                DRowAdditional["Remarks"] = Convert.ToString(FlexAdditionalCharges[i + 1, 19]);
                DRowAdditional["SINO"] = Convert.ToInt32(i + 1);
                DRowAdditional["UserId"] = Convert.ToString(FlexAdditionalCharges[i + 1, 21]);
                DtDataAdditional.Rows.Add(DRowAdditional);
                DtAllocateAdditional = DtDataAdditional;

            }

            DataRow DRowTerms = null;
            DtDataTerms.Columns.Add(new DataColumn("TermsDetails", typeof(string)));
            DtDataTerms.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < FlxTerms.Rows.Count - 1; i++)
            {
                DRowTerms = DtDataTerms.NewRow();
                DRowTerms["TermsDetails"] = Convert.ToString(FlxTerms[i + 1, 1]);
                DRowTerms["SINo"] = Convert.ToInt32(i + 1);
                DtDataTerms.Rows.Add(DRowTerms);
                DtAllocateTerms = DtDataTerms;
            }

            DataRow DRowCertificate = null;
            DtDataCertificate.Columns.Add(new DataColumn("Description", typeof(string)));
            DtDataCertificate.Columns.Add(new DataColumn("Applicable", typeof(int)));
            DtDataCertificate.Columns.Add(new DataColumn("InspectionBy", typeof(string)));
            DtDataCertificate.Columns.Add(new DataColumn("PaidBy", typeof(string)));
            DtDataCertificate.Columns.Add(new DataColumn("Charges", typeof(string)));
            DtDataCertificate.Columns.Add(new DataColumn("SlNo", typeof(int)));
            for (int i = 0; i < FlxCertification.Rows.Count - 1; i++)
            {
                if (Convert.ToInt32(FlxCertification[i + 1, 2]) == 1)
                {
                    DRowCertificate = DtDataCertificate.NewRow();
                    DRowCertificate["Description"] = Convert.ToString(FlxCertification[i + 1, 1]);
                    DRowCertificate["Applicable"] = Convert.ToInt32(FlxCertification[i + 1, 2]);
                    DRowCertificate["InspectionBy"] = Convert.ToString(FlxCertification[i + 1, 3]);
                    DRowCertificate["PaidBy"] = Convert.ToString(FlxCertification[i + 1, 4]);
                    DRowCertificate["Charges"] = Convert.ToString(FlxCertification[i + 1, 5]);
                    DRowCertificate["SlNo"] = Convert.ToInt32(i + 1);
                    DtDataCertificate.Rows.Add(DRowCertificate);
                    DtAllocateCertificate = DtDataCertificate;
                }
            }

            DataRow DRowTesting = null;
            DtDataTesting.Columns.Add(new DataColumn("Description", typeof(string)));
            DtDataTesting.Columns.Add(new DataColumn("Applicable", typeof(int)));
            DtDataTesting.Columns.Add(new DataColumn("InspectionBy", typeof(string)));
            DtDataTesting.Columns.Add(new DataColumn("PaidBy", typeof(string)));
            DtDataTesting.Columns.Add(new DataColumn("Charges", typeof(string)));
            DtDataTesting.Columns.Add(new DataColumn("Value", typeof(string)));
            DtDataTesting.Columns.Add(new DataColumn("SlNo", typeof(int)));
            for (int i = 0; i < FlexTesting.Rows.Count - 1; i++)
            {
                if (Convert.ToInt32(FlexTesting[i + 1, 2]) == 1)
                {
                    DRowTesting = DtDataTesting.NewRow();
                    DRowTesting["Description"] = Convert.ToString(FlexTesting[i + 1, 1]);
                    DRowTesting["Applicable"] = Convert.ToInt32(FlexTesting[i + 1, 2]);
                    DRowTesting["InspectionBy"] = Convert.ToString(FlexTesting[i + 1, 3]);
                    DRowTesting["PaidBy"] = Convert.ToString(FlexTesting[i + 1, 4]);
                    DRowTesting["Charges"] = Convert.ToString(FlexTesting[i + 1, 5]);
                    DRowTesting["Value"] = Convert.ToString(FlexTesting[i + 1, 6]);
                    DRowTesting["SlNo"] = Convert.ToInt32(i + 1);
                    DtDataTesting.Rows.Add(DRowTesting);
                    DtAllocateTesting = DtDataTesting;
                }
            }

            DataRow DRowDoc = null;
            DtDataDoc.Columns.Add(new DataColumn("Document", typeof(string)));
            DtDataDoc.Columns.Add(new DataColumn("Applicable", typeof(int)));
            DtDataDoc.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < FlxDoc.Rows.Count - 1; i++)
            {
                if (Convert.ToInt32(FlxDoc[i + 1, 2]) == 1)
                {
                    DRowDoc = DtDataDoc.NewRow();
                    DRowDoc["Document"] = Convert.ToString(FlxDoc[i + 1, 1]);
                    DRowDoc["Applicable"] = Convert.ToInt32(FlxDoc[i + 1, 2]);
                    DRowDoc["SINo"] = Convert.ToInt32(i + 1);
                    DtDataDoc.Rows.Add(DRowDoc);
                    DtAllocateDoc = DtDataDoc;
                }
            }




            String sChkOpenFlag = ChkOpen.Checked == true ? sChkOpenFlag = "1" : sChkOpenFlag = "0";

            String sChkScheduleFlag = ChkSchedule.Checked == true ? sChkScheduleFlag = "1" : sChkScheduleFlag = "0";

            String Schkrevision = Convert.ToString(ChkRev);
            String Chkrevision;

            if (ChkRev.Checked == true)
            {
                Chkrevision = "1";
                TxtRevWoNo.Text = RefWoNo;
            }
            else
            {
                Chkrevision = "0";
                TxtRevWoNo.Text = com.ToString();
            }
            string Cncel = ChkCancel.Checked == true ? Cncel = "1" : Cncel = "0";
            String sChkRecFlag;
            if (ChkReceive.Checked == true)
            {
                sChkRecFlag = "1";
            }
            else
            {
                sChkRecFlag = "0";
            }
            string Scheduleno = "";
            string Schew = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
            if (Schew == "1")
            {
                Scheduleno = TxtLocationCode.Text + TmpIncsch + '/' + txtAccYear.Text;
            }
            else
            {
                Scheduleno = "";
            
            }

            DtInsert = BL.WorkOrderInsertGST(com.ToString(), TxtWoDt.Text, TxtIncMat.Text, txtAccYear.Text, TxtCustcode.Text, txtCustOrdNo.Text, TxtCustOrderDt.Text,
            TxtQuotNo.Text, TxtQuotDate.Text, CmbOrderType.Text, TxtDisPer.Text, TxtDisAmt.Text, txtPackForAmt.Text, txtedamt.Text,
            txtTaxAmt.Text, txtPayTerm.Text, txtModeDespatch.Text,
            txtDelivery.Text, txtFreight.Text, TxtAgainstForm.Text, txtgrandtotal.Text, txtNetAmt.Text, txtRndAmt.Text, txtRemarks.Text, sChkOpenFlag,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), TxtAmorEDPer.Text, TxtAmorEDAmount.Text,
            sChkScheduleFlag, TxtAdvanceAmount.Text, TxtBalanceAmount.Text, Type, DtAllocate, TxtAmountInWord.Text, TxtAsseValue.Text,
            TxtSerTaxAmt.Text, TxtAmorTotal.Text, CmbStatus.Text, TxtLocationCode.Text, TxtRevisionNo.Text,
            TxtRevisionDate.Text, TxtApprovedBy.Text, TxtTaxTotal.Text, Chkrevision, TxtRevWoNo.Text, TxtRevisionNo.Text, TxtRevRemarks.Text, TxtPOValidtill.Text,
            Cncel, TxtReason.Text, TxtSBCessAmt.Text, CmbContractType.Text, CmbSalesType.Text, SW.SWDateNow().ToString(), SWOT_MFG.MdlAuto.StrUserName, CmbBussiness.Text, TxtKKCessPer.Text, TxtKKCessAmount.Text,
            cmbType.Text, txtCurrencyCode.Text, txtCurrencyValue.Text, sChkRecFlag, DtAllocateAdditional, DtAllocateTerms, DtAllocateCertificate, DtAllocateTesting,
            DtAllocateUpload, DtAllocate4, TxtFilePath.Text, Scheduleno, DtAllocateDoc, CmbQap.Text, CmbdrwAp.Text, textBox12.Text);



            string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
            if (Sch == "1")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    CodeGenSchedule();
                }
                DataTable DtInsertSch = new DataTable();

                string comSch = TxtLocationCode.Text + TmpIncsch + '/' + txtAccYear.Text;
                DataRow DRowSch = null;
                DtDataSch.Columns.Add(new DataColumn("MonthSchNo", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("CustOrderNo", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("RevisedQty", typeof(double)));
                DtDataSch.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtDataSch.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtDataSch.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("UserId", typeof(string)));
                DtDataSch.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));

                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                {
                    DRowSch = DtDataSch.NewRow();
                    DRowSch["MonthSchNo"] = Convert.ToString(comSch);
                    DRowSch["WoNo"] = Convert.ToString(com);
                    DRowSch["CustOrderNo"] = "";
                    DRowSch["PartCode"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                    DRowSch["RevisedQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                    DRowSch["ScheduleQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                    DRowSch["UOM"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]);
                    DRowSch["Remarks"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 29]);
                    DRowSch["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);

                    DRowSch["PoLineNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 30]);

                    DRowSch["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRowSch["EntryDatetime"] = SW.SWDateNow();
                    DRowSch["SINo"] = Convert.ToInt32(i + 1);
                    DtDataSch.Rows.Add(DRowSch);
                    DtAllocateSch = DtDataSch;
                }
                DtAllocate1 = DtData1;
                if (DtAllocate1.Rows.Count > 0)
                {
                    DtInsert = BL.MonthlySchedule(comSch.ToString(), txtAccYear.Text, TxtWoDt.Text, TxtCustcode.Text, TxtCustName.Text, "", TxtWoDt.Text,
                   "", "", "", "", "", txtRemarks.Text,
                    TmpIncsch, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocateSch, DtAllocate1, CmbStatus.Text,
                    TxtLocationCode.Text, TxtApprovedBy.Text, MdlAuto.StrUserName, "", "", "");
                }
            }



            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Approved Successfully");
                }

                PreparedByEmail = "";
                ApprovedByEmail = "";
                if (TxtpreparedBy.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtpreparedBy.Text);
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
                if (StrAction == "Save")
                {
                    string Autoreview = SW.SWGet_Name("AutoReview", "Tbl_salessettingscreen", "1", "1");
                    if (Autoreview == "1")
                    {
                        this.Refresh();
                        this.Close();
                        String WoNo = Convert.ToString(com);
                        FrmContactReview ContactReview = new FrmContactReview(WoNo);
                        ContactReview.TopLevel = true;
                        ContactReview.Dock = DockStyle.None;
                        ContactReview.StartPosition = FormStartPosition.CenterScreen;
                        ContactReview.Location = new Point(1, 0);
                        //ContactReview.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Height) - Convert.ToInt32(ContactReview.Height)) / 2), 0);
                        ContactReview.WindowState = FormWindowState.Maximized;
                        //ContactReview.Height = Convert.ToInt32(splitContainer1.ClientSize.Height);
                        ContactReview.Show();
                        ContactReview.BringToFront();

                    }
                }

                if ((BtnSubmit.Text == "&Update") && (ChkRev.Checked == false))
                {
                    if (CmbStatus.Text != "Pending")
                    {
                        this.Refresh();
                        this.Close();
                        WorkOrderAmendment_Approval WorkOrderAmdApp = new WorkOrderAmendment_Approval();
                        WorkOrderAmdApp.Dock = DockStyle.None;
                        WorkOrderAmdApp.Location = new Point(1, 0);
                        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                        WorkOrderAmdApp.BringToFront();
                        WorkOrderAmdApp.Show();

                    }
                }
                if (StrAction == "Update" && CmbStatus.Text == "Approved")
                {
                    SW.SWFormButtonStatus(this, "Exit");
                }
                DtData.Rows.Clear();
                DtDataDoc.Rows.Clear();
                FlexGrdCustEnquiry.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbOrderType.Focus();
                //ChkSchedule.Checked = true;
                //ChkSchedule.Enabled = false;
                ChkSchedule.Enabled = true;
                ChkRev.Visible = false;
                TxtboxClear();
                FillGrid("FillGrid");
                FlexGrdCustEnquiry.Rows.Count = 2;
                TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //label36.Visible = false;
                //TxtPOValidtill.Visible = false;
                //dateTimePicker2.Visible = false;
                //label35.Visible = false;
                ChkCancel.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                CmbSalesType.SelectedIndex = -1;
                CmbContractType.SelectedIndex = -1;
                CmbOrderType.Enabled = true;
                CmbBussiness.SelectedIndex = -1;
                cmbType.SelectedIndex = -1;
                GrdTax.Rows.Count = 1;
                GrdTax.Rows.Count = 2;

                FlexAdditionalCharges.Rows.Count = 1;
                FlexAdditionalCharges.Rows.Count = 2;
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
                FlexUpload.Rows.Count = 1;
                FlexUpload.Rows.Count = 2;
                FlxDoc.Rows.Count = 1;
                FlxDoc.Rows.Count = 2;

                FlxCertification.Rows.Count = 1;
                FlxCertification.Rows.Count = 2;
                FlexTesting.Rows.Count = 1;
                FlexTesting.Rows.Count = 2;
                FlexSpecification.Rows.Count = 1;
                FlexSpecification.Rows.Count = 2;
                DtDataAdditional.Rows.Clear();
                DtDataCertificate.Rows.Clear();
                DtDataTerms.Rows.Clear();
                DtDataTesting.Rows.Clear();
                DtDataUpload.Rows.Clear();
                DtData4.Rows.Clear();
                DtData1.Rows.Clear();
                DtDataSch.Rows.Clear();
                CmbOrderType.Enabled = true;
                CmbStatus.Enabled = true;
                CmbdrwAp.SelectedIndex = -1;
                CmbQap.SelectedIndex = -1;


            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        
        //  private void AutoInsertTable(string Type)
        //{
        //    if (StrAction == "Save")
        //    {
        //        CodeGen();
        //    }
        //    string com;
        //    DataTable DtInsert = new DataTable();
        //    DataTable DtData = new DataTable();
        //    DataTable DtAllocate = new DataTable();
        //    com = TxtLocationCode.Text + txtWoNo.Text;
        //    if (StrAction == "Update")
        //    {
        //        if (ChkRev.Checked == true)
        //        {
        //            RevGen();
        //        }
        //        else
        //        {
        //            com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
        //        }
        //    }
        //    DataRow DRow = null;
        //    DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("CustPartNo", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("AmorQty", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("AmorRate", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("AmorAmount", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ExciseDutyPer", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ExciseDutyAmt", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("SalesTaxType", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("SalesTaxPer", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("SalesTaxAmt", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ServiceTaxPer", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ServiceTaxAmt", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("TaxTotal", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("PackPerQty", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("PackAmount", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ForwardingPer", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("ForwardingAmt", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("TariffCode", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
        //    DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
        //    DtData.Columns.Add(new DataColumn("SBCessPer", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("SBCessAmt", typeof(double)));
        //    DtData.Columns.Add(new DataColumn("CustomerRevNo", typeof(String)));
        //    DtData.Columns.Add(new DataColumn("PoLineNo", typeof(String)));
        //    Approveditem = "";
        //    for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
        //    {
        //        DRow = DtData.NewRow();
        //        FlexGrdCustEnquiry[i + 1, 27] = Convert.ToString(com);
        //        DRow["WoNo"] = FlexGrdCustEnquiry[i + 1, 27];
        //        DRow["PartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
        //        DRow["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
        //        DRow["CustPartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 3]);
        //        DRow["Qty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
        //        DRow["UOM"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]);
        //        DRow["Rate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
        //        DRow["Amount"] =Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 7]);
        //        DRow["AmorQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 8]);
        //        DRow["AmorRate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 9]);
        //        DRow["AmorAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);

        //        DRow["ExciseDutyPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 12]);
        //        DRow["ExciseDutyAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 13]);
        //        DRow["SalesTaxType"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 11]);

        //        DRow["SalesTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 14]);
        //        DRow["SalesTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 15]);
        //        DRow["ServiceTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 16]);
        //        DRow["ServiceTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 17]);
        //        DRow["SBCessPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 18]);
        //        DRow["SBCessAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 19]);
        //        DRow["PackPerQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 20]);
        //        DRow["PackAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 21]);
        //        DRow["ForwardingPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]);
        //        DRow["ForwardingAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 23]);
        //        DRow["TaxTotal"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]);
        //        DRow["TariffCode"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 25]);
        //        DRow["CustomerRevNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 26]);
        //        DRow["Remarks"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 27]);
        //        DRow["PoLineNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 28]);
        //        DRow["SINO"] = Convert.ToInt32(i + 1);
        //        DRow["UserId"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 31]);
        //        DRow["EntryDatetime"] = SW.SWDateNow();
        //        Approveditem = Approveditem + "Item " + " " + Convert.ToInt16(i + 1) + ":" + " " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]) + "  " + "----> " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]) + Environment.NewLine;
        //        DtData.Rows.Add(DRow);
        //        DtAllocate = DtData;
        //    }
        //    String sChkOpenFlag = ChkOpen.Checked == true ? sChkOpenFlag = "1" : sChkOpenFlag = "0";

        //    String sChkScheduleFlag = ChkSchedule.Checked == true ? sChkScheduleFlag = "1" : sChkScheduleFlag = "0";
         
        //    String Schkrevision = Convert.ToString(ChkRev);
        //    String Chkrevision;

        //    if (ChkRev.Checked == true)
        //    {
        //        Chkrevision = "1";
        //        TxtRevWoNo.Text = RefWoNo;
        //    }
        //    else
        //    {
        //        Chkrevision = "0";
        //        TxtRevWoNo.Text = com.ToString();
        //    }
        //    string Cncel= ChkCancel.Checked==true ?Cncel="1":Cncel="0" ;
        //    String sChkRecFlag;
        //    if (ChkReceive.Checked == true)
        //    {
        //        sChkRecFlag = "1";
        //    }
        //    else
        //    {
        //        sChkRecFlag = "0";
        //    }
        //    if (FlexGrdCustEnquiry.Rows.Count - 1 > 0 && DtData.Rows.Count >0)
        //    {
        //        DtInsert = BL.WorkOrderInsertGST(com.ToString(), TxtWoDt.Text, TxtIncMat.Text, txtAccYear.Text, TxtCustcode.Text, txtCustOrdNo.Text, TxtCustOrderDt.Text,
        //        TxtQuotNo.Text, TxtQuotDate.Text, CmbOrderType.Text, TxtDisPer.Text, TxtDisAmt.Text, txtPackForAmt.Text, txtedamt.Text,
        //        txtTaxAmt.Text, txtPayTerm.Text, txtModeDespatch.Text,
        //        txtDelivery.Text, txtFreight.Text, TxtAgainstForm.Text, txtgrandtotal.Text, txtNetAmt.Text, txtRndAmt.Text, txtRemarks.Text, sChkOpenFlag,
        //        SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), TxtAmorEDPer.Text, TxtAmorEDAmount.Text,
        //        sChkScheduleFlag, TxtAdvanceAmount.Text, TxtBalanceAmount.Text, Type, DtAllocate, TxtAmountInWord.Text, TxtAsseValue.Text,
        //        TxtSerTaxAmt.Text, TxtAmorTotal.Text, CmbStatus.Text, TxtLocationCode.Text, TxtRevisionNo.Text,
        //        TxtRevisionDate.Text, TxtApprovedBy.Text, TxtTaxTotal.Text, Chkrevision, TxtRevWoNo.Text, TxtRevisionNo.Text, TxtRevRemarks.Text, TxtPOValidtill.Text,
        //        Cncel, TxtReason.Text, TxtSBCessAmt.Text, CmbContractType.Text, CmbSalesType.Text, SW.SWDateNow().ToString(), SWOT_MFG.MdlAuto.StrUserName, CmbBussiness.Text, TxtKKCessPer.Text, TxtKKCessAmount.Text,
        //        cmbType.Text, txtCurrencyCode.Text, txtCurrencyValue.Text, sChkRecFlag,);

        //        ErrorResult = BL.checkErrorinDatatable(DtInsert);
        //        if (ErrorResult == "No Error" || ErrorResult == "No Records")
        //        {
        //            DtData.Rows.Clear();
        //            FlexGrdCustEnquiry.Rows.Count = 1;
        //            StrAction = "Save";
        //            GrdTax.Rows.Count = 1;
        //            GrdTax.Rows.Count = 2;
        //            FlexGrdCustEnquiry.Rows.Count = 2;

        //        }
        //        else
        //        {
        //            MessageBox.Show("Error Result :" + ErrorResult.ToString());
        //        }
        //    }
        //    else
        //    {
        //        MessageBox.Show("Excel  Data Mismatch ");
        //    }
        //}
        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Work Order is " + " " + status + "" + Environment.NewLine;
            string WorkOrderNo = Environment.NewLine + "Work Order No :" + " " + TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text + Environment.NewLine;
            string Customer = Environment.NewLine + "Customer Name :" + " " + TxtCustName.Text + "" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Marketing Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "WORK ORDER  APPROVAL ";
            mail.Body = Msg + WorkOrderNo + Customer + Msg1 + Environment.NewLine + Msg3;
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                int CurrentRow = FlexGrdCustEnquiry.Row;
                string Autoreview = "";
                switch (_strOpt)
                {
                    case "Location":
                        //  Autoreview = SW.SWGet_Name("AutoReview", "Tbl_salessettingscreen", "1", "1");
                        //if (Autoreview == "1")
                        //{
                        //    DataTable DT1 = new DataTable();
                        //    DT1 = BL.SelectWorkOrder("", "", "", "", "WorkorderPending", "", "", "", "", "", "");
                        //    if (DT1.Rows.Count > 0)
                        //    {

                        //        if (Convert.ToInt16(DT1.Rows[0]["count"].ToString())>0)
                        //        {
                        //            MessageBox.Show("Contract Review is Not Completed Previous work order");
                        //            return;
                        //        }

                        //    }

                        //}
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Customer":
                        // Autoreview = SW.SWGet_Name("AutoReview", "Tbl_salessettingscreen", "1", "1");
                        //if (Autoreview == "1")
                        //{
                        //    DataTable DT1 = new DataTable();
                        //    DT1 = BL.SelectWorkOrder("", "", "", "", "WorkorderPending", "", "", "", "", "", "");
                        //    if (DT1.Rows.Count > 0)
                        //    {

                        //        if (Convert.ToInt16(DT1.Rows[0]["count"].ToString())>0)
                        //        {
                        //            MessageBox.Show("Contract Review is Not Completed Previous work order");
                        //            return;
                        //        }

                        //    }

                        //}
                        SW.SWComSearch("MarketingCallsearch", "WOCUSTOMER", "Customer", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "GSTPER":
                        SW.SWComSearch("MarketingCallsearch", "GSTTAXSales", "GSTPER", "", "", "", "", "", "", "", "", "");
                        break;
                    case "CertificationList":
                        SW.SWComSearch("MarketingCallsearch", "CertificationList", "CertificationList", "", "", "", "", "", "", "", "", "");
                        break;
                    case "TestingList":
                        SW.SWComSearch("MarketingCallsearch", "TestingList", "TestingList", "", "", "", "", "", "", "", "", "");
                        break;
                    case "PARTENQUIRY":
                        SW.SWComSearch("MarketingCallsearch", "ServicePartWo", "PARTENQUIRY", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;
                    case "Category":
                        SW.SWComSearch("MarketingCallsearch", "Category", "Category", "", "", "", "", "", "", "", "", "");
                        break;
                    case "GSTPER1":
                           int currow = FlexGrdCustEnquiry.RowSel;
                        SW.SWComSearch("MarketingCallsearch", "GSTTAXSales", "GSTPER1", Convert.ToString(FlexGrdCustEnquiry[currow, 1]), "", "", "", "", "", "", "", "");
                        break;
                    case "Part":
                         DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["MappingCustomer"]) == "1")
                               {
                                   if (CmbSalesType.Text == "Discrete")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPARTDiscreteWithoutMapping", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                                   else if (CmbOrderType.Text == "Service")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOServicePART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                                   else
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPARTWithoutMapping", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                               }
                               else
                               {
                                   if (CmbSalesType.Text == "Discrete")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPARTDiscrete", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                                   else if (CmbOrderType.Text == "Service")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOServicePART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                                   else
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }

                                   String CustomerType;

                                   CustomerType = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);


                                   if (CustomerType == "SEZ")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPARTNew", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }

                               }
                           }
                           else
                           {
                               if (CmbSalesType.Text == "Discrete")
                               {
                                   SW.SWComSearch("MarketingCallsearch", "WOPARTDiscrete", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                               }
                               else if (CmbOrderType.Text == "Service")
                               {
                                   SW.SWComSearch("MarketingCallsearch", "WOServicePART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                               }
                               else
                               {
                                   String customertype = SW.SWGet_Name("customertype", "tbl_customerht", "CustomerCode", TxtCustcode.Text);

                                   if (customertype == "SEZ")
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPARTnew", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }

                                   else
                                   {
                                       SW.SWComSearch("MarketingCallsearch", "WOPART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                                   }
                               }
                           }
                
                       
                        break;
                    //case "Part1":
                    //    SW.SWComSearch("MarketingCallsearch", "WOPART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                    //    break;
                    case "CustQuot":
                        SW.SWComSearch("MarketingCallsearch", "WOQUOTATION", "CustQuot", SWOT_MFG.MdlAuto.StrAccYear, TxtCustcode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Tarrif":
                        SW.SWComSearch("MarketingCallsearch", "WOTARRIF", "Tarrif", SWOT_MFG.MdlAuto.StrAccYear, TxtCustcode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "WOFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustomerCode.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filterload":
                        SW.SWComSearch("MarketingCallsearch", "WOFILTERLOAD", "Filterload", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "WOFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSWoNo.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter3":
                        SW.SWComSearch("MarketingCallsearch", "WOFILTER3", "Filter3", MdlAuto.StrAccYear, TxtSWoNo.Text, TxtSCustomerCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "PrePare":
                        SW.SWComSearch("MarketingCallsearch", "PREPAREENQUIRY", "PrePare", "", "", "", "", "", "", "", "", "");
                        break;
                    case "TaxPer":
                        SW.SWComSearch("MarketingCallsearch", "WOTaxCode", "TaxPer", "", "", "", "", "", "", "", "", "");
                        break;
                    case "CustRevNo":
                        int a = FlexGrdCustEnquiry.RowSel;
                        string sql1 = SW.SWGet_Name("maincode", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[a, 1]));
                        SW.SWComSearch("MarketingCallsearch", "WOCustRevNo", "CustRevNo", sql1.ToString(), "", "", "", "", "", "", "", "");
                        break;

                    case "Currency":
                        
                      SW.SWComSearch("MarketingCallsearch", "WOCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                       
                        break;

                    //case "Currency":
                    //    CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                    //    if (CurrencyValue == "Yes")
                    //    {
                    //        SW.SWComSearch("MarketingCallsearch", "WOCURRENCYKI", "Currency", "", "", "", "", "", "", "", "", "");
                    //    }
                    //    else
                    //    {
                    //        SW.SWComSearch("MarketingCallsearch", "WOCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                    //    }
                    //    break;
                    case "Terms":
                        SW.SWComSearch("MarketingCallsearch", "Terms", "Terms", "", "", "", "", "", "", "", "", "");
                        break;
                        
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (CmbOrderType.Text != "")
                    //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                    //    CmbOrderType.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("CustQuot");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyChar);
                if (ascii == 8 || ascii == 46)
                {
                    TxtQuotNo.Clear();
                    TxtQuotDate.Clear();
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    return;
                }
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("CustQuot");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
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

        private void TxtQuotNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelpa.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelpa.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    TxtQuotNo.Clear();
                    TxtQuotDate.Clear();
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    return;
                }
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("CustQuot");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        FrmV.Show(this);
                    }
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Wo":
                        TxtSWoNo.Text = FrmViewNew.listvar;
                        break;

                    //case "Currency":
                    //    txtCurrencyCode.Text = FrmViewNew.listvar;
                    //    txtCurrencyName.Text = FrmViewNew.ListSubVar;
                    //    txtCurrencyValue.Focus();
                    //    break;

                    case "Currency":
                      
                        CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                        if (CurrencyValue == "Yes")
                        {
                            txtCurrencyCode.Text = FrmViewNew.listvar;
                            txtCurrencyName.Text = FrmViewNew.ListSubVar;
                            txtCurrencyValue.Text = FrmViewNew.ListSubVar1;
                            txtCurrencyValue.ReadOnly = true;
                        }
                        else
                        {
                            txtCurrencyCode.Text = FrmViewNew.listvar;
                            txtCurrencyName.Text = FrmViewNew.ListSubVar;
                            txtCurrencyValue.Focus();
                        }
                        break;
                    case "Category":
                        int CurRow = FlexGrdCustEnquiry.RowSel;
                        FlexGrdCustEnquiry[CurRow, 34] = FrmViewNew.listvar;
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        break;  
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text).ToUpper();
                        if (TxtCustcode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text).ToUpper();
                        }
                        TxtCustcode.Focus();
                        CodeGen();
                        break;
                    case "GSTPER":
                        FlexAdditionalCharges[FlexAdditionalCharges.RowSel, 9] = FrmViewNew.ListSubVar1;
                        break;
                    case "GSTPER1":
                        FlexGrdCustEnquiry[FlexGrdCustEnquiry.RowSel, 13] = FrmViewNew.ListSubVar1;
                        break;
                    case "PARTENQUIRY":
                        int RowCount1 = FlexAdditionalCharges.Rows.Count;
                        if ((FlexAdditionalCharges.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexAdditionalCharges, FrmViewNew.listvar, 1))
                            {
                                RowCount1 = FlexAdditionalCharges.Rows.Count;
                                FlexAdditionalCharges[RowCount1 - 1, 2] = FrmViewNew.listvar;
                                FlexAdditionalCharges[RowCount1 - 1, 3] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                        }
                        else
                        {
                            int selectRow1 = FlexAdditionalCharges.Row;
                            if (SW.SWFlexGridCheckReapted(FlexAdditionalCharges, FrmViewNew.listvar, 1))
                            {
                                FlexAdditionalCharges[selectRow1, 2] = FrmViewNew.listvar;
                                FlexAdditionalCharges[selectRow1, 3] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                        }
                        break;
                    case "CertificationList":
                        RowCount1 = FlxCertification.Rows.Count;
                        if ((FlxCertification.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlxCertification, FrmViewNew.ListSubVar, 1))
                            {
                                RowCount1 = FlxCertification.Rows.Count;
                                FlxCertification[RowCount1 - 1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxCertification);
                        }
                        else
                        {
                            int selectRow1 = FlxCertification.Row;
                            if (SW.SWFlexGridCheckReapted(FlxCertification, FrmViewNew.ListSubVar, 1))
                            {
                                FlxCertification[selectRow1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxCertification);
                        }
                        break;
                    case "Terms":
                        RowCount1 = FlxTerms.Rows.Count;
                        if ((FlxTerms.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlxTerms, FrmViewNew.listvar, 1))
                            {
                                RowCount1 = FlxTerms.Rows.Count;
                                FlxTerms[RowCount1 - 1, 1] = FrmViewNew.listvar;
                            }
                            else
                            {
                                MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxTerms);
                        }
                        else
                        {
                            int selectRow1 = FlxTerms.Row;
                            if (SW.SWFlexGridCheckReapted(FlxTerms, FrmViewNew.listvar, 1))
                            {
                                FlxTerms[selectRow1, 1] = FrmViewNew.listvar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxTerms);
                        }
                        break;
                    case "TestingList":
                        RowCount1 = FlexTesting.Rows.Count;
                        if ((FlexTesting.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexTesting, FrmViewNew.ListSubVar, 1))
                            {
                                RowCount1 = FlexTesting.Rows.Count;
                                FlexTesting[RowCount1 - 1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexTesting);
                        }
                        else
                        {
                            int selectRow1 = FlexTesting.Row;
                            if (SW.SWFlexGridCheckReapted(FlexTesting, FrmViewNew.ListSubVar, 1))
                            {
                                FlexTesting[selectRow1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexTesting);
                        }
                        break;
                    case "Customer":
                        TxtCustcode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                       // CmbBussiness.Text = FrmViewNew.ListSubVar1;

                        DataTable dtnew = BL.SelectWorkOrder("", FrmViewNew.listvar, "", "", "SelectBusinessVertical", "", "", "", "", "", "");

                        if (dtnew.Rows.Count > 0)
                        {
                            CmbBussiness.Items.Clear();
                            for (int i = 0; i < dtnew.Rows.Count; i++)
                            {
                                CmbBussiness.Items.Add(dtnew.Rows[i]["BusinessVerticalName"].ToString());
                            }
                            CmbBussiness.Text = dtnew.Rows[0]["BusinessVerticalName"].ToString();

                        }
                        txtPayTerm.Text = SW.SWGet_Name("CreditDay", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text).ToUpper();
                        }
                        if (TxtCustcode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text).ToUpper();
                        }
                        certificatetest();
                        //cboTaxType.Text = SW.SWGet_Name("TaxType", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        TxtQuotNo.Focus();
                        break;
                    case "Part":
                         CurRow = FlexGrdCustEnquiry.RowSel;
                        DataSet DS = new DataSet();
                        DS = BL.Salessettingscreen("Selecthd", "");
                      int row5 = DS.Tables[0].Rows.Count;
                      if (TxtQuotNo.Text != "")
                      {
                          if (row5 > 0 && Convert.ToString(DS.Tables[0].Rows[0]["PolineNo"]) == "Yes")
                          {
                              FlexGrdCustEnquiry[CurRow, 1] = FrmViewNew.listvar;
                              FlexGrdCustEnquiry[CurRow, 2] = FrmViewNew.ListSubVar;
                              FlexGrdCustEnquiry[CurRow, 3] = FrmViewNew.ListSubVar2;
                              // FlexGrdCustEnquiry[CurRow, 4] = "0.00";
                              //String Rate1 = SW.SWGet_NameTwo("Rate", "Tbl_CustItemDt", "CustomerCode", TxtCustcode.Text, "ItemCode", FrmViewNew.listvar);
                              //FlexGrdCustEnquiry[CurRow, 6] = Rate1;
                              FlexGrdCustEnquiry[CurRow, 5] = FrmViewNew.ListSubVar1;
                              FlexGrdCustEnquiry[CurRow, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                              FlexGrdCustEnquiry[CurRow, 8] = FrmViewNew.ListSubVar3;
                              FlexGrdCustEnquiry[CurRow, 9] = FrmViewNew.ListSubVar4;
                              FlexGrdCustEnquiry[CurRow, 13] = FrmViewNew.ListSubVar5;
                             
                              //FlexGrdCustEnquiry[CurRow, 16] = "0.00";
                              //FlexGrdCustEnquiry[CurRow, 18] = "0.00";
                          }
                          else
                          {
                              if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 1))
                              {
                                  // GrdflxSuppPrice.Rows.Add();
                                  FlexGrdCustEnquiry[CurRow, 1] = FrmViewNew.listvar;
                                  FlexGrdCustEnquiry[CurRow, 2] = FrmViewNew.ListSubVar;
                                  FlexGrdCustEnquiry[CurRow, 3] = FrmViewNew.ListSubVar2;
                                  //FlexGrdCustEnquiry[CurRow, 4] = "0.00";
                                  //String Rate1 = SW.SWGet_NameTwo("Rate", "Tbl_CustItemDt", "CustomerCode", TxtCustcode.Text, "ItemCode", FrmViewNew.listvar);
                                  //FlexGrdCustEnquiry[CurRow, 6] = Rate1;
                                  FlexGrdCustEnquiry[CurRow, 5] = FrmViewNew.ListSubVar1;
                                  FlexGrdCustEnquiry[CurRow, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                  FlexGrdCustEnquiry[CurRow, 8] = FrmViewNew.ListSubVar3;
                                  FlexGrdCustEnquiry[CurRow, 9] = FrmViewNew.ListSubVar4;
                                  FlexGrdCustEnquiry[CurRow, 13] = FrmViewNew.ListSubVar5;
                             
                                  //FlexGrdCustEnquiry[CurRow, 15] = "0.00";
                                  //FlexGrdCustEnquiry[CurRow, 16] = "0.00";
                                  //FlexGrdCustEnquiry[CurRow, 18] = "0.00";

                              }
                              else
                              {
                                  MessageBox.Show("This Part Already Exist", SW.strCompanyName);
                              }
                          }
                        
                      }
                      else
                      {
                          if (row5 > 0 && Convert.ToString(DS.Tables[0].Rows[0]["PolineNo"]) == "Yes")
                          {
                              FlexGrdCustEnquiry[CurRow, 1] = FrmViewNew.listvar;
                              FlexGrdCustEnquiry[CurRow, 2] = FrmViewNew.ListSubVar;
                              FlexGrdCustEnquiry[CurRow, 3] = FrmViewNew.ListSubVar2;
                              FlexGrdCustEnquiry[CurRow, 4] = "0.00";
                              String Rate1 = SW.SWGet_NameTwo("Rate", "Tbl_CustItemDt", "CustomerCode", TxtCustcode.Text, "ItemCode", FrmViewNew.listvar);
                              FlexGrdCustEnquiry[CurRow, 6] = Rate1;
                              FlexGrdCustEnquiry[CurRow, 5] = FrmViewNew.ListSubVar1;
                              FlexGrdCustEnquiry[CurRow, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                              FlexGrdCustEnquiry[CurRow, 8] = FrmViewNew.ListSubVar3;
                              FlexGrdCustEnquiry[CurRow, 9] = FrmViewNew.ListSubVar4;
                              FlexGrdCustEnquiry[CurRow, 13] = FrmViewNew.ListSubVar5;
                              FlexGrdCustEnquiry[CurRow, 15] = "0.00";
                              FlexGrdCustEnquiry[CurRow, 16] = "0.00";
                              FlexGrdCustEnquiry[CurRow, 18] = "0.00";
                              FlexGrdCustEnquiry[CurRow, 38] = FrmViewNew.listvar;
                              //FlexGrdCustEnquiry[CurRow, 15] = "0.00";
                          }
                          else
                          {
                              if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 1))
                              {
                                  // GrdflxSuppPrice.Rows.Add();
                                  FlexGrdCustEnquiry[CurRow, 1] = FrmViewNew.listvar;
                                  FlexGrdCustEnquiry[CurRow, 2] = FrmViewNew.ListSubVar;
                                  FlexGrdCustEnquiry[CurRow, 3] = FrmViewNew.ListSubVar2;
                                  FlexGrdCustEnquiry[CurRow, 4] = "0.00";
                                  String Rate1 = SW.SWGet_NameTwo("Rate", "Tbl_CustItemDt", "CustomerCode", TxtCustcode.Text, "ItemCode", FrmViewNew.listvar);
                                  FlexGrdCustEnquiry[CurRow, 6] = Rate1;
                                  FlexGrdCustEnquiry[CurRow, 5] = FrmViewNew.ListSubVar1;
                                  FlexGrdCustEnquiry[CurRow, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                  FlexGrdCustEnquiry[CurRow, 8] = FrmViewNew.ListSubVar3;
                                  FlexGrdCustEnquiry[CurRow, 9] = FrmViewNew.ListSubVar4;
                                  FlexGrdCustEnquiry[CurRow, 13] = FrmViewNew.ListSubVar5;
                                  FlexGrdCustEnquiry[CurRow, 15] = "0.00";
                                  FlexGrdCustEnquiry[CurRow, 16] = "0.00";
                                  FlexGrdCustEnquiry[CurRow, 18] = "0.00";
                                  FlexGrdCustEnquiry[CurRow, 38] = FrmViewNew.listvar;

                              }
                              else
                              {
                                  MessageBox.Show("This Part Already Exist", SW.strCompanyName);
                              }
                          }
                          DataTable DtUploadItem = new DataTable();
                          int rowItem;
                          DtUploadItem = BL.SelectWorkOrder("", FrmViewNew.listvar, "", "", "ItemUpload", "", "", "", "", "", "");
                          rowItem = DtUploadItem.Rows.Count;
                          FlexUpload.Rows.Count = 1;
                          if (rowItem > 0)
                          {
                              DtDataUpload = DtUploadItem.Copy();
                          }
                      }
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        break;
                    case "CustQuot":
                        TxtQuotNo.Text = FrmViewNew.listvar;
                        TxtQuotDate.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                        CmbOrderType.Text = SW.SWGet_Name("QuotationType", "Tbl_QuotationHd", "QuotationNo", FrmViewNew.listvar);
                         String S = SW.SWGet_Name("OrderType", "Tbl_QuotationHd", "QuotationNo", FrmViewNew.listvar);
                        
                             cmbType.Text = S;

                             if (S != "")
                             {
                                 CmbOrderType.Enabled = false;
                                 cmbType.Enabled = false;
                             }
                             else { CmbOrderType.Enabled = true; }
                     

                        if (S != "Domestic")
                        {
                            GrpCurrency.Visible = true;
                            txtCurrencyCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_QuotationHd", "QuotationNo", FrmViewNew.listvar);
                            txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_QuotationHd", "QuotationNo", FrmViewNew.listvar);
                        }
                        else
                        {
                            GrpCurrency.Visible = false;
                        }
                        DataTable dt = new DataTable();
                        dt = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquot", "", "", "", "", "", "");
                        int row = dt.Rows.Count;
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlexGrdCustEnquiry.Rows.Add();
                                String Itemcode = Convert.ToString(SW.SWGet_Name("ItemCode", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString()));
                                if (Itemcode == "")
                                {
                                    FlexGrdCustEnquiry[i + 1, 1] = "";
                                    FlexGrdCustEnquiry[i + 1, 2] = "";

                                }
                                else
                                {
                                    FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                                    FlexGrdCustEnquiry[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                                }
                                
                                FlexGrdCustEnquiry[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                                //if (ChkOpen.Checked == true)
                                //{
                                //    FlexGrdCustEnquiry[i + 1, 3] = 0.00;
                                //}
                                //else
                                //{
                                //    FlexGrdCustEnquiry[i + 1, 3] = dt.Rows[i]["Qty"].ToString();
                                //}
                                FlexGrdCustEnquiry[i + 1, 4] = dt.Rows[i]["Qty"].ToString();
                                FlexGrdCustEnquiry[i + 1, 5] = dt.Rows[i]["UOM"].ToString();
                                FlexGrdCustEnquiry[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                                FlexGrdCustEnquiry[i + 1, 34] = dt.Rows[i]["Category"].ToString();
                                FlexGrdCustEnquiry[i + 1, 35] = dt.Rows[i]["CategoryType"].ToString();
                                FlexGrdCustEnquiry[i + 1, 13] = dt.Rows[i]["TaxPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 15] = dt.Rows[i]["TaxType"].ToString();
                                FlexGrdCustEnquiry[i + 1, 16] = dt.Rows[i]["TaxPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 18] = dt.Rows[i]["SerTaxPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 22] = dt.Rows[i]["Packing"].ToString();
                                FlexGrdCustEnquiry[i + 1, 24] = dt.Rows[i]["Forwarding"].ToString();


                                FlexGrdCustEnquiry[i + 1, 38] = dt.Rows[i]["PartNo"].ToString();
                                FlexGrdCustEnquiry[i + 1, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[i, 1]));
                                Double _Qty, _Rate, _Amount;
                                _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                                _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                FlexGrdCustEnquiry[i + 1, 7] =(Convert.ToDouble(_Amount));
                            }
                        }
                        DataTable dtAdditional = new DataTable();
                        dtAdditional = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotAdditional", "", "", "", "", "", "");
                        row = dtAdditional.Rows.Count;
                        FlexAdditionalCharges.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlexAdditionalCharges.Rows.Add();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 2] = dtAdditional.Rows[i]["PartNo"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 3] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", dtAdditional.Rows[i]["PartNo"].ToString());
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 4] = dtAdditional.Rows[i]["Qty"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 5] = dtAdditional.Rows[i]["UOM"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 6] = dtAdditional.Rows[i]["Rate"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 7] = dtAdditional.Rows[i]["Amount"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 9] = dtAdditional.Rows[i]["TaxPer"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 10] = dtAdditional.Rows[i]["CGSTPer"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 11] = dtAdditional.Rows[i]["CGSTAmount"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 12] = dtAdditional.Rows[i]["SGSTPer"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 13] = dtAdditional.Rows[i]["SGSTAmount"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 14] = dtAdditional.Rows[i]["IGSTPer"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 15] = dtAdditional.Rows[i]["IGSTAmount"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 18] = dtAdditional.Rows[i]["TotalAmount"].ToString();
                                FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 19] = dtAdditional.Rows[i]["Remarks"].ToString();
                            }
                        }

                        DataTable dtTerms = new DataTable();
                        dtTerms = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotTerms", "", "", "", "", "", "");
                        row = dtTerms.Rows.Count;
                        FlxTerms.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlxTerms.Rows.Add();
                                FlxTerms[FlxTerms.Rows.Count - 1, 1] = dtTerms.Rows[i]["Terms"].ToString();
                            }
                            SW.SWRowHeaderNocomp(FlxTerms);
                        }
                        else
                        {
                            FlxTerms.Rows.Count = 1;
                            FlxTerms.Rows.Count = 2;
                        }
                        certificatetest();
                        DataTable DtUpload = new DataTable();
                        DtUpload = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotUpload", "", "", "", "", "", "");
                        row = DtUpload.Rows.Count;
                        FlexUpload.Rows.Count = 1;
                        if (row > 0)
                        {
                            DtDataUpload = DtUpload.Copy();
                        }
                        DataTable DtSpecification = new DataTable();
                        DtSpecification = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotSpec", "", "", "", "", "", "");
                        row = DtSpecification.Rows.Count;
                        FlexUpload.Rows.Count = 1;
                        if (row > 0)
                        {
                            DtData4 = DtSpecification.Copy();
                        }


                        DataTable DTDocument = new DataTable();
                        DTDocument = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotDocument", "", "", "", "", "", "");
                        row = DTDocument.Rows.Count;
                        FlxDoc.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlxDoc.Rows.Add();
                                FlxDoc[FlxDoc.Rows.Count - 1, 1] = Convert.ToString(DTDocument.Rows[i]["Document"]);
                                FlxDoc[FlxDoc.Rows.Count - 1, 2] = Convert.ToInt32(DTDocument.Rows[i]["Applicable"]);
                            }
                            SW.SWRowHeaderNocomp(FlxDoc);
                        }

                        SubTotal();
                        CalTotal();
                        CalculateNetTotal();
                        CmbOrderType.Focus();
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                        SW.SWRowHeaderNocomp(FlxTerms);
                        SW.SWRowHeaderNocomp(FlxCertification);
                        SW.SWRowHeaderNocomp(FlexTesting);
                        break;

                    case "Filter1":
                        TxtSWoNo.Text = FrmViewNew.listvar;
                        TxtSWoNo.ForeColor = Color.Black;
                        break;
                    case "Filterload":
                        TxtLoadWorkOrder.Text = FrmViewNew.listvar;
                        //TxtSWoNo.ForeColor = Color.Black;
                        break;
                    case "Filter2":
                        TxtSCustomerCode.Text = FrmViewNew.listvar;
                        TxtSCustomerCode.ForeColor = Color.Black;
                        break;
                    case "Filter3":
                        TxtSPartNo.Text = FrmViewNew.listvar;
                        TxtSPartNo.ForeColor = Color.Black;
                        break;
                    case "PrePare":
                        TxtApprovedBy.Text = FrmViewNew.ListSubVar;
                        TxtApprovedBy.ForeColor = Color.Black;
                        break;
                    case "TaxPer":
                        TxtKKCessPer.Text = FrmViewNew.listvar;
                        //TxtApprovedBy.ForeColor = Color.Black;
                        break;
                    case "CustRevNo":
                       int currow=FlexGrdCustEnquiry.RowSel;
                       string sql1 = SW.SWGet_Name("maincode", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[currow, 1]));
                       dt = BL.SelectItemDetails(sql1,"Custrev", "", "", "", "", "");
                       int row1 = dt.Rows.Count;
                       if (row1 > 0)
                       {
                           for (int i = 0; i < row1; i++)
                           {
                               if (FrmViewNew.listvar == dt.Rows[i]["RevNo"].ToString())
                               {
                                   FlexGrdCustEnquiry[currow, 28] = FrmViewNew.ListSubVar;
                               }
                               else
                               {
                                   MessageBox.Show("please select the Final revision", SW.strCompanyName);
                                   return;
                               }

                           }
                       }
                       FlexGrdCustEnquiry[currow, 28] = FrmViewNew.ListSubVar;
                      // SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                       break;
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void certificatetest()
        {
            int row = 0;
            DataTable DtCertificate = new DataTable();
            DtCertificate = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotCertification", "", "", "", "", "", "");
            row = DtCertificate.Rows.Count;
            FlxCertification.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxCertification.Rows.Add();
                    FlxCertification[FlxCertification.Rows.Count - 1, 1] = DtCertificate.Rows[i]["Description"].ToString();
                    FlxCertification[FlxCertification.Rows.Count - 1, 2] = Convert.ToInt32(DtCertificate.Rows[i]["Applicable"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 3] = Convert.ToString(DtCertificate.Rows[i]["InspectionBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 4] = Convert.ToString(DtCertificate.Rows[i]["PaidBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 5] = Convert.ToString(DtCertificate.Rows[i]["Charges"]);
                }
                SW.SWRowHeaderNocomp(FlxCertification);
            }

            DataTable DtTesting = new DataTable();
            DtTesting = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquotTesting", "", "", "", "", "", "");
            row = DtTesting.Rows.Count;
            FlexTesting.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexTesting.Rows.Add();
                    FlexTesting[FlexTesting.Rows.Count - 1, 1] = Convert.ToString(DtTesting.Rows[i]["Description"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 2] = Convert.ToInt32(DtTesting.Rows[i]["Applicable"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 3] = Convert.ToString(DtTesting.Rows[i]["InspectionBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 4] = Convert.ToString(DtTesting.Rows[i]["PaidBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 5] = Convert.ToString(DtTesting.Rows[i]["Charges"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 6] = Convert.ToString(DtTesting.Rows[i]["Value"]);
                }
                SW.SWRowHeaderNocomp(FlexTesting);
            }
        }
       
        private void TxtCustOrderDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls5, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrderDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtCustOrderDt.Text != "")
                {
                    if (TxtCustOrderDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtCustOrderDt.Text);
                        TxtCustOrderDt.Clear();
                        TxtCustOrderDt.Focus();
                    }
                    else if (TxtCustOrderDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Customer Order Date", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtCustOrderDt.Text), "Purchase Order Date") == false)
                        {
                            TxtCustOrderDt.Text = "";
                            TxtCustOrderDt.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP3, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtQuotDate);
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCustOrderDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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

        private void TxtCessPer1_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (CmbOrderType.Text != "")
            //    {
            //        if (TxtCessPer1.Text != "")
            //        {
            //            if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer1.Text)))
            //            {
            //                TxtCessPer1.Text = "";
            //                TxtCessPer1.Focus();
            //            }
            //        }
            //        CalculateNetTotal();
            //        SW.SWNumeric(Convert.ToString(TxtCessPer1.Text), e);
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //        MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //        CmbOrderType.Focus();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtserTaxPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (CmbOrderType.Text != "")
            //    {
            //        if (TxtserTaxPer.Text != "")
            //        {
            //            if (SW.SWPercentChk(Convert.ToDouble(TxtserTaxPer.Text)))
            //            {
            //                TxtserTaxPer.Text = "";
            //                TxtserTaxPer.Focus();
            //            }
            //        }
            //        CalculateNetTotal();
            //        SW.SWNumeric(Convert.ToString(TxtserTaxPer.Text), e);
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //        MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //        CmbOrderType.Focus();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtShPer1_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (CmbOrderType.Text != "")
            //    {
            //        if (TxtShPer1.Text != "")
            //        {
            //            if (SW.SWPercentChk(Convert.ToDouble(TxtShPer1.Text)))
            //            {
            //                TxtShPer1.Text = "";
            //                TxtShPer1.Focus();
            //            }
            //        }
            //        CalculateNetTotal();
            //        SW.SWNumeric(Convert.ToString(TxtShPer1.Text), e);
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //        MessageBox.Show("Select the PO Type", SW.strCompanyName);
            //        CmbOrderType.Focus();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtShAmt1_Validating(object sender, CancelEventArgs e)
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

        private void TxtCessAmt1_Validating(object sender, CancelEventArgs e)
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

        private void TxtSerTaxAmt_Validating(object sender, CancelEventArgs e)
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

        private void TxtShAmt1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCessAmt1_KeyPress(object sender, KeyPressEventArgs e)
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
        private void WaterMark()
        {
            TxtSWoNo.ForeColor = Color.LightGray;
            TxtSWoNo.Text = "Press F1 For Choose";
            this.TxtSWoNo.Leave += new System.EventHandler(this.TxtSWoNo_Leave);
            this.TxtSWoNo.Enter += new System.EventHandler(this.TxtSWoNo_Enter);

            TxtSCustomerCode.ForeColor = Color.LightGray;
            TxtSCustomerCode.Text = "Press F1 For Choose";
            this.TxtSCustomerCode.Leave += new System.EventHandler(this.TxtSCustomerCode_Leave);
            this.TxtSCustomerCode.Enter += new System.EventHandler(this.TxtSCustomerCode_Enter);

            TxtSPartNo.ForeColor = Color.LightGray;
            TxtSPartNo.Text = "Press F1 For Choose";
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);

        }

        private void WorkOrder_Load(object sender, EventArgs e)
        {

            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry); SW.SWRowHeaderNocomp(FlexEditWO);
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
            WaterMark();
            new FormBorderizer(this.Controls);
            // FillGrid("FillGrid");
            //CmbPageSize.SelectedIndex = 0;
            //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            // FillGrid("FillGrid1");
            //TxtPageNo.Text = "1";
            SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            //Rad
            //TxtPOValidtill.Enabled = false;
            //TxtCustOrderDt.Enabled = false;

            FlexGrdCustEnquiry.Cols[11].Editor = this.textBox1;
            FlexGrdCustEnquiry.Cols[14].Editor = this.textBox2;
            FlexGrdCustEnquiry.Cols[6].Editor = this.textBox3;
            FlexGrdCustEnquiry.Cols[4].Editor = this.textBox4;
            FlexGrdCustEnquiry.Cols[7].Editor = this.textBox5;
            FlexGrdCustEnquiry.Cols[9].Editor = this.textBox6;
            FlexGrdCustEnquiry.Cols[10].Editor = this.textBox7;
            FlexGrdCustEnquiry.Cols[16].Editor = this.textBox8;
            FlexGrdCustEnquiry.Cols[17].Editor = this.textBox9;
            FlexGrdCustEnquiry.Cols[20].Editor = this.textBox10;
            FlexGrdCustEnquiry.Cols[21].Editor = this.textBox11;
            FlexGrdCustEnquiry.Cols[22].Editor = this.TxtForwardingPer;

            FlexGrdCustEnquiry.Cols[35].Editor = this.CmpType;

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    CmbOrderType.Enabled = true;
            //}
            //else
            //{
            //    CmbOrderType.Enabled = false;
            //}
            if (MdlAuto.CompanyName == "Sri Ganeshraam Enterprises" || (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd"))
            {
                BtnAutoGen.Visible = true;
                TxtFilePath.Visible = true;
            }
            else
            {
                BtnAutoGen.Visible = false;
                TxtFilePath.Visible = false;
            }
            //ChkSchedule.Checked = true;
            //ChkSchedule.Enabled = false;
            ChkSchedule.Enabled = true;
            CmbStatus.Text = "Pending";
            DataSet DS = new DataSet();
            DS = BL.Salessettingscreen("Selecthd", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["MappingCustomer"]) == "1")
                {
                    FlexGrdCustEnquiry.Cols[3].AllowEditing = true;
                }
                else
                {
                    FlexGrdCustEnquiry.Cols[3].AllowEditing = false;
                }
            }
            else
            {
                FlexGrdCustEnquiry.Cols[3].AllowEditing = false;
            }
            //LblRevNo.Visible = false;
            //TxtRevisionNo.Visible = false;
            //label43.Visible = false;
            //TxtRevisionDate.Visible = false;
            ChkRev.Visible = false;
            TxtLocationCode.Focus();
            label36.Visible = true;
            TxtPOValidtill.Visible = true;
            dateTimePicker2.Visible = true;
            //label35.Visible = true;

            if (data != "1")
            {

                DtDataUpload.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("Path", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("CreatedDate", typeof(DateTime)));
                DtDataUpload.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
                DtDataUpload.Columns.Add(new DataColumn("SINo", typeof(int)));


                DtData4.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Category", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Specification", typeof(string)));
                DtData4.Columns.Add(new DataColumn("EnquirySpecification", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINo", typeof(string)));
            }
            cmbType.Enabled = true;

            string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
            if (Sch == "1")
            {
                ChkSchedule.Visible = false;
            }
            else
            {
                ChkSchedule.Visible = true;
            }
            DataTable dtnew1 = new DataTable();
             dtnew1 = BL.SelectWorkOrder("", "", "", "", "SelectBusinessVertical", "", "", "", "", "", "");

            if (dtnew1.Rows.Count > 0)
            {
                CmbBussiness.Items.Clear();
                for (int i = 0; i < dtnew1.Rows.Count; i++)
                {
                    CmbBussiness.Items.Add(dtnew1.Rows[i]["BusinessVerticalName"].ToString());
                }
            }

            CmbContractType.Text = "Purchase Order";

            CmbSalesType.Text = "Regular";

            CmbQap.Text = "Customer";

            CmbdrwAp.Text = "Customer";
        }


        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder("", "", "", "", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }
        private void FillGrid(string Event)
        {

            //FlexEditWO.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid")
            {
                dt = BL.SelectWorkOrder("", "", "", "", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            }
            if (Event == "Get")
            {
                dt = BL.SelectWorkOrder(TxtSWoNo.Text, "", TxtSCustomerCode.Text, TxtSPartNo.Text, "Get", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "", comboBox1.Text);
            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectWorkOrder(TxtSWoNo.Text, "", TxtSCustomerCode.Text, TxtSPartNo.Text, "FillGrid1", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text, "");
            }
            FillData(dt, Event);
        }

        private void FillData(DataTable Filldt, String Event)
        {
            //FlexEditWO.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {

                FlexEditWO.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexEditWO);
                FlexEditWO.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            }
            else
            {
                FlexEditWO.DataSource = Filldt;
                FlexEditWO.Refresh();
            }
                   /* FlexEditWO.Rows.Add();
                    if (Event == "FillGrid1")
                    {
                        FlexEditWO[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexEditWO[i + 1, 1] = Filldt.Rows[i]["WONo"].ToString();
                    FlexEditWO[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    FlexEditWO[i + 1, 3] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FlexEditWO[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    FlexEditWO[i + 1, 5] = Filldt.Rows[i]["ContractType"].ToString();
                    FlexEditWO[i + 1, 6] = Filldt.Rows[i]["SalesType"].ToString();
                    FlexEditWO[i + 1, 7] = Filldt.Rows[i]["Status"].ToString();

                }*/
            
            //if (Event != "FillGrid1")
            //{
            //    SW.SWRowHeaderNocomp(FlexEditWO);
            //}
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexEditWO.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show("Maximum pages are " + TotalPage + "");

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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexEditWO.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid1");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexEditWO.Rows.Count) > 2)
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

        private void WorkOrder_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtgrandtotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNetAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void ChkOpen_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkOpen.Checked == true)
                {
                    for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                    {
                        FlexGrdCustEnquiry[i + 1, 4] = "0.00";
                        //FlexGrdCustEnquiry[i + 1, 3] =textBox4.Text ;
                        textBox4.ReadOnly = true;
                    }
                    SubTotal();
                    ChkSchedule.Checked = true;
                    label36.Visible = true;
                    TxtPOValidtill.Visible = true;
                    dateTimePicker2.Visible = true;
                   // label35.Visible = true;
                    //TxtboxClear();
                    //txtCustOrdNo.Clear();
                    //TxtCustcode.Clear();
                    //TxtCustName.Clear();
                    //TxtCustOrderDt.Clear();
                    //TxtQuotNo.Clear();
                    //TxtQuotDate.Clear();
                    //TxtAsseValue.Clear();
                    //TxtBalanceAmount.Clear();
                    //TxtAdvanceAmount.Clear();
                    //txtPayTerm.Clear();
                    //TxtFreightCharges.Clear();
                    //TxtPackingCharges.Clear();
                    //TxtAmorEDPer.Clear();
                    //TxtAmorTotal.Clear();
                    //txtDelivery.Clear();
                    //txtFreight.Clear();
                    //txtRemarks.Clear();
                    //TxtAmountInWord.Clear();
                    //FlexGrdCustEnquiry.Rows.Count = 1;
                    //FlexGrdCustEnquiry.Rows.Count = 2;
                }
                else
                {
                    for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                    {
                        //FlexGrdCustEnquiry[i + 1, 3]= textBox4.Text;
                        textBox4.ReadOnly = false;
                    }
                    SubTotal();
                    //label36.Visible = false;
                    //TxtPOValidtill.Visible = false;
                    //dateTimePicker2.Visible = false;
                    //label35.Visible = false;
                    //TxtPOValidtill.Clear();
                    //ChkSchedule.Checked = false;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdCustEnquiry_SetupEditor(object sender, RowColEventArgs e)
        {
            FlexGrdCustEnquiry.Cols[13].Editor = this.textBox1;
            FlexGrdCustEnquiry.Cols[16].Editor = this.textBox2;
            FlexGrdCustEnquiry.Cols[6].Editor = this.textBox3;
            FlexGrdCustEnquiry.Cols[4].Editor = this.textBox4;
            FlexGrdCustEnquiry.Cols[7].Editor = this.textBox5;
            FlexGrdCustEnquiry.Cols[9].Editor = this.textBox6;
            FlexGrdCustEnquiry.Cols[10].Editor = this.textBox7;
            FlexGrdCustEnquiry.Cols[18].Editor = this.textBox8;
            FlexGrdCustEnquiry.Cols[19].Editor = this.textBox9;
            FlexGrdCustEnquiry.Cols[22].Editor = this.textBox10;
            FlexGrdCustEnquiry.Cols[23].Editor = this.textBox11;
            FlexGrdCustEnquiry.Cols[24].Editor = this.TxtForwardingPer;
            FlexGrdCustEnquiry.Cols[35].Editor = this.CmpType;
        }

        private void textBox3_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void txtedamt_Validated(object sender, EventArgs e)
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

        private void TxtCessAmt_Validated(object sender, EventArgs e)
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

        private void TxtHCessAmt_Validating(object sender, CancelEventArgs e)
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

        private void txtTaxAmt_Validating(object sender, CancelEventArgs e)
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

        private void TxtserTaxPer_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (TxtserTaxPer.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(TxtserTaxPer.Text)))
            //        {
            //            TxtserTaxPer.Text = "";
            //            TxtserTaxPer.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCessPer1_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (TxtCessPer1.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer1.Text)))
            //        {
            //            TxtCessPer1.Text = "";
            //            TxtCessPer1.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtShPer1_Validating(object sender, CancelEventArgs e)
        {
            //try
            //{
            //    if (TxtShPer1.Text != "")
            //    {
            //        if (SW.SWPercentChk(Convert.ToDouble(TxtShPer1.Text)))
            //        {
            //            TxtShPer1.Text = "";
            //            TxtShPer1.Focus();
            //        }
            //    }
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtCustOrdNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtCustOrdNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Tmpvar();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tmpvar()
        {
            String Tmpvar = "";
            Tmpvar = SW.SWGetTblFldExa("CustPoNo", "Tbl_CustPo1Hd", "CustomerCode", TxtCustcode.Text, "CustPoNo", txtCustOrdNo.Text, "PoType", CmbOrderType.Text, "AccYear", MdlAuto.StrAccYear, "", "");
            if (Tmpvar != "")
            {
                if (MessageBox.Show("This Customer Order No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                {
                    txtCustOrdNo.Clear();
                    txtCustOrdNo.Focus();
                }
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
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

        private void txtgrandtotal_KeyDown(object sender, KeyEventArgs e)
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

        private void txtNetAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void txtPackForAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void txtedamt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtHCessAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void txtTaxAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void WorkOrder_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
            e.Cancel = true;
            // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustOrderDt.Text != "")
                {
                    TxtWoDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.EntryDtChkGrt("Customer Po Date", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtCustOrderDt.Text), "Work Order Date") == false)
                    {
                        TxtCustOrderDt.Text = "";
                        TxtCustOrderDt.Focus();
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
            try
            {
                StrAction = "Cancel";
                if (BtnSubmit.Text == "&Approval")
                {
                    StrAction = "Exit";
                }
                if (SW.SWCallSave(this, StrAction))
                {
                    if (BtnSubmit.Text == "&Approval")
                    {
                        SW.SWCallSave(this, "EXIT");
                        SW.SWFormButtonStatus(this, "Exit");

                    }
                    SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    //CodeGen();
                    StrAction = "Save";
                    CmbOrderType.Focus();
                    //CmbOrderType.Enabled = true;
                     ChkSchedule.Checked = true;
                    //ChkSchedule.Enabled = false;
                    ChkSchedule.Enabled = true;
                    ChkRev.Visible = false;
                    TxtboxClear();
                    FlexGrdCustEnquiry.Rows.Count = 2;
                    FillGrid("FillGrid");
                    TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbStatus.Text = "Pending";
                    //label36.Visible = false;
                    //TxtPOValidtill.Visible = false;
                    //dateTimePicker2.Visible = false;
                    //label35.Visible = false;
                    ChkCancel.Visible = false;
                    LblReason.Visible = false;
                    TxtReason.Visible = false;
                    CmbSalesType.SelectedIndex = -1;
                    CmbContractType.SelectedIndex = -1;
                    CmbOrderType.Enabled = true;
                    CmbBussiness.SelectedIndex = -1;
                    GrdTax.Rows.Count = 1;
                    GrdTax.Rows.Count = 2;
                    FlxDoc.Rows.Count = 1;
                    FlxDoc.Rows.Count = 2;

                    FlexAdditionalCharges.Rows.Count = 1;
                    FlexAdditionalCharges.Rows.Count = 2;
                    FlxTerms.Rows.Count = 1;
                    FlxTerms.Rows.Count = 2;
                    FlexUpload.Rows.Count = 1;
                    FlexUpload.Rows.Count = 2;

                    FlxCertification.Rows.Count = 1;
                    FlxCertification.Rows.Count = 2;
                    FlexTesting.Rows.Count = 1;
                    FlexTesting.Rows.Count = 2;
                    FlexSpecification.Rows.Count = 1;
                    FlexSpecification.Rows.Count = 2;
                    DtDataUpload.Rows.Clear();
                    DtData4.Rows.Clear();
                    cmbType.Enabled = true;
                    DtData1.Rows.Clear();
                    CmbOrderType.Enabled = true;
                    CmbStatus.Enabled = true;
                    CmbdrwAp.SelectedIndex = -1;
                    CmbQap.SelectedIndex = -1;
                }
            }
            catch (Exception ex)

            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlCustomerWO_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlCustomerWO.SelectedTab.Text == "Edit")
                {
                    if (FlexGrdCustEnquiry.Rows.Count > 1)
                    {
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        ChkSchedule.Checked = true;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            //CmbOrderType.Enabled = true;
                            CmbStatus.Enabled = true;
                            ChkOpen.Enabled = true;
                        }
                        else
                        {
                            //CmbOrderType.Enabled = false;
                            CmbStatus.Enabled = true;
                            ChkOpen.Enabled = false;
                        }

                        //ChkSchedule.Checked = true;
                        //ChkSchedule.Enabled = false;
                        //ChkSchedule.Enabled = true;
                        FlexGrdCustEnquiry.Rows.Count = 2;
                    }
                    else
                    {
                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        ChkSchedule.Checked = true;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbOrderType.Enabled = true;
                            CmbStatus.Enabled = true;
                            TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            //LblRevNo.Visible = false;
                            //TxtRevisionNo.Visible = false;
                            //label43.Visible = false;
                            //TxtRevisionDate.Visible = false;
                            //dateTimePicker1.Visible = false;
                            //label42.Visible = false;
                            //label12.Visible = false;
                            //label33.Visible = false;
                            //TxtRevRemarks.Visible = false;
                        }

                        else
                        {
                            CmbOrderType.Enabled = false;
                            //CmbStatus.Enabled = false;
                            CmbStatus.Enabled = true;
                            //LblRevNo.Visible = true;
                            //TxtRevisionNo.Visible = true;
                            //label43.Visible = true;
                            //TxtRevisionDate.Visible = true;
                            //dateTimePicker1.Visible = true;
                            //label42.Visible = true;
                            //TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            //label12.Visible = true;
                            //label33.Visible = true;
                            //TxtRevRemarks.Visible = true;
                        }

                        // ChkSchedule.Checked = true;
                        //ChkSchedule.Enabled = false;
                        ChkSchedule.Enabled = true;
                    }
                }
                else
                {
                    //TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        ChkSchedule.Checked = true;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbOrderType.Enabled = true;
                        }
                        else
                        {
                            CmbOrderType.Enabled = false;
                        }
                        //ChkSchedule.Checked = true;
                        //ChkSchedule.Enabled = false;
                       // ChkSchedule.Enabled = true;
                        FlexGrdCustEnquiry.Rows.Count = 2;

                    }
                }
                //TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                if (txtCustOrdNo.Text != string.Empty && StrAction == "Save")
                {
                    if (SW.ChkRepeatDataFour("Tbl_CustPo1Hd", "CustPoNo", txtCustOrdNo.Text, "CustomerCode", TxtCustcode.Text, "PoType", CmbOrderType.Text, "AccYear", MdlAuto.StrAccYear) == false)
                    {
                        txtCustOrdNo.Text = "";
                        txtCustOrdNo.Focus();
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    CmbStatus.Text = "Pending";
                    //CodeGen();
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
                    if (CmbStatus.Visible == false)
                    {
                        if (CmbStatus.Text == "Not Approved")
                        {
                            CmbStatus.Text = "Pending";
                        }
                    }


                    if (ChkCancel.Checked == true)
                    {
                        if (TxtReason.Text == "")
                        {
                            MessageBox.Show("Enter the Reason");
                            return;
                        }
                    }
                    String S = SW.SWGet_Name("Cancel", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text);
                    if (S == "1")
                    {
                        MessageBox.Show("This WorkOrder  Already cancelled");
                        return;
                    }
                    string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                    if (ChkCancel.Checked == false)
                    {
                        if (Sch != "1")
                        {
                            if (SW.ChkReverseData("This Work Order No", "Tbl_SchMonthDt", "WoNo", Convert.ToString(TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text), "", "", "Monthly Schedule"))
                            {
                                if (SW.ChkReverseData("This Work Order No", "Tbl_WoAmdHd", "WoNo", Convert.ToString(TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text), "", "", "Work Order Amendment"))
                                {
                                    string Status = SW.SWGet_Name("Status", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text);
                                    if (Status == "Approved")
                                    {
                                        if (SW.ChkReverseData("This Work Order", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text, "", "", "Customer Work Order Approval"))
                                        {
                                            StrAction = "Update";
                                        }
                                        else
                                        {
                                            return;
                                        }
                                    }
                                }
                                else
                                {
                                    return;
                                }
                            }
                            else
                            {
                                return;
                            }
                        }
                        else
                        {
                            if (SW.ChkReverseData("This Work Order No", "Tbl_WoAmdHd", "WoNo", Convert.ToString(TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text), "", "", "Work Order Amendment"))
                            {
                                string Status = SW.SWGet_Name("Status", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text);
                                if (Status == "Approved")
                                {
                                    if (SW.ChkReverseData("This Work Order", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text, "", "", "Customer Work Order Approval"))
                                    {
                                        StrAction = "Update";
                                    }
                                    else
                                    {
                                        return;
                                    }
                                }
                            }
                            else
                            {
                                return;
                            }
                        }
                    }
                    else
                    {
                        StrAction = "Update";
                    }
                }
                if (BtnSubmit.Text == "&Approve")
                {
                    StrAction = "Approve";
                }
                if (ChkOpen.Checked == true)
                {
                    FlexGrdCustEnquiry.Tag = "SOOOSNOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    FlexGrdCustEnquiry.Tag = "SOONSNNOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                if (ChkOpen.Checked == true)
                {
                    if (TxtPOValidtill.Text == "")
                    {
                        MessageBox.Show("Please enter the POValid Till", SW.strCompanyName);
                        return;
                    }
                }
                if (ChkReceive.Checked == true)
                {
                    txtCustOrdNo.Tag = "";
                    TxtCustOrderDt.Tag = "";
                }
                else
                {
                    txtCustOrdNo.Tag = "S Customer Po No";
                    TxtCustOrderDt.Tag = "D Customer PO Date";
                }



                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdCustEnquiry))
                    {
                        string Schedule = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                        if (Schedule == "1")
                        {

                            if (ChkInnerGridQty(DtData1) == false)
                            {
                                return;
                            }

                        }

                        if (BtnSubmit.Text == "&Submit")
                        {
                            for (int i = 1; i < FlexGrdCustEnquiry.Rows.Count; i++)
                            {
                                if ((FlexGrdCustEnquiry[i, 11] == "0.00") && (FlexGrdCustEnquiry[i, 13] == String.Empty) && (FlexGrdCustEnquiry[i, 14] == "0.00") && (FlexGrdCustEnquiry[i, 16] == "0.00") && (FlexGrdCustEnquiry[i, 18] == "0.00"))
                                {
                                    if (MessageBox.Show("Not Specified The Tax.Do you want to " + StrAction + " the details anyway?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                    else
                                    {
                                        FlexGrdCustEnquiry.Focus();
                                    }
                                }


                            }


                        }
                         string Schedule1 = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                         if (Schedule1 != "1")
                         {
                             

                             if (ChkOpen.Checked == false)
                             {
                                 if (ChkSchedule.Checked == false)
                                 {
                                     MessageBox.Show("Schedule has not been selected, Do you want to Proceed ?", SW.strCompanyName);
                                 }
                             }
                         }

                         string Status = SW.SWGet_Name("Status", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text);
                        //code changed to allow the user to cancel the purchase order even after approval
                         //if (Status == "Approved" 
                         if (Status == "Approved" && ChkCancel.Checked == false)
                         {
                             if (ChkReceive.Checked == true)
                             {
                                 StrAction = "Update";
                                 ChangeRecord(StrAction);


                             }
                             else
                             {

                                 if (SW.ChkReverseData("This Work Order", "Tbl_CustPo1Hd", "WoNo", TxtLocationCode.Text + txtWoNo.Text + "/" + txtAccYear.Text, "", "", "Customer Work Order Approval"))
                                 {
                                     StrAction = "Update";
                                 }

                                 else
                                 {
                                     return;
                                 }
                             }
                         }
                         else
                         {
                             if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                             {
                                 ChangeRecord(StrAction);
                             }
                         }
                    }
                    //string Status = SW.SWGet_Name("Status", "Tbl_CustPo1Hd", "WoNo", TxtRevWoNo.Text);
                    //if (Status == "Approved")
                    //{
                    //    if (SW.ChkReverseData("This Work Order", "Tbl_CustPo1Hd", "WoNo", TxtRevWoNo.Text, "", "", "Customer Work Order Approval"))
                    //    {

                    //    }
                    //}
                    //else
                    //{
                    //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //    {
                    //        ChangeRecord(StrAction);
                    //    }
                    //}
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string WoNo, ItemCode, PolineNo;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]) > 0)
                    {
                        String com = TxtLocationCode.Text + txtWoNo.Text;
                        if (StrAction == "Update")
                        {
                            if (ChkRev.Checked == true)
                            {
                                RevGen();
                            }
                            else
                            {
                                com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                            }
                        }
                        WoNo = com.ToString();
                        ItemCode = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                        Schqty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                        PolineNo = Convert.ToString(FlexGrdCustEnquiry[i + 1, 30]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ( 
                                
                                (DtData1.Rows[inti]["PartCode"].ToString() == ItemCode) &
                                (DtData1.Rows[inti]["PoLineNo"].ToString() == PolineNo))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["SchQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Schedule Qty and Inner Qty Mismatched in Row No::" + (i + 1), SW.strCompanyName);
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

        private void textBox11_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox11);
        }

        private void textBox11_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox11, e);
        }

        private void textBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox10, e);
        }

        private void textBox8_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox8, e);
        }

        private void textBox9_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox9, e);
        }

        private void textBox7_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox7, e);
        }

        private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumericthree(textBox6, e);
        }

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox5, e);
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox4, e);
        }

        private void textBox10_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox10);
        }

        private void textBox9_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox9);
        }

        private void textBox8_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox8);
        }

        private void textBox7_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox7);
        }

        private void textBox6_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox6);
        }

        private void textBox5_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox5);
        }

        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void check()
        {
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 4]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 6]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 6] = "0.000";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 7]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 8]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 9]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 10]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 10] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 11]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 12]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 14]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 14] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 15]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 16]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 17]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 18]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 19]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 20]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 21]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 21] = "0.00";
                }
               
            }
        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            if (TxtSWoNo.Text == "Press F1 For Choose")
            {
                TxtSWoNo.Text = "";
                TxtSWoNo.ForeColor = Color.Gray;

            }
        }

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            if (TxtSWoNo.Text.Length == 0)
            {
                TxtSWoNo.Text = "Press F1 For Choose";
                TxtSWoNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSCustomerCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustomerCode.Text.Length == 0)
            {
                TxtSCustomerCode.Text = "Press F1 For Choose";
                TxtSCustomerCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustomerCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustomerCode.Text == "Press F1 For Choose")
            {
                TxtSCustomerCode.Text = "";
                TxtSCustomerCode.ForeColor = Color.Gray;

            }
        }

        private void TxtSCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
            FrmV.ShowDialog(this);
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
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

        private void TxtSPartNo_Enter(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
                TxtSPartNo.ForeColor = Color.Gray;

            }
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter3");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
            FrmV.ShowDialog(this);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            WaterMark();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            Emp1();
        }
        private void Emp()
        {
            if (TxtSWoNo.Text == "Press F1 For Choose")
            {
                TxtSWoNo.Text = "";
            }
            if (TxtSCustomerCode.Text == "Press F1 For Choose")
            {
                TxtSCustomerCode.Text = "";
            }
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
        }
        private void Emp1()
        {
            if (TxtSWoNo.Text == "")
            {
                TxtSWoNo.ForeColor = Color.Gray;
                TxtSWoNo.Text = "Press F1 For Choose";
                this.TxtSWoNo.Leave += new System.EventHandler(this.TxtSWoNo_Leave);
                this.TxtSWoNo.Enter += new System.EventHandler(this.TxtSWoNo_Enter);
            }
            if (TxtSCustomerCode.Text == "")
            {
                TxtSCustomerCode.ForeColor = Color.Gray;
                TxtSCustomerCode.Text = "Press F1 For Choose";
                this.TxtSCustomerCode.Leave += new System.EventHandler(this.TxtSCustomerCode_Leave);
                this.TxtSCustomerCode.Enter += new System.EventHandler(this.TxtSCustomerCode_Enter);

            }
            if (TxtSPartNo.Text == "")
            {
                TxtSPartNo.ForeColor = Color.Gray;
                TxtSPartNo.Text = "Press F1 For Choose";
                this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
                this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            }
        }
        public void DisplayDtTable(string WoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder(WoNo, "", "", "", "SelectDt", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                FlexGrdCustEnquiry.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdCustEnquiry.Rows.Add();
                        FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                        FlexGrdCustEnquiry[i + 1, 3] = dt.Rows[i]["CustPartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 4] = dt.Rows[i]["Qty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 5] = dt.Rows[i]["UOM"].ToString();
                        FlexGrdCustEnquiry[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 7] = dt.Rows[i]["Amount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 8] = dt.Rows[i]["AmorQty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 9] = dt.Rows[i]["AmorRate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 10] = dt.Rows[i]["AmorAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 14] = dt.Rows[i]["ExciseDutyPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 15] = dt.Rows[i]["ExciseDutyAmt"].ToString();
                   

                        FlexGrdCustEnquiry[i + 1, 11] = dt.Rows[i]["DiscountPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 12] = dt.Rows[i]["DiscountAmount"].ToString();

                        FlexGrdCustEnquiry[i + 1, 13] = dt.Rows[i]["taxper"].ToString();
                        FlexGrdCustEnquiry[i + 1, 16] = dt.Rows[i]["SalesTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 17] = dt.Rows[i]["SalesTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 18] = dt.Rows[i]["ServiceTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 19] = dt.Rows[i]["ServiceTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 20] = dt.Rows[i]["SBCessPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 21] = dt.Rows[i]["SBCessAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 22] = dt.Rows[i]["PackPerQty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 23] = dt.Rows[i]["PackAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 24] = dt.Rows[i]["ForwardingPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 25] = dt.Rows[i]["ForwardingAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 26] = dt.Rows[i]["TaxTotal"].ToString();
                        FlexGrdCustEnquiry[i + 1, 27] = dt.Rows[i]["TariffCode"].ToString();
                        FlexGrdCustEnquiry[i + 1, 28] = dt.Rows[i]["CustomerRevNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 29] = dt.Rows[i]["Remarks"].ToString();
                        FlexGrdCustEnquiry[i + 1, 30] = dt.Rows[i]["PoLineNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 31] = dt.Rows[i]["WoNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 32] = dt.Rows[i]["UserId"].ToString();
                        FlexGrdCustEnquiry[i + 1, 33] = dt.Rows[i]["EntryDatetime"].ToString();
                        FlexGrdCustEnquiry[i + 1, 34] = Convert.ToString(dt.Rows[i]["Category"]);
                        FlexGrdCustEnquiry[i + 1, 35] = Convert.ToString(dt.Rows[i]["Type"]);
                        FlexGrdCustEnquiry[i + 1, 38] = Convert.ToString(dt.Rows[i]["CustQuotPartNo"]);
                        FlexGrdCustEnquiry[i + 1, 39] = Convert.ToString(dt.Rows[i]["SalesType"]);

                        

                    }
                }
                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);

                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code == "SEZ")
                {



                }

                else
                {
                    check();
                    SubTotal();
                    CalTotal();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTableLoad(string WoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder(WoNo, "", "", "", "SelectDt", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                FlexGrdCustEnquiry.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdCustEnquiry.Rows.Add();
                        FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                        FlexGrdCustEnquiry[i + 1, 3] = dt.Rows[i]["CustPartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 4] = "";
                        FlexGrdCustEnquiry[i + 1, 5] = dt.Rows[i]["UOM"].ToString();
                        FlexGrdCustEnquiry[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 7] = "";
                        FlexGrdCustEnquiry[i + 1, 8] = dt.Rows[i]["AmorQty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 9] = dt.Rows[i]["AmorRate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 10] = dt.Rows[i]["AmorAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 14] = dt.Rows[i]["ExciseDutyPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 15] = dt.Rows[i]["ExciseDutyAmt"].ToString();


                        FlexGrdCustEnquiry[i + 1, 11] = dt.Rows[i]["DiscountPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 12] = dt.Rows[i]["DiscountAmount"].ToString();

                        FlexGrdCustEnquiry[i + 1, 13] = dt.Rows[i]["taxper"].ToString();
                        FlexGrdCustEnquiry[i + 1, 16] = dt.Rows[i]["SalesTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 17] = dt.Rows[i]["SalesTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 18] = dt.Rows[i]["ServiceTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 19] = dt.Rows[i]["ServiceTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 20] = dt.Rows[i]["SBCessPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 21] = dt.Rows[i]["SBCessAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 22] = dt.Rows[i]["PackPerQty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 23] = dt.Rows[i]["PackAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 24] = dt.Rows[i]["ForwardingPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 25] = dt.Rows[i]["ForwardingAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 26] = dt.Rows[i]["TaxTotal"].ToString();
                        FlexGrdCustEnquiry[i + 1, 27] = dt.Rows[i]["TariffCode"].ToString();
                        FlexGrdCustEnquiry[i + 1, 28] = dt.Rows[i]["CustomerRevNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 29] = dt.Rows[i]["Remarks"].ToString();
                        FlexGrdCustEnquiry[i + 1, 30] = dt.Rows[i]["PoLineNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 31] = dt.Rows[i]["WoNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 32] = dt.Rows[i]["UserId"].ToString();
                        FlexGrdCustEnquiry[i + 1, 33] = dt.Rows[i]["EntryDatetime"].ToString();
                        FlexGrdCustEnquiry[i + 1, 38] = Convert.ToString(dt.Rows[i]["CustQuotPartNo"]);
                        FlexGrdCustEnquiry[i + 1, 39] = Convert.ToString(dt.Rows[i]["SalesType"]);

                    }
                }
                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);

                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code == "SEZ")
                {



                }

                else
                {
                    check();
                    SubTotal();
                    CalTotal();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtAdditionalTable(string Wono)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WonoAdditional", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexAdditionalCharges.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexAdditionalCharges.Rows.Add();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 3] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", dt.Rows[i]["PartNo"].ToString());
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 4] = dt.Rows[i]["Qty"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 5] = dt.Rows[i]["UOM"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 6] = dt.Rows[i]["Rate"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 7] = dt.Rows[i]["Amount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 9] = dt.Rows[i]["TaxPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 10] = dt.Rows[i]["CGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 11] = dt.Rows[i]["CGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 12] = dt.Rows[i]["SGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 13] = dt.Rows[i]["SGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 14] = dt.Rows[i]["IGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 15] = dt.Rows[i]["IGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 18] = dt.Rows[i]["TotalAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 19] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlexAdditionalCharges);
            }
            String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

            if (Code == "SEZ")
            {



            }

            else
            {
                check();
                SubTotal();
                CalTotal();

            }

        }
        public void DisplayDtTermsTable(string Wono)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WoNoTerms", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlxTerms.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxTerms.Rows.Add();
                    FlxTerms[FlxTerms.Rows.Count - 1, 1] = dt.Rows[i]["Terms"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxTerms);
            }
            else
            {
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
            }

        }

        public void DisplayDtCertificateTable(string Wono)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WonoCertification", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlxCertification.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxCertification.Rows.Add();
                    FlxCertification[FlxCertification.Rows.Count - 1, 1] =Convert.ToString(dt.Rows[i]["Description"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 3] = Convert.ToString(dt.Rows[i]["InspectionBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 4] = Convert.ToString(dt.Rows[i]["PaidBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 5] = Convert.ToString(dt.Rows[i]["Charges"]);
                }
                SW.SWRowHeaderNocomp(FlxCertification);
            }
            else
            {
                FlxCertification.Rows.Count = 1;
                FlxCertification.Rows.Count = 2;
            }

        }
        public void DisplayDtTestingTable(string Wono)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WonoTesting", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexTesting.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexTesting.Rows.Add();
                    FlexTesting[FlexTesting.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 3] = Convert.ToString(dt.Rows[i]["InspectionBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 4] = Convert.ToString(dt.Rows[i]["PaidBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 5] = Convert.ToString(dt.Rows[i]["Charges"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 6] = Convert.ToString(dt.Rows[i]["Value"]);
                }
                SW.SWRowHeaderNocomp(FlexTesting);
            }
            else
            {
                FlexTesting.Rows.Count = 1;
                FlexTesting.Rows.Count = 2;
            }

        }
        public void DisplayDtUploadTable(string Wono)
        {
            DtDataUpload.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WonoUpload", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexUpload.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {

                    //FlexUpload.Rows.Add();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 0] = dt.Rows[i]["DrawingNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 1] = dt.Rows[i]["Path"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 2] = dt.Rows[i]["DrawingRevisionNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 3] = Convert.ToDateTime(dt.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                    //FlexUpload[FlexUpload.Rows.Count - 1, 4] = dt.Rows[i]["DrawingOwner"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 5] = dt.Rows[i]["DrawingBy"].ToString();
                    DtDataUpload = dt.Copy();

                }
                //SW.SWRowHeaderNocomp(FlexUpload);
                //LblAttachment.Visible = true;
                //LblAttachment.Text = row + " Attachment Available";
                //LblAttachment.ForeColor = Color.Green;
            }
            else
            {
                FlexUpload.Rows.Count = 1;
                FlexUpload.Rows.Count = 2;
                //LblAttachment.Visible = true;
                //LblAttachment.Text = "Attachment Not Available";
                //LblAttachment.ForeColor = Color.Red;
            }

        }
        public void DisplayDtSpecTable(string Wono)
        {
            DtData4.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WoNoSpec", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexSpecification.Rows.Count = 1;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{

                    //FlexUpload.Rows.Add();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 0] = dt.Rows[i]["DrawingNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 1] = dt.Rows[i]["Path"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 2] = dt.Rows[i]["DrawingRevisionNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 3] = Convert.ToDateTime(dt.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                    //FlexUpload[FlexUpload.Rows.Count - 1, 4] = dt.Rows[i]["DrawingOwner"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 5] = dt.Rows[i]["DrawingBy"].ToString();
                    DtData4 = dt.Copy();

                //}
                //SW.SWRowHeaderNocomp(FlexUpload);
                //LblAttachment.Visible = true;
                //LblAttachment.Text = row + " Attachment Available";
                //LblAttachment.ForeColor = Color.Green;
            }
            else
            {
                FlexSpecification.Rows.Count = 1;
                FlexSpecification.Rows.Count = 2;
                //LblAttachment.Visible = true;
                //LblAttachment.Text = "Attachment Not Available";
                //LblAttachment.ForeColor = Color.Red;
            }

        }

        public void DisplayHeaderTable(String WoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder(WoNo, "", "", "", "SelectHd", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                      string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                      if (Sch == "1")
                      {
                          if (Convert.ToString(dt.Rows[0]["ScheduleNo"]) != "")
                          {
                              string sp = (Convert.ToString(dt.Rows[0]["ScheduleNo"]));
                              string[] sps;
                              sps = sp.Split("/".ToCharArray());
                              TmpIncsch = Convert.ToString(dt.Rows[0]["ScheduleNo"]).Substring(sps[0].Length - 5, 5);
                          }
                      }
                      
                    TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
                    //txtWoNo.Text = dt.Rows[0]["WoNo"].ToString();
                    txtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    TxtAdvanceAmount.Text = dt.Rows[0]["AdvanceAmt"].ToString();
                    TxtBalanceAmount.Text = dt.Rows[0]["BalanceAmt"].ToString();
                    TxtAsseValue.Text = dt.Rows[0]["AsseValue"].ToString();
                    //TxtFreightCharges.Text = dt.Rows[0]["FreightCharges"].ToString();
                    //TxtPackingCharges.Text = dt.Rows[0]["PackingCharges"].ToString();
                    TxtAmorEDPer.Text = dt.Rows[0]["AmorEDPer"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmorEDAmt"].ToString();
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoDate"]) == "")
                    {
                        TxtWoDt.Text = "";
                    }
                    else
                    {
                        TxtWoDt.Text = (Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustcode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    txtCustOrdNo.Text = dt.Rows[0]["CustPoNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["CustPoDate"]) == "")
                    {
                        TxtCustOrderDt.Text = "";
                    }
                    else
                    {
                        TxtCustOrderDt.Text = (Convert.ToDateTime(dt.Rows[0]["CustPoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtQuotNo.Text = dt.Rows[0]["QuotationNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                    {
                        TxtQuotDate.Text = "";
                    }
                    else
                    {
                        TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                    }
                    CmbOrderType.Text = dt.Rows[0]["PoType"].ToString();
                    cmbType.Text = dt.Rows[0]["TypeofMode"].ToString();
                    TxtDisPer.Text = dt.Rows[0]["DisPer"].ToString();
                    TxtDisAmt.Text = dt.Rows[0]["DisAmt"].ToString();
                    //txtPackFor.Text = dt.Rows[0]["PackPer"].ToString();
                    txtPackForAmt.Text = dt.Rows[0]["PackAmt"].ToString();
                    //txtEd.Text = dt.Rows[0]["EdPer"].ToString();
                    txtedamt.Text = dt.Rows[0]["EdAmt"].ToString();
                    //TxtCess.Text = dt.Rows[0]["CessPer"].ToString();
                    //TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                    //TxtHCessPer.Text = dt.Rows[0]["ShPer"].ToString();
                    //TxtHCessAmt.Text = dt.Rows[0]["ShAmt"].ToString();
                    //cboTaxType.Text = dt.Rows[0]["TaxType"].ToString();
                    //txtTax.Text = dt.Rows[0]["TaxPer"].ToString();
                    txtTaxAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                    txtPayTerm.Text = dt.Rows[0]["CreditDay"].ToString();
                    txtModeDespatch.Text = dt.Rows[0]["Despatch"].ToString();
                    txtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    txtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    TxtAgainstForm.Text = dt.Rows[0]["SalesTax"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmortisationAmt"].ToString();
                    txtgrandtotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                    txtNetAmt.Text = dt.Rows[0]["NetTotal"].ToString();
                    txtRndAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                    txtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtKKCessPer.Text = dt.Rows[0]["KKCessPer"].ToString();
                    TxtKKCessAmount.Text = dt.Rows[0]["KKCessAmount"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
                    {
                        ChkOpen.Checked = true;
                    }
                    else
                    {
                        ChkOpen.Checked = false;
                    }
                    //TxtCessPer1.Text = dt.Rows[0]["CessPer1"].ToString();
                    //TxtCessAmt1.Text = dt.Rows[0]["CessAmt1"].ToString();
                    //TxtShPer1.Text = dt.Rows[0]["ShPer1"].ToString();
                    //TxtShAmt1.Text = dt.Rows[0]["ShAmt1"].ToString();
                    //TxtserTaxPer.Text = dt.Rows[0]["ServiceTaxper"].ToString();
                    TxtSerTaxAmt.Text = dt.Rows[0]["ServiceTaxAmt"].ToString();
                    if (Convert.ToString(dt.Rows[0]["Schedule"]).ToString() == "1")
                    {
                        ChkSchedule.Checked = true;
                    }
                    else
                    {
                        ChkSchedule.Checked = false;
                    }
                    TxtAmountInWord.Text = dt.Rows[0]["AmdInWords"].ToString();
                    ChkSchedule.Enabled = true;
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    if (Convert.ToString(dt.Rows[0]["ChkRev"].ToString()) == "1")
                    {
                        ChkRev.Checked = true;
                    }
                    else
                    {
                        ChkRev.Checked = false;
                    }
                    TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();
                    if (Convert.ToString(SW.SWGet_Name("RevisionDate", "Tbl_CustPo1Hd", "RevisionNo", dt.Rows[0]["RevisionNo"].ToString())) == "")
                    {
                        TxtRevisionDate.Text = "";
                    }
                    else
                    {
                        TxtRevisionDate.Text = Convert.ToDateTime(dt.Rows[0]["RevisionDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtRevWoNo.Text = dt.Rows[0]["RevWoNo"].ToString();
                    TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
                    TxtTaxTotal.Text = dt.Rows[0]["TaxTotal"].ToString();
                    TxtRevRemarks.Text = dt.Rows[0]["RevRemarks"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
                    {
                        label36.Visible = true;
                        TxtPOValidtill.Visible = true;
                        dateTimePicker2.Visible = true;
                        //label35.Visible = true;
                    }
                    else
                    {
                        //label36.Visible = false;
                        //TxtPOValidtill.Visible = false;
                        //dateTimePicker2.Visible = false;
                        //label35.Visible = false;
                        //TxtPOValidtill.Clear();
                    }
                    if (Convert.ToString(dt.Rows[0]["PovalidTill"]) == "")
                    {
                        TxtPOValidtill.Text = "";
                    }
                    else
                    {
                        TxtPOValidtill.Text = (Convert.ToDateTime(dt.Rows[0]["PovalidTill"]).ToString("dd/MM/yyyy"));
                    }
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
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
                    TxtReason.Text = dt.Rows[0]["Reason"].ToString();
                    textBox12.Text = dt.Rows[0]["AgreementNo"].ToString();

                    txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                    txtCurrencyName.Text = dt.Rows[0]["CurrencyName"].ToString();
                    txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();

                    CmbOrderType.Enabled = false;
                    TxtSBCessAmt.Text = dt.Rows[0]["SBCessTotal"].ToString();
                    CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                    CmbBussiness.Items.Clear();
                    CmbBussiness.Items.Add(dt.Rows[0]["BussinessVertical"].ToString());
                    CmbBussiness.Text = dt.Rows[0]["BussinessVertical"].ToString();
                    TxtFilePath.Text = Convert.ToString(dt.Rows[0]["Filepath"]);
                    string PreparedBy = dt.Rows[0]["UserId"].ToString();
                    if (Convert.ToString(dt.Rows[0]["ChkReceive"]).ToString() == "1")
                    {
                        ChkReceive.Checked = true;
                    }
                    else
                    {
                        ChkReceive.Checked = false;
                    }
                    string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                    if (EmpCode != "")
                    {
                        TxtpreparedBy.Text = EmpCode;
                    }
                    else
                    {
                        TxtpreparedBy.Text = "";
                    }
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text).ToUpper();
                    }
                    if (TxtCustcode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text).ToUpper();
                    }
                    CmbQap.Text = dt.Rows[0]["QAPApprove"].ToString();
                    CmbdrwAp.Text = dt.Rows[0]["DrawApprove"].ToString();
                }
                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                if (Code == "SEZ")
                {
                }

                else
                {
                    CalTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTableLoad(String WoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder(WoNo, "", "", "", "SelectHd", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtIncMat.Text = "";
                    txtWoNo.Text = "";
                    txtAccYear.Text = "";
                    TxtAdvanceAmount.Text = dt.Rows[0]["AdvanceAmt"].ToString();
                    TxtBalanceAmount.Text = dt.Rows[0]["BalanceAmt"].ToString();
                    TxtAsseValue.Text = dt.Rows[0]["AsseValue"].ToString();
                    //TxtFreightCharges.Text = dt.Rows[0]["FreightCharges"].ToString();
                    //TxtPackingCharges.Text = dt.Rows[0]["PackingCharges"].ToString();
                    TxtAmorEDPer.Text = dt.Rows[0]["AmorEDPer"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmorEDAmt"].ToString();
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoDate"]) == "")
                    {
                        TxtWoDt.Text = "";
                    }
                    else
                    {
                        TxtWoDt.Text = (Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustcode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    txtCustOrdNo.Text = "";
                    if (Convert.ToString(dt.Rows[0]["CustPoDate"]) == "")
                    {
                        TxtCustOrderDt.Text = "";
                    }
                    else
                    {
                        TxtCustOrderDt.Text ="";
                    }
                    TxtQuotNo.Text = dt.Rows[0]["QuotationNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                    {
                        TxtQuotDate.Text = "";
                    }
                    else
                    {
                        TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                    }
                    CmbOrderType.Text = dt.Rows[0]["PoType"].ToString();
                    cmbType.Text = dt.Rows[0]["TypeofMode"].ToString();
                    TxtDisPer.Text = dt.Rows[0]["DisPer"].ToString();
                    TxtDisAmt.Text = dt.Rows[0]["DisAmt"].ToString();
                    //txtPackFor.Text = dt.Rows[0]["PackPer"].ToString();
                    txtPackForAmt.Text = dt.Rows[0]["PackAmt"].ToString();
                    //txtEd.Text = dt.Rows[0]["EdPer"].ToString();
                    txtedamt.Text = dt.Rows[0]["EdAmt"].ToString();
                    //TxtCess.Text = dt.Rows[0]["CessPer"].ToString();
                    //TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                    //TxtHCessPer.Text = dt.Rows[0]["ShPer"].ToString();
                    //TxtHCessAmt.Text = dt.Rows[0]["ShAmt"].ToString();
                    //cboTaxType.Text = dt.Rows[0]["TaxType"].ToString();
                    //txtTax.Text = dt.Rows[0]["TaxPer"].ToString();
                    txtTaxAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                    txtPayTerm.Text = dt.Rows[0]["CreditDay"].ToString();
                    txtModeDespatch.Text = dt.Rows[0]["Despatch"].ToString();
                    txtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    txtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    TxtAgainstForm.Text = dt.Rows[0]["SalesTax"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmortisationAmt"].ToString();
                    txtgrandtotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                    txtNetAmt.Text = dt.Rows[0]["NetTotal"].ToString();
                    txtRndAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                    txtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtKKCessPer.Text = dt.Rows[0]["KKCessPer"].ToString();
                    TxtKKCessAmount.Text = dt.Rows[0]["KKCessAmount"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
                    {
                        ChkOpen.Checked = true;
                    }
                    else
                    {
                        ChkOpen.Checked = false;
                    }
                    //TxtCessPer1.Text = dt.Rows[0]["CessPer1"].ToString();
                    //TxtCessAmt1.Text = dt.Rows[0]["CessAmt1"].ToString();
                    //TxtShPer1.Text = dt.Rows[0]["ShPer1"].ToString();
                    //TxtShAmt1.Text = dt.Rows[0]["ShAmt1"].ToString();
                    //TxtserTaxPer.Text = dt.Rows[0]["ServiceTaxper"].ToString();
                    TxtSerTaxAmt.Text = dt.Rows[0]["ServiceTaxAmt"].ToString();
                    if (Convert.ToString(dt.Rows[0]["Schedule"]).ToString() == "1")
                    {
                        ChkSchedule.Checked = true;
                    }
                    else
                    {
                        ChkSchedule.Checked = false;
                    }
                    TxtAmountInWord.Text = dt.Rows[0]["AmdInWords"].ToString();
                    ChkSchedule.Enabled = true;
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    if (Convert.ToString(dt.Rows[0]["ChkRev"].ToString()) == "1")
                    {
                        ChkRev.Checked = true;
                    }
                    else
                    {
                        ChkRev.Checked = false;
                    }
                    TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();
                    if (Convert.ToString(SW.SWGet_Name("RevisionDate", "Tbl_CustPo1Hd", "RevisionNo", dt.Rows[0]["RevisionNo"].ToString())) == "")
                    {
                        TxtRevisionDate.Text = "";
                    }
                    else
                    {
                        TxtRevisionDate.Text = Convert.ToDateTime(dt.Rows[0]["RevisionDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtRevWoNo.Text = dt.Rows[0]["RevWoNo"].ToString();
                    TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
                    TxtTaxTotal.Text = dt.Rows[0]["TaxTotal"].ToString();
                    TxtRevRemarks.Text = dt.Rows[0]["RevRemarks"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
                    {
                        label36.Visible = true;
                        TxtPOValidtill.Visible = true;
                        dateTimePicker2.Visible = true;
                        //label35.Visible = true;
                    }
                    else
                    {
                        //label36.Visible = false;
                        //TxtPOValidtill.Visible = false;
                        //dateTimePicker2.Visible = false;
                        //label35.Visible = false;
                        //TxtPOValidtill.Clear();
                    }
                    if (Convert.ToString(dt.Rows[0]["PovalidTill"]) == "")
                    {
                        TxtPOValidtill.Text = "";
                    }
                    else
                    {
                        TxtPOValidtill.Text = (Convert.ToDateTime(dt.Rows[0]["PovalidTill"]).ToString("dd/MM/yyyy"));
                    }
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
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
                    TxtReason.Text = dt.Rows[0]["Reason"].ToString();

                    txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                    textBox12.Text = dt.Rows[0]["AgreementNo"].ToString();
                    txtCurrencyName.Text = dt.Rows[0]["CurrencyName"].ToString();
                    txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();

                    CmbOrderType.Enabled = false;
                    TxtSBCessAmt.Text = dt.Rows[0]["SBCessTotal"].ToString();
                    CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                    CmbBussiness.Text = dt.Rows[0]["BussinessVertical"].ToString();
                    string PreparedBy = dt.Rows[0]["UserId"].ToString();
                    if (Convert.ToString(dt.Rows[0]["ChkReceive"]).ToString() == "1")
                    {
                        ChkReceive.Checked = true;
                    }
                    else
                    {
                        ChkReceive.Checked = false;
                    }
                    string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                    if (EmpCode != "")
                    {
                        TxtpreparedBy.Text = EmpCode;
                    }
                    else
                    {
                        TxtpreparedBy.Text = "";
                    }
                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text).ToUpper();
                    }
                    if (TxtCustcode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text).ToUpper();
                    }
                }
                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                //if (Code == "SEZ")
                //{
                //}

                //else
                //{
                    CalTotal();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInner(string FlagType, String MonthSchNo)
        {
            //DataTable Dt = new DataTable();
            //DataRow DRow = null;
            DtData1 = BL.CustomerSchMonth("SelectInner", MonthSchNo, "", "", "", "", "", "", "", "", "", "", "");
            //if (Dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Dt.Rows.Count; i++)
            //    {
            //        DRow = DtData1.NewRow();
            //        txtschqty.Text = Dt.Rows[i]["SchQty"].ToString();
            //        Txttotal.Text = Dt.Rows[i]["SchQty"].ToString();
            //        GrdSchDt.Rows[i].Cells[0].Value = Dt.Rows[i]["ScheduleDate"].ToString();
            //        GrdSchDt.Rows[i].Cells[1].Value = Dt.Rows[i]["SchQty"].ToString();
            //    }
            //}
        }
        public void DisplayDocTable(string Wono)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectWorkOrder(Wono, "", "", "", "WoNoDoc", "", "", "", "", "", "");
           // dt = BL.SelectWorkOrder("WoNoDoc", Wono, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlxDoc.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxDoc.Rows.Add();
                    FlxDoc[FlxDoc.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Document"]);
                    FlxDoc[FlxDoc.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                }
                SW.SWRowHeaderNocomp(FlxDoc);
            }
            else
            {
                FlxDoc.Rows.Count = 1;
                FlxDoc.Rows.Count = 2;
            }

        }
            

        private void FlexEditWO_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditWO.MouseRow > 0)
                {
                    int selectedRow = FlexEditWO.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlexEditWO[selectedRow, 1]) != "")
                        {
                            if (FlexEditWO.ColSel == 10)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
                                // WorkOrder_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                ChkRev.Visible = false;
                                ChkCancel.Visible = true;
                                //LblRevNo.Visible = true;
                                //TxtRevisionNo.Visible = true;
                                //label43.Visible = true;
                                //TxtRevisionDate.Visible = true;
                                string sp = (Convert.ToString(FlexEditWO[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                txtWoNo.Text = Convert.ToString(FlexEditWO[selectedRow, 1]).Substring(sps[0].Length - 5, 5);

                                //if (StrAction == "Update")
                                //{
                                //    if (ChkReceive.Checked == true)
                                //    {
                                //        TxtboxReadonlyT();
                                //    }
                                //    else
                                //    {
                                //        TxtboxReadonlyF();
                                //    }
                                //}
                                
                                
                                DisplayHeaderTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtAdditionalTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtCertificateTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTermsTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTestingTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtUploadTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtSpecTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDocTable(Convert.ToString(FlexEditWO[selectedRow, 1])); 
                                DisplayInner("", TxtLocationCode.Text + TmpIncsch + '/' + txtAccYear.Text);
                                if (StrAction == "Update")
                                {
                                    if (ChkReceive.Checked == true)
                                    {
                                        TxtboxReadonlyT();
                                    }
                                    else
                                    {
                                        TxtboxReadonlyF();
                                    }
                                }
                                SW.SWFormButtonStatus(this, "Update");
                                TblCtrlCustomerWO.SelectedTab = Add;
                                TxtQuotNo.Focus();
                                FlexEditWO.Col = 1;
                                digit();
                                String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                                if (Code == "SEZ")
                                {
                                }

                                else
                                {

                                    SubTotal();
                                }
                                cmbType.Enabled = false;
                            }
                            else if (FlexEditWO.ColSel == 11)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }

                                FlexEditWO.Col = 1;
                                string WoNo = Convert.ToString(FlexEditWO[selectedRow, 1]);
                                String S1 = SW.SWGet_Name("Cancel", "Tbl_CustPo1Hd", "WoNo", Convert.ToString(FlexEditWO[selectedRow, 1]));
                                if (S1 == "1")
                                {
                                    MessageBox.Show("This Workorder  Already cancelled");
                                    return;
                                }
                                string TblWoNo = SW.SWGet_Name("WoNo", "Tbl_CustPo1Hd", "WoNo", WoNo);
                                if (WoNo == TblWoNo)
                                {
                                     string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                                     if (Sch != "1")
                                     {
                                         if (SW.ChkReverseData("This Work Order No", "Tbl_SchMonthDt", "WoNo", Convert.ToString(FlexEditWO[selectedRow, 1]), "", "", "Monthly Schedule") == false)
                                         {
                                             return;
                                         }
                                     }
                                     if (SW.ChkReverseData("This Work Order No", "Tbl_WoAmdHd", "WoNo", Convert.ToString(FlexEditWO[selectedRow, 1]), "", "", "Work Order Amendment"))
                                     {

                                         if ((SW.ChkReverseData("This Work Order", "Tbl_CustPo1Hd", "WoNo", Convert.ToString(FlexEditWO[selectedRow, 1]), "Status", "Approved", "Customer Work Order Approval")) == false)
                                         {
                                             return;
                                         }

                                         if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                         {
                                             String StrDeleteErrorResult;
                                             DataTable DeleteDtData = new DataTable();
                                             DeleteDtData = BL.SelectWorkOrder(Convert.ToString(FlexEditWO[selectedRow, 1]), "", "", "", "Delete", "", MdlAuto.StrUserName, "", "", "", "");
                                             StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                             if (StrDeleteErrorResult == "547")
                                             {
                                                 MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                             }
                                             else if (StrDeleteErrorResult == "No Error")
                                             {
                                                 MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                                                 if (FlexEditWO.Rows.Count > 1)
                                                 {
                                                     TxtPageNo.Text = "1";
                                                     TxtPageNo.ReadOnly = false;
                                                 }
                                                 else
                                                 {
                                                     TxtPageNo.Text = "1";
                                                     TxtPageNo.ReadOnly = true;
                                                 }
                                                 ChkRev.Visible = false;
                                             }
                                             else
                                             {
                                                 MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                             }
                                         }
                                     }
                                    
                                }
                            }
                            else
                            {
                                //MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                                if (FlexEditWO.Rows.Count > 1)
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                }
                                else
                                {
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = true;
                                }
                                ChkRev.Visible = false;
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

        private void WorkOrder_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void FlexGrdCustEnquiry_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (TxtLocationCode.Text != "")
            {

                if ((int)e.KeyCode == keyCode)
                {
                    if (FlexGrdCustEnquiry.ColSel == 1)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        FrmV.ShowDialog(this);
                    }
                    if (FlexGrdCustEnquiry.ColSel == 34)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        FrmV.ShowDialog(this);
                    }
                    //if (FlexGrdCustEnquiry.ColSel == 13)
                    //{
                    //    Callsearch("GSTPER1");
                    //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                    //    FrmV.ShowDialog(this);
                    //}
                    ////if (FlexGrdCustEnquiry.ColSel == 26)
                    ////{
                    ////    int selectedRow = FlexGrdCustEnquiry.RowSel;
                    ////    if (FlexGrdCustEnquiry[selectedRow, 1] != "")
                    ////    {
                    ////        FlexGrdCustEnquiry.Cols[26].AllowEditing = false;
                    ////        Callsearch("CustRevNo");
                    ////        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                    ////        FrmV.ShowDialog(this);
                    ////    }
                    ////}
                }
            }
            else
            {
                MessageBox.Show(" Select Location and Customer Code",SW.strCompanyName);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdCustEnquiry.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdCustEnquiry);
                    SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexGrdCustEnquiry.RowSel;
                int Col = FlexGrdCustEnquiry.ColSel;

                FlexGrdCustEnquiry.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdCustEnquiry);
                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
            }
            if (e.KeyCode == Keys.Enter)
            {
                if (ChkOpen.Checked == true)
                {
                    FlexGrdCustEnquiry.Tag = "SSOOSOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    FlexGrdCustEnquiry.Tag = "SSONSNNOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdCustEnquiry, FlexGrdCustEnquiry.Cols.Count, 13);
            }
        
        }

        private void ChkApproval_CheckedChanged(object sender, EventArgs e)
        {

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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void DTP4_Validated(object sender, EventArgs e)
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
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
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

        private void CmbOrderType_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (CmbOrderType.Text == "Labour")
            //    {
            //        panel1.Visible = true;
            //        panel2.Visible = false;
            //    }
            //    else
            //    {
            //        panel1.Visible = false;
            //        panel2.Visible = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                TxtRevisionNo.Visible = true;
                label43.Visible = true;
                TxtRevisionDate.Visible = true;
                dateTimePicker1.Visible = true;
                label42.Visible = true;
                TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                label12.Visible = true;
                TxtRevWoNo.Visible = true;
                label33.Visible = true;
                TxtRevRemarks.Visible = true;
            }
            else
            {
                LblRevNo.Visible = false;
                TxtRevisionNo.Visible = false;
                label43.Visible = false;
                TxtRevisionDate.Visible = false;
                dateTimePicker1.Visible = false;
                label42.Visible = false;
                label12.Visible = false;
                TxtRevWoNo.Visible = false;
                label33.Visible = false;
                TxtRevRemarks.Visible = false;
            }
        }

        private void txtPayTerm_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtPayTerm.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void FlexGrdCustEnquiry_AfterEdit(object sender, RowColEventArgs e)
        {
            check();
            if (FlexGrdCustEnquiry.ColSel == 30)
            {
                string a, b;
                int currow = FlexGrdCustEnquiry.RowSel;

                b = Convert.ToString(FlexGrdCustEnquiry[currow, 30]);
                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 2; i++)
                {
                    a = Convert.ToString(FlexGrdCustEnquiry[i + 1, 30]);
                    if (a == b)
                    {

                        MessageBox.Show("This Po Line No is Already Exist", SW.strCompanyName);
                        FlexGrdCustEnquiry[currow, 30] = "";
                    }


                }
            }
            
        }

        private void FlexGrdCustEnquiry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if ((FlexGrdCustEnquiry.MouseCol > 0) && (FlexGrdCustEnquiry.MouseRow > 0))
                    {
                        if (FlexGrdCustEnquiry.ColSel == 1)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                            FrmV.Show(this);
                        }
                        if (FlexGrdCustEnquiry.ColSel == 34)
                        {
                            Callsearch("Category");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                            FrmV.Show(this);
                        }
                        //if (FlexGrdCustEnquiry.ColSel == 13)
                        //{
                        //    Callsearch("GSTPER1");
                        //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                        //    FrmV.ShowDialog(this);
                        //}
                        ////if (FlexGrdCustEnquiry.ColSel == 26)
                        ////{
                        ////    int selectedRow = FlexGrdCustEnquiry.RowSel;
                        ////    if (FlexGrdCustEnquiry[selectedRow, 1] != null)
                        ////    {
                        ////        FlexGrdCustEnquiry.Cols[26].AllowEditing = false;
                        ////        Callsearch("CustRevNo");
                        ////        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                        ////        FrmV.Show(this);
                               
                        ////    }
                        ////    else
                        ////    {
                        ////        MessageBox.Show("Select the Part Code",SW.strCompanyName);
                        ////    }
                        ////}
                    }
                }
                else
                {
                    MessageBox.Show(" Select Location And Customer Code",SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelSch(DataTable DT1)
        {

            String com = TxtLocationCode.Text + txtWoNo.Text;
            if (StrAction == "Update")
            {
                if (ChkRev.Checked == true)
                {
                    RevGen();
                }
                else
                {
                    com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                }
            }
            int CurrentRow = FlexGrdCustEnquiry.Row;
            string VntSchNo;
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string WoNo = com.ToString();
                    string PartCode = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                    string PoLineNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 30]);
                    if ( DtData1.Rows[j - 1]["WoNo"].ToString() ==
                        WoNo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode & DtData1.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo)
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = FlexGrdCustEnquiry.Row;
                String com = TxtLocationCode.Text + txtWoNo.Text;
                if (StrAction == "Update")
                {
                    if (ChkRev.Checked == true)
                    {
                        RevGen();
                    }
                    else
                    {
                        com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                    }
                }
                //string DCNo = Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text.Trim());
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = Convert.ToString(FlexGrdCustEnquiry[SelectedRow, 1]);
                        if (
                            DtDataUpload.Rows[j - 1]["PartCode"].ToString() == PartCode
                           )
                        {
                            DtDataUpload.Rows.Remove(DtDataUpload.Rows[j - 1]);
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
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = FlexGrdCustEnquiry.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[SelectedRow,38])))
                {
                    String com = TxtLocationCode.Text + txtWoNo.Text;
                    if (StrAction == "Update")
                    {
                        if (ChkRev.Checked == true)
                        {
                            RevGen();
                        }
                        else
                        {
                            com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                        }
                    }
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtDataUpload")
                    {
                        FlexUpload.Rows.Count = 1;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (
                                (DtDataUpload.Rows[inti]["PartCode"].ToString() == Convert.ToString(FlexGrdCustEnquiry[SelectedRow, 38]))
                               )
                            {
                                FlexUpload.Rows.Count += 1;
                                FlexUpload[FlexUpload.Rows.Count - 1, 0] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["Path"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingRevisionNo"]);

                                if (Convert.ToString(DataTab.Rows[inti]["CreatedDate"]) == "")
                                {
                                    FlexUpload[FlexUpload.Rows.Count - 1, 3] = "";
                                }
                                else
                                {
                                    FlexUpload[FlexUpload.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                                }
                                
                                FlexUpload[FlexUpload.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DrawingOwner"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["DrawingBy"]);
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


        private void FillInnerGridSch(DataTable DataTab, string st)
        {
            int CurrentRow = FlexGrdCustEnquiry.Row;

            String com = TxtLocationCode.Text + txtWoNo.Text;
            if (StrAction == "Update")
            {
                if (ChkRev.Checked == true)
                {
                    RevGen();
                }
                else
                {
                    com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                }
            }
            if (Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]) != string.Empty)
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
                            (DtData1.Rows[inti]["WoNo"].ToString() == com.ToString()) &
                            (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]))
                            & (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 30])))
                        {
                            GrdSchDt.Rows.Add();
                            GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["SchQty"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }
        private void FillInnerGridSpec(DataTable DataTab, String st,String PartNo,String Category)
        {
            int CurrentRow = FlexGrdCustEnquiry.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData4")
            {
                FlexSpecification.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData4.Rows[inti]["PartNo"].ToString() == (PartNo)) &&
                        (DtData4.Rows[inti]["Category"].ToString() == (Category)))
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = DataTab.Rows[inti]["Specification"].ToString();
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 2] = DataTab.Rows[inti]["EnquirySpecification"].ToString();
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
            }

        }

        private void Draw()
        {
            
            for (int i = 0; i < FlexUpload.Rows.Count - 1; i++)
            {
                String Draw = SW.SWGet_Name("DrawingNo", "Tbl_ItemHd", "ItemCode", TxtFPartCode.Text);
                FlexUpload[FlexUpload.Rows.Count - 1, 0] = Draw;

                Rev = SW.SWGetMaxCode("Tbl_DrwRevNo", "RevCount", "", "ItemCode", TxtFPartCode.Text, "");
                String D1 = SW.SWGet_NameTwo("DrawingRevNo", "Tbl_DrwRevNo", "ItemCode", TxtFPartCode.Text, "RevCount", Convert.ToString(Rev - 1));
                FlexUpload[FlexUpload.Rows.Count - 1, 2] = D1;
               
            }

        }
  

        private void FlexGrdCustEnquiry_Click(object sender, EventArgs e)
        {
            int SelectedRow = FlexGrdCustEnquiry.Row;
            //CalTotal();
            String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

            if (Code == "SEZ")
            {


            }

            else
            {
                CalTotal();
            }
            if (FlexGrdCustEnquiry.ColSel == 37)
            {
                TxtFPartCode.Text = Convert.ToString(FlexGrdCustEnquiry[SelectedRow, 1]);
                if (DtDataUpload.Rows.Count >= 1)
                {
                    FillInnerGrid(DtDataUpload, "DtDataUpload");
                   
                }
                if (FlexUpload.Rows.Count == 1)
                {
                    FlexUpload.Rows.Count = 1;
                    FlexUpload.Rows.Count = 2;
                }
                Draw();
                panel1.Visible = true;
                panel1.BringToFront();
                FlexUpload.Visible = true;
            }

            int CurrentRow = FlexGrdCustEnquiry.RowSel;
            if (FlexGrdCustEnquiry.ColSel == 35)
            {
                String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);
                DataTable dt = BL.SelectCustEnq("SelectCategoryType", Category, "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    CmpType.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmpType.Items.Add(dt.Rows[i]["TypeOfCategory"].ToString());
                    }

                }

            }
            //if (FlexGrdCustEnquiry.MouseRow > 0)
            //{
            if (FlexGrdCustEnquiry.ColSel == 36)
            {

                //if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6])))
                //{

                TxtPartCode1.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                TxtCategory.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);
                PnlSpecification.Visible = true;
                PnlSpecification.BringToFront();
                FlexSpecification.Rows.Count = 1;
                FlexSpecification.Rows.Count = 2;

                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 38])))
                    {

                        String PartNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 38]);
                        String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);

                        var Results = from row in DtData4.AsEnumerable()
                                      where
                                          ((row.Field<String>("PartNo") == PartNo) && (row.Field<string>("Category") == Category))
                                      select row;
                        DataTable DTVocuher = new DataTable();
                        if (Results.Any())
                        {
                            DTVocuher = Results.CopyToDataTable();
                        }

                        if (DTVocuher.Rows.Count > 0)
                        {
                            FillInnerGridSpec(DtData4, "DtData4", PartNo, Category);
                        }
                        else
                        {
                            DataTable dt = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexSpecification.Rows.Add();
                                    FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                                    //FlexSpecification[i + 1, 2] = dt.Rows[i]["EnquirySpecification"].ToString();
                                }

                                SW.SWRowHeaderNocomp(FlexSpecification);
                            }
                        }

                    }
                }
                else if (StrAction == "Update")
                {
                    String PartNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                    String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);


                    var Results = from row in DtData4.AsEnumerable() where
                                      ((row.Field<String>("PartNo") == PartNo) && (row.Field<string>("Category") == Category))
                                  select row;
                    DataTable DTVocuher = new DataTable();
                    if (Results.Any())
                    {
                        DTVocuher = Results.CopyToDataTable();
                    }

                    if (DTVocuher.Rows.Count > 0)
                    {
                        FillInnerGridSpec(DtData4, "DtData4", PartNo, Category);
                    }
                    else
                    {
                      Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);

                        DataTable dt = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlexSpecification.Rows.Add();
                                FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                                //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                            }

                            SW.SWRowHeaderNocomp(FlexSpecification);
                        }
                    }
                }

            }
        }

        private void TxtForwardingPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtForwardingPer, e);
        }

        private void TxtForwardingPer_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtForwardingPer);
        }

        private void txtCustOrdNo_Validated(object sender, EventArgs e)
        {
            if (txtCustOrdNo.Text != string.Empty && StrAction == "Save")
            {
                if (SW.ChkRepeatDataFour("Tbl_CustPo1Hd", "CustPoNo", txtCustOrdNo.Text, "CustomerCode", TxtCustcode.Text, "PoType", CmbOrderType.Text, "AccYear", MdlAuto.StrAccYear) == false)
                {
                    txtCustOrdNo.Text = "";
                    txtCustOrdNo.Focus();
                }
            }
        }
        public void call()
        {
            //StrAction = "Update";
            //BtnSubmit.Text = "&Update";
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtPOValidtill.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void TxtPOValidtill_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtPOValidtill);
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

        private void TxtPOValidtill_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPOValidtill.Text != "")
                {
                    if (TxtPOValidtill.Text.Length < 10)
                    {
                        SW.IsDate(TxtPOValidtill.Text);
                        TxtPOValidtill.Clear();
                        TxtPOValidtill.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("PO ValidTill", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtPOValidtill.Text), "WO Date") == false)
                        {
                            TxtPOValidtill.Text = "";
                            TxtPOValidtill.Focus();
                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            if (TxtPOValidtill.Text != "")
            {
                TxtWoDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.EntryDtChk("PO ValidTill", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtPOValidtill.Text), "WO Date") == false)
                {
                    TxtPOValidtill.Text = "";
                    TxtPOValidtill.Focus();
                }
            }
        }

        private void FlexEditWO_Click(object sender, EventArgs e)
        {

        }

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCancel.Checked == true)
            {
                LblReason.Visible = true;
                TxtReason.Visible = true;
            }
            else
            {
                LblReason.Visible = false;
                TxtReason.Visible = false;
            }
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void FlexEditWO_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexEditWO);
            FlexEditWO.Select(1, 1);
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
                    //////if (SW.SWPercentChk(Convert.ToDouble(TxtKKCessPer.Text)))
                    //////{
                    ////    double rndamt = 0,kkcessamt =0,kkper =0,rndamt1 =0;
                    ////    kkper = Convert.ToDouble(TxtKKCessPer.Text);
                    ////    rndamt = Convert.ToDouble(txtRndAmt .Text );
                    ////    kkcessamt = rndamt * kkper / 100;
                    ////    TxtKKCessAmount.Text = kkcessamt.ToString();
                    ////    rndamt1 = Convert.ToDouble(txtNetAmt.Text) + kkcessamt;
                    ////    txtRndAmt.Text = rndamt1.ToString ();
                    ////   // txtNetAmt.Text = rndamt1.ToString();
                    ////    //TxtKKCessPer.Text = "";
                    ////    //TxtKKCessPer.Text = "";
                    ////    //TxtKKCessPer.Focus();
                    //////}
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAdvanceAmount_Validated(object sender, EventArgs e)
        {
            double rndamt = 0, advamt = 0,Balamt =0;
            rndamt = Convert.ToDouble(txtRndAmt.Text);
            advamt = Convert.ToDouble(TxtAdvanceAmount.Text);
            Balamt = rndamt - advamt;
            TxtBalanceAmount.Text = Balamt.ToString ();
        }

        private void TxtKKCessPer_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                       //Callsearch("TaxPer");
                       // SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                       // FrmV.Show(this);
                
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LinkWorkOrder_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
               // DataTable dt = new DataTable();
            //    dt = BL.SelectWorkOrder("", "", "", "", "SelectHdPreviousData", "", "", "", "", "", "");
            //    if (dt.Rows.Count > 0)
            //    {
            //        TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
            //        //txtWoNo.Text = dt.Rows[0]["WoNo"].ToString();
            //        txtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
            //        TxtAdvanceAmount.Text = dt.Rows[0]["AdvanceAmt"].ToString();
            //        TxtBalanceAmount.Text = dt.Rows[0]["BalanceAmt"].ToString();
            //        TxtAsseValue.Text = dt.Rows[0]["AsseValue"].ToString();
            //        //TxtFreightCharges.Text = dt.Rows[0]["FreightCharges"].ToString();
            //        //TxtPackingCharges.Text = dt.Rows[0]["PackingCharges"].ToString();
            //        TxtAmorEDPer.Text = dt.Rows[0]["AmorEDPer"].ToString();
            //        TxtAmorTotal.Text = dt.Rows[0]["AmorEDAmt"].ToString();
            //        CmbStatus.Text = dt.Rows[0]["Status"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["WoDate"]) == "")
            //        {
            //            TxtWoDt.Text = "";
            //        }
            //        else
            //        {
            //            TxtWoDt.Text = (Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
            //        }
            //        TxtCustcode.Text = dt.Rows[0]["CustomerCode"].ToString();
            //        TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
            //        //txtCustOrdNo.Text = dt.Rows[0]["CustPoNo"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["CustPoDate"]) == "")
            //        {
            //            TxtCustOrderDt.Text = "";
            //        }
            //        else
            //        {
            //            TxtCustOrderDt.Text = (Convert.ToDateTime(dt.Rows[0]["CustPoDate"]).ToString("dd/MM/yyyy"));
            //        }
            //        TxtQuotNo.Text = dt.Rows[0]["QuotationNo"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
            //        {
            //            TxtQuotDate.Text = "";
            //        }
            //        else
            //        {
            //            TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
            //        }
            //        CmbOrderType.Text = dt.Rows[0]["PoType"].ToString();
            //        cmbType.Text = dt.Rows[0]["TypeofMode"].ToString();
            //        TxtDisPer.Text = dt.Rows[0]["DisPer"].ToString();
            //        TxtDisAmt.Text = dt.Rows[0]["DisAmt"].ToString();
            //        //txtPackFor.Text = dt.Rows[0]["PackPer"].ToString();
            //        txtPackForAmt.Text = dt.Rows[0]["PackAmt"].ToString();
            //        //txtEd.Text = dt.Rows[0]["EdPer"].ToString();
            //        txtedamt.Text = dt.Rows[0]["EdAmt"].ToString();
            //        //TxtCess.Text = dt.Rows[0]["CessPer"].ToString();
            //        //TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
            //        //TxtHCessPer.Text = dt.Rows[0]["ShPer"].ToString();
            //        //TxtHCessAmt.Text = dt.Rows[0]["ShAmt"].ToString();
            //        //cboTaxType.Text = dt.Rows[0]["TaxType"].ToString();
            //        //txtTax.Text = dt.Rows[0]["TaxPer"].ToString();
            //        txtTaxAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
            //        txtPayTerm.Text = dt.Rows[0]["CreditDay"].ToString();
            //        txtModeDespatch.Text = dt.Rows[0]["Despatch"].ToString();
            //        txtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
            //        txtFreight.Text = dt.Rows[0]["Freight"].ToString();
            //        TxtAgainstForm.Text = dt.Rows[0]["SalesTax"].ToString();
            //        TxtAmorTotal.Text = dt.Rows[0]["AmortisationAmt"].ToString();
            //        txtgrandtotal.Text = dt.Rows[0]["GrandTotal"].ToString();
            //        txtNetAmt.Text = dt.Rows[0]["NetTotal"].ToString();
            //        txtRndAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
            //        txtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
            //        TxtKKCessPer.Text = dt.Rows[0]["KKCessPer"].ToString();
            //        TxtKKCessAmount.Text = dt.Rows[0]["KKCessAmount"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
            //        {
            //            ChkOpen.Checked = true;
            //        }
            //        else
            //        {
            //            ChkOpen.Checked = false;
            //        }
            //        //TxtCessPer1.Text = dt.Rows[0]["CessPer1"].ToString();
            //        //TxtCessAmt1.Text = dt.Rows[0]["CessAmt1"].ToString();
            //        //TxtShPer1.Text = dt.Rows[0]["ShPer1"].ToString();
            //        //TxtShAmt1.Text = dt.Rows[0]["ShAmt1"].ToString();
            //        //TxtserTaxPer.Text = dt.Rows[0]["ServiceTaxper"].ToString();
            //        TxtSerTaxAmt.Text = dt.Rows[0]["ServiceTaxAmt"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["Schedule"]).ToString() == "1")
            //        {
            //            ChkSchedule.Checked = true;
            //        }
            //        else
            //        {
            //            ChkSchedule.Checked = false;
            //        }
            //        TxtAmountInWord.Text = dt.Rows[0]["AmdInWords"].ToString();
            //        ChkSchedule.Enabled = true;
            //        TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
            //        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            //        if (Convert.ToString(dt.Rows[0]["ChkRev"].ToString()) == "1")
            //        {
            //            ChkRev.Checked = true;
            //        }
            //        else
            //        {
            //            ChkRev.Checked = false;
            //        }
            //        TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();
            //        if (Convert.ToString(SW.SWGet_Name("RevisionDate", "Tbl_CustPo1Hd", "RevisionNo", dt.Rows[0]["RevisionNo"].ToString())) == "")
            //        {
            //            TxtRevisionDate.Text = "";
            //        }
            //        else
            //        {
            //            TxtRevisionDate.Text = Convert.ToDateTime(dt.Rows[0]["RevisionDate"]).ToString("dd/MM/yyyy");
            //        }
            //        TxtRevWoNo.Text = dt.Rows[0]["RevWoNo"].ToString();
            //        TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
            //        TxtTaxTotal.Text = dt.Rows[0]["TaxTotal"].ToString();
            //        TxtRevRemarks.Text = dt.Rows[0]["RevRemarks"].ToString();
            //        if (Convert.ToString(dt.Rows[0]["WoOpen"]).ToString() == "1")
            //        {
            //            label36.Visible = true;
            //            TxtPOValidtill.Visible = true;
            //            dateTimePicker2.Visible = true;
            //            label35.Visible = true;
            //        }
            //        else
            //        {
            //            //label36.Visible = false;
            //            //TxtPOValidtill.Visible = false;
            //            //dateTimePicker2.Visible = false;
            //            //label35.Visible = false;
            //            //TxtPOValidtill.Clear();
            //        }
            //        if (Convert.ToString(dt.Rows[0]["PovalidTill"]) == "")
            //        {
            //            TxtPOValidtill.Text = "";
            //        }
            //        else
            //        {
            //            TxtPOValidtill.Text = (Convert.ToDateTime(dt.Rows[0]["PovalidTill"]).ToString("dd/MM/yyyy"));
            //        }
            //        if (dt.Rows[0]["Cancel"].ToString() == "1")
            //        {
            //            ChkCancel.Checked = true;
            //            LblReason.Visible = true;
            //            TxtReason.Visible = true;
            //            ChkCancel.Enabled = false;
            //            TxtReason.Enabled = false;
            //        }
            //        else
            //        {
            //            LblReason.Visible = false;
            //            TxtReason.Visible = false;
            //            ChkCancel.Checked = false;
            //            ChkCancel.Enabled = true;
            //            TxtReason.Enabled = true;
            //        }
            //        TxtReason.Text = dt.Rows[0]["Reason"].ToString();
            //        CmbOrderType.Enabled = false;
            //        TxtSBCessAmt.Text = dt.Rows[0]["SBCessTotal"].ToString();
            //        CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
            //        CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
            //        CmbBussiness.Text = dt.Rows[0]["BussinessVertical"].ToString();
            //        string PreparedBy = dt.Rows[0]["UserId"].ToString();
            //        string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
            //        if (EmpCode != "")
            //        {
            //            TxtpreparedBy.Text = EmpCode;
            //        }
            //        else
            //        {
            //            TxtpreparedBy.Text = "";
            //        }
            //    }
            //    CalTotal();

                PanelLoadPrevious.Visible = true;
                tabControl1.Visible = false;
                PanelLoadPrevious.BringToFront();
                TxtLoadWorkOrder.Clear();
                //TxtLoadWorkOrder.Clear;
                FlexloadGrid.Rows.Count = 1;
                DataTable DS = new DataTable();
                DS = BL.SelectWorkOrder("", "", "", "", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexloadGrid.Rows.Add();
                        //FlexloadGrid[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                        FlexloadGrid[i + 1, 1] = DS.Rows[i]["WONo"].ToString();
                        FlexloadGrid[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                        FlexloadGrid[i + 1, 3] = DS.Rows[i]["CustomerCode"].ToString();
                        FlexloadGrid[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustomerCode"].ToString());              
                    }
                }
                SW.SWRowHeaderNocomp(FlexloadGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSchedule_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtKKCessPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAmorEDPer_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDisAmt_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void cmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbType.Text == "Export")
            {
                GrpCurrency.Visible = true;
                txtCurrencyCode.Clear();
                txtCurrencyValue.Clear();
            }
            else
            {
                GrpCurrency.Visible = false;
                txtCurrencyCode.Clear();
                txtCurrencyValue.Clear();
            }
        }

        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                FrmV.Show(this);
            }
        }

        private void txtCurrencyCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlpCurrency.Visible = true;
            }
        }

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlpCurrency.Visible = false;
            }
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Currency");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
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
        }

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Currency");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void BtnAutoGen_Click(object sender, EventArgs e)
        {
                try
            {

           if (TxtLocationCode.Text =="")
            {
                MessageBox.Show("Location Code Is Empty");
                return;
            }
           if (TxtCustcode.Text == "")
           {
               MessageBox.Show("Customer Code Is Empty");
               return;
           }
           if (CmbContractType.Text == "")
           {
               MessageBox.Show("ContractType Is Empty");
               return;
           }
           if (CmbSalesType.Text == "")
           {
               MessageBox.Show("Sales Type Is Empty");
               return;
           }
           if (cmbType.Text == "")
           {
               MessageBox.Show(" Type Is Empty");
               return;
           }
                if (CmbOrderType.Text == "")
           {
               MessageBox.Show("Order Type Is Empty");
               return;
           }

                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFilePath.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                    ImportExcelDatas(TxtFilePath.Text);


                    DataTable DS = new DataTable();
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    DS = BL.SelectWorkOrder("", "", TxtCustcode.Text, "", "AutoWoorder", "", "", "", "", "", "");
                    int row = DS.Rows.Count;
                    if (row > 0)
                    {

                        for (int i = 0; i < row; i++)
                        {
                            //PONO,PODATE,VALIDTILLDATE 

                            TxtPOValidtill.Text = (Convert.ToDateTime(DS.Rows[i]["VALIDTILLDATE"]).ToString("dd/MM/yyyy"));
                            txtCustOrdNo.Text = DS.Rows[i]["PONO"].ToString();
                            TxtCustOrderDt.Text = (Convert.ToDateTime(DS.Rows[i]["PODATE"]).ToString("dd/MM/yyyy"));

                            FillAuto(TxtCustcode.Text, DS.Rows[i]["PONO"].ToString(), "", "");
                            //ChkOpen.Checked = true;
                            //ChkSchedule.Checked=true;
                            StrAction = "Save";
                            //  CmbStatus.Text = "Approved";
                            CmbStatus.Text = "Pending";
                           //  AutoInsertTable("Insert");


                        }
                        MessageBox.Show("Excel Sheet Uploaded Successfully");
                        TxtFilePath.Text = "";
                    }
                }
                }

        

            catch (Exception ex)
            {
                if(ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                MessageBox.Show(ex.Message);
                }
            }
        }
          public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_WoOrderUpload";
           
                myexceldataquery = "select CUSTCODE,PONO,PODATE,VALIDTILLDATE,CUSTPARTNO,RATE,TAXPER,CGSTPER,SGSTPER,IGSTPER,UGSTPER,POLINENO from [Sheet1$]";
            
            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);
                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
          private void FillAuto(String Custcode,string wono,string PartNo,String PlanNo)
        {
            int RowCount = FlexGrdCustEnquiry.RowSel;
            RowCount = FlexGrdCustEnquiry.Rows.Count;

            DataTable DS2 = new DataTable  ();
            DS2 = BL.SelectWorkOrder(wono, "", TxtCustcode.Text, "", "Autowono", "", "", "", "", "", "");
           // DS2 = BL.Invoiceselect1GST(wono, "Autoplanno", PartNo, wono, Custcode, "", "", PlanNo, "", "", "", "", "");
                if (DS2.Rows.Count > 0)
                {
                    for (int i = 0; i < DS2.Rows.Count; i++)
                    {
                        FlexGrdCustEnquiry.Rows.Add();
                        FlexGrdCustEnquiry[i+1, 1] = DS2.Rows[i]["Itemcode"].ToString();// FrmViewNew.listvar;
                        FlexGrdCustEnquiry[i + 1, 2] = DS2.Rows[i]["ItemName"].ToString();// FrmViewNew.ListSubVar;
                        FlexGrdCustEnquiry[i + 1, 3] = DS2.Rows[i]["CustomerPartNo"].ToString();// FrmViewNew.ListSubVar2;
                        FlexGrdCustEnquiry[i + 1, 4] = "0.00";
                       // String Rate1 = SW.SWGet_NameTwo("Rate", "Tbl_CustItemDt", "CustomerCode", TxtCustcode.Text, "ItemCode", DS2.Rows[i]["Itemcode"].ToString());
                       // FlexGrdCustEnquiry[i + 1, 6] = Rate1;
                        FlexGrdCustEnquiry[i + 1, 6] = DS2.Rows[i]["RATE"].ToString();
                        FlexGrdCustEnquiry[i + 1, 5] = DS2.Rows[i]["UOM"].ToString();//FrmViewNew.ListSubVar1;
                        FlexGrdCustEnquiry[i + 1, 27] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", DS2.Rows[i]["Itemcode"].ToString());
                        FlexGrdCustEnquiry[i + 1, 8] = DS2.Rows[i]["AmorQty"].ToString();//FrmViewNew.ListSubVar3;
                        FlexGrdCustEnquiry[i + 1, 9] = DS2.Rows[i]["AmorRate"].ToString();//FrmViewNew.ListSubVar4;
                        FlexGrdCustEnquiry[i + 1, 13] = DS2.Rows[i]["TAXPER"].ToString();//FrmViewNew.ListSubVar5;
                        FlexGrdCustEnquiry[i + 1, 15] = "0.00";
                        FlexGrdCustEnquiry[i + 1, 16] = "0.00";
                        FlexGrdCustEnquiry[i + 1, 18] = "0.00";
                        FlexGrdCustEnquiry[i + 1, 30] = DS2.Rows[i]["POLINENO"].ToString();
                    }
                    CalTotal();
                    SubTotal();

                }
            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);

        }

          private void TxtLoadWorkOrder_DoubleClick(object sender, EventArgs e)
          {
              Callsearch("Filterload");
              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
              FrmV.ShowDialog(this);
          }

          private void TxtLoadWorkOrder_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if ((int)e.KeyCode == keyCode)
              {
                  Callsearch("Filterload");
                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                  FrmV.ShowDialog(this);
              }
              else
              {
                  e.SuppressKeyPress = false;
              }
          }

          private void TxtLoadWorkOrder_KeyPress(object sender, KeyPressEventArgs e)
          {
              if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
              {
                  Callsearch("Filterload");
                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                  FrmV.ShowDialog(this);
                  e.Handled = true;
              }
          }

          private void TxtLoadWorkOrder_TextChanged(object sender, EventArgs e)
          {
              if (TxtLoadWorkOrder.Text != "")
              {
                  FlexloadGrid.Rows.Count = 1;
                  DataTable DS = new DataTable();
                  DS = BL.SelectWorkOrder("", "", "", "", "TextChange", MdlAuto.StrAccYear, TxtLoadWorkOrder.Text, "", "", "", "");
                  int row = DS.Rows.Count;
                  if (row > 0)
                  {
                      for (int i = 0; i < row; i++)
                      {
                          FlexloadGrid.Rows.Add();
                         // FlexloadGrid[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                          FlexloadGrid[i + 1, 1] = DS.Rows[i]["WONo"].ToString();
                          FlexloadGrid[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                          FlexloadGrid[i + 1, 3] = DS.Rows[i]["CustomerCode"].ToString();
                          FlexloadGrid[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustomerCode"].ToString());
                      }
                  }
                  SW.SWRowHeaderNocomp(FlexloadGrid);
              }
          }

          private void Btnok1_Click(object sender, EventArgs e)
          {
             
              //int Count = 0;
              //int RowCount = FlexloadGrid.Rows.Count;
              //int j = 0, i = 0;
              //while (j < RowCount - 1)
              //{
              //    if (Convert.ToBoolean(FlexloadGrid[j + 1, 7]) != true)
              //    {
              //        Count = Count + 1;
              //        j = j + 1;
              //    }
              //    else
              //    {
              //        j = j + 1;
              //    }
              //}
              //if (RowCount != Count + 1)
              //{
              //    while (i < RowCount - 1)
              //    {
              //        if (Convert.ToBoolean(FlexloadGrid[i + 1, 7]) != true)
              //        {
              //            FlexloadGrid.Rows.Remove(FlexloadGrid.Rows[i + 1]);
              //            //RowCount = FlexloadGrid.Rows.FlexloadGrid;
              //            SW.SWRowHeaderNocomp(FlexloadGrid);
              //        }
              //        else
              //        {
              //            i = i + 1;
              //        }
              //    }
              ////}
              //int selectedRow = FlexEditWO.Row;
              //if (selectedRow >= 1)
              //{
                  //if (Convert.ToBoolean(FlexloadGrid[selectedRow, 7]) = true)
                  //{
                  //}
                 
                  string sp = (Convert.ToString(TxtLoadWorkOrder.Text));
                  string[] sps;
                  sps = sp.Split("/".ToCharArray());
                  txtWoNo.Text = Convert.ToString(TxtLoadWorkOrder.Text).Substring(sps[0].Length - 5, 5);
                  DisplayHeaderTableLoad(Convert.ToString(TxtLoadWorkOrder.Text));
                  DisplayDtTableLoad(Convert.ToString(TxtLoadWorkOrder.Text));
                  SW.SWFormButtonStatus(this, "save");
              //}
              PanelLoadPrevious.Visible = false;
              tabControl1.Visible = true;
          }

          private void FlexUpload_Click(object sender, EventArgs e)
          {
              int selectedRow = FlexUpload.Row;
              if (FlexUpload.ColSel == 6)
              {
                  if (Convert.ToString(txtWoNo.Text) != "")
                  {
                      DialogResult result = openFileDialog2.ShowDialog();
                      if (result == DialogResult.OK)
                      {
                          string file = openFileDialog2.FileName;
                          String filename = DialogResult.ToString();
                          FlexUpload[selectedRow, 1] = file;
                          FileExtension = Path.GetExtension(Convert.ToString(FlexUpload[selectedRow, 1]));
                      }
                  }
              }
              if (FlexUpload.ColSel == 7)
              {
                  if (Convert.ToString(txtWoNo.Text) != "")
                  {
                      if (Convert.ToString(FlexUpload[selectedRow, 1]) != "")
                      {
                           DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   string PAth = Convert.ToString(FlexUpload[selectedRow, 1]);
                                   string targetURL = "http:" + PAth;
                                   System.Diagnostics.Process.Start(targetURL);
                               }
                               else 
                               {
                                   System.Diagnostics.Process.Start(Convert.ToString(FlexUpload[selectedRow, 1]));
                               }
                           }
                           else
                           {
                               System.Diagnostics.Process.Start(Convert.ToString(FlexUpload[selectedRow, 1]));
                           }
                          
                      }
                  }
              }
          }

          private void BtnOkSpec_Click(object sender, EventArgs e)
          {
              string com = TxtLocationCode.Text + txtWoNo.Text;
              if (StrAction == "Update")
              {
                  if (ChkRev.Checked == true)
                  {
                      RevGen();
                  }
                  else
                  {
                      com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                  }
              }
              InnerDataDel1(DtData4);
              for (int j = 1; j < FlexSpecification.Rows.Count; j++)
              {
                  DRow4 = DtData4.NewRow();
                  DRow4["WoNo"] = com.ToString();
                  DRow4["PartNo"] = TxtPartCode1.Text;
                  DRow4["Category"] = TxtCategory.Text;
                  DRow4["Specification"] = Convert.ToString(FlexSpecification[j, 1]);
                  DRow4["EnquirySpecification"] = Convert.ToString(FlexSpecification[j, 2]);
                  DRow4["SINO"] = Convert.ToInt32(j);
                  DtData4.Rows.Add(DRow4);
                  DtAllocate4 = DtData4;
              }
              PnlSpecification.Visible = false;
              PnlSpecification.SendToBack();
          }
          private void InnerDataDel1(DataTable DT2)
          {
              try
              {
                  int CurrentRow = FlexGrdCustEnquiry.RowSel;
                  //string InvNo = Convert.ToString(TxtInvNo.Text);
                  int j = 0;
                  j = DT2.Rows.Count;
                  if ((j > 0))
                  {
                      while ((j > 0))
                      {
                          //string DCNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                          //string PlanNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                          string Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 34]);
                          string PartCode = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);

                          if ((DtData4.Rows[j - 1]["PartNo"].ToString() == PartCode & DtData4.Rows[j - 1]["Category"].ToString() == Category))
                          {
                              DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

          private void BtnCancelSpec_Click(object sender, EventArgs e)
          {
              PnlSpecification.Visible = false;
              FlexSpecification.Rows.Count = 1;
              PnlSpecification.SendToBack();
          }

          private void FlexSpecification_Enter(object sender, EventArgs e)
          {
              label42.Visible = true;
              label43.Visible = true;
          }

          private void FlexSpecification_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.F2)
              {
                  if (FlexSpecification.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlexSpecification);
                      SW.SWRowHeaderNocomp(FlexSpecification);
                  }
              }
              //if (FlexGrdCustEnquiry.ColSel == 14)
              //{
              if (e.KeyCode == Keys.Delete)
              {
                  int Row = FlexSpecification.RowSel;
                  int Col = FlexSpecification.ColSel;

                  FlexSpecification.Clear(ClearFlags.Content, Row, Col);

              }
              //}

              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlexSpecification);
                  SW.SWRowHeaderNocomp(FlexSpecification);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlexSpecification, FlexSpecification.Cols.Count, 13);
              }
              SW.SWRowHeaderNocomp(FlexSpecification);
          }

          private void FlexSpecification_Leave(object sender, EventArgs e)
          {
              label42.Visible = false;
              label43.Visible = false;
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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Workorder";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Workorder\\" + fileName + "." + sps.Last();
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
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Workorder";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Workorder\\" + fileName + "." + sps.Last();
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
              catch (System.IO.IOException e)
              {
                  Console.WriteLine(e.Message);
                  return;
              }
          }

          private void button1_Click(object sender, EventArgs e)
          {
              String com = TxtLocationCode.Text + txtWoNo.Text;
              if (StrAction == "Update")
              {
                  if (ChkRev.Checked == true)
                  {
                      RevGen();
                  }
                  else
                  {
                      com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                  }
              }
              for (int i = 1; i < FlexUpload.Rows.Count; i++)
              {
                  String Path = Convert.ToString(FlexUpload[i, 1]);
                  string item = Convert.ToString(com.ToString() + "-" + i) + TxtFPartCode.Text;
                  FileCopy(Path, item);
                  FlexUpload[i, 1] = Convert.ToString(UplodeFile);
              }
              //if (txtrte1.Text != "")
              //{
              //    String Path = Convert.ToString(txtrte1.Text);
              //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-'+ TxtAccYear.Text + "-1");
              //    FileCopy(Path, item);
              //    txtrte1.Text = Convert.ToString(UplodeFile);
              //}

              //if (txtrte2.Text != "")
              //{
              //    String Path = Convert.ToString(txtrte2.Text);
              //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
              //    FileCopy(Path, item);
              //    txtrte2.Text = Convert.ToString(UplodeFile);
              //}

              //if (txtrte3.Text != "")
              //{
              //    String Path = Convert.ToString(txtrte3.Text);
              //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-'+ TxtAccYear.Text + "-1");
              //    FileCopy(Path, item);
              //    txtrte3.Text = Convert.ToString(UplodeFile);
              //}

              //if (txtrte4.Text != "")
              //{
              //    String Path = Convert.ToString(txtrte4.Text);
              //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
              //    FileCopy(Path, item);
              //    txtrte4.Text = Convert.ToString(UplodeFile);
              //}

              //if (txtrte5.Text != "")
              //{
              //    String Path = Convert.ToString(txtrte5.Text);
              //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
              //    FileCopy(Path, item);
              //    txtrte5.Text = Convert.ToString(UplodeFile);
              //}
              int SelectedRow = FlexGrdCustEnquiry.Row;
              InnerDataDel(DtDataUpload);
              DataRow DRowUpload = null;
              for (int i = 1; i < FlexUpload.Rows.Count; i++)
              {
                  DRowUpload = DtDataUpload.NewRow();
                  DRowUpload["WoNo"] = com.ToString();
                  DRowUpload["PartCode"] = TxtFPartCode.Text;
                  DRowUpload["DrawingNo"] = Convert.ToString(FlexUpload[i, 0]);
                  DRowUpload["Path"] = Convert.ToString(FlexUpload[i, 1]);
                  DRowUpload["DrawingRevisionNo"] = Convert.ToString(FlexUpload[i, 2]);
                  if (Convert.ToString(FlexUpload[i, 3]) != "")
                  {
                      DRowUpload["CreatedDate"] = Convert.ToDateTime(FlexUpload[i, 3]).ToString("dd/MM/yyyy");
                  }
                  else
                  {
                      DRowUpload["CreatedDate"] = SW.SWDateNow();  
                  }
                     
                  DRowUpload["DrawingOwner"] = Convert.ToString(FlexUpload[i, 4]);
                  DRowUpload["DrawingBy"] = Convert.ToString(FlexUpload[i, 5]);
                  DRowUpload["SINo"] = Convert.ToInt32(i);
                  DtDataUpload.Rows.Add(DRowUpload);
                  DtAllocateUpload = DtDataUpload;
              }
              //if (DtAllocateUpload.Rows.Count > 0)
              //{
              //    FlexGrdCustEnquiry[SelectedRow, FlexGrdCustEnquiry.Cols.Count - 1] = DtAllocateUpload.Rows.Count + " Attachment Available";
               
              //}
              MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
              panel1.Visible = false;
          }

          private void btncncl_Click(object sender, EventArgs e)
          {
              // button1.Visible = false;
              FlexUpload.Rows.Count = 1;
              FlexUpload.Rows.Count = 2;
              panel1.Visible = false;
              panel1.SendToBack();
              FlexUpload.Visible = false;
          }

          private void FlexAdditionalCharges_AfterDragRow(object sender, DragRowColEventArgs e)
          {

          }

          private void FlexAdditionalCharges_AfterEdit(object sender, RowColEventArgs e)
          {
              Stringcheck();
          }

          private void FlexAdditionalCharges_Click(object sender, EventArgs e)
          {
              CalTotal();
          }

          private void FlexAdditionalCharges_Enter(object sender, EventArgs e)
          {
              if (FlexAdditionalCharges.ColSel == 7 || FlexAdditionalCharges.ColSel == 8)
              {
                  //CalTotal();
                  CalTotal();
              }
          }

          private void FlexAdditionalCharges_EnterCell(object sender, EventArgs e)
          {
              if (FlexAdditionalCharges.ColSel == 9 || FlexAdditionalCharges.ColSel == 2)
              {
                  lblhelp1.Visible = true;
                  LblInsRow.Visible = true;
                  LblDelRow.Visible = true;
              }
              else
              {
                  lblhelp1.Visible = false;
                  LblInsRow.Visible = false;
                  LblDelRow.Visible = false;
              }
          }

          private void FlexAdditionalCharges_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;

              }
              if ((int)e.KeyCode == keyCode)
              {
                  //if (CostEstimationNo != "" && CostEstimationNo != null)
                  //{
                  if (FlexAdditionalCharges.ColSel == 2)
                  {
                      Callsearch("PARTENQUIRY");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
                  if (FlexAdditionalCharges.ColSel == 9)
                  {
                      Callsearch("GSTPER");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
                  //}
              }
              if (e.KeyCode == Keys.F2)
              {
                  if (FlexAdditionalCharges.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlexAdditionalCharges);
                      SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                  }
              }
              if (FlexAdditionalCharges.ColSel == 8)
              {
                  if (e.KeyCode == Keys.Delete)
                  {
                      int Row = FlexAdditionalCharges.RowSel;
                      int Col = FlexAdditionalCharges.ColSel;

                      FlexAdditionalCharges.Clear(ClearFlags.Content, Row, Col);

                  }
              }

              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlexAdditionalCharges);
                  SW.SWRowHeaderNocomp(FlexAdditionalCharges);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlexAdditionalCharges, FlexAdditionalCharges.Cols.Count, 13);
              }
          }

          private void FlexAdditionalCharges_KeyDownEdit(object sender, KeyEditEventArgs e)
          {

          }

          private void FlexAdditionalCharges_KeyPress(object sender, KeyPressEventArgs e)
          {
              if (FlexAdditionalCharges.ColSel == 2)
              {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      Callsearch("PARTENQUIRY");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
              }
              if (FlexAdditionalCharges.ColSel == 9)
              {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      Callsearch("GSTPER");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
              }
          }

          private void FlexAdditionalCharges_KeyUp(object sender, KeyEventArgs e)
          {
              CalTotal();
          }

          private void FlexAdditionalCharges_Leave(object sender, EventArgs e)
          {
              CalTotal();
              lblhelp1.Visible = false;
              LblInsRow.Visible = false;
              LblDelRow.Visible = false;
          }

          private void FlexAdditionalCharges_LeaveCell(object sender, EventArgs e)
          {
              CalTotal();
              if (FlexAdditionalCharges.ColSel == 9 || FlexAdditionalCharges.ColSel == 2)
              {
                  lblhelp1.Visible = true;
                  LblInsRow.Visible = true;
                  LblDelRow.Visible = true;
              }
              else
              {
                  lblhelp1.Visible = false;
                  LblInsRow.Visible = false;
                  LblDelRow.Visible = false;
              }
          }

          private void FlexAdditionalCharges_MouseDoubleClick(object sender, MouseEventArgs e)
          {
              try
              {
                  //if (TxtQuotNo.Text != "")
                  //{
                      if (FlexAdditionalCharges.ColSel == 2)
                      {
                          Callsearch("PARTENQUIRY");
                           SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                          FrmV.Show(this);
                      }
                      if (FlexAdditionalCharges.ColSel == 9)
                      {
                          Callsearch("GSTPER");
                          SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                          FrmV.ShowDialog(this);
                      }
                  //}
                  //else
                  //{
                  //    MessageBox.Show("Select QuotationNo", SW.strCompanyName);
                  //}
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void FlxTerms_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
              }
              if ((int)e.KeyCode == keyCode)
              {
                  //if (FlxTerms.ColSel == 1)
                  //{
                  //    Callsearch("Terms");
                  //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                  //    FrmV.ShowDialog(this);
                  //}
              }
              if (e.KeyCode == Keys.F2)
              {
                  if (FlxTerms.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlxTerms);
                      SW.SWRowHeaderNocomp(FlxTerms);
                  }
              }
              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlxTerms);
                  SW.SWRowHeaderNocomp(FlxTerms);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlxTerms, FlxTerms.Cols.Count, 13);
              }
              SW.SWRowHeaderNocomp(FlxTerms);
          }

          private void FlexTesting_EnterCell(object sender, EventArgs e)
          {

              if (FlexTesting.ColSel == 1)
              {
                  lblhelp1.Visible = true;
                  LblInsRow.Visible = true;
                  LblDelRow.Visible = true;
              }
              else
              {
                  lblhelp1.Visible = false;
                  LblInsRow.Visible = false;
                  LblDelRow.Visible = false;
              }
          }

          private void FlexTesting_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;

              }
              if ((int)e.KeyCode == keyCode)
              {
                  if (FlexTesting.ColSel == 1)
                  {
                      Callsearch("TestingList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }

              }
              if (e.KeyCode == Keys.F2)
              {
                  if (FlexTesting.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlexTesting);
                      SW.SWRowHeaderNocomp(FlexTesting);
                  }
              }
              if (FlexTesting.ColSel == 8)
              {
                  if (e.KeyCode == Keys.Delete)
                  {
                      int Row = FlexTesting.RowSel;
                      int Col = FlexTesting.ColSel;
                      FlexTesting.Clear(ClearFlags.Content, Row, Col);
                  }
              }

              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlexTesting);
                  SW.SWRowHeaderNocomp(FlexTesting);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlexTesting, FlexTesting.Cols.Count, 13);
              }
          }

          private void FlexTesting_KeyPress(object sender, KeyPressEventArgs e)
          {
              if (FlexTesting.ColSel == 1)
              {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      Callsearch("TestingList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
              }
          }

          private void FlexTesting_Leave(object sender, EventArgs e)
          {
              lblhelp1.Visible = false;
              LblInsRow.Visible = false;
              LblDelRow.Visible = false;
          }

          private void FlexTesting_LeaveCell(object sender, EventArgs e)
          {
              if (FlexTesting.ColSel == 1)
              {
                  lblhelp1.Visible = true;
                  LblInsRow.Visible = true;
                  LblDelRow.Visible = true;
              }
              else
              {
                  lblhelp1.Visible = false;
                  LblInsRow.Visible = false;
                  LblDelRow.Visible = false;
              }
          }

          private void FlexTesting_MouseDoubleClick(object sender, MouseEventArgs e)
          {
              try
              {
                  if (FlexTesting.ColSel == 1)
                  {
                      Callsearch("TestingList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.Show(this);
                  }
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void FlxCertification_EnterCell(object sender, EventArgs e)
          {

          }

          private void FlxCertification_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;

              }
              if ((int)e.KeyCode == keyCode)
              {
                  if (FlxCertification.ColSel == 1)
                  {
                      Callsearch("CertificationList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }

              }
              if (e.KeyCode == Keys.F2)
              {
                  if (FlxCertification.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlxCertification);
                      SW.SWRowHeaderNocomp(FlxCertification);
                  }
              }
              if (FlxCertification.ColSel == 8)
              {
                  if (e.KeyCode == Keys.Delete)
                  {
                      int Row = FlxCertification.RowSel;
                      int Col = FlxCertification.ColSel;
                      FlxCertification.Clear(ClearFlags.Content, Row, Col);
                  }
              }

              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlxCertification);
                  SW.SWRowHeaderNocomp(FlxCertification);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlxCertification, FlxCertification.Cols.Count, 13);
              }
          }

          private void FlxCertification_KeyPress(object sender, KeyPressEventArgs e)
          {
              if (FlxCertification.ColSel == 1)
              {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      Callsearch("CertificationList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.ShowDialog(this);
                  }
              }
          }

          private void FlxCertification_Leave(object sender, EventArgs e)
          {
              lblhelp1.Visible = false;
              LblInsRow.Visible = false;
              LblDelRow.Visible = false;
          }

          private void FlxCertification_MouseDoubleClick(object sender, MouseEventArgs e)
          {
              try
              {

                  if (FlxCertification.ColSel == 1)
                  {
                      Callsearch("CertificationList");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
                      FrmV.Show(this);
                  }
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void BtnAttachment_Click(object sender, EventArgs e)
          {
              try
              {

                  DialogResult result = openFileDialog2.ShowDialog();
                  if (result == DialogResult.OK)
                  {
                      string file = openFileDialog2.FileName;
                      String filename = DialogResult.ToString();
                      TxtFilePath.Text = file;
                      FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                      String Pathnew = Convert.ToString(TxtFilePath.Text);
                      string item = Convert.ToString(TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text);
                      FileCopy(Pathnew, item);
                      TxtFilePath.Text = Convert.ToString(UplodeFile);
                  }
                  //String Path = Convert.ToString(TxtCert1.Text);
                  //string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-1");
                  //FileCopy(Path, item);
                  //TxtCert1.Text = Convert.ToString(UplodeFile);
                  
              }

              catch (Exception ex)
              {
                  System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                  System.Diagnostics.StackFrame sf = st.GetFrame(0);
                  BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void PicPreview_Click(object sender, EventArgs e)
          {

             if (Convert.ToString(TxtFilePath.Text) != "")
              {
                  System.Diagnostics.Process.Start(Convert.ToString(TxtFilePath.Text));
              }
              else
              {
                  MessageBox.Show("Attachment not available", SW.strCompanyName);
              }
          }
          private void InnerTotal()
          {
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

          private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
          {
              if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
              {
                  InnerTotal();
                  if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                  {

                      if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule  Date") == false)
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

          private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
          {
              if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
              {
                  InnerTotal();
                  if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                  {

                      if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "PoSchedule Date") == false)
                      {
                          GrdSchDt.CurrentRow.Cells[0].Value = "";
                          GrdSchDt.Focus();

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
          private void InnerDataDelF2(DataTable DT1, String WoNo, String PartCode)
          {

              int j = 0;
              j = DT1.Rows.Count;
              if ((j > 0))
              {
                  while ((j > 0))
                  {
                      if ((DtData1.Rows[j - 1]["WoNo"].ToString() == WoNo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode))
                      {
                          DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                      }
                      j -= 1;
                  }
              }

          }

          private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
          {
              string com = TxtLocationCode.Text + txtWoNo.Text;
              if (StrAction == "Update")
              {
                  if (ChkRev.Checked == true)
                  {
                      RevGen();
                  }
                  else
                  {
                      com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                  }
              }
              int CurrentRow = FlexGrdCustEnquiry.Row;
              int keyCode = (int)Keys.F2;
              if ((int)e.KeyCode == keyCode)
              {
                  if (GrdSchDt.Rows.Count > 0)
                  {
                      String WoNo, PartCode;
                      WoNo = com;
                      PartCode = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                      InnerDataDelF2(DtData1, WoNo, PartCode);
                      SW.STRowDelete(GrdSchDt);
                  }
              }
              SW.SWRowHeaderNo(GrdSchDt);
          }

          private void btnOk_Click(object sender, EventArgs e)
          {
              int CurrentRow = FlexGrdCustEnquiry.Row;
              if (SW.SWGridValidate(GrdSchDt))
              {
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
                  double qty = Convert.ToDouble(txtschqty.Text);
                  double count = 0.0;
                  double a = 0.0;
                  for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
                  {
                      if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                      {
                          MessageBox.Show("Schedule Date should not be empty Row No::" + (i + 1), SW.strCompanyName);
                          goto Skip;
                      }
                      else
                      {
                          count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                          a = a + count;
                      }
                  }
                  //for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                  //{
                  //    String Month1;
                  //    Month1 = Cmbmonth.Text;
                  //    String Month2;
                  //    Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                  //    if (Month2 != Month1)
                  //    {
                  //        MessageBox.Show(" Schedule date should be for Schedule Month:" + Month1, SW.strCompanyName);
                  //        return;
                  //    }
                  //}
                  //for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                  //{
                  //    String year;
                  //    year = TxtYr.Text;
                  //    String year1;
                  //    year1 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("yyyy");
                  //    if (year1 != year)
                  //    {
                  //        MessageBox.Show("Schedule date should be for Schedule year:" + year, SW.strCompanyName);
                  //        return;
                  //    }
                  //}



                  if (qty == a)
                  {
                      DataTable_Read();
                      Visibletrue();
                      groupBox1.Visible = true;
                      groupBox2.Visible = true;
                      groupBox3.Visible = true;
                      GrpInnSchedule.Visible = false;
                      //groupBox4.Visible = true;
                      FlexGrdCustEnquiry.Visible = true;
                      GrdSchDt.Visible = false;
                      FlexGrdCustEnquiry.Col = 6;
                  }
                  else
                  {
                      MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                  }
              }
          Skip:
              return;
          }
          public void DataTable_Read()
          {
              string com = TxtLocationCode.Text + txtWoNo.Text;
              if (StrAction == "Update")
              {
                  if (ChkRev.Checked == true)
                  {
                      RevGen();
                  }
                  else
                  {
                      com = TxtLocationCode.Text + txtWoNo.Text + '/' + txtAccYear.Text;
                  }
              }
              int CurrentRow = FlexGrdCustEnquiry.Row;
              InnerDataDelSch(DtData1);
              for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
              {
                  DRow1 = DtData1.NewRow();
                  DRow1["WoNo"] = com.ToString();
                  DRow1["MonthSchNo"] = TxtLocationCode.Text + TmpIncsch + '/' + txtAccYear.Text;
                  DRow1["PartCode"] = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                  if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) != "")
                  {
                      DRow1["ScheduleDate"] = (Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                  }
                  else
                  {
                      DRow1["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                  }
                  DRow1["SchQty"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                  DRow1["PoLineNo"] = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 30]);
                  DRow1["SINO"] = Convert.ToInt16(i + 1);
                  DRow1["RowNo"] = Convert.ToInt16(i);
                  DtData1.Rows.Add(DRow1);
                  DtAllocate1 = DtData1;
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

          private void btnCancle_Click(object sender, EventArgs e)
          {
              FlexGrdCustEnquiry.Visible = true;
              GrpInnSchedule.Visible = false;
              //groupBox4.Visible = true;
              GrdSchDt.Visible = false;
              Visibletrue();
              FlexGrdCustEnquiry.Col = 6;
          }

          private void FlexGrdCustEnquiry_ChangeUICues(object sender, UICuesEventArgs e)
          {

          }

          private void FlexUpload_KeyDown(object sender, KeyEventArgs e)
          {
              if (e.KeyCode == Keys.F2)
              {
                  if (FlexUpload.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlexUpload);
                      //SW.SWRowHeaderNocomp(FlexUpload);
                  }
              }
              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlexUpload);
                  //SW.SWRowHeaderNocomp(FlexUpload);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlexUpload, FlexUpload.Cols.Count, 13);
              }
              //SW.SWRowHeaderNocomp(FlexUpload);
          }

          private void FlexGrdCustEnquiry_LeaveCell(object sender, EventArgs e)
          {
              try
              {
                  //if (FlexGrdCustEnquiry.ColSel == 3 || FlexGrdCustEnquiry.ColSel == 5 || FlexGrdCustEnquiry.ColSel == 6 || FlexGrdCustEnquiry.ColSel == 4 || FlexGrdCustEnquiry.ColSel == 8 || FlexGrdCustEnquiry.ColSel == 9 || FlexGrdCustEnquiry.ColSel == 11)
                  //{
                  String Code = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);

                  if (Code == "SEZ")
                  {

                      Double _Rate, _Amount, _Qty;
                      for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                      {
                          _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                          _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);


                          _Amount = Convert.ToDouble(_Qty * _Rate);
                          FlexGrdCustEnquiry[i + 1, 7] = (Convert.ToDouble(_Amount));


                          txtgrandtotal.Text = _Amount.ToString("0.00");

                          TxtSubtotalNew.Text = (Convert.ToString(_Amount));


                          TxtDisAmt.Text = "0.00";

                          TxtAmorTotal.Text = "0.00";

                          TxtAdditionalCharges.Text = "0.00";

                          TxtGstTotal.Text = "0.00";

                          TxtTaxTotal.Text = "0.00";

                          txtRndAmt.Text = "0.00";

                          TxtDisPer.Text = "0.00";
                          TxtAdvanceAmount.Text = "0.00";

                          txtPackForAmt.Text = "0.00";

                          txtFreight.Text = "0.00";

                          TxtBalanceAmount.Text = "0.00";
                      }
                  }

                  else
                  {
                      SubTotal();
                  }
                  //}
                  if (FlexGrdCustEnquiry.ColSel == 0)
                  {
                      lblhelp1.Visible = false;
                  }
                  if (FlexGrdCustEnquiry.Rows.Count > 1)
                  {
                      LblDelRow.Visible = true;
                  }
                  else
                  {
                      LblDelRow.Visible = false;
                  }
                  LblInsRow.Visible = false;


                  String CustomerType;

                  CustomerType = SW.SWGet_Name("CustomerType", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);


                  if (CustomerType == "SEZ")
                  {
                  }
                  else
                  {
                      CalTotal();
                  }

               //   CalTotal();

                  if (FlexGrdCustEnquiry.ColSel == 11)
                  {
                      CalTotal();
                  }

                  if (FlexGrdCustEnquiry.ColSel == 4)
                  {
                      int Currentrow = FlexGrdCustEnquiry.Row;
                      string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                      if (Sch == "1")
                      {
                          if (Currentrow >= 1)
                          {

                              if (Convert.ToDouble(FlexGrdCustEnquiry[Currentrow, 4]) > 0.00)
                              {
                                  TxtPartNo.Text = Convert.ToString(FlexGrdCustEnquiry[Currentrow, 1]);
                                  txtPartname.Text = Convert.ToString(FlexGrdCustEnquiry[Currentrow, 2]);
                                  txtschqty.Text = Convert.ToString(FlexGrdCustEnquiry[Currentrow, 4]);
                                  GrdSchDt.Visible = true;
                                  GrpInnSchedule.Visible = true;
                                  GrpInnSchedule.BringToFront();
                                  if (DtData1.Rows.Count >= 1)
                                  {
                                      FillInnerGridSch(DtData1, "DtData1");
                                  }
                                  InnerTotal();
                                  Visiblefalse();
                              }
                              else
                              {
                                  if (ChkOpen.Checked == false)
                                  {
                                      FlexGrdCustEnquiry.Col = 4;
                                      MessageBox.Show("Enter Qty", SW.strCompanyName);
                                  }
                              }
                          }

                      }

                      DataSet dt = new DataSet();
                      dt = BL.Salessettingscreen("Selecthd", "");
                      int row = dt.Tables[0].Rows.Count;
                      if (row > 0)
                      {
                          if (Convert.ToString(dt.Tables[0].Rows[0]["MultipleRate"]) == "1")
                          {
                              if(TxtQuotNo.Text=="")
                              {

                                  if (Convert.ToDouble(FlexGrdCustEnquiry[Currentrow, 4]) > 0.00)
                                  {
                                      Double Qty = 0;
                                      Qty = Convert.ToDouble(FlexGrdCustEnquiry[Currentrow, 4]);
                                      DataTable dt1 = new DataTable();
                                      dt1 = BL.SelectWorkOrder(Convert.ToString(FlexGrdCustEnquiry[Currentrow, 1]), TxtCustcode.Text, "", "", "selectRateCustomer", Convert.ToString(Qty), "", "", "", "", "");

                                      int row1 = dt1.Rows.Count;
                                      if (dt1.Rows.Count > 0)
                                      {

                                          FlexGrdCustEnquiry[Currentrow, 6] = dt1.Rows[0]["Rate"].ToString();
                                      }
                                  }
                              }
                          }
                      }

                  }


                  if (FlexGrdCustEnquiry.ColSel == 26)
                  {
                      int currow = FlexGrdCustEnquiry.RowSel;
                      string sql1 = SW.SWGet_Name("maincode", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[currow, 1]));
                      dt = BL.SelectItemDetails(sql1, "Custrev", "", "", "", "", "");
                      int row1 = dt.Rows.Count;
                      if (dt.Rows.Count > 0)
                      {
                          for (int i = 0; i < row1; i++)
                          {
                              if (Convert.ToString(FlexGrdCustEnquiry[currow, 28]).ToString() == dt.Rows[i]["RevNo"].ToString())
                              {
                                  FlexGrdCustEnquiry[currow, 28] = dt.Rows[i]["RevNo"].ToString();
                              }
                              else
                              {
                                  MessageBox.Show("please select the Final revision", SW.strCompanyName);
                                  FlexGrdCustEnquiry[currow, 28] = "";
                              }
                          }
                      }
                      else
                      {
                          MessageBox.Show("please select the PartNo", SW.strCompanyName);
                      }
                  }



                  //int currow1 = FlexGrdCustEnquiry.RowSel;
                  //if (currow1 > 1)
                  //{
                  //    if (SW.SWFlexGridCheckReaptedTwo(FlexGrdCustEnquiry, Convert.ToString(FlexGrdCustEnquiry[currow1, 1]), Convert.ToString(FlexGrdCustEnquiry[currow1, 28]), 1, 28))
                  //    {

                  //    }
                  //    else
                  //    {
                  //        MessageBox.Show("This Part Already Exist", SW.strCompanyName);

                  //    }
                  //}

              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
          {
              if (e.KeyCode == Keys.F2)
              {
                  if (FlxDoc.Rows.Count > 1)
                  {
                      SW.C1RowDelete(FlxDoc);
                      SW.SWRowHeaderNocomp(FlxDoc);
                  }
              }
              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlxDoc);
                  SW.SWRowHeaderNocomp(FlxDoc);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlxDoc, FlxDoc.Cols.Count, 13);
              }
              SW.SWRowHeaderNocomp(FlxDoc);
          }

          private void FlxTerms_KeyPress(object sender, KeyPressEventArgs e)
         {
          //    Callsearch("Terms");
          //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
          //    FrmV.ShowDialog(this);
          }

          private void FlxTerms_DoubleClick(object sender, EventArgs e)
          {
              //Callsearch("Terms");
              //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOGST");
              //FrmV.ShowDialog(this);
          }

          private void txtCustOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidatenew(txtCustOrdNo, e);
          }

          private void txtCustOrdNo_KeyDown(object sender, KeyEventArgs e)
          {
              //SW.SpaceValidate(txtCustOrdNo, e);
          }

          private void Add_Click(object sender, EventArgs e)
          {

          }

          //private void TxtSWoNo_TextChanged(object sender, EventArgs e)
          //{

          //}
      
        

    }
}
