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
    public partial class WorkOrder : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        DataTable DS = new DataTable();
        int _intIncNo, _RevIncNo;
        String TmprevInc;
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

        public WorkOrder(string WoNo = "")
        {
            InitializeComponent();
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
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
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                label17.Visible = true;
                CmbStatus.Visible = true;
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
                }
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
            //if (txtPackFor.Text == "") txtPackFor.Text = "0.00";
            if (txtPackForAmt.Text == "") txtPackForAmt.Text = "0.00";
            //if (txtEd.Text == "") txtEd.Text = "0.00";
            if (txtedamt.Text == "") txtedamt.Text = "0.00";
            //if (TxtCess.Text == "") TxtCess.Text = "0.00";
            //if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            //if (TxtHCessPer.Text == "") TxtHCessPer.Text = "0.00";
            //if (TxtHCessAmt.Text == "") TxtHCessAmt.Text = "0.00";
            //if (txtTax.Text == "") txtTax.Text = "0.00";
            if (txtTaxAmt.Text == "") txtTaxAmt.Text = "0.00";
            if (txtFreight.Text == "") txtFreight.Text = "0.00";
            if (TxtAmorTotal.Text == "") TxtAmorTotal.Text = "0.00";
            if (txtgrandtotal.Text == "") txtgrandtotal.Text = "0.00";
            if (txtNetAmt.Text == "") txtNetAmt.Text = "0.00";
            if (txtRndAmt.Text == "") txtRndAmt.Text = "0.00";
            //if (TxtCessPer1.Text == "") TxtCessPer1.Text = "0.00";
            //if (TxtCessAmt1.Text == "") TxtCessAmt1.Text = "0.00";
            //if (TxtShPer1.Text == "") TxtShPer1.Text = "0.00";
            //if (TxtShAmt1.Text == "") TxtShAmt1.Text = "0.00";
            //if (TxtserTaxPer.Text == "") TxtserTaxPer.Text = "0.00";
            if (TxtSerTaxAmt.Text == "") TxtSerTaxAmt.Text = "0.00";
            if (TxtAdvanceAmount.Text == "") TxtAdvanceAmount.Text = "0.00";
            if (TxtBalanceAmount.Text == "") TxtBalanceAmount.Text = "0.00";
            if (TxtAgainstForm.Text == "") TxtAgainstForm.Text = "0.00";
            if (TxtSBCessAmt.Text == "") TxtSBCessAmt.Text = "0.00";
            if (TxtKKCessPer.Text == "") TxtKKCessPer.Text = "0.00";
            if (TxtKKCessAmount.Text == "") TxtKKCessAmount.Text = "0.00";
        }
        private void TxtboxClear()
        {
            //TxtCess.Clear();
            //TxtCessAmt.Clear();
            //TxtHCessPer.Clear();
            //TxtHCessAmt.Clear();
            //txtTax.Clear();
            txtTaxAmt.Clear();
            //TxtCessPer1.Clear();
            //TxtCessAmt1.Clear();
            //txtEd.Clear();
            txtedamt.Clear();
            //TxtserTaxPer.Clear();
            TxtSerTaxAmt.Clear();
            //TxtShPer1.Clear();
            //TxtShAmt1.Clear();
            TxtAmorTotal.Clear();
            txtgrandtotal.Clear();
            txtRndAmt.Clear();
            txtNetAmt.Clear();
            //txtPackFor.Clear();
            txtPackForAmt.Clear();
            TxtDisAmt.Clear();
            TxtDisPer.Clear();
            TxtAgainstForm.Clear();
            TxtBalanceAmount.Clear();
            TxtAdvanceAmount.Clear();
            TxtSBCessAmt.Clear();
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
                    FlexGrdCustEnquiry[i + 1, 6] = "0.00";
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
            }
        }
        private void CalTotal()
        {
            try
            {
                digit();
                Stringcheck();
                Double _Qty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, TotSBTaxAmt, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                _SerTaxper, _SBTaxPer, _SerTaxAmt = 0.00, _SBTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _TotTaxAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00; TotSBTaxAmt = 0.00;
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00, _AmorAmt = 0.00;
                //double AmorEDPer = 0.00; TotAmorAmt = 0.00; AmorEDAmt = 0.00;
                //Double TotEDAmount, TotSalesTaxAmt, TotSerTaxAmt, TotPackAmt, TotAmt, GridTotAmt;

                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                    _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    FlexGrdCustEnquiry[i + 1, 7] = Convert.ToDouble(Math.Round(_Amount,2));
                    _AmorAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);

                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 20]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 20]) != "")
                    {
                        _PFPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 20]);
                        //if (_PFPer > 100)
                        //{
                        //    MessageBox.Show("Packing Percentage Should Not Be Greater Than 100");
                        //    FlexGrdCustEnquiry[i + 1, 16] = "0.00";
                        //}
                        //else
                        //{
                        _PFAmt = _PFPer * _Qty;
                        FlexGrdCustEnquiry[i + 1, 21] = Convert.ToString(_PFAmt);
                        //   }
                    }

                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 11]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 11]) != "")
                    {
                        _EdPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 11]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            FlexGrdCustEnquiry[i + 1, 11] = "0.00";
                        }
                        else
                        {
                            _EdAmt = _EdPer * ((_Amount + _AmorAmt + _PFAmt) / 100);
                            FlexGrdCustEnquiry[i + 1, 12] = Convert.ToString(_EdAmt);
                        }
                        TxtAmorEDPer.Text = _EdPer.ToString();
                        double AmorEDPer = Convert.ToDouble(TxtAmorEDPer.Text);
                        double TotAmorAmt = Convert.ToDouble(TxtAmorTotal.Text);
                        double AmorEDAmt = AmorEDPer * (TotAmorAmt / 100);
                        TxtAmorEDAmount.Text = AmorEDAmt.ToString();
                    }
                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 14]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 14]) != "")
                    {
                        _TaxPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 14]);
                        if (_TaxPer > 100)
                        {
                            MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                            FlexGrdCustEnquiry[i + 1, 14] = "0.00";
                        }
                        else
                        {
                            _TaxAmt = _TaxPer * ((_Amount + _EdAmt + _AmorAmt + _PFAmt) / 100);
                            FlexGrdCustEnquiry[i + 1, 15] = Convert.ToString(_TaxAmt);
                        }
                    }
                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 16]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 16]) != "")
                    {
                        _SerTaxper = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 16]);
                        if (_SerTaxper > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            FlexGrdCustEnquiry[i + 1, 16] = "0.00";
                        }
                        else
                        {
                            _SerTaxAmt = _SerTaxper * ((_Amount + _AmorAmt) / 100);
                            FlexGrdCustEnquiry[i + 1, 17] = Convert.ToString(_SerTaxAmt);
                        }
                    }
                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 18]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 18]) != "")
                    {
                        _SBTaxPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 18]);
                        if (_SBTaxPer > 100)
                        {
                            MessageBox.Show("Swachh Bharat Tax Percentage Should Not Be Greater Than 100");
                            FlexGrdCustEnquiry[i + 1, 18] = "0.00";
                        }
                        else
                        {
                            _SBTaxAmt = _SBTaxPer * ((_Amount + _AmorAmt) / 100);
                            FlexGrdCustEnquiry[i + 1, 19] = Convert.ToString(_SBTaxAmt);
                        }
                    }
                    if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 22]) != null || Convert.ToString(FlexGrdCustEnquiry[i + 1, 22]) != "")
                    {
                        _PFPer = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]);
                        //if (_PFPer > 100)
                        //{
                        //    MessageBox.Show("Forwarding Percentage Should Not Be Greater Than 100");
                        //    FlexGrdCustEnquiry[i + 1, 18] = "0.00";
                        //}
                        //else
                        //{
                        _ForwardingAmt = _PFPer * _Qty;
                        //_ForwardingAmt = _PFPer * (_Qty) ;
                        FlexGrdCustEnquiry[i + 1, 23] = Convert.ToString(_ForwardingAmt);
                        //  }
                    }

                    _TotTaxAmt = _Amount + _EdAmt + _TaxAmt + _SerTaxAmt + _SBTaxAmt + _PFAmt + _ForwardingAmt + _AmorAmt;
                    FlexGrdCustEnquiry[i + 1, 24] = Convert.ToString(_TotTaxAmt);

                    FlexGrdCustEnquiry[i + 1, 7] =Math.Round(Convert.ToDouble(_Amount));

                    TotEDAmt = TotEDAmt + _EdAmt;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    TotSBTaxAmt = TotSBTaxAmt + _SBTaxAmt;
                    _TotalAmt = _TotalAmt + _Amount;
                    OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    _OverForwardingAmt += _ForwardingAmt;
                }
                String a = _TotalAmt.ToString();
                txtgrandtotal.Text = _TotalAmt.ToString();
                TxtTaxTotal.Text = OverTaxAmt.ToString();
                txtedamt.Text = TotEDAmt.ToString();
                txtTaxAmt.Text = TotSalesTax.ToString();
                TxtSerTaxAmt.Text = TotSerTax.ToString();
                TxtSBCessAmt.Text = TotSBTaxAmt.ToString();
                txtPackForAmt.Text = OverPackAmt.ToString();
                txtFreight.Text = _OverForwardingAmt.ToString();
                OverTotAmt = _TotalAmt + OverTaxAmt + OverPackAmt;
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
                    if (TxtDisPer.Text != "")
                    {
                        Double DisPer = Convert.ToDouble(TxtDisPer.Text);
                        Double DisAmt = DisPer * (((Convert.ToDouble(txtgrandtotal.Text)) + (Convert.ToDouble(TxtAmorTotal.Text))) / 100);
                        TxtDisAmt.Text = STCOM.STRndFormatNo(DisAmt, 2).ToString();
                    }
                    //if (txtPackFor.Text != "")
                    //{
                    //    Double PFPer = Convert.ToDouble(txtPackFor.Text);
                    //    Double PFAmt = PFPer * ((Convert.ToDouble(txtgrandtotal.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    txtPackForAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                    //}
                    //if (txtEd.Text != "")
                    //{
                    //    Double Edper = Convert.ToDouble(txtEd.Text);
                    //    Double Ed = Edper * ((Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(txtPackForAmt.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    txtedamt.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                    //}
                    //if (TxtCess.Text != "")
                    //{
                    //    float Cessper = float.Parse(TxtCess.Text);
                    //    Double CessAmt = Cessper * ((Convert.ToDouble(txtedamt.Text)) / 100);
                    //    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                    //}
                    //if (TxtHCessPer.Text != "")
                    //{
                    //    float SHper = float.Parse(TxtHCessPer.Text);
                    //    Double ShAmt = SHper * ((Convert.ToDouble(txtedamt.Text)) / 100);
                    //    TxtHCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                    //}
                    //if (txtTax.Text != "")
                    //{
                    //    float TaxPer = float.Parse(txtTax.Text);
                    //    Double TaxAmt = TaxPer * ((Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(txtedamt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtHCessAmt.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    txtTaxAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                    //}
                    Double NetAmt; double assevalue, BalanceAmount;
                    //NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(txtedamt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtHCessAmt.Text) + Convert.ToDouble(txtTaxAmt.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    NetAmt = (Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) - Convert.ToDouble(TxtDisAmt.Text));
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
                    //if (txtPackFor.Text != "")
                    //{
                    //    Double PFPer = Convert.ToDouble(txtPackFor.Text);
                    //    Double PFAmt = PFPer * ((Convert.ToDouble(txtgrandtotal.Text) - Convert.ToDouble(TxtDisAmt.Text)) / 100);
                    //    txtPackForAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                    //}
                    //if (TxtserTaxPer.Text != "")
                    //{
                    //    float SerTaxPer = float.Parse(TxtserTaxPer.Text);
                    //    Double SerTaxAmt = SerTaxPer * ((Convert.ToDouble(txtgrandtotal.Text)) / 100);
                    //    TxtSerTaxAmt.Text = STCOM.STRndFormatNo(SerTaxAmt, 2).ToString();
                    //}
                    //if (TxtCessPer1.Text != "")
                    //{
                    //    float Cessper1 = float.Parse(TxtCessPer1.Text);
                    //    Double CessAmt1 = Cessper1 * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
                    //    TxtCessAmt1.Text = STCOM.STRndFormatNo(CessAmt1, 2).ToString();
                    //}
                    //if (TxtShPer1.Text != "")
                    //{
                    //    float SHper1 = float.Parse(TxtShPer1.Text);
                    //    Double ShAmt1 = SHper1 * ((Convert.ToDouble(TxtSerTaxAmt.Text)) / 100);
                    //    TxtShAmt1.Text = STCOM.STRndFormatNo(ShAmt1, 2).ToString();
                    //}
                    Double NetAmt, assevalue, BalanceAmount;
                    //NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(TxtSerTaxAmt.Text) + Convert.ToDouble(TxtCessAmt1.Text) + Convert.ToDouble(TxtShAmt1.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    NetAmt = (Convert.ToDouble(TxtTaxTotal.Text) - Convert.ToDouble(TxtDisAmt.Text));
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
                    //BalanceAmount = (Convert.ToDouble(txtNetAmt.Text)) - Convert.ToDouble(TxtAdvanceAmount.Text);
                    //TxtBalanceAmount.Text = BalanceAmount.ToString();
                    txtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    if (NetAmt > 0)
                    {
                        TxtAmountInWord.Text = SW.SWAmtToWord(txtRndAmt.Text).ToString();
                    }
                }
            }
            else
            {
                //TxtCessAmt.Text = "0.00";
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                FlexGrdCustEnquiry[i + 1, 7] =Math.Round(Convert.ToDouble(_Amount));
                _GridAmount = Math.Round(Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 7]));
                _TotAmt = _TotAmt + _GridAmount;

                _AmorAmount = Convert.ToDouble(_AmorQty * _AmorRate);
                FlexGrdCustEnquiry[i + 1, 10] = Convert.ToDouble(_AmorAmount);
                _GridAmorAmount = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);
                _TotAmorAmount = _TotAmorAmount + _GridAmorAmount;

                //FlexGrdCustEnquiry[i + 1, 10] = Convert.ToDouble(_EDAmt);
                //_GridEDAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);
                //TotEDAmt = TotEDAmt + _GridEDAmt;

                //FlexGrdCustEnquiry[i + 1, 13] = Convert.ToDouble(_SalesTaxAmt);
                //_GridSalesTaxAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 13]);
                //TotSalesTaxAmt = TotSalesTaxAmt + _GridSalesTaxAmt;

                //FlexGrdCustEnquiry[i + 1, 15] = Convert.ToDouble(_SerTaxAmt);
                //_GridSerTaxAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 15]);
                //TotSerTaxAmt = TotSerTaxAmt + _GridSerTaxAmt;

                //FlexGrdCustEnquiry[i + 1, 17] = Convert.ToDouble(_PackAmount);
                //_GridPackAmt = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 17]);
                //TotPackAmt = TotPackAmt + _GridPackAmt;
            }
            //txtedamt.Text = TotEDAmt.ToString();
            //txtTaxAmt.Text = TotSalesTaxAmt.ToString();
            //TxtSerTaxAmt.Text = TotSerTaxAmt.ToString();
            //txtPackForAmt.Text = TotPackAmt.ToString();
            TxtAmorTotal.Text = _TotAmorAmount.ToString();
            txtgrandtotal.Text = _TotAmt.ToString();
            CalculateNetTotal();
        }

        private void FlexGrdCustEnquiry_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                //if (FlexGrdCustEnquiry.ColSel == 3 || FlexGrdCustEnquiry.ColSel == 5 || FlexGrdCustEnquiry.ColSel == 6 || FlexGrdCustEnquiry.ColSel == 4 || FlexGrdCustEnquiry.ColSel == 8 || FlexGrdCustEnquiry.ColSel == 9 || FlexGrdCustEnquiry.ColSel == 11)
                //{
                SubTotal();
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
                CalTotal();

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
                            if (FlexGrdCustEnquiry[currow, 26].ToString() == dt.Rows[i]["RevNo"].ToString())
                            {
                                FlexGrdCustEnquiry[currow, 26] = dt.Rows[i]["RevNo"].ToString();
                            }
                            else
                            {
                                MessageBox.Show("please select the Final revision", SW.strCompanyName);
                                FlexGrdCustEnquiry[currow, 26] = "";
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("please select the PartNo", SW.strCompanyName);
                    }
                }


                //int row = FlexGrdCustEnquiry.Row;
                //if (Convert.ToString(FlexGrdCustEnquiry[row, 26]) != "")
                //{
                //    string sql1 = SW.SWGet_Name("maincode", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[row, 1]));
                //    int a = Convert.ToInt16(SW.SWGet_Name("CustomerRevNo", "Tbl_ItemHd", "maincode", sql1));
                //    if (a != Convert.ToInt16(sql1))
                //    {
                //        MessageBox.Show("Item IssueNo doesn't match");
                //        FlexGrdCustEnquiry[row, 26] = "";
                //        return;
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdCustEnquiry_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if ((FlexGrdCustEnquiry.MouseCol > 0) && (FlexGrdCustEnquiry.MouseRow > 0))
                {
                    if (FlexGrdCustEnquiry.ColSel == 1)
                    {
                        //if (CmbOrderType.Text != "")
                        //{
                        //    Callsearch("Part");
                        //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustWo");
                        //    FrmV.Show(this);
                        //}
                    }
                }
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
                SubTotal();
                //}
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
                CalTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdCustEnquiry_BeforeEdit(object sender, RowColEventArgs e)
        {
            int CurRow = FlexGrdCustEnquiry.RowSel;

            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count; i++)
            {
                if (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "")
                {
                    if (e.Row == i & e.Col == 4)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i & e.Col == 6)
                    {
                        e.Cancel = true;
                    }
                }
                else
                {
                    if (e.Row == i & e.Col == 7)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i & e.Col == 10)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i & e.Col == 12)
                    {
                        e.Cancel = true;
                    }
                    //if (e.Row == i & e.Col == 12)
                    //{
                    //    e.Cancel = true;
                    //}
                }
                if (ChkOpen.Checked == true)
                {
                    if (e.Row == i & e.Col == 4)
                    {
                        e.Cancel = true;
                        //FlexGrdCustEnquiry[i, 4] = Color.LightGray;
                        C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
                        cc.BackColor = Color.LightGray;
                        this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];

                    }
                }
                else
                {
                    if (e.Row == i & e.Col == 4)
                    {
                        e.Cancel = false;
                        //FlexGrdCustEnquiry[i, 4] = Color.White;
                        C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
                        cc.BackColor = Color.White;
                        this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];
                    }
                }
                if (e.Row == i & e.Col == 7)
                {
                    e.Cancel = true;
                    //FlexGrdCustEnquiry[i, 4] = Color.LightGray;
                    C1.Win.C1FlexGrid.CellStyle cc = this.FlexGrdCustEnquiry.Styles.Add("ColumnColor");
                    cc.BackColor = Color.LightGray;
                    this.FlexGrdCustEnquiry.Cols[4].Style = this.FlexGrdCustEnquiry.Styles["ColumnColor"];
                }
            }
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
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerValue", typeof(String)));
            Approveditem = "";
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                FlexGrdCustEnquiry[i + 1, 27] = Convert.ToString(com);
                DRow["WoNo"] = FlexGrdCustEnquiry[i + 1, 27];
                DRow["PartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                DRow["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
                DRow["CustPartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 3]);
                DRow["Qty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                DRow["UOM"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]);
                DRow["Rate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                DRow["Amount"] = Math.Round(Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 7]),2);
                DRow["AmorQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 8]);
                DRow["AmorRate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 9]);
                DRow["AmorAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 10]);
                DRow["ExciseDutyPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 11]);
                DRow["ExciseDutyAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 12]);
                DRow["SalesTaxType"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]);
                DRow["SalesTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 14]);
                DRow["SalesTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 15]);
                DRow["ServiceTaxPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 16]);
                DRow["ServiceTaxAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 17]);
                DRow["SBCessPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 18]);
                DRow["SBCessAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 19]);
                DRow["PackPerQty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 20]);
                DRow["PackAmount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 21]);
                DRow["ForwardingPer"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 22]);
                DRow["ForwardingAmt"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 23]);
                DRow["TaxTotal"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 24]);
                DRow["TariffCode"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 25]);
                DRow["CustomerRevNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 26]);
                DRow["Remarks"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 27]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 30]);
                DRow["EntryDatetime"] = SW.SWDateNow();
                Approveditem = Approveditem + "Item " + " " + Convert.ToInt16(i + 1) + ":" + " " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]) + "  " + "----> " + Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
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
            string Cncel= ChkCancel.Checked==true ?Cncel="1":Cncel="0" ;
         

            DtInsert = BL.WorkOrderInsert(com.ToString(), TxtWoDt.Text, TxtIncMat.Text, txtAccYear.Text, TxtCustcode.Text, txtCustOrdNo.Text, TxtCustOrderDt.Text,
            TxtQuotNo.Text, TxtQuotDate.Text, CmbOrderType.Text, TxtDisPer.Text, TxtDisAmt.Text, txtPackForAmt.Text, txtedamt.Text,
            txtTaxAmt.Text, txtPayTerm.Text, txtModeDespatch.Text,
            txtDelivery.Text, txtFreight.Text, TxtAgainstForm.Text, txtgrandtotal.Text, txtNetAmt.Text, txtRndAmt.Text, txtRemarks.Text, sChkOpenFlag,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), TxtAmorEDPer.Text, TxtAmorEDAmount.Text,
            sChkScheduleFlag, TxtAdvanceAmount.Text, TxtBalanceAmount.Text, Type, DtAllocate, TxtAmountInWord.Text, TxtAsseValue.Text,
            TxtSerTaxAmt.Text, TxtAmorTotal.Text, CmbStatus.Text, TxtLocationCode.Text, TxtRevisionNo.Text,
            TxtRevisionDate.Text, TxtApprovedBy.Text, TxtTaxTotal.Text, Chkrevision, TxtRevWoNo.Text, TxtRevisionNo.Text, TxtRevRemarks.Text, TxtPOValidtill.Text,
            Cncel, TxtReason.Text, TxtSBCessAmt.Text, CmbContractType.Text, CmbSalesType.Text, SW.SWDateNow().ToString(), SWOT_MFG.MdlAuto.StrUserName, CmbBussiness.Text, TxtKKCessPer.Text, TxtKKCessAmount.Text, cmbType.Text,txtCurrencyCode.Text, txtCurrencyValue.Text);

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
                FlexGrdCustEnquiry.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Work Order");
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
                cmbType.SelectedIndex = -1;
                CmbContractType.SelectedIndex = -1;
                CmbOrderType.Enabled = true;
                CmbBussiness.SelectedIndex = -1;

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
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Customer":
                        SW.SWComSearch("MarketingCallsearch", "WOCUSTOMER", "Customer", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Part":
                        SW.SWComSearch("MarketingCallsearch", "WOPART", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "CustQuot":
                        SW.SWComSearch("MarketingCallsearch", "WOQUOTATION", "CustQuot", SWOT_MFG.MdlAuto.StrAccYear, TxtCustcode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Tarrif":
                        SW.SWComSearch("MarketingCallsearch", "WOTARRIF", "Tarrif", SWOT_MFG.MdlAuto.StrAccYear, TxtCustcode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "WOFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustomerCode.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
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
                        int currow = FlexGrdCustEnquiry.RowSel;
                        string sql1 = SW.SWGet_Name("maincode", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[currow, 1]));
                        SW.SWComSearch("MarketingCallsearch", "WOCustRevNo", "CustRevNo", sql1.ToString(), "", "", "", "", "", "", "", "");
                        break;
                    case "Currency":
                        SW.SWComSearch("MarketingCallsearch", "WOCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                    case "Currency":
                        txtCurrencyCode.Text = FrmViewNew.listvar;
                        txtCurrencyName.Text = FrmViewNew.ListSubVar;
                        txtCurrencyValue.Focus();
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtCustcode.Focus();
                        break;
                    case "Customer":
                        TxtCustcode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        txtPayTerm.Text = SW.SWGet_Name("CreditDay", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        //cboTaxType.Text = SW.SWGet_Name("TaxType", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        TxtQuotNo.Focus();
                        break;
                    case "Part":
                        int CurRow = FlexGrdCustEnquiry.RowSel;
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
                            FlexGrdCustEnquiry[CurRow, 25] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            FlexGrdCustEnquiry[CurRow, 8] = FrmViewNew.ListSubVar3;
                            FlexGrdCustEnquiry[CurRow, 9] = FrmViewNew.ListSubVar4;
                            
                            //DataTable dtGetTax = new DataTable();
                            //dtGetTax = BL.SelectWorkOrder("", "", TxtCustcode.Text, FrmViewNew.listvar,"ItemTaxDetails", "", "", "", "", "", "");
                            //if (dtGetTax.Rows.Count>0)
                            //{
                            //    FlexGrdCustEnquiry[CurRow, 11] = dtGetTax.Rows[0]["GST"].ToString();
                            //    //FlexGrdCustEnquiry[CurRow, 13] = dtGetTax.Rows[0]["SalesTaxType"].ToString();
                            //    //FlexGrdCustEnquiry[CurRow, 14] = dtGetTax.Rows[0]["saltaxPer"].ToString();//SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", FrmViewNew.ListSubVar4);
                            //    //FlexGrdCustEnquiry[CurRow, 16] = dtGetTax.Rows[0]["ServiceTax"].ToString();
                            //}
                        }
                        else
                        {
                            MessageBox.Show("This Part Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        break;
                    case "CustQuot":
                        TxtQuotNo.Text = FrmViewNew.listvar;
                        TxtQuotDate.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                        CmbOrderType.Text = SW.SWGet_Name("QuotationType", "Tbl_QuotationHd", "QuotationNo", FrmViewNew.listvar);
                        DataTable dt = new DataTable();
                        dt = BL.SelectWorkOrder("", TxtQuotNo.Text, "", "", "custquot", "", "", "", "", "", "");
                        int row = dt.Rows.Count;
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlexGrdCustEnquiry.Rows.Add();
                                FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                                FlexGrdCustEnquiry[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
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
                                FlexGrdCustEnquiry[i + 1, 11] = dt.Rows[i]["EdPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 13] = dt.Rows[i]["TaxType"].ToString();
                                FlexGrdCustEnquiry[i + 1, 14] = dt.Rows[i]["TaxPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 16] = dt.Rows[i]["SerTaxPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 20] = dt.Rows[i]["PFPer"].ToString();
                                FlexGrdCustEnquiry[i + 1, 23] = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlexGrdCustEnquiry[i, 1]));
                                Double _Qty, _Rate, _Amount;
                                _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                                _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                                _Amount = Convert.ToDouble(_Qty * _Rate);
                                FlexGrdCustEnquiry[i + 1, 7] = Math.Round(Convert.ToDouble(_Amount),2);
                            }
                        }
                        SubTotal();
                        CalTotal();
                        CalculateNetTotal();
                        CmbOrderType.Focus();
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        break;

                    case "Filter1":
                        TxtSWoNo.Text = FrmViewNew.listvar;
                        TxtSWoNo.ForeColor = Color.Black;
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
                                   FlexGrdCustEnquiry[currow, 26] = FrmViewNew.ListSubVar;
                               }
                               else
                               {
                                   MessageBox.Show("please select the Final revision", SW.strCompanyName);
                                   return;
                               }

                           }
                       }
                       FlexGrdCustEnquiry[currow, 26] = FrmViewNew.ListSubVar;
                      // SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                       break;
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry); SW.SWRowHeaderNocomp(FlexEditWO);
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
            WaterMark();
            new FormBorderizer(this.Controls);
           // FillGrid("FillGrid");
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            FillGrid("FillGrid1");
            TxtPageNo.Text = "1";
            SW.SetFunctionalrights("Marketing", "Customer Work Order");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");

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

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    CmbOrderType.Enabled = true;
            //}
            //else
            //{
            //    CmbOrderType.Enabled = false;
            //}
  
            ChkSchedule.Checked = true;
            //ChkSchedule.Enabled = false;
            ChkSchedule.Enabled = true;
            CmbStatus.Text = "Pending";
            //LblRevNo.Visible = false;
            //TxtRevisionNo.Visible = false;
            //label43.Visible = false;
            //TxtRevisionDate.Visible = false;
            ChkRev.Visible = false;
            TxtLocationCode.Focus();
            label36.Visible = true;
            TxtPOValidtill.Visible = true;
            dateTimePicker2.Visible = true;
            label35.Visible = true;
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

            FlexEditWO.Rows.Count = 1;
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
            FlexEditWO.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexEditWO.Rows.Add();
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

                }
            }
            if (Event != "FillGrid1")
            {
                SW.SWRowHeaderNocomp(FlexEditWO);
            }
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
                    label35.Visible = true;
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
            SW.SetFunctionalrights("Marketing", "Customer Work Order");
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
                    SW.SetFunctionalrights("Marketing", "Customer Work Order");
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
                        TxtPageNo.Text = "1";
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
                        TxtPageNo.Text = "1";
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
                    TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                    CmbStatus.Text = "Pending";
                    //CodeGen();
                }
                else
                {
                    StrAction = "Update";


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
                    //if (ChkRev.Checked == true)
                    //{
                    //    RevGen();
                    //} 

                    if (ChkCancel.Checked == false)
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
                        StrAction = "Update";
                    }
                }
                if (ChkOpen.Checked == true)
                {
                    FlexGrdCustEnquiry.Tag = "SSOOSOOOOOOOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    FlexGrdCustEnquiry.Tag = "SSONSNNOOOOOOOOOOOOOOOOOOOOOOO";
                }
                if (ChkOpen.Checked == true)
                {
                    if (TxtPOValidtill.Text == "")
                    {
                        MessageBox.Show("Please enter the POValid Till", SW.strCompanyName);
                        return;
                    }
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdCustEnquiry))
                    {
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
                                else
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                            }
                        }
                             else
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
            SW.FlexAllowNumeric(textBox6, e);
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
                    FlexGrdCustEnquiry[i + 1, 6] = "0.00";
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
            FrmV.ShowDialog(this);
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        FlexGrdCustEnquiry[i + 1, 11] = dt.Rows[i]["ExciseDutyPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 12] = dt.Rows[i]["ExciseDutyAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 13] = dt.Rows[i]["SalesTaxType"].ToString();
                        FlexGrdCustEnquiry[i + 1, 14] = dt.Rows[i]["SalesTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 15] = dt.Rows[i]["SalesTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 16] = dt.Rows[i]["ServiceTaxPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 17] = dt.Rows[i]["ServiceTaxAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 18] = dt.Rows[i]["SBCessPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 19] = dt.Rows[i]["SBCessAmt"].ToString();
                        FlexGrdCustEnquiry[i + 1, 20] = dt.Rows[i]["PackPerQty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 21] = dt.Rows[i]["PackAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 22] = dt.Rows[i]["ForwardingPer"].ToString();
                        FlexGrdCustEnquiry[i + 1, 23] = dt.Rows[i]["ForwardingAmount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 24] = dt.Rows[i]["TaxTotal"].ToString();
                        FlexGrdCustEnquiry[i + 1, 25] = dt.Rows[i]["TariffCode"].ToString();
                        FlexGrdCustEnquiry[i + 1, 26] = dt.Rows[i]["CustomerRevNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 27] = dt.Rows[i]["Remarks"].ToString();
                        FlexGrdCustEnquiry[i + 1, 28] = dt.Rows[i]["WoNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 29] = dt.Rows[i]["UserId"].ToString();
                        FlexGrdCustEnquiry[i + 1, 30] = dt.Rows[i]["EntryDatetime"].ToString();
                    }
                }
                check();
                SubTotal();
                CalTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                        label35.Visible = true;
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
                    CmbOrderType.Enabled = false;
                    TxtSBCessAmt.Text = dt.Rows[0]["SBCessTotal"].ToString();
                    CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                    CmbBussiness.Text = dt.Rows[0]["BussinessVertical"].ToString();
                    string PreparedBy = dt.Rows[0]["UserId"].ToString();
                    string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                    if (EmpCode != "")
                    {
                        TxtpreparedBy.Text = EmpCode;
                    }
                    else
                    {
                        TxtpreparedBy.Text = "";
                    }
                    txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                    txtCurrencyName.Text = dt.Rows[0]["CurrencyName"].ToString();
                    txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                }
                CalTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                            if (FlexEditWO.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Work Order");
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
                                DisplayHeaderTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                TblCtrlCustomerWO.SelectedTab = Add;
                                TxtQuotNo.Focus();
                                FlexEditWO.Col = 1;
                                digit();
                                SubTotal();
                            }
                            else if (FlexEditWO.ColSel == 9)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Work Order");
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
                                    if (SW.ChkReverseData("This Work Order No", "Tbl_SchMonthDt", "WoNo", Convert.ToString(FlexEditWO[selectedRow, 1]), "", "", "Monthly Schedule"))
                                    {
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                    FlexGrdCustEnquiry.Tag = "SSOOSNOOOOOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    FlexGrdCustEnquiry.Tag = "SSONSNNOOOOOOOOOOOOOOOOOOOOOO";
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                            FrmV.Show(this);
                        }
                        //if (FlexGrdCustEnquiry.ColSel == 26)
                        //{
                        //    int selectedRow = FlexGrdCustEnquiry.RowSel;
                        //    if (FlexGrdCustEnquiry[selectedRow, 1] != null)
                        //    {
                        //        FlexGrdCustEnquiry.Cols[26].AllowEditing = false;
                        //        Callsearch("CustRevNo");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                        //        FrmV.Show(this);
                               
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Select the Part Code",SW.strCompanyName);
                        //    }
                        //}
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

        private void FlexGrdCustEnquiry_Click(object sender, EventArgs e)
        {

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
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder("", "", "", "", "SelectHdPreviousData", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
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
                    //txtCustOrdNo.Text = dt.Rows[0]["CustPoNo"].ToString();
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
                        label35.Visible = true;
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
                    CmbOrderType.Enabled = false;
                    TxtSBCessAmt.Text = dt.Rows[0]["SBCessTotal"].ToString();
                    CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                    CmbBussiness.Text = dt.Rows[0]["BussinessVertical"].ToString();
                    string PreparedBy = dt.Rows[0]["UserId"].ToString();
                    string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", PreparedBy);
                    if (EmpCode != "")
                    {
                        TxtpreparedBy.Text = EmpCode;
                    }
                    else
                    {
                        TxtpreparedBy.Text = "";
                    }
                }
                CalTotal();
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

        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlpCurrency.Visible = false;
            }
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

    }
}
