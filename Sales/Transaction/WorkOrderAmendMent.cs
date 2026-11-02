using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
namespace SWOT_MFG
{
    public partial class WorkOrderAmendMent : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        string PreparedByEmail, Approveditem, ApprovedByEmail = "";
        DataTable dt = new DataTable();
        DataTable DS = new DataTable();
        DataSet dt1 = new DataSet();
        private int CurrentPageIndex = 1;
        int _intIncNo, _RevIncNo;
        string TmprevInc;
        private int Revision = 12;
        private int TotalPage = 0;
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        public static string RefAmdNo = "";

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
        public WorkOrderAmendMent(string AmndNo = "")
        {
           
            InitializeComponent();
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;            
            groupBox4.Enabled = true;
            CmbStatus.Text = "Pending";
            label17.Visible = false;
            CmbStatus.Visible = false;
            label44.Visible = false;
            TxtApprovedBy.Visible = false;
            lblAppHelp.Visible = false;

            if (!String.IsNullOrEmpty(AmndNo))
            {
                string sp = (Convert.ToString(AmndNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                int Count=sps.Length;

                String AppLocCode = SW.SWGet_Name("LocationCode", "Tbl_WoAmdHd", "WoAmendmentNo", sp);
                if (Count > 1)
                {
                    TxtAccYear.Text = sps[1];
                }
                TxtAmndNo.Text = Convert.ToString(AmndNo).Substring(sps[0].Length - 5, 5);
               // TxtAmndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(AppLocCode.ToString().Length))+"/"+TxtAccYear.Text;
                DisplayHeaderTable(AmndNo);
                DisplayDtTable(AmndNo);
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                label17.Visible = true;
                label44.Visible = true;
                lblAppHelp.Visible = true;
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
            }
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_WoAmdHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
             //   _intIncNo = SW.SWGetMaxCode("Tbl_WoAmdHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtAmndNo.Text = TmpInc + "/" + TxtAccYear.Text;
                TxtIncMat.Text = TmpInc;
                TxtAmndDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
            
        }
        private void RevGen()
        {
            if (BtnSubmit.Text == "&Update")
            {
                _RevIncNo = SW.SWGetMaxCode("Tbl_WoAmdHd", "RevIncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TmprevInc = Convert.ToString(string.Format("{0:D5}", _RevIncNo));
                TxtRevisionNo.Text = Convert.ToString(_RevIncNo);
                TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtRevAmdNo.Text = "REV" + TmprevInc + "/" + TxtAccYear.Text;               
            }
        }

        private void digit()
        {
            if (TxtDisAmt.Text == "") TxtDisAmt.Text = "0.00";
            if (TxtDisPer.Text == "") TxtDisPer.Text = "0.00";
            if (txtPackFor.Text == "") txtPackFor.Text = "0.00";
            if (txtPackForAmt.Text == "") txtPackForAmt.Text = "0.00";            
            if (txtFreight.Text == "") txtFreight.Text = "0.00";
            if (TxtAmorTotal.Text == "") TxtAmorTotal.Text = "0.00";
            if (txtgrandtotal.Text == "") txtgrandtotal.Text = "0.00";
            if (txtNetAmt.Text == "") txtNetAmt.Text = "0.00";
            if (txtRndAmt.Text == "") txtRndAmt.Text = "0.00";
            if (TxtEdTotal.Text == "") TxtEdTotal.Text = "0.00";
            if (TxtSalesTaxTotal.Text == "") TxtSalesTaxTotal.Text = "0.00";
            if (TxtSerTaxTotal.Text == "") TxtSerTaxTotal.Text = "0.00";            
            if (TxtAgainstForm.Text == "") TxtAgainstForm.Text = "0.00";
            if (TxtSBCessTotal.Text == "") TxtSBCessTotal.Text = "0.00";
            if (TxtKKCessPer.Text == "") TxtKKCessPer.Text = "0.00";
            if (TxtKKCessAmount.Text == "") TxtKKCessAmount.Text = "0.00";
        }

        private void CalculateNetTotal()
        {
            digit();
            if (Convert.ToDouble(txtgrandtotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtWoType.Text == "Manufacturing")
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
                    Double NetAmt; double assevalue;
                    NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(TxtEdTotal.Text) + Convert.ToDouble(TxtSalesTaxTotal.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    txtNetAmt.Text = NetAmt.ToString();

                    assevalue = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text)) - Convert.ToDouble(TxtDisAmt.Text);
                    TxtAsseValue.Text = assevalue.ToString();
                    txtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
                    if (NetAmt > 0)
                    {
                        TxtAmountInWord.Text = SW.SWAmtToWord(txtRndAmt.Text).ToString();
                    }
                }
                if (TxtWoType.Text == "Labour" || TxtWoType.Text == "Service")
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
                    NetAmt = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(txtPackForAmt.Text) + Convert.ToDouble(TxtSerTaxTotal.Text) + Convert.ToDouble(TxtSBCessTotal.Text) + Convert.ToDouble(TxtEdTotal.Text) - Convert.ToDouble(TxtDisAmt.Text));
                    txtNetAmt.Text = NetAmt.ToString();
                    assevalue = (Convert.ToDouble(txtgrandtotal.Text) + Convert.ToDouble(TxtAmorTotal.Text) + Convert.ToDouble(txtPackForAmt.Text)) - Convert.ToDouble(TxtDisAmt.Text) + Convert.ToDouble(TxtKKCessAmount.Text);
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
                TxtAmorTotal.Text = "0.00";
                txtgrandtotal.Text = "0.00";
                txtNetAmt.Text = "0.00";
                txtRndAmt.Text = "0.00";
            }
        }

        private void SubTotal()
        {
            check();
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, _AmorRate, _RevAmorAmount, _GridAmorAmount, _TotAmorAmount, _AmorQty;
            _TotAmt = 0;

            _TotAmorAmount = 0;
            for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdCustPoAmd[i + 1, 5]);
                _Rate = Convert.ToDouble(GrdCustPoAmd[i + 1, 8]);
                _AmorQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 11]);
                _AmorRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 13]);

                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdCustPoAmd[i + 1, 9] = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdCustPoAmd[i + 1, 9]);
                _TotAmt = _TotAmt + _GridAmount;

                _RevAmorAmount = Convert.ToDouble(_AmorQty * _AmorRate);
                GrdCustPoAmd[i + 1, 15] = Convert.ToDouble(_RevAmorAmount);
                _GridAmorAmount = Convert.ToDouble(GrdCustPoAmd[i + 1, 14]);
                _TotAmorAmount = _TotAmorAmount + _GridAmorAmount;
            }
            TxtAmorTotal.Text = _TotAmorAmount.ToString();
            txtgrandtotal.Text = _TotAmt.ToString();
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdCustPoAmd[i + 1, 4]) == "")
                {
                    GrdCustPoAmd[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 5]) == "")
                {
                    GrdCustPoAmd[i + 1, 5] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 7]) == "")
                {
                    GrdCustPoAmd[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 8]) == "")
                {
                    GrdCustPoAmd[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 9]) == "")
                {   
                    GrdCustPoAmd[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 12]) == "")
                {
                    GrdCustPoAmd[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 13]) == "")
                {
                    GrdCustPoAmd[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 14]) == "")
                {
                    GrdCustPoAmd[i + 1, 14] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 15]) == "")
                {
                    GrdCustPoAmd[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 16]) == "")
                {
                    GrdCustPoAmd[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 17]) == "")
                {
                    GrdCustPoAmd[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 19]) == "")
                {
                    GrdCustPoAmd[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 19]) == "")
                {
                    GrdCustPoAmd[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 20]) == "")
                {
                    GrdCustPoAmd[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 21]) == "")
                {
                    GrdCustPoAmd[i + 1, 21] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 22]) == "")
                {
                    GrdCustPoAmd[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 23]) == "")
                {
                    GrdCustPoAmd[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 24]) == "")
                {
                    GrdCustPoAmd[i + 1, 24] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 25]) == "")
                {
                    GrdCustPoAmd[i + 1, 25] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 26]) == "")
                {
                    GrdCustPoAmd[i + 1, 26] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 27]) == "")
                {
                    GrdCustPoAmd[i + 1, 27] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 28]) == "")
                {
                    GrdCustPoAmd[i + 1, 28] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 29]) == "")
                {
                    GrdCustPoAmd[i + 1, 29] = "0.00";
                }
            }
        }

        private void CalTotal()
        {

            try
            {
                digit();
                Stringcheck();
                Double _RevQty, _RevRate, _RevAmount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, TotSBTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                _SerTaxper, _SBTaxPer, _SerTaxAmt = 0.00, _SBTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _TotTaxAmt = 0.00, _GrdTotalAmt = 0.00, _ForwardingAmt = 0.00, OverForwardingAmt = 0.00,
                _AmorQty, _AmorRate, _AmorAmt = 0.00, _RevAmorQty, _RevAmorRate, _RevAmorAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00; TotSBTax = 0.00; 
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00,OverRevAmorAmt=0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00;

                for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
                {
                    _RevQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 5]);
                    _RevRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 8]);
                    _RevAmount = Convert.ToDouble(_RevQty * _RevRate);
                    GrdCustPoAmd[i + 1, 9] = Convert.ToDouble(_RevAmount);

                    _AmorQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 10]);
                    _AmorRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 12]);
                    _AmorAmt = _AmorQty * _AmorRate;
                    GrdCustPoAmd[i + 1, 14] = _AmorAmt.ToString();

                    _RevAmorQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 11]);
                    _RevAmorRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 13]);
                    _RevAmorAmt = _RevAmorQty * _RevAmorRate;
                    GrdCustPoAmd[i + 1, 15] = _RevAmorAmt.ToString();

                    if (Convert.ToString(GrdCustPoAmd[i + 1, 25]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 25]) != "")
                    {
                        _PFPer = Convert.ToDouble(GrdCustPoAmd[i + 1, 25]);
                        //if (_PFPer > 100)
                        //{
                        //    MessageBox.Show("Packing Percentage Should Not Be Greater Than 100");
                        //    GrdCustPoAmd[i + 1, 20] = "0.00";
                        //}
                        //else
                        //{
                            _PFAmt = _PFPer * (_RevQty);
                            GrdCustPoAmd[i + 1, 26] = Convert.ToString(_PFAmt);
                        //}
                    }

                    if (Convert.ToString(GrdCustPoAmd[i + 1, 27]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 27]) != "")
                    {
                        _PFPer = Convert.ToDouble(GrdCustPoAmd[i + 1, 27]);
                        //if (_PFPer > 100)
                        //{
                        //    MessageBox.Show("Forwarding Percentage Should Not Be Greater Than 100");
                        //    GrdCustPoAmd[i + 1, 22] = "0.00";
                        //}
                        //else
                        //{
                            _ForwardingAmt = _PFPer * (_RevQty);
                            GrdCustPoAmd[i + 1, 28] = Convert.ToString(_ForwardingAmt);
                    //    }
                    }

                    if (Convert.ToString(GrdCustPoAmd[i + 1, 16]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 16]) != "")
                    {
                        _EdPer = Convert.ToDouble(GrdCustPoAmd[i + 1, 16]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            GrdCustPoAmd[i + 1, 16] = "0.00";
                        }
                        else
                        {
                            _EdAmt = _EdPer * ((_RevAmount + _PFAmt + _RevAmorAmt) / 100);
                            GrdCustPoAmd[i + 1, 17] = Convert.ToString(_EdAmt);
                        }
                        TxtAmorEDPer.Text = _EdPer.ToString();
                        double AmorEDPer = Convert.ToDouble(TxtAmorEDPer.Text);
                        double TotAmorAmt = Convert.ToDouble(TxtAmorTotal.Text);
                        double AmorEDAmt = AmorEDPer * (TotAmorAmt / 100);
                        TxtAmorEDAmount.Text = AmorEDAmt.ToString();
                    }
                    if (Convert.ToString(GrdCustPoAmd[i + 1, 19]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 19]) != "")
                    {
                        _TaxPer = Convert.ToDouble(GrdCustPoAmd[i + 1, 19]);
                        if (_TaxPer > 100)
                        {
                            MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                            GrdCustPoAmd[i + 1, 19] = "0.00";
                        }
                        else
                        {
                            _TaxAmt = _TaxPer * ((_RevAmount + _PFAmt + _EdAmt + _RevAmorAmt) / 100);
                            GrdCustPoAmd[i + 1, 20] = Convert.ToString(_TaxAmt);
                        }
                    }
                    if (Convert.ToString(GrdCustPoAmd[i + 1, 21]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 21]) != "")
                    {
                        _SerTaxper = Convert.ToDouble(GrdCustPoAmd[i + 1, 21]);
                        if (_SerTaxper > 100)
                        {
                            MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
                            GrdCustPoAmd[i + 1, 21] = "0.00";
                        }
                        else
                        {
                            _SerTaxAmt = _SerTaxper * ((_RevAmount + _RevAmorAmt) / 100);
                            GrdCustPoAmd[i + 1, 22] = Convert.ToString(_SerTaxAmt);
                        }
                    }
                    if (Convert.ToString(GrdCustPoAmd[i + 1, 23]) != null || Convert.ToString(GrdCustPoAmd[i + 1, 23]) != "")
                    {
                        _SBTaxPer = Convert.ToDouble(GrdCustPoAmd[i + 1, 23]);
                        if (_SBTaxPer > 100)
                        {
                            MessageBox.Show("Swachh Bharat Tax Percentage Should Not Be Greater Than 100");
                            GrdCustPoAmd[i + 1, 23] = "0.00";
                        }
                        else
                        {
                            _SBTaxAmt = _SBTaxPer * ((_RevAmount + _RevAmorAmt) / 100);
                            GrdCustPoAmd[i + 1, 24] = Convert.ToString(_SBTaxAmt);
                        }
                    }

                    _GrdTotalAmt = _RevAmount + _EdAmt + _TaxAmt + _SerTaxAmt + _SBTaxAmt + _PFAmt + _ForwardingAmt + _RevAmorAmt;
                    _TotTaxAmt = _EdAmt + _TaxAmt + _SerTaxAmt + _SBTaxAmt;
                    GrdCustPoAmd[i + 1, 29] = Convert.ToString(_GrdTotalAmt);

                    //GrdCustPoAmd[i + 1, 9] = Convert.ToDouble(_RevAmount);

                    TotEDAmt = TotEDAmt + _EdAmt;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    TotSBTax = TotSBTax + _SBTaxAmt;
                    _TotalAmt = _TotalAmt + _RevAmount;
                    OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    OverRevAmorAmt += _RevAmorAmt;
                    OverForwardingAmt += _ForwardingAmt;
                }
                TxtEdTotal.Text = Convert.ToString(TotEDAmt);
                TxtSalesTaxTotal.Text = Convert.ToString(TotSalesTax);
                TxtSerTaxTotal.Text = Convert.ToString(TotSerTax);
                TxtSBCessTotal.Text = Convert.ToString(TotSBTax);
                TxtAmorTotal.Text  = OverRevAmorAmt.ToString(); 
                txtgrandtotal.Text = _TotalAmt.ToString();
                TxtTaxTotal.Text = OverTaxAmt.ToString();
                txtPackForAmt.Text = OverPackAmt.ToString();
                txtFreight.Text = OverForwardingAmt.ToString();
                OverTotAmt = _TotalAmt + OverTaxAmt + OverPackAmt;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlexGrdWoAmend_LeaveCell(object sender, EventArgs e)
        {
            
        }


        public void DisplayDtTable(string AmenNo)
        {
            try
            {
                GrdCustPoAmd.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.SelectWOAmd(AmenNo, "", "", "", "", "", "SelectDt", "", "","");
                int row = DS.Tables[0].Rows.Count;

                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCustPoAmd.Rows.Add();

                        GrdCustPoAmd[i + 1, 1] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                        GrdCustPoAmd[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                        GrdCustPoAmd[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                        GrdCustPoAmd[i + 1, 4] = DS.Tables[0].Rows[i]["OrderQty"].ToString();
                        GrdCustPoAmd[i + 1, 5] = DS.Tables[0].Rows[i]["RevisedQty"].ToString();
                        GrdCustPoAmd[i + 1, 6] = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdCustPoAmd[i + 1, 7] = DS.Tables[0].Rows[i]["OrderRate"].ToString();
                        GrdCustPoAmd[i + 1, 8] = DS.Tables[0].Rows[i]["RevisedRate"].ToString();
                        GrdCustPoAmd[i + 1, 9] = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdCustPoAmd[i + 1, 10] = DS.Tables[0].Rows[i]["AmorQty"].ToString();
                        GrdCustPoAmd[i + 1, 11] = DS.Tables[0].Rows[i]["RevisedAmorQty"].ToString();
                        GrdCustPoAmd[i + 1, 12] = DS.Tables[0].Rows[i]["AmorRate"].ToString();
                        GrdCustPoAmd[i + 1, 13] = DS.Tables[0].Rows[i]["RevisedAmorRate"].ToString();
                        GrdCustPoAmd[i + 1, 14] = DS.Tables[0].Rows[i]["AmorAmount"].ToString();
                        GrdCustPoAmd[i + 1, 15] = DS.Tables[0].Rows[i]["RevAmorAmount"].ToString();
                        GrdCustPoAmd[i + 1, 16] = DS.Tables[0].Rows[i]["EdPer"].ToString();
                        GrdCustPoAmd[i + 1, 17] = DS.Tables[0].Rows[i]["EdAmt"].ToString();
                        GrdCustPoAmd[i + 1, 18] = DS.Tables[0].Rows[i]["TaxType"].ToString();
                        GrdCustPoAmd[i + 1, 19] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                        GrdCustPoAmd[i + 1, 20] = DS.Tables[0].Rows[i]["TaxAmt"].ToString();
                        GrdCustPoAmd[i + 1, 21] = DS.Tables[0].Rows[i]["SerTaxPer"].ToString();
                        GrdCustPoAmd[i + 1, 22] = DS.Tables[0].Rows[i]["SerTaxAmt"].ToString();
                        GrdCustPoAmd[i + 1, 23] = DS.Tables[0].Rows[i]["SBCessPer"].ToString();
                        GrdCustPoAmd[i + 1, 24] = DS.Tables[0].Rows[i]["SBCessAmt"].ToString();
                        GrdCustPoAmd[i + 1, 25] = DS.Tables[0].Rows[i]["PFPer"].ToString();
                        GrdCustPoAmd[i + 1, 26] = DS.Tables[0].Rows[i]["PFAmt"].ToString();
                        GrdCustPoAmd[i + 1, 27] = DS.Tables[0].Rows[i]["ForwardingPer"].ToString();
                        GrdCustPoAmd[i + 1, 28] = DS.Tables[0].Rows[i]["ForwardingAmount"].ToString();
                        GrdCustPoAmd[i + 1, 29] = DS.Tables[0].Rows[i]["TaxTotal"].ToString();
                             
                        if (Convert.ToString(DS.Tables[0].Rows[i]["Revision"]) == "1")
                        {
                            GrdCustPoAmd[i + 1, 30] = true;
                        }
                        else
                        {
                            GrdCustPoAmd[i + 1, 30] = false;
                        }
                        GrdCustPoAmd[i + 1, 31] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayHeaderTable(String AmenNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectWOAmd(AmenNo, "", "", "", "", "", "SelectHd", "", "","");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtIncMat.Text = DS.Tables[0].Rows[0]["IncNo"].ToString();
                    //TxtAmndNo.Text = DS.Tables[0].Rows[0]["WoAmendmentNo"].ToString();
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AmendmentDate"]) == "")
                    {
                        TxtAmndDt.Text = "";
                    }
                    else
                    {
                        TxtAmndDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["AmendmentDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtWoNo.Text = DS.Tables[0].Rows[0]["WoNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["WoDate"]) == "")
                    {
                        TxtWoDt.Text = "";
                    }
                    else
                    {
                        TxtWoDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                    TxtOrderNo.Text = DS.Tables[0].Rows[0]["CustOrderNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["CustOrderNo"]) == "")
                    {
                        TxtOrderDt.Text = "";
                    }
                    else
                    {
                        TxtOrderDt.Text = SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DS.Tables[0].Rows[0]["CustOrderNo"].ToString());
                    }
                    TxtWoType.Text = DS.Tables[0].Rows[0]["PoType"].ToString();
               
                    txtPayTerm.Text = DS.Tables[0].Rows[0]["PayTerms"].ToString();
                    txtModeDespatch.Text = DS.Tables[0].Rows[0]["Despatch"].ToString();
                    txtDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                    txtFreight.Text = DS.Tables[0].Rows[0]["Freight"].ToString();
                    //TxtAgainstForm.Text = DS.Tables[0].Rows[0]["SalesTax"].ToString();
                    TxtAmorTotal.Text = DS.Tables[0].Rows[0]["AmortAmt"].ToString();
                    txtgrandtotal.Text = DS.Tables[0].Rows[0]["GrandTotal"].ToString();
                    txtNetAmt.Text = DS.Tables[0].Rows[0]["NetAmt"].ToString();
                    txtRndAmt.Text = DS.Tables[0].Rows[0]["RoundAmt"].ToString();
                    txtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtKKCessPer.Text = DS.Tables[0].Rows[0]["KKCessPer"].ToString();
                    TxtKKCessAmount.Text = DS.Tables[0].Rows[0]["KKCessAmount"].ToString();
                    //TxtCessPer1.Text = DS.Tables[0].Rows[0]["CessPer1"].ToString();
                    //TxtCessAmt1.Text = DS.Tables[0].Rows[0]["CessAmt1"].ToString();
                    //TxtShPer1.Text = DS.Tables[0].Rows[0]["ShPer1"].ToString();
                    //TxtShAmt1.Text = DS.Tables[0].Rows[0]["ShAmt1"].ToString();
                    //TxtserTaxPer.Text = DS.Tables[0].Rows[0]["ServiceTaxper"].ToString();
                    //TxtSerTaxAmt.Text = DS.Tables[0].Rows[0]["ServiceTaxAmt"].ToString();
                    TxtRevisionNo.Text = DS.Tables[0].Rows[0]["RevisionNo"].ToString();
                    TxtAmountInWord.Text = DS.Tables[0].Rows[0]["AmdInWords"].ToString();
                    TxtAsseValue.Text = DS.Tables[0].Rows[0]["AssessableValue"].ToString();
                    TxtFreightCharges.Text = DS.Tables[0].Rows[0]["FreightCharges"].ToString();
                    TxtPackingCharges.Text = DS.Tables[0].Rows[0]["PackingCharges"].ToString();
                    TxtAmorEDPer.Text = DS.Tables[0].Rows[0]["AmortEDPer"].ToString();
                    TxtAmorTotal.Text = DS.Tables[0].Rows[0]["AmortEDAmt"].ToString();
                    CmbStatus.Text = DS.Tables[0].Rows[0]["Status"].ToString();
                    TxtReasonForAmendment.Text = DS.Tables[0].Rows[0]["ReasonForAmd"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ChkRev"].ToString()) == "1")
                    {
                        ChkRev.Checked = true;
                    }
                    else
                    {
                        ChkRev.Checked = false;
                    }
                    if (DS.Tables[0].Rows[0]["RevisionDate"].ToString() == "")
                    {
                        TxtRevisionDate.Text = "";
                    }
                    else
                    {
                        TxtRevisionDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["RevisionDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtRevAmdNo.Text = DS.Tables[0].Rows[0]["RevAmdNo"].ToString();
                    RefAmdNo = DS.Tables[0].Rows[0]["RevAmdNo"].ToString();                   
                    TxtTaxTotal.Text = DS.Tables[0].Rows[0]["TaxTotal"].ToString();
                    TxtEdTotal.Text = DS.Tables[0].Rows[0]["EdTotal"].ToString();
                    TxtSalesTaxTotal.Text = DS.Tables[0].Rows[0]["SalesTaxTotal"].ToString();
                    TxtSerTaxTotal.Text = DS.Tables[0].Rows[0]["SerTaxTotal"].ToString();
                    TxtRevRemarks.Text = DS.Tables[0].Rows[0]["RevRemarks"].ToString();
                    TxtApprovedBy.Text = SW.SWGet_Name("UserName", "Tbl_LoginDetails", "EmployeeCode", DS.Tables[0].Rows[0]["AppBy"].ToString());
                    string WoOpen = SW.SWGet_Name("WoOpen", "Tbl_CustPo1Hd", "WoNo", DS.Tables[0].Rows[0]["WoNo"].ToString());
                    if (WoOpen == "1")
                    {
                        label33.Visible = true;
                        label32.Visible = true;
                        TxtpoValidTill.Visible = true;
                        dateTimePicker2.Visible = true;
                    }
                    else
                    {
                        label33.Visible = false;
                        label32.Visible = false;
                        TxtpoValidTill.Visible = false;
                        dateTimePicker2.Visible = false;
                        TxtpoValidTill.Clear();
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[0]["PoValidTill"]) == "")
                    {
                        TxtpoValidTill.Text = "";
                    }
                    else
                    {
                        TxtpoValidTill.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["PoValidTill"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSBCessTotal.Text = DS.Tables[0].Rows[0]["SBCessTotal"].ToString();
                    CmbContractType.Text = DS.Tables[0].Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = DS.Tables[0].Rows[0]["SalesType"].ToString();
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
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPackFor_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtPackFor.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtPackFor.Text)))
                    {
                        txtPackFor.Text = "";
                        txtPackFor.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtPackFor.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void GrdCustPoAmd_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;

            if ((int)e.KeyCode == keyCode)
            {
                if (GrdCustPoAmd.ColSel == 1)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                    FrmV.ShowDialog(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdCustPoAmd.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdCustPoAmd);
                    SW.SWRowHeaderNocomp(GrdCustPoAmd);
                }
            }
            if (GrdCustPoAmd.ColSel == 13)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = GrdCustPoAmd.RowSel;
                    int Col = GrdCustPoAmd.ColSel;

                    GrdCustPoAmd.Clear(ClearFlags.Content, Row, Col);

                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdCustPoAmd);
                SW.SWRowHeaderNocomp(GrdCustPoAmd);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdCustPoAmd, GrdCustPoAmd.Cols.Count, 13);
            }


        }

        private void GrdCustPoAmd_Validated(object sender, EventArgs e)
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



        private void GrdCustPoAmd_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCustPoAmd.ColSel == 1)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void txtPackFor_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                if (txtPackFor.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtPackFor.Text)))
                    {
                        txtPackFor.Text = "";
                        txtPackFor.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void GrdCustPoAmd_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCustPoAmd.ColSel == 5 || GrdCustPoAmd.ColSel == 6 || GrdCustPoAmd.ColSel == 8 || GrdCustPoAmd.ColSel == 9 || GrdCustPoAmd.ColSel == 11 || GrdCustPoAmd.ColSel == 12 || GrdCustPoAmd.ColSel == 13 || GrdCustPoAmd.ColSel == 14)
                {
                    Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, _AmorRate, _RevAmorRate, _AmorAmount, _RevAmorAmount, _GridAmorAmount, 
                    _GridRevAmorAmount, _TotAmorAmount, _TotRevAmorAmount, _AmorQty, _RevAmorQty;
                    _TotAmt = 0; _TotAmorAmount = 0; _TotRevAmorAmount = 0;
                    for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
                    {
                        _Qty = Convert.ToDouble(GrdCustPoAmd[i + 1, 5]);
                        _Rate = Convert.ToDouble(GrdCustPoAmd[i + 1, 8]);
                        _AmorQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 10]);
                        _RevAmorQty = Convert.ToDouble(GrdCustPoAmd[i + 1, 11]);
                        _AmorRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 12]);
                        _RevAmorRate = Convert.ToDouble(GrdCustPoAmd[i + 1, 13]);

                        _Amount = Convert.ToDouble(_Qty * _Rate);
                        GrdCustPoAmd[i + 1, 9] = Convert.ToDouble(_Amount);
                        _GridAmount = Convert.ToDouble(GrdCustPoAmd[i + 1, 9]);
                        _TotAmt = _TotAmt + _GridAmount;

                        _AmorAmount = Convert.ToDouble(_AmorQty * _AmorRate);
                        GrdCustPoAmd[i + 1, 14] = Convert.ToDouble(_AmorAmount);
                        _GridAmorAmount = Convert.ToDouble(GrdCustPoAmd[i + 1, 14]);
                        _TotAmorAmount = _TotAmorAmount + _GridAmorAmount;

                        _RevAmorAmount = Convert.ToDouble(_RevAmorQty * _RevAmorRate);
                        GrdCustPoAmd[i + 1, 15] = Convert.ToDouble(_RevAmorAmount);
                        _GridRevAmorAmount = Convert.ToDouble(GrdCustPoAmd[i + 1, 15]);
                        _TotRevAmorAmount = _TotRevAmorAmount + _GridRevAmorAmount;

                        if (StrAction == "Update")
                        {
                            GrdCustPoAmd[i + 1, 8] = textBox1.Text;
                            textBox1.ReadOnly = true;
                            GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                            textBox2.ReadOnly = true;
                        }
                        else
                        {
                            if (Convert.ToString(GrdCustPoAmd[i + 1, 1]) == "")
                            {

                                GrdCustPoAmd[i + 1, 8] = textBox1.Text;
                                textBox1.ReadOnly = true;
                                GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                                textBox2.ReadOnly = true;
                            }
                            else
                            {

                                GrdCustPoAmd[i + 1, 9] = textBox3.Text;
                                textBox3.ReadOnly = false;
                                GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                                textBox2.ReadOnly = true;
                            }
                        }

                        if (Convert.ToDouble(GrdCustPoAmd[i + 1, 4]) == 0)
                        {
                            GrdCustPoAmd[i + 1, 5] = textBox4.Text;
                            textBox4.ReadOnly = true;
                        }
                        else
                        {
                            GrdCustPoAmd[i + 1, 5] = textBox4.Text;
                            textBox4.ReadOnly = false;
                        }
                    }
                    TxtAmorTotal.Text = _TotAmorAmount.ToString();
                    txtgrandtotal.Text = _TotAmt.ToString();                   
                }
                CalculateNetTotal();
                LblInsRow.Visible = true;
                lblhelp1.Visible = true;
                if (GrdCustPoAmd.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }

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

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                CmbStatus.Text = "Pending";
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
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtAmndNo.Text;

            if (StrAction == "Update")
            {
                if (ChkRev.Checked == true)
                {
                    RevGen();
                }
                else
                {
                    com = TxtLocationCode.Text + TxtAmndNo.Text + '/' + TxtAccYear.Text;
                }
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("AmenNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrderQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("RevisedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("OrderRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("RevisedRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("RevisedAmorQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("RevisedAmorRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("AmorAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("RevAmorAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("EdPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("EdAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("TaxType", typeof(string)));
            DtData.Columns.Add(new DataColumn("TaxPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("TaxAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("SerTaxPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("SerTaxAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("PFPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("PFAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("ForwardingPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("ForwardingAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("TaxTotal", typeof(double)));
            DtData.Columns.Add(new DataColumn("Revision", typeof(double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("ExcessNormsPer", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
            DtData.Columns.Add(new DataColumn("SBCessPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("SBCessAmt", typeof(double)));

            for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
            {
                string s0 = Convert.ToString(GrdCustPoAmd[i + 1, 25]);
                string schkFlag;
                if (s0 == "True")
                {
                    schkFlag = "1";
                }
                else
                {
                    schkFlag = "0";
                }
                DRow = DtData.NewRow();
                DRow["AmenNo"] = Convert.ToString(com);
                DRow["PartNo"] = Convert.ToString(GrdCustPoAmd[i + 1, 1]);
                DRow["PartName"] = Convert.ToString(GrdCustPoAmd[i + 1, 2]);
                DRow["CustPartNo"] = Convert.ToString(GrdCustPoAmd[i + 1, 3]);
                DRow["OrderQty"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 4]);
                DRow["RevisedQty"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 5]);
                DRow["UOM"] = Convert.ToString(GrdCustPoAmd[i + 1, 6]);
                DRow["OrderRate"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 7]);
                DRow["RevisedRate"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 8]);
                DRow["Amount"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 9]);
                DRow["AmorQty"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 10]);
                DRow["RevisedAmorQty"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 11]);
                DRow["AmorRate"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 12]);
                DRow["RevisedAmorRate"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 13]);
                DRow["AmorAmount"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 14]);
                DRow["RevAmorAmount"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 15]);
                DRow["EdPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 16]);
                DRow["EdAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 17]);
                DRow["TaxType"] = Convert.ToString(GrdCustPoAmd[i + 1, 18]);
                DRow["TaxPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 19]);
                DRow["TaxAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 20]);
                DRow["SerTaxPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 21]);
                DRow["SerTaxAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 22]);
                DRow["SBCessPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 23]);
                DRow["SBCessAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 24]);
                DRow["PFPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 25]);
                DRow["PFAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 26]);
                DRow["ForwardingPer"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 27]);
                DRow["ForwardingAmt"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 28]);
                DRow["TaxTotal"] = Convert.ToDouble(GrdCustPoAmd[i + 1, 29]);                
                DRow["Revision"] = Convert.ToDouble(schkFlag);
                DRow["Remarks"] = Convert.ToString(GrdCustPoAmd[i + 1, 31]);
                DRow["UserId"] = Convert.ToString(GrdCustPoAmd[i + 1, 32]);
                DRow["EntryDatetime"] = SW.SWDateNow();
                DRow["SINO"] = Convert.ToInt32(i + 1);
                Approveditem = Approveditem + "Item " + " " + Convert.ToInt16(i + 1) + ":" + " " + Convert.ToString(GrdCustPoAmd[i + 1, 1]) + "  " + "----> " + Convert.ToString(GrdCustPoAmd[i + 1, 2]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String sChkOpenFlag;
            if (ClosePO.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }
            String Schkrevision = Convert.ToString(ChkRev);
            String Chkrevision;
            String RWoAmdNo;
            if (ChkRev.Checked == true)
            {
                Chkrevision = "1";
                TxtRevAmdNo.Text = RefAmdNo;
            }
            else
            {
                Chkrevision = "0";
                TxtRevAmdNo.Text = com.ToString();
            }
            TxtApprovedBy.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            DtInsert = BL.WOAmd(com.ToString(), TxtAmndDt.Text, TxtIncMat.Text, TxtAccYear.Text, TxtWoNo.Text, TxtWoDt.Text, TxtCustCode.Text,
            TxtOrderNo.Text, TxtOrderDt.Text, TxtWoType.Text, TxtDisPer.Text, TxtDisAmt.Text, txtPackFor.Text, txtPackForAmt.Text, txtPayTerm.Text, txtModeDespatch.Text,
            txtDelivery.Text, txtFreight.Text, TxtAgainstForm.Text, TxtAmorTotal.Text, txtgrandtotal.Text, txtNetAmt.Text, txtRndAmt.Text, txtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,TxtRevisionNo.Text, DtAllocate, TxtAmountInWord.Text, TxtAsseValue.Text, TxtFreightCharges.Text, TxtPackingCharges.Text, TxtAmorEDPer.Text, TxtAmorEDAmount.Text, TxtReasonForAmendment.Text,
            sChkOpenFlag, TxtRevisionDate.Text, CmbStatus.Text, TxtLocationCode.Text, Chkrevision.ToString(),TxtRevisionNo.Text,TxtRevAmdNo.Text,TxtTaxTotal.Text,TxtEdTotal.Text,
            TxtSalesTaxTotal.Text, TxtSerTaxTotal.Text, TxtRevRemarks.Text, TxtApprovedBy.Text, TxtpoValidTill.Text, TxtSBCessTotal.Text, CmbContractType.Text, CmbSalesType.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), SWOT_MFG.MdlAuto.StrUserName, TxtKKCessPer.Text, TxtKKCessAmount.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Amendment No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                DtData.Rows.Clear();
                GrdCustPoAmd.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                TxtboxClear();
                SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAmndNo.Focus();
                FillGrid("FillGrid");
                GrdCustPoAmd.Rows.Count = 2;
                TxtAmndDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                label33.Visible = false;
                label32.Visible = false;
                TxtpoValidTill.Visible = false;
                dateTimePicker2.Visible = false;
                CmbSalesType.SelectedIndex = -1;
                CmbContractType.SelectedIndex = -1;
                CmbStatus.Text = "Pending";
          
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
            string WorkOrderAmdNo = Environment.NewLine + "Work Order Amendment No :" + " " + TxtLocationCode.Text + TxtAmndNo.Text + '/' + TxtAccYear.Text +Environment.NewLine;
            string WorkOrderNo = Environment.NewLine + "Work Order No :" + " " + TxtWoNo.Text + Environment.NewLine;
            string Customer = Environment.NewLine + "Customer Name :" + " " + TxtCustName.Text + "" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Marketing Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "WORK ORDER AMENDMENT APPROVAL ";
            mail.Body = Msg + WorkOrderAmdNo + WorkOrderNo + Customer + Msg1 + Environment.NewLine + Msg3;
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
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LocationMaster", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "CustWo":
                        SW.SWComSearch("MarketingCallsearch", "WOAMendCUST", "CustWo", SWOT_MFG.MdlAuto.StrAccYear,TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Part":
                        SW.SWComSearch("MarketingCallsearch", "WOAMendPART", "Part", TxtCustCode.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "WOAFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSWoNo.Text, comboBox1.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "WOAFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSAmendmentNo.Text, comboBox1.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter3":
                        SW.SWComSearch("MarketingCallsearch", "WOAFILTER3", "Filter3", MdlAuto.StrAccYear, TxtSAmendmentNo.Text, TxtSWoNo.Text, TxtFrom.Text, TxtTo.Text, comboBox1.Text, "", "", "");
                        break;
                    case "PrePare":
                        SW.SWComSearch("MarketingCallsearch", "PREPAREENQUIRY", "PrePare", "", "", "", "", "", "", "", "", "");
                        break;

                }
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
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtWoNo.Focus();
                        break;
                    case "CustWo":
                        TxtWoNo.Text = FrmViewNew.listvar;
                        if (Convert.ToString(FrmViewNew.ListSubVar) == "")
                        {
                            TxtWoDt.Text = "";
                        }
                        else
                        {
                            TxtWoDt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        }
                        TxtCustCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = FrmViewNew.ListSubVar2;
                        TxtOrderNo.Text = FrmViewNew.ListSubVar3;
                        TxtOrderDt.Text = Convert.ToDateTime(SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar, "CustomerCode", FrmViewNew.ListSubVar1, "CustPoNo", FrmViewNew.ListSubVar3)).ToString("dd/MM/yyyy");
                        TxtWoType.Text = FrmViewNew.ListSubVar5;
                        CmbContractType.Text = SW.SWGet_Name("ContractType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                        CmbSalesType.Text = SW.SWGet_Name("SalesType", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                        string POValidTill= SW.SWGet_Name("PoValidTill", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                        string WoOpen = SW.SWGet_Name("WoOpen", "Tbl_CustPo1Hd", "WoNo", FrmViewNew.listvar);
                        if(POValidTill!="")
                        {
                            TxtpoValidTill.Text = Convert.ToDateTime(POValidTill).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtpoValidTill.Text = "";
                        }
                        if (WoOpen == "1")
                        {
                            label33.Visible = true;
                            label32.Visible = true;
                            TxtpoValidTill.Visible = true;
                            dateTimePicker2.Visible = true;
                        }
                        else
                        {
                            label33.Visible = false;
                            label32.Visible = false;
                            TxtpoValidTill.Visible = false;
                            dateTimePicker2.Visible = false;
                            TxtpoValidTill.Clear();
                        }



                        int count = 0;
                        DataSet DS = new DataSet();
                        DS = BL.SelectWOAmd(TxtAmndNo.Text, TxtWoNo.Text, "", "", "", "", "selectcount", "", "","");
                        if (Convert.ToInt16(DS.Tables[0].Rows[0]["Ret"].ToString()) > 0)
                        {
                            if (DS.Tables[0].Rows[0]["Ret"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(DS.Tables[0].Rows[0]["Ret"].ToString());
                            }
                        }
                        TxtRevisionNo.Enabled = true;
                        TxtRevisionNo.Text = count.ToString();

                        if (count == 1)
                        {
                            String AmdNo = SW.SWGetTblFld("WoAmendmentNo", "Tbl_WoAmdHd", "CustomerCode", TxtCustCode.Text, "WoNo", TxtWoNo.Text, "RevisionNo", (count - 1).ToString());
                            DisplayHeaderWOAmd(AmdNo);
                        }
                        else
                        {
                            DisplayHeaderWO(FrmViewNew.listvar);
                        }
                        DS = BL.SelectWOAmd("", TxtWoNo.Text, "", "", "", "", "selectview", "", "","");

                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            double d;
                            GrdCustPoAmd.Rows.Count = 1;
                            for (int i = 0; i < row; i++)
                            {

                                GrdCustPoAmd.Rows.Add();
                                GrdCustPoAmd[i + 1, 1] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                                GrdCustPoAmd[i + 1, 2] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                GrdCustPoAmd[i + 1,3] = DS.Tables[0].Rows[i]["CustPartNo"].ToString();
                                GrdCustPoAmd[i + 1, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                                GrdCustPoAmd[i + 1, 5] = DS.Tables[0].Rows[i]["Qty"].ToString();
                                GrdCustPoAmd[i + 1, 6] = DS.Tables[0].Rows[i]["UOM"].ToString();
                                GrdCustPoAmd[i + 1, 7] = DS.Tables[0].Rows[i]["Rate"].ToString();
                                GrdCustPoAmd[i + 1, 8] = DS.Tables[0].Rows[i]["Rate"].ToString();
                                GrdCustPoAmd[i + 1, 9] = Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"].ToString()) * Convert.ToDouble(DS.Tables[0].Rows[i]["Rate"].ToString());
                                if (DS.Tables[0].Rows[i]["AmorQty"].ToString() == "")
                                {
                                    d = 0.00;
                                }
                                else
                                {
                                    d = Convert.ToDouble(DS.Tables[0].Rows[i]["AmorQty"].ToString());
                                }
                                GrdCustPoAmd[i + 1, 10] =d;
                                GrdCustPoAmd[i + 1, 11] = d;
                                GrdCustPoAmd[i + 1, 12] = DS.Tables[0].Rows[i]["AmorRate"].ToString();
                                GrdCustPoAmd[i + 1, 13] = DS.Tables[0].Rows[i]["AmorRate"].ToString();
                                GrdCustPoAmd[i + 1, 14] = d * Convert.ToDouble(DS.Tables[0].Rows[i]["AmorRate"].ToString());
                                GrdCustPoAmd[i + 1, 15] = d * Convert.ToDouble(DS.Tables[0].Rows[i]["AmorRate"].ToString());
                                //GrdCustPoAmd[i + 1, 16] = SW.SWGetTblFld("ExciseDutyPer", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 17] = SW.SWGetTblFld("ExciseDutyAmt", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 18] = SW.SWGetTblFld("SalesTaxType", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 19] = SW.SWGetTblFld("SalesTaxPer", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 20] = SW.SWGetTblFld("SalesTaxAmt", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 21] = SW.SWGetTblFld("ServiceTaxPer", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 22] = SW.SWGetTblFld("ServiceTaxAmt", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 23] = SW.SWGetTblFld("SBCessPer", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 24] = SW.SWGetTblFld("SBCessAmt", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 25] = SW.SWGetTblFld("PackPerQty", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 26] = SW.SWGetTblFld("PackAmount", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 27] = SW.SWGetTblFld("ForwardingPer", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 28] = SW.SWGetTblFld("ForwardingAmount", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 29] = SW.SWGetTblFld("TaxTotal", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", DS.Tables[0].Rows[i]["PartNo"].ToString(), "", "");
                                //GrdCustPoAmd[i + 1, 30] = SW.SWGetTblFld("Remarks", "Tbl_CustPo1Dt", "WoNo", TxtWoNo.Text, "PartNo", Convert.ToString(GrdCustPoAmd[i + 1, 1]), "", "");
                                GrdCustPoAmd[i + 1, 16] = DS.Tables[0].Rows[i]["ExciseDutyPer"].ToString();
                                GrdCustPoAmd[i + 1, 18] = DS.Tables[0].Rows[i]["SalesTaxType"].ToString();
                                GrdCustPoAmd[i + 1, 19] = DS.Tables[0].Rows[i]["SalesTaxPer"].ToString();
                                GrdCustPoAmd[i + 1, 21] = DS.Tables[0].Rows[i]["ServiceTaxPer"].ToString();
                                GrdCustPoAmd[i + 1, 23] = DS.Tables[0].Rows[i]["SBCessPer"].ToString();
                                GrdCustPoAmd[i + 1, 25] = DS.Tables[0].Rows[i]["PackPerQty"].ToString();
                                GrdCustPoAmd[i + 1, 27] = DS.Tables[0].Rows[i]["ForwardingPer"].ToString();
                            }
                            CalTotal();
                            SW.SWRowHeaderNocomp(GrdCustPoAmd);
                        }
                        break;

                    case "Part":
                        int RowCount = GrdCustPoAmd.Rows.Count;
                        if (SW.SWFlexGridCheckReapted(GrdCustPoAmd, FrmViewNew.listvar, 1))
                        {
                            RowCount = GrdCustPoAmd.Rows.Count;
                            GrdCustPoAmd[RowCount - 1, 1] = FrmViewNew.listvar;
                            GrdCustPoAmd[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            GrdCustPoAmd[RowCount - 1, 6] = FrmViewNew.ListSubVar1;
                            GrdCustPoAmd[RowCount - 1, 3] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("This Part No is Already Exist", SW.strCompanyName);
                        }


                        break;

                    case "Filter2":
                        TxtSWoNo.Text = FrmViewNew.listvar;
                        TxtSWoNo.ForeColor = Color.Black;
                        break;
                    case "Filter1":
                        TxtSAmendmentNo.Text = FrmViewNew.listvar;
                        TxtSAmendmentNo.ForeColor = Color.Black;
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

        public void DisplayHeaderWO(String WoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectWorkOrder(WoNo, "", "", "", "SelectHd", "", "", "", "", "","");
                if (dt.Rows.Count > 0)
                {

                    TxtWoNo.Text = dt.Rows[0]["WoNo"].ToString();
                    TxtAsseValue.Text = dt.Rows[0]["AsseValue"].ToString();
                    //TxtFreightCharges.Text = dt.Rows[0]["FreightCharges"].ToString();
                    //TxtPackingCharges.Text = dt.Rows[0]["PackingCharges"].ToString();
                    TxtFreightCharges.Text = dt.Rows[0]["Freight"].ToString();
                    TxtPackingCharges.Text = dt.Rows[0]["PackAmt"].ToString();
                    TxtAmorEDPer.Text = dt.Rows[0]["AmorEDPer"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmorEDAmt"].ToString();
                    if (Convert.ToString(dt.Rows[0]["WoDate"]) == "")
                    {
                        TxtWoDt.Text = "";
                    }
                    else
                    {
                        TxtWoDt.Text = (Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    TxtOrderNo.Text = dt.Rows[0]["CustPoNo"].ToString();
                    TxtWoType.Text = dt.Rows[0]["PoType"].ToString();
                    //TxtDisPer.Text = dt.Rows[0]["DisPer"].ToString();
                    //TxtDisAmt.Text = dt.Rows[0]["DisAmt"].ToString();
                    //txtPackFor.Text = dt.Rows[0]["PackPer"].ToString();
                    //txtPackForAmt.Text = dt.Rows[0]["PackAmt"].ToString();
                    //txtEd.Text = dt.Rows[0]["EdPer"].ToString();
                    //txtedamt.Text = dt.Rows[0]["EdAmt"].ToString();
                    //TxtCess.Text = dt.Rows[0]["CessPer"].ToString();
                    //TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                    //TxtHCessPer.Text = dt.Rows[0]["ShPer"].ToString();
                    //TxtHCessAmt.Text = dt.Rows[0]["ShAmt"].ToString();
                    //cboTaxType.Text = dt.Rows[0]["TaxType"].ToString();
                    //txtTax.Text = dt.Rows[0]["TaxPer"].ToString();
                    //txtTaxAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                    txtPayTerm.Text = dt.Rows[0]["CreditDay"].ToString();
                    txtModeDespatch.Text = dt.Rows[0]["Despatch"].ToString();
                    txtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    txtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    //TxtAgainstForm.Text = dt.Rows[0]["SalesTax"].ToString();
                    TxtAmorTotal.Text = dt.Rows[0]["AmortisationAmt"].ToString();
                    txtgrandtotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                    txtNetAmt.Text = dt.Rows[0]["NetTotal"].ToString();
                    txtRndAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                    txtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    //TxtCessPer1.Text = dt.Rows[0]["CessPer1"].ToString();
                    //TxtCessAmt1.Text = dt.Rows[0]["CessAmt1"].ToString();
                    //TxtShPer1.Text = dt.Rows[0]["ShPer1"].ToString();
                    //TxtShAmt1.Text = dt.Rows[0]["ShAmt1"].ToString();
                    //TxtserTaxPer.Text = dt.Rows[0]["ServiceTaxper"].ToString();
                    //TxtSerTaxAmt.Text = dt.Rows[0]["ServiceTaxAmt"].ToString();
                    TxtAmountInWord.Text = dt.Rows[0]["AmdInWords"].ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderWOAmd(string AmdNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectWOAmd(AmdNo, "", "", "", "", "", "SelectHd", "", "","");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtDisPer.Text = DS.Tables[0].Rows[0]["DisPer"].ToString();
                    txtPackFor.Text = DS.Tables[0].Rows[0]["PackPer"].ToString();
                    TxtDisAmt.Text = DS.Tables[0].Rows[0]["DisAmt"].ToString();
                    txtPackForAmt.Text = DS.Tables[0].Rows[0]["PackAmt"].ToString();                    
                    txtDelivery.Text = DS.Tables[0].Rows[0]["Delivery"].ToString();
                    txtModeDespatch.Text = DS.Tables[0].Rows[0]["Despatch"].ToString();
                    txtFreight.Text = DS.Tables[0].Rows[0]["Freight"].ToString();
                    txtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();                   
                    TxtAmorTotal.Text = DS.Tables[0].Rows[0]["AmortAmt"].ToString();
                    txtgrandtotal.Text = DS.Tables[0].Rows[0]["GrandTotal"].ToString();
                    txtNetAmt.Text = DS.Tables[0].Rows[0]["NetAmt"].ToString();
                    txtRndAmt.Text = DS.Tables[0].Rows[0]["RoundAmt"].ToString();
                    txtPayTerm.Text = DS.Tables[0].Rows[0]["PayTerms"].ToString();
                    txtFreight.Text = DS.Tables[0].Rows[0]["Freight"].ToString();
                    TxtAgainstForm.Text = DS.Tables[0].Rows[0]["SalesTax"].ToString();
                    TxtAsseValue.Text = DS.Tables[0].Rows[0]["AssessableValue"].ToString();
                    TxtFreightCharges.Text = DS.Tables[0].Rows[0]["FreightCharges"].ToString();
                    TxtPackingCharges.Text = DS.Tables[0].Rows[0]["PackingCharges"].ToString();
                    TxtAmorEDPer.Text = DS.Tables[0].Rows[0]["AmortEDPer"].ToString();
                    TxtAmorTotal.Text = DS.Tables[0].Rows[0]["AmortEDAmt"].ToString();
                    CmbStatus.Text = DS.Tables[0].Rows[0]["Status"].ToString();
                    TxtEdTotal.Text = DS.Tables[0].Rows[0]["EdTotal"].ToString();
                    TxtSalesTaxTotal.Text = DS.Tables[0].Rows[0]["SalesTaxTotal"].ToString();
                    TxtSerTaxTotal.Text = DS.Tables[0].Rows[0]["SerTaxTotal"].ToString();
                    TxtSBCessTotal.Text = DS.Tables[0].Rows[0]["SBCessTotal"].ToString();
                    TxtRevRemarks.Text = DS.Tables[0].Rows[0]["RevRemarks"].ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtOrderdt_Enter(object sender, EventArgs e)
        {

        }

        private void TxtOrderdt_Leave(object sender, EventArgs e)
        {

        }

        private void TxtOrderdt_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtCustname_KeyPress(object sender, KeyPressEventArgs e)
        {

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

        private void TxtDisPer_KeyPress(object sender, KeyPressEventArgs e)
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
                SW.SWNumeric(TxtDisPer.Text, e);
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

        private void FrmCustPoAmd_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtAmenno_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPono_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("CustWo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPono_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("CustWo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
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

        private void TxtPono_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }
        }

        private void TxtPono_Leave(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = false;
            }
        }

        private void TxtPono_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("CustWo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.Show(this);
            }
        }

        private void TxtAmenno_Validated(object sender, EventArgs e)
        {

        }

        private void TxtAmendt_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPodt_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtAmendt_Enter(object sender, EventArgs e)
        {

        }

        private void TxtAmendt_Leave(object sender, EventArgs e)
        {

        }

        private void TxtPodt_Enter(object sender, EventArgs e)
        {

        }

        private void TxtPodt_Leave(object sender, EventArgs e)
        {

        }

        private void TxtboxClear()
        {            
            TxtAmorTotal.Clear();
            txtgrandtotal.Clear();
            txtNetAmt.Clear();
            txtRndAmt.Clear();
            CmbSalesType.Text = "";
            CmbContractType.Text = "";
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

        private void txtedamt_Validating(object sender, CancelEventArgs e)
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

        private void TxtCessAmt_Validating(object sender, CancelEventArgs e)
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

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtOrderno_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtOrderno_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtCustname_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtRevisionNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtRevisionNo_KeyDown(object sender, KeyEventArgs e)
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
        private void GrdCustPoAmd_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void FrmCustPoAmd_FormClosing(object sender, FormClosingEventArgs e)
        {
          
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {

        }

        private void DTP3_Validated(object sender, EventArgs e)
        {

        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdType.CurrentCell.ColumnIndex == 6)
            //        {
            //            FrmCustPoAmd_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtAmndNo.Text = sps[0];
            //            TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
            //            DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
            //            TbCtrlCustPOAmnd.SelectedTab = Add;
            //            TxtWoType.Focus();
            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdType.CurrentCell.ColumnIndex == 7)
            //        {
            //            FrmCustPoAmd_Activated("", e);
            //            //if (MdlAuto.StrDelete == "1")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}
            //            if (SW.ChkReverseData("This Work Order No", "Tbl_JobCard", "WoNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "", "", "Jobcard Details"))
            //            {
            //                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //                {
            //                    String StrDeleteErrorResult;
            //                    DataTable DeleteDtData = new DataTable();
            //                    DeleteDtData = BL.DeleteCustPoAmd("",Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
            //                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                    if (StrDeleteErrorResult == "547")
            //                    {
            //                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                    }
            //                    else if (StrDeleteErrorResult == "No Error")
            //                    {
            //                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                        TxtSAmndNo.Clear();
            //                        FillGrid();
            //                    }
            //                    else
            //                    {
            //                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                    }                                                             
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        private void FillGrid(string Event)
        {

            FlexEditWO.Rows.Count = 1;
            DataSet dt = new DataSet();
            if (Event == "FillGrid")
            {
                dt = BL.SelectWOAmd("", "", "", "", "", MdlAuto.StrAccYear, "FillGrid", "", "","");
            }
            if (Event == "Get")
            {
                dt = BL.SelectWOAmd(TxtSAmendmentNo.Text, TxtSWoNo.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "Get", "", "",comboBox1.Text);
            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectWOAmd(TxtSAmendmentNo.Text, TxtSWoNo.Text, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "FillGrid1", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            }
            FillData(dt, Event);
            FlexEditWO.AutoSizeCols();
        }

        private void FillData(DataSet Filldt, String Event)
        {
            FlexEditWO.Rows.Count = 1;
            if (Filldt.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Tables[0].Rows.Count; i++)
                {
                    FlexEditWO.Rows.Add();
                    if (Event == "FillGrid1")
                    {
                        FlexEditWO[i + 1, 0] = Filldt.Tables[0].Rows[i]["RowNumber"].ToString();
                    }
                    FlexEditWO[i + 1, 1] = Filldt.Tables[0].Rows[i]["WoAmendmentNo"].ToString();
                    FlexEditWO[i + 1, 2] = Convert.ToDateTime(Filldt.Tables[0].Rows[i]["AmendmentDate"]).ToString("dd/MM/yyyy");
                    FlexEditWO[i + 1, 3] = Filldt.Tables[0].Rows[i]["WoNo"].ToString();
                    FlexEditWO[i + 1, 4] = SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", Filldt.Tables[0].Rows[i]["WoNo"].ToString());

                    FlexEditWO[i + 1, 5] = Filldt.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditWO[i + 1, 6] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Tables[0].Rows[i]["CustomerCode"].ToString());
                    FlexEditWO[i + 1, 7] = Filldt.Tables[0].Rows[i]["ContractType"].ToString();
                    FlexEditWO[i + 1, 8] = Filldt.Tables[0].Rows[i]["SalesType"].ToString();
                    FlexEditWO[i + 1, 9] = Filldt.Tables[0].Rows[i]["Status"].ToString();
                }
            }
            if (Event != "FillGrid1")
            {
                SW.SWRowHeaderNocomp(FlexEditWO);
            }
        }



        private void FrmCustPoAmd_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order Amendment", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order Amendment", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmCustPoAmd_Load(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                groupBox6.Visible = false;
                label19.Visible = false;
                CmbPageSize.Visible = false;
                comboBox1.SelectedIndex = -1;
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                WaterMark();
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

            TxtSAmendmentNo.ForeColor = Color.LightGray;
            TxtSAmendmentNo.Text = "Press F1 For Choose";
            this.TxtSAmendmentNo.Leave += new System.EventHandler(this.TxtSAmendmentNo_Leave);
            this.TxtSAmendmentNo.Enter += new System.EventHandler(this.TxtSAmendmentNo_Enter);

            TxtSPartNo.ForeColor = Color.LightGray;
            TxtSPartNo.Text = "Press F1 For Choose";
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    //CodeGen();
                }
                else
                {
                    StrAction = "Update";
                    //if (ChkRev.Checked == true)
                    //{
                    //    RevGen();
                    //}                  
                }
                string Status = "";
                Status = SW.SWGet_Name("Status", "Tbl_WoAmdHd", "WoAmendmentNo", TxtLocationCode.Text + TxtAmndNo.Text + '/' + TxtAccYear.Text);
                if (Status == "Approved")
                {
                    if (SW.ChkReverseData("This Work Order Amendment", "Tbl_WoAmdHd", "WoAmendmentNo", TxtLocationCode.Text + TxtAmndNo.Text + '/' + TxtAccYear.Text, "", "", "Customer Work Order Amendment Approval"))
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
                    if (SW.SWFlxGridValidate(GrdCustPoAmd))
                    {
                        SubTotal();
                        CalTotal();
                        CalculateNetTotal();

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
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
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdCustPoAmd.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CmbSalesType.SelectedIndex = -1;
                    CmbContractType.SelectedIndex = -1;
                    TxtboxClear();
                    StrAction = "Save";
                    TxtAmndNo.Focus();
                    CmbStatus.Text = "Pending";
                    FillGrid("FillGrid");
                    TxtWoNo.Focus();
                    GrdCustPoAmd.Rows.Count = 2;
                    TxtAmndDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    label33.Visible = false;
                    label32.Visible = false;
                    TxtpoValidTill.Visible = false;
                    dateTimePicker2.Visible = false;
                    CmbStatus.Text = "Pending";

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter3");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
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

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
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

        private void TxtSPartNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text.Length == 0)
            {
                TxtSPartNo.Text = "Press F1 For Choose";
                TxtSPartNo.ForeColor = Color.LightGray;
            }
        }




        private void GrdCustPoAmd_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdCustPoAmd.ColSel == 1)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                        FrmV.Show(this);
                    }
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
                    if (FlexEditWO.Rows.Count > 1)
                    {
                        GrdCustPoAmd.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        groupBox6.Visible = true;
                        label19.Visible = true;
                        CmbPageSize.Visible = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdCustPoAmd.Rows.Count = 2;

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
                    }
                }

                else
                {
                    TxtAmndDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                    if (StrAction == "Cancel")
                    {
                        FlexEditWO.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FlexEditWO.Rows.Count = 2;
                        TxtAmndDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtWoNo.Focus();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustPoAmd_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

        }

        private void TxtAmountInWord_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtRndAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtRndAmt.Text != "")
                {
                    TxtAmountInWord.Text = SW.SWAmtToWord(txtRndAmt.Text).ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtAmorTotal_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAmorTotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void cboWOrderType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void cboWOrderType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdCustPoAmd_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //if ((GrdCustPoAmd.MouseCol > 0) && (GrdCustPoAmd.MouseRow > 0))
            //{
            //    if (GrdCustPoAmd.ColSel == 1)
            //    {
            //        Callsearch("Part");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
            //        FrmV.Show(this);
            //    }
            //}
        }

        private void GrdCustPoAmd_Enter(object sender, EventArgs e)
        {
            if (GrdCustPoAmd.ColSel == 5 || GrdCustPoAmd.ColSel == 6 || GrdCustPoAmd.ColSel == 8 || GrdCustPoAmd.ColSel == 9 || GrdCustPoAmd.ColSel == 11 || GrdCustPoAmd.ColSel == 12 || GrdCustPoAmd.ColSel == 13 || GrdCustPoAmd.ColSel == 14)
            {
                //CalTotal();

                for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
                {
                    if (StrAction == "Update")
                    {
                        GrdCustPoAmd[i + 1, 8] = textBox1.Text;
                        textBox1.ReadOnly = true;
                        GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                        textBox2.ReadOnly = true;
                    }
                    else
                    {
                        if (Convert.ToString(GrdCustPoAmd[i + 1, 1]) == "")
                        {

                            GrdCustPoAmd[i + 1, 8] = textBox1.Text;
                            textBox1.ReadOnly = true;
                            GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                            textBox2.ReadOnly = true;
                        }
                        else
                        {

                            GrdCustPoAmd[i + 1, 9] = textBox3.Text;
                            textBox3.ReadOnly = false;
                            GrdCustPoAmd[i + 1, 13] = textBox2.Text;
                            textBox2.ReadOnly = true;
                        }
                    }

                    if (Convert.ToDouble(GrdCustPoAmd[i + 1, 4]) == 0)
                    {
                        GrdCustPoAmd[i + 1, 5] = textBox4.Text;
                        textBox4.ReadOnly = true;
                    }
                    else
                    {
                        GrdCustPoAmd[i + 1, 5] = textBox4.Text;
                        textBox4.ReadOnly = false;
                    }
                }

                //CalculateNetTotal();
                LblInsRow.Visible = true;
                lblhelp1.Visible = true;
                if (GrdCustPoAmd.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            CalTotal();
            CalculateNetTotal();
        }        

        private void GrdCustPoAmd_Leave(object sender, EventArgs e)
        {

        }

        private void WorkOrderAmendMent_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GrdCustPoAmd); //SW.SWRowHeaderNocomp(GrdType);
                SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //Column checkboxCol = GrdCustPoAmd.Cols[Revision];
                //checkboxCol.DataType = typeof(Boolean);
                //checkboxCol.Width = 75;
                WaterMark();
                new FormBorderizer(this.Controls);
                FillGrid("FillGrid");
                groupBox6.Visible = true;
                label19.Visible = true;
                CmbPageSize.Visible = true;
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid1");
                TxtPageNo.Text = "1";
                CmbStatus.Text = "Pending";
              
                GrdCustPoAmd.Cols[8].Editor = this.textBox1;
                GrdCustPoAmd.Cols[13].Editor = this.textBox2;
                GrdCustPoAmd.Cols[9].Editor = this.textBox3;
                GrdCustPoAmd.Cols[5].Editor = this.textBox4;
                GrdCustPoAmd.Cols[27].Editor = this.textBox5;
                //if (TxtWoType.Text == "Labour")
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
                //label17.Visible = false;
                //label44.Visible = false;
                //lblAppHelp.Visible = false;
                //CmbStatus.Visible = false;
                //TxtApprovedBy.Visible = false;
                TxtLocationCode.Focus();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRevisionDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAmendmentNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
            FrmV.ShowDialog(this);
        }

        private void TxtSAmendmentNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSAmendmentNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSAmendmentNo_Leave(object sender, EventArgs e)
        {
            if (TxtSAmendmentNo.Text.Length == 0)
            {
                TxtSAmendmentNo.Text = "Press F1 For Choose";
                TxtSAmendmentNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSAmendmentNo_Enter(object sender, EventArgs e)
        {
            if (TxtSAmendmentNo.Text == "Press F1 For Choose")
            {
                TxtSAmendmentNo.Text = "";
                TxtSAmendmentNo.ForeColor = Color.Gray;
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

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            if (TxtSWoNo.Text == "Press F1 For Choose")
            {
                TxtSWoNo.Text = "";
                TxtSWoNo.ForeColor = Color.Gray;

            }
        }

        private void TxtSWoNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
            FrmV.ShowDialog(this);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            groupBox6.Visible = false;
            label19.Visible = false;
            CmbPageSize.Visible = false;
            FillGrid("Get");
            Emp1();
           
        }
        private void Emp()
        {
            if (TxtSWoNo.Text == "Press F1 For Choose")
            {
                TxtSWoNo.Text = "";
            }
            if (TxtSAmendmentNo.Text == "Press F1 For Choose")
            {
                TxtSAmendmentNo.Text = "";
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
            if (TxtSAmendmentNo.Text == "")
            {
                TxtSAmendmentNo.ForeColor = Color.Gray;
                TxtSAmendmentNo.Text = "Press F1 For Choose";
                this.TxtSAmendmentNo.Leave += new System.EventHandler(this.TxtSAmendmentNo_Leave);
                this.TxtSAmendmentNo.Enter += new System.EventHandler(this.TxtSAmendmentNo_Enter);

            }
            if (TxtSPartNo.Text == "")
            {
                TxtSPartNo.ForeColor = Color.Gray;
                TxtSPartNo.Text = "Press F1 For Choose";
                this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
                this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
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
            if (FlexEditWO.Rows.Count > 1)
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

        }

        private void BtnGo_Click(object sender, EventArgs e)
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
                MessageBox.Show("PageNumber Should Not be Empty");
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.SelectWOAmd("", "", "", "", "", MdlAuto.StrAccYear, "FillGrid", "", "","");
            int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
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
                                SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
                           //     WorkOrderAmendMent_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlexEditWO[selectedRow, 1]));
                                ChkRev.Visible = true;
                                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_WoAmdHd", "WoAmendmentNo", sp);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                              
                                TxtAmndNo.Text = sps[0].ToString().Substring(sps[0].Length - 5, 5);
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                TblCtrlCustomerWO.SelectedTab = Add;
                                TxtWoNo.Focus();
                                FlexEditWO.Col = 1;
                                digit();
                            }
                            else if (FlexEditWO.ColSel == 11)
                            {
                                if ((SW.ChkReverseData("This Work Order Amendment", "Tbl_WoAmdHd", "WoAmendmentNo", Convert.ToString(FlexEditWO[selectedRow, 1]), "Status", "Approved", "Customer Work Order Approval")) == false)
                                {
                                    return;
                                }
                                SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }

                                string AmenNo = Convert.ToString(FlexEditWO[selectedRow, 1]);
                                string TblAmenNo = SW.SWGet_Name("WoAmendmentNo", "Tbl_WoAmdHd", "WoAmendmentNo", AmenNo);
                                FlexEditWO.Col = 1;
                                if (AmenNo == TblAmenNo)
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteWOAmd(Convert.ToString(FlexEditWO[selectedRow, 1]), "", "Delete");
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
                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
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

        private void WorkOrderAmendMent_Activated(object sender, EventArgs e)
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
        private void check()
        {
            for (int i = 0; i < GrdCustPoAmd.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdCustPoAmd[i + 1, 9]) == "")
                {
                    GrdCustPoAmd[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 8]) == "")
                {
                    GrdCustPoAmd[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 13]) == "")
                {
                    GrdCustPoAmd[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GrdCustPoAmd[i + 1, 5]) == "")
                {
                    GrdCustPoAmd[i + 1, 5] = "0.00";
                }


            }
        }

        private void GrdCustPoAmd_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdCustPoAmd.Cols[8].Editor = this.textBox1;
            GrdCustPoAmd.Cols[13].Editor = this.textBox2;
            GrdCustPoAmd.Cols[9].Editor = this.textBox3;
            GrdCustPoAmd.Cols[5].Editor = this.textBox4;
            GrdCustPoAmd.Cols[27].Editor = this.textBox5;
        }

        private void GrdCustPoAmd_BeforeEdit(object sender, RowColEventArgs e)
        {
            int CurRow = GrdCustPoAmd.RowSel;

            for (int i = 0; i < GrdCustPoAmd.Rows.Count; i++)
            {
                if (Convert.ToString(GrdCustPoAmd[CurRow, 1]) == "")
                {
                    if (e.Row == i & e.Col == 9)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i & e.Col == 14)
                    {
                        e.Cancel = true;
                    }
                }
                else
                {
                    if (e.Row == i & e.Col == 9)
                    {
                        e.Cancel = true;
                    }
                    if (e.Row == i & e.Col == 14)
                    {
                        e.Cancel = true;
                    }

                }
            }



        }

        private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox6, e);
        }

        private void textBox6_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox6);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox4, e);
        }

        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void WorkOrderAmendMent_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Work Order Amendment");
            e.Cancel = true;
           // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtWoNo_Layout(object sender, LayoutEventArgs e)
        {
           
        }

        private void TxtWoNo_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = false;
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

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp2.Visible = false;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOAMND");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdCustPoAmd_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                //if (GrdCustPoAmd.ColSel == 5 || GrdCustPoAmd.ColSel == 6 || GrdCustPoAmd.ColSel == 8 || GrdCustPoAmd.ColSel == 9 || GrdCustPoAmd.ColSel == 11 || GrdCustPoAmd.ColSel == 12 || GrdCustPoAmd.ColSel == 13 || GrdCustPoAmd.ColSel == 14)
                //{
                    CalTotal();
                    CalculateNetTotal();
                //}
                lblhelp1.Visible = false;
                LblInsRow.Visible = true;
                if (GrdCustPoAmd.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                GrpBoxRev.Visible = true;
                TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
            else
            {
                GrpBoxRev.Visible = false;
            }
        }

        private void TxtWoType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //if (TxtWoType.Text == "Labour")
                //{
                //    panel1.Visible = true;
                //    panel2.Visible = false;
                //}
                //else
                //{
                //    panel1.Visible = false;
                //    panel2.Visible = true;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmorEDPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtAmorEDPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtAmorEDPer.Text)))
                    {
                        TxtAmorEDPer.Text = "";
                        TxtAmorEDPer.Focus();
                    }
                }                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox5, e);
        }

        private void textBox5_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox5);
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }

        private void GrdCustPoAmd_Click(object sender, EventArgs e)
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtpoValidTill.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void TxtpoValidTill_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtpoValidTill.Text != "")
                {
                    if (TxtpoValidTill.Text.Length < 10)
                    {
                        SW.IsDate(TxtpoValidTill.Text);
                        TxtpoValidTill.Clear();
                        TxtpoValidTill.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("PO ValidTill", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtpoValidTill.Text), "WO Date") == false)
                        {
                            TxtpoValidTill.Text = "";
                            TxtpoValidTill.Focus();
                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtpoValidTill_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtpoValidTill);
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

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            if (TxtpoValidTill.Text != "")
            {
                if (SW.EntryDtChk("PO ValidTill", Convert.ToDateTime(TxtWoDt.Text), Convert.ToDateTime(TxtpoValidTill.Text), "WO Date") == false)
                {
                    TxtpoValidTill.Text = "";
                    TxtpoValidTill.Focus();
                }
            }
        }

        private void CmbContractType_SelectedIndexChanged(object sender, EventArgs e)
        {
            

        }

        private void CmbSalesType_SelectedIndexChanged(object sender, EventArgs e)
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
    }
}
