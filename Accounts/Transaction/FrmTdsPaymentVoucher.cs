using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmTdsPaymentVoucher : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();

        public FrmTdsPaymentVoucher()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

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

        private void CodeGen()
        {
            try
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_TDSPaymentVoucherHd", "IncNo", "", "AccYear", MdlAuto.StrAccYear, "");
                TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
                TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = MdlAuto.StrAccYear;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                //String StrSql, Where = "Where";
                switch (_strOpt)
                {
                    case "TDSPaymentVoucher":
                        SW.SWComSearch("Select distinct VoucherNo,VoucherDate From Tbl_TDSPaymentVoucherHd where AccYear='" + MdlAuto.StrAccYear + "'", "TDSPaymentVoucher", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "TDSPaymentVoucher":
                        TxtSVoucherNo.Text = FrmView.listvar;
                        TxtSVoucherDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertTDSPaymentVoucher(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertTDSPaymentVoucher(StrFlagtype);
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

        public void DisplayHeaderTable(String Type, String VoucherNo)
        {
            try
            {
                String voucherno = Convert.ToString(GrdTDSPaymentVoucher.CurrentRow.Cells[0].Value);
                dt = BL.TDSPaymentVoucher(voucherno, "Select", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtAccYear.Text = dt.Rows[0]["Accyear"].ToString();

                    if (Convert.ToString(dt.Rows[0]["FromDate"]) == "")
                    {
                        TxtFromDate.Text = "";
                    }
                    else
                    {
                        TxtFromDate.Text = Convert.ToDateTime(dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(dt.Rows[0]["ToDate"]) == "")
                    {
                        TxtToDate.Text = "";
                    }
                    else
                    {
                        TxtToDate.Text = Convert.ToDateTime(dt.Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                    }
                    CmbTDSType.Text = Convert.ToString(dt.Rows[0]["TDSType"]);
                    TxtCode.Text = Convert.ToString(dt.Rows[0]["Code"]);
                    TxtIncomeTax.Text = dt.Rows[0]["IncomeTax"].ToString();
                    TxtServiceCharge.Text = dt.Rows[0]["ServiceCharge"].ToString();
                    TxtEducationCess.Text = dt.Rows[0]["EducationCess"].ToString();
                    TxtInterest.Text = dt.Rows[0]["Interest"].ToString();
                    TxtPenalty.Text = dt.Rows[0]["Penalty"].ToString();
                    TxtTotal.Text = dt.Rows[0]["Total"].ToString();
                    TxtTotalInWords.Text = dt.Rows[0]["TotalInWords"].ToString();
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

        private void InsertTDSPaymentVoucher(String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dtData = new DataTable();
                DataTable DataAllocate = new DataTable();
                string Com = TxtVoucherNo.Text + "/" + TxtAccYear.Text;

                if (Type == "Insert")
                {
                    CodeGen();
                }
                dt = BL.TDSPaymentVoucher(Com, TxtVoucherDate.Text, CmbTDSType.Text,
                    TxtCode.Text, TxtIncomeTax.Text, TxtServiceCharge.Text, TxtEducationCess.Text, TxtInterest.Text, TxtPenalty.Text,
                     Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"),
                    Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), TxtTotal.Text, TxtTotalInWords.Text,
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DataAllocate, Type, TxtVoucherNo.Text, TxtAccYear.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);

                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");

                    CodeGen();
                    TxtCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (TxtVoucherNo.Text == "")
                {
                    MessageBox.Show("Voucher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtVoucherNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CmbTDSType.Items.Clear();
                            CodeGen();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";

                    CodeGen();
                    TxtCode.Focus();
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

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);

                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtTo);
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Focus();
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
       
        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtToDate);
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

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                        TxtFromDate.Focus();
                    }
                    else
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
                            }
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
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

        private void FillGrid()
        {
            try
            {
                GrdTDSPaymentVoucher.Rows.Clear();
                dt = BL.TDSPaymentVoucher("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdTDSPaymentVoucher.Rows.Add();
                        GrdTDSPaymentVoucher.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdTDSPaymentVoucher.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdTDSPaymentVoucher.Rows[i].Cells[2].Value = dt.Rows[i]["TDSType"].ToString();
                        GrdTDSPaymentVoucher.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdTDSPaymentVoucher.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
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

        private void GrdTDSPaymentVoucher_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDSPaymentVoucher);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSPaymentVoucher_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDSPaymentVoucher);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtSInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TDSPaymentVoucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
                    FrmV.ShowDialog(this);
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
       
        private void TxtSCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
                    FrmV.ShowDialog(this);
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

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
                    FrmV.ShowDialog(this);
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
        
        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
            try
            {
                LblSDate.Visible = false;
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt ("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            SW.SWDate(keyascii, TxtTo);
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
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                    TxtFrom.Focus();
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtFrom.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
                            }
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSVoucherNo.Text != "" && TxtSVoucherDate.Text != "")
                            {
                                dt = BL.TDSPaymentVoucher(TxtSVoucherNo.Text,"FromDt",TxtVoucherDate.Text,TxtFrom.Text,TxtTo.Text);
                                //StrSql = "select VoucherNo,VoucherDate,FromDate,TODate from Tbl_TDSPaymentVoucherHd where  VoucherNo='" + TxtSVoucherNo.Text + "' and VoucherDate='" + TxtSVoucherDate.Text + "' and EntryDate Between '" + TxtFrom.Text + "' and '" + TxtTo.Text + "' order by VoucherDate Desc";
                            }

                            else if (TxtSVoucherNo.Text != "" && TxtSVoucherDate.Text == "")
                            {
                                dt = BL.TDSPaymentVoucher(TxtSVoucherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                                //StrSql = "select VoucherNo,VoucherDate,FromDate,TODate from Tbl_TDSPaymentVoucherHd Where VoucherNo='" + TxtSVoucherNo.Text + "'and EntryDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by VoucherDate Desc";
                            }
                            else if (TxtSVoucherNo.Text == "" && TxtSVoucherDate.Text != "")
                            {
                                dt = BL.TDSPaymentVoucher("", "FromDt2", TxtSVoucherDate.Text, TxtFrom.Text, TxtTo.Text);
                                //StrSql = "select VoucherNo,VoucherDate,FromDate,TODate from Tbl_TDSPaymentVoucherHd Where VoucherNo='" + TxtSVoucherNo.Text + "'and EntryDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by VoucherDate Desc";
                            }

                            else
                            {
                                dt = BL.TDSPaymentVoucher("", "FromDt3", "", TxtFrom.Text, TxtTo.Text);
                               // StrSql = "select VoucherNo,VoucherDate,FromDate,TODate from Tbl_TDSPaymentVoucherHd Where EntryDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by VoucherDate Desc";
                            }
                            GrdTDSPaymentVoucher.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                               for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdTDSPaymentVoucher.Rows.Add();
                                    GrdTDSPaymentVoucher.Rows[i].Cells[0].Value = dt.Rows[0]["VoucherNo"].ToString();
                                    GrdTDSPaymentVoucher.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[0]["VoucherDate"]).ToString("dd/MM/yyyy");
                                    GrdTDSPaymentVoucher.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                                    GrdTDSPaymentVoucher.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                                }
                            }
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtTo.Text.Length == 10)
                        {
                            if (TxtSVoucherNo.Text != "" && TxtSVoucherDate.Text != "")
                            {
                                dt = BL.TDSPaymentVoucher(TxtSVoucherNo.Text, "FromDt", TxtVoucherDate.Text, TxtFrom.Text, TxtTo.Text);
                            }

                            else if (TxtSVoucherNo.Text != "" && TxtSVoucherDate.Text == "")
                            {
                                dt = BL.TDSPaymentVoucher(TxtSVoucherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSVoucherNo.Text == "" && TxtSVoucherDate.Text != "")
                            {
                                dt = BL.TDSPaymentVoucher("", "FromDt2", TxtSVoucherDate.Text, TxtFrom.Text, TxtTo.Text);
                            }

                            else
                            {
                                dt = BL.TDSPaymentVoucher("", "FromDt3", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdTDSPaymentVoucher.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdTDSPaymentVoucher.Rows.Add();
                                    GrdTDSPaymentVoucher.Rows[i].Cells[0].Value = dt.Rows[0]["VoucherNo"].ToString();
                                    GrdTDSPaymentVoucher.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[0]["VoucherDate"]).ToString("dd/MM/yyyy");
                                    GrdTDSPaymentVoucher.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                                    GrdTDSPaymentVoucher.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                                }
                            }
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

        private void FrmTDSPaymentVoucher_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    if (ChkFlag == true)
                    {
                        SW.SWFormKeyPress(this, e.KeyChar);
                    }
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTDSPaymentVoucher_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdTDSPaymentVoucher);
                SW.SWRowHeaderNo(GrdTDSPaymentVoucher);
                CmbTDSType.SelectedIndex = -1;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                Digits();
                TxtCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmTDSPaymentVoucher_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TpTDSPaymentVoucher_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlTDSPaymentVoucher.SelectedTab.Text == "Edit")
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWCntrlsClear(this);
                    CmbTDSType.SelectedIndex = -1;
                    FillGrid();
                    TxtSVoucherNo.Focus();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";

                        CodeGen();
                        TxtCode.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP2.Value).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
                            }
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

        private void TxtSVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TDSPaymentVoucher");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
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

        private void TxtSVoucherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.VisibleF1Hlp(LblS4, LblSHelp, 0);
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

        private void TxtSVoucherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TDSPaymentVoucher");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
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

        private void TxtSVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TDSPaymentVoucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSPaymentVoucher");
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

        private void TxtSVoucherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVoucherNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text != "")
                {
                    dt = BL.TDSPaymentVoucher(TxtSVoucherNo.Text, "TextChanged", "","", "");
                    GrdTDSPaymentVoucher.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdTDSPaymentVoucher.Rows.Add();
                            GrdTDSPaymentVoucher.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                            GrdTDSPaymentVoucher.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdTDSPaymentVoucher.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdTDSPaymentVoucher.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                    }
                }
                
                if (TxtFrom.Text != "" && TxtTo.Text!="")
                {
                    dt = BL.TDSPaymentVoucher("", "TextChanged1", "", MdlAuto.StrAccYear, "");
                    if (dt.Rows.Count>0)
                    {
                        GrdTDSPaymentVoucher.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdTDSPaymentVoucher.Rows.Add();
                            GrdTDSPaymentVoucher.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                            GrdTDSPaymentVoucher.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                            GrdTDSPaymentVoucher.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                            GrdTDSPaymentVoucher.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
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

        private void DeleteTable()
        {
            try
            {
                string VoucherNo = TxtSVoucherNo.Text;
                dt = BL.TDSPaymentVoucher(VoucherNo,"Delete","","","");
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Digits()
        {
            try
            {
                if (TxtPenalty.Text == "") TxtPenalty.Text = "0.00";
                if (TxtInterest.Text == "") TxtInterest.Text = "0.00";
                if (TxtEducationCess.Text == "") TxtEducationCess.Text = "0.00";
                if (TxtServiceCharge.Text == "") TxtServiceCharge.Text = "0.00";
                if (TxtIncomeTax.Text == "") TxtIncomeTax.Text = "0.00";
                if (TxtTotal.Text == "") TxtTotal.Text = "0.00";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TotalAmount()
        {
            try
            {
                Digits();
                double TotalAmt;
                TotalAmt = Convert.ToDouble(TxtIncomeTax.Text) + Convert.ToDouble(TxtServiceCharge.Text) + Convert.ToDouble(TxtEducationCess.Text) + Convert.ToDouble(TxtInterest.Text) + Convert.ToDouble(TxtPenalty.Text);
                TxtTotal.Text = TotalAmt.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSPaymentVoucher_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdTDSPaymentVoucher.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdTDSPaymentVoucher.CurrentCell.ColumnIndex == 5)
                    {
                        FrmTdsPaymentVoucher_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        String[] Sps = Convert.ToString(GrdTDSPaymentVoucher.CurrentRow.Cells[0].Value).Split('/');
                        TxtVoucherNo.Text = Sps[0];
                        TxtAccYear.Text = Sps[1];
                        DisplayHeaderTable("Select", FrmView.listvar);
                        TbCtrlTDSPaymentVoucher.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdTDSPaymentVoucher.CurrentCell.ColumnIndex == 6)
                    {
                        FrmTdsPaymentVoucher_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.TDSPaymentVoucher(Convert.ToString(GrdTDSPaymentVoucher.CurrentRow.Cells[0].Value), "Delete","","","");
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

        private void TxtTotal_Validated(object sender, EventArgs e)
        {
            TxtTotalInWords.Text = SW.SWAmtToWord(TxtTotal.Text);
        }

        private void TxtServiceCharge_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtServiceCharge.Text, e);
        }

        private void TxtEducationCess_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtEducationCess.Text, e);
        }

        private void TxtInterest_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtInterest.Text, e);
        }

        private void TxtPenalty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPenalty.Text, e);
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtTotal.Text, e);
        }

        private void CmbTDSType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbTDSType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbTDSType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbTDSType.Text == "TDS PAYABLE ON RENT")
                {
                    TxtCode.Text = "94I";
                    string CrEntry = "A00222";
                    dt = BL.TDSPaymentVoucher(CrEntry, "cmbTDS", "", TxtFromDate.Text, TxtToDate.Text);
                    if (dt.Rows.Count > 0)
                    {
                        TxtIncomeTax.Text = dt.Rows[0]["Amount"].ToString();
                    }
                }

                if (CmbTDSType.Text == "TDS PAYABLE ON PROFESSIONAL")
                {
                    TxtCode.Text = "94J";
                    string CrEntry = "A00223";
                    dt = BL.TDSPaymentVoucher(CrEntry, "cmbTDS", "", TxtFromDate.Text, TxtToDate.Text);
                    if (dt.Rows.Count > 0)
                    {
                        TxtIncomeTax.Text = dt.Rows[0]["Amount"].ToString();
                    }
                }
                if (CmbTDSType.Text == "TDS PAYABLE ON SUBCONTRACTOR")
                {
                    TxtCode.Text = "94C";
                    string CrEntry = "A00224";
                    dt = BL.TDSPaymentVoucher(CrEntry, "cmbTDS", "", TxtFromDate.Text, TxtToDate.Text);
                    if (dt.Rows.Count > 0)
                    {
                        TxtIncomeTax.Text = dt.Rows[0]["Amount"].ToString();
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

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDate);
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

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                        TxtFromDate.Focus();
                    }
                    else
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
                            }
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

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void TxtIncomeTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtIncomeTax.Text, e);
        }

        private void TxtIncomeTax_Validated(object sender, EventArgs e)
        {
            TotalAmount();
        }

        private void TxtServiceCharge_Validated(object sender, EventArgs e)
        {
            TotalAmount();
        }

        private void TxtEducationCess_Validated(object sender, EventArgs e)
        {
            TotalAmount();
        }

        private void TxtInterest_Validated(object sender, EventArgs e)
        {
            TotalAmount();
        }

        private void TxtPenalty_Validated(object sender, EventArgs e)
        {
            TotalAmount();
        }

        private void FrmTdsPaymentVoucher_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "TDS Payment", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "TDS Payment", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
    }
}

     
    
        
        
        

       

        

       
     
   

   

       

        

       

        

       
       

        

        
        

       
  

