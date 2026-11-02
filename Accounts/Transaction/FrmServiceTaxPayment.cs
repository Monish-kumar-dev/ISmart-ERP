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
    public partial class FrmServiceTaxPayment : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int _intIncNo;
        //string FlagG = "RE";

        public FrmServiceTaxPayment()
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

        private void FillGrid()
        {
            try
            {
                GrdServiceTax.Rows.Clear();
                dt = BL.SelectServiceTax("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdServiceTax.Rows.Add();
                        GrdServiceTax.Rows[i].Cells[0].Value = dt.Rows[i]["SiNo"].ToString();
                        GrdServiceTax.Rows[i].Cells[1].Value = dt.Rows[i]["SiDate"].ToString();
                        GrdServiceTax.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdServiceTax.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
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

        private void FrmServiceTaxPayment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmServiceTaxPayment_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    Insert(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    Insert(StrFlagtype);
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

        private void DigitalZero()
        {
            try
            {
                if (TxtPED.Text == "") TxtPED.Text = "0.00";
                if (TxtPChess.Text == "") TxtPChess.Text = "0.00";
                if (TxtPShChess.Text == "") TxtPShChess.Text = "0.00";
                if (TxtPTotal.Text == "") TxtPTotal.Text = "0.00";
                if (TxtSED.Text == "") TxtSED.Text = "0.00";
                if (TxtSChess.Text == "") TxtSChess.Text = "0.00";
                if (TxtSShChess.Text == "") TxtSShChess.Text = "0.00";
                if (TxtSTotal.Text == "") TxtSTotal.Text = "0.00";
                if (TxtTotalDiff.Text == "") TxtTotalDiff.Text = "0.00";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Insert(String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                DigitalZero();

                dt = BL.InsertServiceTax(txtSINo.Text + '/' + TxtAccYear.Text, TxtSlDate.Text, TxtAccYear.Text, txtSINo.Text, TxtFrom.Text, TxtTo.Text, TxtPED.Text, TxtPChess.Text, TxtPShChess.Text, TxtPTotal.Text,
                    TxtSED.Text, TxtSChess.Text, TxtSShChess.Text, TxtSTotal.Text, TxtSTotal.Text, SWOT_MFG.MdlAuto.StrUserName,
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);

                StrErrorResult = BL.checkErrorinDatatable(dt);

                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DigitalZero();
                    TxtFrom.Enabled = true;
                    TxtTo.Enabled = true;
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
                    FillGrid();
                    txtSINo.Focus();
                    CodeGen();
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
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                    DigitalZero();
                    TxtFrom.Enabled = true;
                    TxtTo.Enabled = true;
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
                    TxtFrom.Focus();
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS1, LblDate, 0);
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
                LblDate.Visible = false;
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (StrAction == "Save")
                {
                    if (TxtFrom.Text.Length == 10)
                    {
                        String varType = "";
                        //cmd = new SqlCommand("Select FromDate From Tbl_ServiceTaxPayment Where '" + Convert.ToDateTime(TxtFrom.Text).ToString("yyyy/MMM/dd") + "' Between FromDate And ToDate", con);
                        dt = BL.SelectServiceTax("", "TxtFrom", "", TxtFrom.Text, "");
                        if (dt.Rows.Count > 0)
                        {
                            varType = dt.Rows[0][0].ToString();
                        }
                        if (varType != "")
                        {
                            MessageBox.Show("Date already Processed", CompanyName);
                            TxtFrom.Clear();
                            TxtFrom.Focus();
                            return;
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
                LblDate.Visible = false;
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                if (StrAction == "Save")
                {
                    if (TxtTo.Text.Length == 10)
                    {
                        String varType = "";
                        dt = BL.SelectServiceTax("", "TxtFrom", "", "", TxtTo.Text);
                        //cmd = new SqlCommand("Select FromDate From Tbl_ServiceTaxPayment Where '" + Convert.ToDateTime(TxtTo.Text).ToString("yyyy/MMM/dd") + "' Between FromDate And ToDate", con);
                        if (dt.Rows.Count > 0)
                        {
                            varType = dt.Rows[0][0].ToString();
                        }
                        if (varType != "")
                        {
                            MessageBox.Show("Date already Processed", CompanyName);
                            TxtTo.Clear();
                            TxtTo.Focus();
                            return;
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        dt = BL.SelectServiceTax("", "BtnProcess", "", TxtFrom.Text, TxtTo.Text);
                        if (dt.Rows.Count > 0)
                        {
                            TxtPED.Text = dt.Rows[0]["EdAmount"].ToString();
                            TxtPChess.Text = dt.Rows[0]["CessAmount"].ToString();
                            TxtPShChess.Text = dt.Rows[0]["ShCessAmount"].ToString();
                            TxtPTotal.Text = dt.Rows[0]["Total"].ToString();
                        }

                        DataTable dt2 = new DataTable();
                        dt2 = BL.SelectServiceTax("", "BtnProcess1", "", TxtFrom.Text, TxtTo.Text);
                        if (dt2.Rows.Count > 0)
                        {
                            TxtSED.Text = dt2.Rows[0]["EdAmount"].ToString();
                            TxtSChess.Text = dt2.Rows[0]["CessAmount"].ToString();
                            TxtSShChess.Text = dt2.Rows[0]["ShCessAmount"].ToString();
                            TxtSTotal.Text = dt2.Rows[0]["Total"].ToString();
                        }

                        DigitalZero();
                        if (Convert.ToDouble(TxtPTotal.Text) > Convert.ToDouble(TxtSTotal.Text))
                        {
                            TxtTotalDiff.Text = (Convert.ToDouble(TxtPTotal.Text) - Convert.ToDouble(TxtSTotal.Text)).ToString();
                        }
                        else
                        {
                            TxtTotalDiff.Text = (Convert.ToDouble(TxtSTotal.Text) - Convert.ToDouble(TxtPTotal.Text)).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter To Date", CompanyName);
                        TxtTo.Focus();
                    }
                }
                else
                {
                    MessageBox.Show("Enter From Date", CompanyName);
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

        private void GrdServiceTax_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdServiceTax.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdServiceTax.CurrentCell.ColumnIndex == 4)
                    {
                        FrmServiceTaxPayment_Activated("", e);
                        StrAction = "Update";

                        string Credit = Convert.ToString(GrdServiceTax.CurrentRow.Cells[0].Value);
                        string[] SP;
                        SP = Credit.Split("/".ToCharArray());
                        txtSINo.Text = SP[0];
                        TxtAccYear.Text = SP[1];
                        DisplayTable(Credit, "Select");
                        TpCtrlServiceTaxPayment.SelectedTab = Add;
                        TxtFrom.Enabled = false;
                        TxtTo.Enabled = false;
                        DTP1.Enabled = false;
                        DTP2.Enabled = false;
                        BtnProcess.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdServiceTax.CurrentCell.ColumnIndex == 5)
                    {
                        FrmServiceTaxPayment_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectServiceTax(Convert.ToString(GrdServiceTax.CurrentRow.Cells[0].Value), "Delete", "", "", "");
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

        private void GrdServiceTax_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdServiceTax);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdServiceTax_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdServiceTax);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayTable(String SiNo, String Flag)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
                txtSINo.Text = Convert.ToString(GrdServiceTax.CurrentRow.Cells[0].Value);
                SelectDtData = BL.SelectServiceTax(SiNo, Flag, "", "", "");
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error")
                {
                    DigitalZero();
                    TxtFrom.Text = SelectDtData.Rows[0]["FromDate"].ToString();
                    TxtTo.Text = SelectDtData.Rows[0]["ToDate"].ToString();
                    TxtPED.Text = SelectDtData.Rows[0]["PEd"].ToString();
                    TxtPChess.Text = SelectDtData.Rows[0]["PChess"].ToString();
                    TxtPShChess.Text = SelectDtData.Rows[0]["PShChess"].ToString();
                    TxtPTotal.Text = SelectDtData.Rows[0]["PTotal"].ToString();
                    TxtSED.Text = SelectDtData.Rows[0]["SEd"].ToString();
                    TxtSChess.Text = SelectDtData.Rows[0]["SChess"].ToString();
                    TxtSShChess.Text = SelectDtData.Rows[0]["SShChess"].ToString();
                    TxtSTotal.Text = SelectDtData.Rows[0]["STotal"].ToString();
                    TxtTotalDiff.Text = SelectDtData.Rows[0]["TotalDiff"].ToString();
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

        private void FrmServiceTaxPayment_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Payment", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Payment", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TpCtrlServiceTaxPayment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    TxtFrom.Enabled = false;
                    TxtTo.Enabled = false;
                    DTP1.Enabled = false;
                    DTP2.Enabled = false;
                    CodeGen();
                }
                else
                {
                    TxtFrom.Enabled = true;
                    TxtTo.Enabled = true;
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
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

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtSlDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            try
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ServiceTaxPayment", "IncNo", "", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                txtSINo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtSlDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmServiceTaxPayment_Load_1(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdServiceTax);
                SW.SWRowHeaderNo(GrdServiceTax);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                DigitalZero();
                TxtFrom.Enabled = true;
                TxtTo.Enabled = true;
                DTP1.Enabled = true;
                DTP2.Enabled = true;
                TxtFrom.Focus();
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
    }
}
