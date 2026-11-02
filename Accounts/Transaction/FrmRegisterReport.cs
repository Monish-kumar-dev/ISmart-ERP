using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmRegisterReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmRegisterReport()
        {
            InitializeComponent();
        }

        private void FrmRegisterReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrDregister);
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            } 
            if(MdlAuto.Rpt==0)
            {
                this.Text="SALES REGISTER";
                label3.Visible = false;
                TxtCustcode.Visible = false;
                TxtCustName.Visible = false;
            }
            else if(MdlAuto.Rpt==1)
            {
                this.Text="Payment Details";
                label3.Visible = false;
                TxtCustcode.Visible = false;
                TxtCustName.Visible = false;
            }
            else if (MdlAuto.Rpt == 2)
            {
                this.Text = "Purchase Register";
                label3.Visible = false;
                TxtCustcode.Visible = false;
                TxtCustName.Visible = false;
            }
            else if (MdlAuto.Rpt == 3)
            {
                this.Text = "Purchase Register GST";
                label3.Visible = false;
                TxtCustcode.Visible = false;
                TxtCustName.Visible = false;
            }
            else if (MdlAuto.Rpt == 4)
            {
                this.Text = "Receipt";
                label3.Visible = true;
                TxtCustcode.Visible = true;
                TxtCustName.Visible = true;
                TxtCustcode.SendToBack();
                TxtCustName.BringToFront();
            }
            else if (MdlAuto.Rpt == 5)
            {
                this.Text = "Purchase For Audit Format";
                label3.Visible = false;
                TxtCustcode.Visible = false;
                TxtCustName.Visible = false;
                TxtCustcode.SendToBack();
                TxtCustName.BringToFront();
            }
            else if (MdlAuto.Rpt == 7)
            {
                this.Text = "Debit Note Tally Format";
                label3.Visible = true;
                TxtCustcode.Visible = true;
                TxtCustName.Visible = true;
                TxtCustcode.SendToBack();
                TxtCustName.BringToFront();
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrDregister.DataSource = null;
            GrDregister.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrDregister.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrDregister.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrDregister.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog | PrintGridFlags.FitToPageWidth);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrDregister.DataSource = null;
             DataTable dt = new DataTable();
             if(MdlAuto.Rpt==0)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text,  "SALES REGISTER",TxtTo.Text,"");
             }
             else if (MdlAuto.Rpt == 1)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "Payment Details", TxtTo.Text,"");
             }
             else if (MdlAuto.Rpt == 2)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "Purchase Register", TxtTo.Text,"");
                
             }
             else if (MdlAuto.Rpt == 3)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "Process", TxtTo.Text,"");
             }
             else if (MdlAuto.Rpt == 4)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "Receipt", TxtTo.Text,TxtCustcode.Text);
             }
             else if (MdlAuto.Rpt == 5)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "AuditPurchase", TxtTo.Text, TxtCustcode.Text);
             }
             else if (MdlAuto.Rpt == 7)
             {
                 dt = Bl.SelectRegister(TxtFrom.Text, "DebitDetails", TxtTo.Text, TxtCustcode.Text);
             }
             if (dt.Rows.Count > 0)
             {
                 GrDregister.DataSource = dt;
                 GrDregister.AutoSizeCols();
                 //SW.SWRowHeaderNoComp(GrDregister);
             }
             else
             {
                 MessageBox.Show("No Records Found", SW.strCompanyName);
             }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SCustomerCode":
                        if (MdlAuto.Rpt == 7)
                        {
                            SW.SWComSearch("DebitCallsearch", "Customer", "SCustomerCode", "", TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("ReceiptCallsearch", "SCustomerCode", "SCustomerCode", "", TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        }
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

                    case "SCustomerCode":
                        TxtCustcode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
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
                        if (TxtFrom.Text != "")
                        {

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtCustName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SCustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReceiptReport");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCustomerCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReceiptReport");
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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReceiptReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtCustName_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {

        }
    }
}
