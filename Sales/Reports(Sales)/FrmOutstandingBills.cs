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
    public partial class FrmOutstandingBills : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmOutstandingBills()
        {
            InitializeComponent();
        }

        private void FrmOutstandingBills_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Outstanding Bills");
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            textBox1.Text = SW.AccountYear();
            TxtPartyCode.Clear();
            TxtPartName.Clear();
            GrdOutstandingBills.Rows = 1;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtPartyCode.Text == "")
                {
                    MessageBox.Show("Party Code not be empty");
                    return;
                }
                LoadReport();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdOutstandingBills.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Outstanding Bills");
            textBox1.Text = SW.AccountYear();
            TxtPartyCode.Clear();
            TxtPartName.Clear();
            GrdOutstandingBills.Rows = 1;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdOutstandingBills.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdOutstandingBills.PrintGrid("Outstanding Bills",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("PartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOutstandingBills");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOutstandingBills");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("PartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOutstandingBills");
                FrmV.Show(this);
                e.Handled = true;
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
                case "PartyCode":
                    SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account where 1=1", "PartyCode", "AccCode", "AccName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "PartyCode":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartName.Text= FrmView.ListSubVar;
                        break;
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
        private void LoadReport()
        {
            GrdOutstandingBills.Cols = 6;
            GrdOutstandingBills.Rows = 1;
            DataTable dt = new DataTable();
            dt = BL.OustandingBills(TxtPartyCode.Text, TxtFrom.Text, TxtTo.Text, "Outstanding Bills",textBox1.Text);

            GrdOutstandingBills[0, 0] = "SI No";
            GrdOutstandingBills[0, 1] = "Customer Code";
            GrdOutstandingBills[0, 2] = "Bill No";
            GrdOutstandingBills[0, 3] = "Bill Date";
            GrdOutstandingBills[0, 4] = "Bill Amount";
            GrdOutstandingBills[0, 5] = "Pending Amount";

            int j = 0;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                GrdOutstandingBills.Rows = GrdOutstandingBills.Rows + 1;
                GrdOutstandingBills[GrdOutstandingBills.Rows - 1, 1] = dt.Rows[i]["PartyCode"].ToString();
                GrdOutstandingBills[GrdOutstandingBills.Rows - 1, 2] = dt.Rows[i]["BillNo"].ToString();
                GrdOutstandingBills[GrdOutstandingBills.Rows - 1, 3] = Convert.ToDateTime(dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                GrdOutstandingBills[GrdOutstandingBills.Rows - 1, 4] = dt.Rows[i]["BillAmount"].ToString();
                GrdOutstandingBills[GrdOutstandingBills.Rows - 1, 5] = dt.Rows[i]["BalAmt"].ToString();
                j++;
            }
            SW.SWRowHeaderNocomp(GrdOutstandingBills);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_KeyPress_1(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtTo_KeyPress_1(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            

        }
    }
}
