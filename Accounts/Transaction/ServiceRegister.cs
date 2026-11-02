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
    public partial class ServiceRegister : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public ServiceRegister()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdInv);
           TxtLocationCode.Clear();
           TxtLocationName.Clear();
           CmbService.Items.Clear();
           GrdInv.Rows.Count = 1;
           SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
           DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (TxtLocationCode.Text == "")
           {
               SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
           }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("servicecallSearchjobcard", "SERVICEINPUTLOCATION", "Location", TxtLocationCode.Text, CmbService.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrUserName, "", "", "", "");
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
                        break;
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
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServiceInput");
                    FrmV.Show(this);
                    e.Handled = true;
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServiceInput");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ServiceInput");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdInv);
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            CmbService.Items.Clear();
            GrdInv.Rows.Count = 1;
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }
        public void LoadReport()
        {
        DataTable Dt = new DataTable();
        Dt = Bl.ServiceRegister(TxtLocationCode.Text, "", "", "", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), CmbService.Text, "ServiceInput");
            GrdInv.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {               
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdInv.Rows.Add();
                    GrdInv.Rows[i + 1][1] = Dt.Rows[i]["AccountName"].ToString();
                    GrdInv.Rows[i + 1][2] = Dt.Rows[i]["ServiceType"].ToString();
                    GrdInv.Rows[i + 1][3] = Dt.Rows[i]["BillNo"].ToString();
                    if (Convert.ToString(Dt.Rows[i]["BillDate"]) == "" || Convert.ToString(Dt.Rows[i]["BillDate"]) == "01/01/1900 00:00:00")
                    {
                        GrdInv.Rows[i + 1][4] = "";
                    }
                    else
                    {
                        GrdInv.Rows[i + 1][4] = Convert.ToDateTime(Dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdInv.Rows[i + 1][5] = Dt.Rows[i]["VoucherNo"].ToString();
                    GrdInv.Rows[i + 1][6] = Convert.ToDateTime(Dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    GrdInv.Rows[i + 1][7] = Dt.Rows[i]["NetTotal"].ToString();
                    GrdInv.Rows[i + 1][8] = Dt.Rows[i]["TaxableValueAmount"].ToString();
                    GrdInv.Rows[i + 1][9] = Dt.Rows[i]["ServiceTaxAmount"].ToString();
                    GrdInv.Rows[i + 1][10] = Dt.Rows[i]["STCessAmount"].ToString();
                    GrdInv.Rows[i + 1][11] = Dt.Rows[i]["STSHCessAmount"].ToString();
                    GrdInv.Rows[i + 1][12] = Dt.Rows[i]["Totaltax"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdInv);
                GrdInv.AutoSizeCols();
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 7, "ServiceValue");
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 8, "RecipientAmount");
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 9, "ServiceTaxAmount");
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 10, "STCessAmount");
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 11, "STSHCessAmount");
                GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 12, "STSHCessAmount");
            }
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                BtnProcess.Enabled = false;
                LoadReport();
                GrdInv.AutoSizeCols();
                BtnProcess.Enabled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
      
        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year",SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(DTP6.Text)> SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void InvoiceReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InvoiceReport_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CmbInvType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }

        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdInv.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInv.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void CmbService_Click(object sender, EventArgs e)
        {
            CmbProduct();
        }

        private void CmbService_Enter(object sender, EventArgs e)
        {
            CmbProduct();
        }


        private void CmbProduct()
        {
            DataTable dt45 = new DataTable();
            dt45 = Bl.ServiceRegister(TxtLocationCode.Text, "", "", "", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), CmbService.Text, "ServiceInputCombo");
            if (dt45.Rows.Count > 0)
            {
                CmbService.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbService.Items.Add(dt45.Rows[i]["ServiceType"].ToString());
                }
            }
        }
    }
}
