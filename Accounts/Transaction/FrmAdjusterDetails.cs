using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid.Classic;
using System.Drawing.Printing;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmAdjusterDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable DT = new DataTable();
        DataSet Ds = new DataSet();
        Blayer BL = new Blayer();
        public FrmAdjusterDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        private void ComboBox()
        {
            DataSet ds = new DataSet();
            ds = BL.AdjusterDetails("", "", MdlAuto.StrAccYearNew, "", "", "Data", "");
            if (ds.Tables[0].Rows.Count > 0)
            {
                cmbType.Items.Clear();
                cmbType.Items.Add("ALL");
                for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                {
                    cmbType.Items.Add(ds.Tables[0].Rows[i]["Type"].ToString());
                }
                cmbType.Text = "Select";
            }
        }


        private void BtnShow_Click(object sender, EventArgs e)
        {
            Process();
        }

        private void Process()
        {
            FlexAdjuster.DataSource = null;
            DataSet DT = new DataSet();
            DT = BL.AdjusterDetails(DTP1.Text, DTP2.Text, MdlAuto.StrAccYearNew, TxtCustomerCode.Text, TxtRefNo.Text, "Data", cmbType.Text);
            Cursor.Current = Cursors.WaitCursor;
            if (DT.Tables[1].Rows.Count > 0)
            {
                FlexAdjuster.DataSource = DT.Tables[1];
                Cursor.Current = Cursors.Default;
            }
            else
            {
                MessageBox.Show("No Records Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            FlexAdjuster.AutoSizeCols();
            FlexAdjuster.AllowEditing = false;
            FlexAdjuster.AllowSorting = AllowSortingEnum.None;
        }
        
 

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "CustomerCode":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCusName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Callsearch(string _strOpt)
        {
            try
            {

                switch (_strOpt)
                {

                    case "CustomerCode":
                        string str = "select distinct  a.customercode,a.customername from ViwAllVendors a where 1=1";
                        SW.SWComSearch(str, "CustomerCode", "a.customercode", "a.customername", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmARDPhysicalStock_Load(object sender, EventArgs e)
        {
           
        }

        private void FlexSaleOS_Click(object sender, EventArgs e)
        {

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
           
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
         
        }

        


        private void cmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CustomerCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AdjusterDetails");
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

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AdjusterDetails");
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

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AdjusterDetails");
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

        private void TxtRefNo_TextChanged(object sender, EventArgs e)
        {
            Process();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FlexAdjuster.DataSource = null;
            FlexAdjuster.Rows = 1;
            ComboBox();
            cmbType.SelectedIndex = 0;
        }

        private void FrmAdjusterDetails_Load(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            ComboBox();
            cmbType.SelectedIndex = 0;
        }

        private void BtnExcelExport_Click_1(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlexAdjuster.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnPrint_Click_1(object sender, EventArgs e)
        {
            PrintDocument pd = FlexAdjuster.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexAdjuster.PrintGrid("Subtotals", C1.Win.C1FlexGrid.PrintGridFlags.ShowPreviewDialog);
        }
    }
}
