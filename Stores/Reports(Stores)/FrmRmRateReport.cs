using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmRmRateReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();   

        public FrmRmRateReport()
        {
            InitializeComponent();
        }

        private void FrmRmRateReport_Load(object sender, EventArgs e)
        {
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;
            DataTable dt = BL.SelectRmRate("","","", "Selectlocation","","","");
            CmbCategory.DataSource = dt;
            CmbCategory.DisplayMember = "LocationName";
            CmbCategory.ValueMember = "LocationCode";
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbMonth.Text == "")
            {
                MessageBox.Show("Month should not be empty");
                return;
            }

            if (TxtYear.Text == "")
            {
                MessageBox.Show("Year should not be empty");
                return;
            }

            DateTime now = Convert.ToDateTime("01/" + Convert.ToInt16(CmbMonth.SelectedIndex + 1) + "/" + TxtYear.Text);
            DateTime startDate = now.AddMonths(-2);
            DateTime endDate = now.AddMonths(1).AddDays(-1);

            DataTable Dt = new DataTable();
            Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), startDate.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmRate","","","");
            GrdRMRate.DataSource = Dt;
            GrdRMRate.Cols[1].Visible = false;
            GrdRMRate.Cols[3].Visible = false;

            Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), now.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmQty","","","");
            GrdRmQty.DataSource = Dt;
            GrdRmQty.Cols[1].Visible = false;
            GrdRmQty.Cols[3].Visible = false;
        }

        private void GrdRMRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void GrdRMRate_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdRMRate.RowSel > 0)
            {
                if (CmbMonth.Text == "")
                {
                    MessageBox.Show("Month should not be empty");
                    return;
                }

                if (TxtYear.Text == "")
                {
                    MessageBox.Show("Year should not be empty");
                    return;
                }

                DateTime now = Convert.ToDateTime("01/" + Convert.ToInt16(CmbMonth.SelectedIndex + 1) + "/" + TxtYear.Text);
                DateTime startDate = now.AddMonths(-2);
                DateTime endDate = now.AddMonths(1).AddDays(-1);
                DataTable Dt = new DataTable();
                int Row = GrdRMRate.RowSel;
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), startDate.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmRateSupplier", Convert.ToString(GrdRMRate[Row, 1]), Convert.ToString(GrdRMRate[Row, 3]), Convert.ToString(GrdRMRate[Row, 5]));
                    GrdRMRate.DataSource = Dt;
                    GrdRMRate.Cols[2].Visible = false;
                    GrdRMRate.Cols[4].Visible = false;
                    GrdRMRate.AutoSizeCols();
                }
                else if ((int)e.KeyCode == (int)Keys.Back)
                {
                    Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), startDate.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmRate", "", "", "");
                    GrdRMRate.DataSource = Dt;
                    GrdRMRate.Cols[1].Visible = false;
                    GrdRMRate.Cols[3].Visible = false;
                }

            }
        }

        private void GrdRmQty_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdRmQty.RowSel > 0)
            {
                if (CmbMonth.Text == "")
                {
                    MessageBox.Show("Month should not be empty");
                    return;
                }

                if (TxtYear.Text == "")
                {
                    MessageBox.Show("Year should not be empty");
                    return;
                }

                DateTime now = Convert.ToDateTime("01/" + Convert.ToInt16(CmbMonth.SelectedIndex + 1) + "/" + TxtYear.Text);
                DateTime startDate = now.AddMonths(-2);
                DateTime endDate = now.AddMonths(1).AddDays(-1);
                DataTable Dt = new DataTable();
                int Row = GrdRmQty.RowSel;
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), now.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmQtySupplier", Convert.ToString(GrdRmQty[Row, 1]), Convert.ToString(GrdRmQty[Row, 3]), Convert.ToString(GrdRmQty[Row, 5]));
                    GrdRmQty.DataSource = Dt;
                    GrdRmQty.AutoSizeCols();
                }
                else if ((int)e.KeyCode == (int)Keys.Back)
                {
                    Dt = BL.SelectRmRate(CmbCategory.SelectedValue.ToString(), now.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), "RmQty", "", "", "");
                    GrdRmQty.DataSource = Dt;
                    GrdRmQty.Cols[1].Visible = false;
                    GrdRmQty.Cols[3].Visible = false;
                }

            }
        }
    }
}
