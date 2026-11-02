using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmGSTR : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public FrmGSTR()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmGSTR_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            if (Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)) == "2017")
            {
                DtpFromDt.Text = "01/07/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
            else
            {
                DtpFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
            DtpToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DtpToDt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DtpToDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            CmbRptType.Text = "Summary";
            BtnShow.Focus();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)) == "2017")
            {
                DtpFromDt.Text = "01/07/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
            else
            {
                DtpFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
            DtpToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DtpToDt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DtpToDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            GrdGST.Rows = 0;
            GrdGST.Rows = 1;
            CmbRptType.Text = "Summary";
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdGST.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            loadData();              
        }

        public void loadData()
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;
                DataTable DtRecord = new DataTable();
                DtRecord = BL.GetGSTR3B(DtpFromDt.Text, DtpToDt.Text, CmbRptType.Text);
                if (DtRecord.Rows.Count > 0)
                {
                    GrdGST.Rows = 3;
                    GrdGST.FixedRows = 3;
                    GrdGST.Cols = 8;

                    GrdGST[2, 0] = "Particulars";
                    GrdGST[2, 1] = "No.of Transaction";
                    GrdGST[2, 2] = "Taxable Value";
                    GrdGST[2, 3] = "Non-Taxable Value";
                    GrdGST[2, 4] = "Central Tax Amt";
                    GrdGST[2, 5] = "State Tax Amt";
                    GrdGST[2, 6] = "Integrated Tax Amt";
                    GrdGST[2, 7] = "Total Tax Amt";

                    for (int i = 0; i < DtRecord.Rows.Count; i++)
                    {
                        GrdGST.Rows += 1;
                        GrdGST[GrdGST.Rows - 1, 0] = DtRecord.Rows[i]["Particulars"];
                        GrdGST[GrdGST.Rows - 1, 1] = DtRecord.Rows[i]["No.of Transaction"];
                        GrdGST[GrdGST.Rows - 1, 2] = DtRecord.Rows[i]["Taxable Value"];
                        GrdGST[GrdGST.Rows - 1, 3] = DtRecord.Rows[i]["Non-Taxable Value"];
                        GrdGST[GrdGST.Rows - 1, 4] = DtRecord.Rows[i]["Central Tax Amt"];
                        GrdGST[GrdGST.Rows - 1, 5] = DtRecord.Rows[i]["State Tax Amt"];
                        GrdGST[GrdGST.Rows - 1, 6] = DtRecord.Rows[i]["Integrated Tax Amt"];
                        GrdGST[GrdGST.Rows - 1, 7] = DtRecord.Rows[i]["Total Tax Amt"];
                        if (DtRecord.Rows[i]["Particulars"].ToString() == "Total Outward Supplies" || DtRecord.Rows[i]["Particulars"].ToString() == "Total Inward Supplies")
                        {
                            GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdGST.Rows - 1, 0, GrdGST.Rows - 1, GrdGST.Cols - 1, true);
                        }
                    }

                    GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdGST.Cols - 1, "GSTR-3B");
                    GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdGST.Cols - 1, SW.strCompanyName.ToUpper());
                    GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdGST.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, GrdGST.Cols - 1, true);

                    GrdGST.set_MergeRow(0, true);
                    GrdGST.set_MergeRow(1, true);
                    GrdGST.set_MergeCol(0, true);
                    GrdGST.set_MergeCol(1, true);
                    GrdGST.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdGST.Rows - 1, 0, GrdGST.Rows - 1, GrdGST.Cols - 1, true);

                    GrdGST.set_ColWidth(0, 180);
                    GrdGST.set_ColWidth(1, 140);
                    GrdGST.set_ColWidth(2, 140);
                    GrdGST.set_ColWidth(3, 140);
                    GrdGST.set_ColWidth(4, 140);
                    GrdGST.set_ColWidth(5, 140);
                    GrdGST.set_ColWidth(6, 140);
                    GrdGST.set_ColWidth(7, 140);
                }
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
