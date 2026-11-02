using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;
using System.Windows.Forms.DataVisualization.Charting;

namespace SWOT_MFG
{
    public partial class FrmMaintainenceHistory : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        public FrmMaintainenceHistory()
        {
            InitializeComponent();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Item":
                    SW.SWComSearch("MaintenanceMasterItemList", "ITEMMASTER1", "Item","", "", "", "", "", "", "", "", "");
                    break;

                case "CompanyRef":
                    SW.SWComSearch("MaintenanceMasterItemList", "ITEMMASTER1", "CompanyRef", "", "", "", "", "", "", "", "", "");
                    break;

              
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    //TxtSCheckCode.Text = FrmViewNew.listvar;
                    txtitemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);     
                    break;
                case "CompanyRef":
                    txtcompanyrefno.Text = FrmViewNew.ListSubVar;
                    break;
           
            }
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport();
        }
        private void LoadReport()
        {
            DataTable dt = BL.SelectMaintanenceListRpt("PROCESS2", txtitemcode.Text, "", "", "");
            C1.Win.C1FlexGrid.CellStyle cc = this.GridnonreturnableRpt.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GridnonreturnableRpt.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GridnonreturnableRpt.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle C5 = this.GridnonreturnableRpt.Styles.Add("Col");
            C5.ForeColor = Color.Red;

            C1.Win.C1FlexGrid.CellStyle C51 = this.GridnonreturnableRpt.Styles.Add("Col66");
            C51.TextAlign = TextAlignEnum.CenterCenter;
            GridnonreturnableRpt.AllowMerging = AllowMergingEnum.FixedOnly;


            //  C5.BackColor = Color.Black;
            C5.Font = new Font("Arial", 11, FontStyle.Bold);
            GridnonreturnableRpt.Rows.Count = 2;
            GridnonreturnableRpt.Rows.Fixed = 2;
            GridnonreturnableRpt.Cols.Count = 11;
            GridnonreturnableRpt.Rows[0].AllowMerging = true;
            int r = GridnonreturnableRpt.Cols.Count;
            if (dt.Rows.Count > 0)
            {

                for (int i = 1; i < r; i++)
                {

                    GridnonreturnableRpt[0, i] = "MAINTENANCE HISTORY SUMMARY ";

                }
                this.GridnonreturnableRpt.Rows[0].Style = this.GridnonreturnableRpt.Styles["Col66"];

                //SWRowHeaderNocomp(GrdSummary);
            }

            GridnonreturnableRpt[1, 0] = "SL No.";
            GridnonreturnableRpt[1, 1] = "TransactionNo";
            GridnonreturnableRpt[1, 2] = "Problem Status";
            GridnonreturnableRpt[1, 3] = "Start Time";
            GridnonreturnableRpt[1, 4] = "End Time";
            GridnonreturnableRpt[1, 5] = "Total Down Time";
            GridnonreturnableRpt[1, 6] = "Nature of Brake Down";
            GridnonreturnableRpt[1, 7] = "No of Spares Replaced ";
            GridnonreturnableRpt[1, 8] = "Total Amount of Spares";
            GridnonreturnableRpt[1, 9] = "Signature";

            // GridnonreturnableRpt[0, 14] = "DcType";
            GridnonreturnableRpt.Cols[1].Width = 150;
            GridnonreturnableRpt.Cols[2].Width = 150;
            GridnonreturnableRpt.Cols[3].Width = 75;
            GridnonreturnableRpt.Cols[4].Width = 100;
            GridnonreturnableRpt.Cols[5].Width = 150;
            GridnonreturnableRpt.Cols[6].Width = 225;
            GridnonreturnableRpt.Cols[7].Width = 80;
            GridnonreturnableRpt.Cols[8].Width = 125;
            GridnonreturnableRpt.Cols[9].Width = 125;
            GridnonreturnableRpt.Cols[10].Width = 100;



            GridnonreturnableRpt.Cols[1].Style = cc;
            GridnonreturnableRpt.Cols[2].Style = cc;
            GridnonreturnableRpt.Cols[3].Style = cc;
            GridnonreturnableRpt.Cols[4].Style = cc;
            GridnonreturnableRpt.Cols[5].Style = cc1;
            GridnonreturnableRpt.Cols[6].Style = cc1;
            GridnonreturnableRpt.Cols[7].Style = cc1;
            GridnonreturnableRpt.Cols[8].Style = cc1;
            GridnonreturnableRpt.Cols[9].Style = cc1;
            GridnonreturnableRpt.Cols[10].Style = cc1;


            //String LocationCode,String ItemCode,String DCNo,String PartyCode, String Flag

            Double Qty = 0.00, Amount = 0.00, TransQty = 0.00, TransAmout = 0.00;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridnonreturnableRpt.Rows.Add();
                    GridnonreturnableRpt[i + 2, 0] = i + 1;
                    GridnonreturnableRpt[i + 2, 1] = dt.Rows[i]["TransactionNo"].ToString();
                    GridnonreturnableRpt[i + 2, 2] = dt.Rows[i]["Type"].ToString();//Convert.ToDateTime(dt.Rows[i]["DcDate"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 3] = dt.Rows[i]["StartTime"].ToString();
                    GridnonreturnableRpt[i + 2, 4] = dt.Rows[i]["FinalTime"].ToString();  //Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 5] = dt.Rows[i]["DownTime"].ToString();
                   // GridnonreturnableRpt[i + 2, 6] = dt.Rows[i]["SpareQty"].ToString();//SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    //GridnonreturnableRpt[i + 2, 7] = dt.Rows[i]["Model"].ToString();  //SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GridnonreturnableRpt[i + 2, 8] = dt.Rows[i]["SpareQty"].ToString();
                  
                }

                //SW.SWRowHeaderNocomp(GridnonreturnableRpt);
                GridnonreturnableRpt.AutoSizeCols();
                GridnonreturnableRpt.Rows.Add();


            }
            else
            {
                MessageBox.Show("No Records Found");
            }
           // GridnonreturnableRpt.DataSource = dt;
        }

        private void txtitemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceHistoryItem");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtitemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceHistoryItem");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceHistoryItem");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtcompanyrefno_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("CompanyRef");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceHistoryItem");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GridnonreturnableRpt.Clear();
            txtitemcode.Clear();
            txtItemName.Clear();
            txtcompanyrefno.Clear();
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridnonreturnableRpt.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            // Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            GridnonreturnableRpt.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridnonreturnableRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmMaintainenceHistory_Load(object sender, EventArgs e)
        {

        }
    }
}
