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
    public partial class FrmMaterialStatusReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmMaterialStatusReport()
        {
            InitializeComponent();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
           // FlexProcess.DataSource = null;
            FlexProcess.Rows = 1;
            TxtLocationName.Clear();
            TxtPriority.Clear();
            TxtScope.Clear();
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "WoNo":
                        SW.SWComSearch("USPS_ManufProcessRpt", "WoNo", "WoNo", TxtLocationName.Text, TxtScope.Text, "", "", "", "", "", "", "");
                        break;
                    case "Scope":
                        SW.SWComSearch("USPS_ManufProcessRpt", "Scope", "Scope", TxtLocationName.Text, TxtScope.Text, "", "", "", "", "", "", "");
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
                    case "WoNo":
                        TxtLocationName.Text = FrmViewNew.listvar;
                        break;

                    case "Scope":
                        TxtScope.Text = FrmViewNew.listvar;
                        break;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport2();
        }
        public void LoadReport2()
        {
            try
            {
                //FlexProcess.DataSource = null;
                FlexProcess.AllowMerging = AllowMergingEnum.Free;
                FlexProcess.Cols = 1;
                FlexProcess.Cols = 12;
                FlexProcess.Rows = 1;
               // FlexProcess.Rows = FlexProcess.Rows + 1;
                FlexProcess.FixedRows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                FlexProcess.set_MergeRow(0, true);
                FlexProcess[FlexProcess.Rows - 1, 0] = "Sl No";
                FlexProcess[FlexProcess.Rows - 1, 1] = "Project";
                FlexProcess[FlexProcess.Rows - 1, 2] = "Unit No";
                FlexProcess[FlexProcess.Rows - 1, 3] = "Part ID ";
                FlexProcess[FlexProcess.Rows - 1, 4] = "Drawning No.";
                FlexProcess[FlexProcess.Rows - 1, 5] = "Category";
                FlexProcess[FlexProcess.Rows - 1, 6] = "Part Name";
                FlexProcess[FlexProcess.Rows - 1, 7] = "Material_ENG";
                FlexProcess[FlexProcess.Rows - 1, 8] = "Total Part Qty";
                FlexProcess[FlexProcess.Rows - 1, 9] = "Priority";
                FlexProcess[FlexProcess.Rows - 1, 10] = "Progress";
                FlexProcess[FlexProcess.Rows - 1, 11] = "Finish Machining Scope";
                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0,1, 0, 9, "KEMCO  INFORMATION");
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 10, 0, 20, "Material Cut Detail");
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 1, 0, 9, Color.SkyBlue);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 10, 0, 20, Color.Green);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 21, 0, 22, Color.SkyBlue);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, 1, 9, Color.LightCoral);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 10, 1, 11, Color.Violet);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 11, 1, 20, Color.Yellow);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 21, 1, 22, Color.SkyBlue);

                dtM = Bl.SelectManfauturingProcess(TxtLocationName.Text, TxtScope.Text, CmpStatus.Text, "Detailed");
                //dtM = Bl.SelectInvoiceDetailedRptBellows(TxtLocationCode.Text, TxtCustCode.Text, "", TxtInvoiceNo.Text, DPFROm.Text, DtpTo.Text, "", "Detailed", "", "", "", "", "");
                if (dtM.Rows.Count > 0)
                {
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        FlexProcess.Rows = FlexProcess.Rows + 1;
                        FlexProcess[FlexProcess.Rows - 1, 1] = dtM.Rows[i]["Project"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 2] = dtM.Rows[i]["FGItemCode"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = dtM.Rows[i]["PartiD"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 4] = dtM.Rows[i]["Drawingno"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 5] = dtM.Rows[i]["CategoryCode"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 6] = dtM.Rows[i]["Itemname"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 7] = dtM.Rows[i]["Standard"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 8] = dtM.Rows[i]["TotalQty"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 9] = dtM.Rows[i]["priority"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 10] = dtM.Rows[i]["Flage"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 11] = dtM.Rows[i]["Scope"].ToString();
                        j++;
                    }
                    SW.SWRowHeaderNocomp(FlexProcess);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
                 Callsearch("WoNo");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                 FrmV.ShowDialog(this);
            
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
           
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            
        }

        private void TxtPriority_DoubleClick(object sender, EventArgs e)
        {

              Callsearch("Priority");
              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                FrmV.ShowDialog(this);
            
        }

        private void TxtPriority_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Priority");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPriority_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Priority");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtScope_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Scope");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
            FrmV.ShowDialog(this);
        }

        private void TxtScope_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Scope");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtScope_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Scope");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ManuprocessRpt");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }
    }
}
