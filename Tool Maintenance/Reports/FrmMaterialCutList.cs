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
    public partial class FrmMaterialCutList : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmMaterialCutList()
        {
            InitializeComponent();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            FlexProcess.Rows = 1;
            TxtLocationName.Clear();
            TxtPriority.Clear();
            tXTNAME.Clear(); CmpStatus.SelectedIndex = -1;
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ITemcode":
                        SW.SWComSearch("USPS_MAtCUTLISTCallsearch", "ITemcode", "ITemcode", TxtPriority.Text, CmpStatus.Text, "", "", "", "", "", "", "");
                        break;
                    case "Priority":
                        SW.SWComSearch("USPS_MAtCUTLISTCallsearch", "Priority", "Priority",TxtLocationName.Text, CmpStatus.Text,"", "", "", "", "", "", "");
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
                    case "ITemcode":
                        TxtLocationName.Text = FrmViewNew.listvar;
                        tXTNAME.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Priority":
                        TxtPriority.Text = FrmViewNew.listvar;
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
        public void LoadReport()
        {
            try
            {
                //FlexProcess.DataSource = null;
                FlexProcess.AllowMerging = AllowMergingEnum.Free;
                FlexProcess.Cols = 1;
                //FlexProcess.Cols = 23;
                FlexProcess.Cols = 23;
                FlexProcess.Rows = 1;
                FlexProcess.Rows = FlexProcess.Rows + 1;
                FlexProcess.FixedRows = 2;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                FlexProcess.set_MergeRow(0, true);
                FlexProcess[FlexProcess.Rows - 1, 0] = "Sl No";
                FlexProcess[FlexProcess.Rows - 1, 1] = "Project&Unit No.";
                FlexProcess[FlexProcess.Rows - 1, 2] = "Part ID";
                FlexProcess[FlexProcess.Rows - 1, 3] = "Drawning No.";
                FlexProcess[FlexProcess.Rows - 1, 4] = "Sub Part Code";
                FlexProcess[FlexProcess.Rows - 1, 5] = "Part Name";
                FlexProcess[FlexProcess.Rows - 1, 6] = "Priority";
                FlexProcess[FlexProcess.Rows - 1, 7] = "Raw Material &Rough Machining Scope";
                FlexProcess[FlexProcess.Rows - 1, 8] = "Finish Machining Scope";
                FlexProcess[FlexProcess.Rows - 1, 9] = "Machine";
                FlexProcess[FlexProcess.Rows - 1, 10] = "Type ";
                FlexProcess[FlexProcess.Rows - 1, 11] = "Qty";
                FlexProcess[FlexProcess.Rows - 1, 12] = "Mtl";
                FlexProcess[FlexProcess.Rows - 1, 13] = "FD1ThicknessDiameter";
                FlexProcess[FlexProcess.Rows - 1, 14] = "FD2 (Width)";
                FlexProcess[FlexProcess.Rows - 1, 15] = "FD3(Length)";
                FlexProcess[FlexProcess.Rows - 1, 16] = "FD4";
                FlexProcess[FlexProcess.Rows - 1, 17] = "RM Cost/KG (INR)";
                FlexProcess[FlexProcess.Rows - 1, 18] = "Density (Kg/M3)";
                FlexProcess[FlexProcess.Rows - 1, 19] = "Volume/Qty";
                FlexProcess[FlexProcess.Rows - 1, 20] = "Total Weight(Kg)";
                FlexProcess[FlexProcess.Rows - 1, 21] = "RM Total Cost(INR)";
                FlexProcess[FlexProcess.Rows - 1, 22] = "Status";
              

                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 0, 11, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, 11, "KEMCO  INFORMATION");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 1, 0, 11, Color.LightPink);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 12, 0, 16, "Material Cut Detail");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 12, 0, 16, Color.LightSkyBlue);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 17, 0, 22, "Rmcost Value");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 12, 0, 16, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 17, 0, 22, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 17, 0, 22, Color.Orange);

                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 22, 0, FlexProcess.Cols - 1, TextAlignEnum.CenterCenter);
                //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, 11, "KEMCO  INFORMATION");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 22, 0, FlexProcess.Cols-1, Color.CadetBlue);


             
                DataTable DTM = new DataTable();
                DTM = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "MachineDt");
                if (DTM.Rows.Count > 0)
                {

                    for (int i = 0; i < DTM.Rows.Count; i++)
                    {
                        FlexProcess.Cols = FlexProcess.Cols + 1;
                        FlexProcess[0, FlexProcess.Cols - 1] = DTM.Rows[i]["MachineCode"].ToString();
                        FlexProcess[1, FlexProcess.Cols - 1] = "Cost";
                        FlexProcess.Cols = FlexProcess.Cols + 1;
                        FlexProcess[0, FlexProcess.Cols - 1] = DTM.Rows[i]["MachineCode"].ToString();
                        FlexProcess[1, FlexProcess.Cols - 1] = "Time (Hrs)";
                    }
                }
                DataTable Mac = new DataTable();
                Mac = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "MachineCost");
                DataTable MatCost = new DataTable();
                MatCost = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "MatCost");
               
                dtM = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "Detailed");
                if (dtM.Rows.Count > 0)
                {
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        FlexProcess.Rows = FlexProcess.Rows + 1;
                        FlexProcess[FlexProcess.Rows - 1, 1] = dtM.Rows[i]["Project"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 2] = dtM.Rows[i]["Part ID"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = dtM.Rows[i]["Drawning No."].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 4] = dtM.Rows[i]["Sub Part Code"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 5] = dtM.Rows[i]["Part Name"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 6] = dtM.Rows[i]["Priority"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 7] = dtM.Rows[i]["Finish Machining Scope"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 8] = dtM.Rows[i]["Finish Machining Scope"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 9] = "";
                        FlexProcess[FlexProcess.Rows - 1, 10] = dtM.Rows[i]["Type"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 11] = dtM.Rows[i]["Total Part Qty"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 12] = dtM.Rows[i]["Material"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 13] = dtM.Rows[i]["FD1ThicknessDiameter"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 14] = dtM.Rows[i]["FD2 (Width)"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 15] = dtM.Rows[i]["FD3(Length)"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 16] = dtM.Rows[i]["FD4"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 17] = dtM.Rows[i]["Price"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 18] = dtM.Rows[i]["Density"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 19] = dtM.Rows[i]["Volume"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 20] = dtM.Rows[i]["Wght"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 21] = dtM.Rows[i]["Cost"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 22] = "";

                        Cursor.Current = Cursors.WaitCursor;
                        for (int m = 23; m < FlexProcess.Cols; m++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            var Results = from Row in Mac.AsEnumerable()
                                          where
                                          Row.Field<String>("Machine") == FlexProcess[0, m].ToString() && "Cost" == FlexProcess[1, m].ToString()

                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlexProcess[FlexProcess.Rows - 1, m] = Convert.ToDouble(Found1.Rows[0]["CostHr"]).ToString("N3");
                            }
                            else
                            {
                                FlexProcess[FlexProcess.Rows - 1, m] = "0.00";
                            }

                        }
                        Cursor.Current = Cursors.WaitCursor;
                   
                        for (int m = 24; m < FlexProcess.Cols; m++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            var Results = from Row in Mac.AsEnumerable()
                                          where
                                          Row.Field<String>("Machine") == FlexProcess[0, m].ToString() && "Time (Hrs)" == FlexProcess[1, m].ToString()

                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlexProcess[FlexProcess.Rows - 1, m] = Convert.ToDouble(Found1.Rows[0]["CostMin"]).ToString("N3");
                            }
                            else
                            {
                                FlexProcess[FlexProcess.Rows - 1, m] = "0.00";
                            }

                        }
                    }
                    SW.SWRowHeaderNocomp(FlexProcess);
                    FlexProcess.AutoSizeCols();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
            if (CmbCutList.Text == "Material Cutlist")
            {
                LoadReport2();
            }
            else
            {
                LoadReport();
            }
        }
        public void LoadReport2()
        {
            try
            {
                //FlexProcess.DataSource = null;
                FlexProcess.AllowMerging = AllowMergingEnum.Free;
                FlexProcess.Cols = 1;
                //FlexProcess.Cols = 23;
                FlexProcess.Cols = 24;
                FlexProcess.Rows = 1;
                FlexProcess.Rows = FlexProcess.Rows + 1;
                FlexProcess.FixedRows = 2;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                FlexProcess.set_MergeRow(0, true);
                FlexProcess[FlexProcess.Rows - 1, 0] = "Sl No";
                FlexProcess[FlexProcess.Rows - 1, 1] = "Project&Unit No.";
                FlexProcess[FlexProcess.Rows - 1, 2] = "Part ID";
                FlexProcess[FlexProcess.Rows - 1, 3] = "Drawning No.";
                FlexProcess[FlexProcess.Rows - 1, 4] = "Sub Part Code";
                FlexProcess[FlexProcess.Rows - 1, 5] = "Part Name";
                FlexProcess[FlexProcess.Rows - 1, 6] = "Priority";
                FlexProcess[FlexProcess.Rows - 1, 7] = "Raw Material &Rough Machining Scope";
                FlexProcess[FlexProcess.Rows - 1, 8] = "Finish Machining Scope";
                FlexProcess[FlexProcess.Rows - 1, 9] = "Machine";
                FlexProcess[FlexProcess.Rows - 1, 10] = "Type ";
                FlexProcess[FlexProcess.Rows - 1, 11] = "Qty";
                FlexProcess[FlexProcess.Rows - 1, 12] = "Mtl";
                FlexProcess[FlexProcess.Rows - 1, 13] = "FD1ThicknessDiameter";
                FlexProcess[FlexProcess.Rows - 1, 14] = "FD2 (Width)";
                FlexProcess[FlexProcess.Rows - 1, 15] = "FD3(Length)";
                FlexProcess[FlexProcess.Rows - 1, 16] = "FD4";
                FlexProcess[FlexProcess.Rows - 1, 17] = "RM Cost/KG (INR)";
                FlexProcess[FlexProcess.Rows - 1, 18] = "Density (Kg/M3)";
                FlexProcess[FlexProcess.Rows - 1, 19] = "Volume/Qty";
                FlexProcess[FlexProcess.Rows - 1, 20] = "Total Weight(Kg)";
                FlexProcess[FlexProcess.Rows - 1, 21] = "RM Total Cost(INR)";
                FlexProcess[FlexProcess.Rows - 1, 22] = "Status";
                FlexProcess[FlexProcess.Rows - 1, 23] = "Machining Cost";

                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 0, 11, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0,1, 0, 11, "KEMCO  INFORMATION");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 1, 0, 11, Color.LightPink);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 12, 0, 16, "Material Cut Detail");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 12, 0, 16, Color.LightSkyBlue);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 17, 0, 22, "Rmcost Value");
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 12, 0, 16, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 17, 0, 22, TextAlignEnum.CenterCenter);
                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 17, 0, 22, Color.Orange);

                dtM = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "Detailed");
                if (dtM.Rows.Count > 0)
                {
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        FlexProcess.Rows = FlexProcess.Rows + 1;
                        FlexProcess[FlexProcess.Rows - 1, 1] = dtM.Rows[i]["Project"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 2] = dtM.Rows[i]["Part ID"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = dtM.Rows[i]["Drawning No."].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 4] = dtM.Rows[i]["Sub Part Code"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 5] = dtM.Rows[i]["Part Name"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 6] = dtM.Rows[i]["Priority"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 7] = dtM.Rows[i]["Finish Machining Scope"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 8] = dtM.Rows[i]["Finish Machining Scope"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 9] = "";
                        FlexProcess[FlexProcess.Rows - 1, 10] = dtM.Rows[i]["Type"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 11] = dtM.Rows[i]["Total Part Qty"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 12] = dtM.Rows[i]["Material"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 13] = dtM.Rows[i]["FD1ThicknessDiameter"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 14] = dtM.Rows[i]["FD2 (Width)"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 15] = dtM.Rows[i]["FD3(Length)"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 16] = dtM.Rows[i]["FD4"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 17] = dtM.Rows[i]["Price"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 18] = dtM.Rows[i]["Density"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 19] = dtM.Rows[i]["Volume"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 20] = dtM.Rows[i]["Wght"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 21] = dtM.Rows[i]["Cost"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 22] = "";

                    }
                    SW.SWRowHeaderNocomp(FlexProcess);
                    FlexProcess.AutoSizeCols();


                    //DataTable DTM = new DataTable();
                    //DTM = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "Detailed");
                    //if (DTM.Rows.Count > 0)
                    //{
                    //    dtM = Bl.SelectMaterialKush(TxtLocationName.Text, TxtPriority.Text, CmpStatus.Text, "Detailed");
                    //    if (dtM.Rows.Count > 0)
                    //    {
                    //        FlexProcess[FlexProcess.Rows - 1, 1] = dtM.Rows[i]["Project"].ToString();
                    //        FlexProcess[FlexProcess.Rows - 1, 2] = dtM.Rows[i]["Part ID"].ToString();
                    //    }
                    //}

                    //FlexProcess.Subtotal(AggregateEnum.Clear);
                    //for (int c = 6; c < 8; c++)
                    //{
                    //    FlexProcess.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    FlexProcess.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
                 Callsearch("ITemcode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
                FrmV.ShowDialog(this);
            
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
           
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ITemcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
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
                    Callsearch("ITemcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            
        }

        private void TxtPriority_DoubleClick(object sender, EventArgs e)
        {

              Callsearch("Priority");
               SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
                FrmV.ShowDialog(this);
            
        }

        private void TxtPriority_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Priority");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MAtCutList");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FrmMaterialCutList_Load(object sender, EventArgs e)
        {
            CmbCutList.Text = "Material Cutlist";
        }
    }
}
