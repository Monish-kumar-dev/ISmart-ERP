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
    public partial class FrmProductionProcessCostReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmProductionProcessCostReport()
        {
            InitializeComponent();
        }

        private void FrmProductionProcessCostReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Production Process Cost Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtWorkOrderNo.Clear();
            TxtProcessCost.Clear();
            TxtProcessCostDate.Clear();
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            CmbShift.Items.Clear();
            TxtAccYear.Text = MdlAuto.StrAccYear;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                FrmV.Show(this);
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
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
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
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCost_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ProcessCost");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCost_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ProcessCost");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProcessCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ProcessCost");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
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
                case "Location":
                    SW.SWComSearch("ProductionProcessCostReport", "LocationCode", "Location", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;

                case "ItemCode":
                    SW.SWComSearch("ProductionProcessCostReport", "ItemCode", "ItemCode", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtMachineCode.Text, TxtProcessCost.Text, TxtWorkOrderNo.Text, CmbShift.Text, "", "", "");
                    break;

                case "Machine":
                    SW.SWComSearch("ProductionProcessCostReport", "Machine", "Machine", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtItemCode.Text, TxtProcessCost.Text, TxtWorkOrderNo.Text, CmbShift.Text, "", "", "");
                    break;

                case "ProcessCost":
                    SW.SWComSearch("ProductionProcessCostReport", "ProcessCost", "ProcessCost", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtItemCode.Text, TxtMachineCode.Text, TxtWorkOrderNo.Text, CmbShift.Text, "", "", "");
                    break;

                case "WorkOrderNo":
                    SW.SWComSearch("ProductionProcessCostReport", "WorkOrderNo", "WorkOrderNo", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtItemCode.Text, TxtMachineCode.Text, TxtProcessCost.Text, CmbShift.Text, "", "", "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Machine":
                        TxtMachineCode.Text = FrmViewNew.listvar;
                        TxtMachineName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ProcessCost":
                        TxtProcessCost.Text = FrmViewNew.listvar;
                        TxtProcessCostDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "WorkOrderNo":
                        TxtWorkOrderNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code Should not be empty");
                    return;
                }
                LoadReport();
                ProdProcessCostReport.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Production Process Cost Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtWorkOrderNo.Clear();
            TxtProcessCost.Clear();
            TxtProcessCostDate.Clear();
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            CmbShift.Items.Clear();
            TxtAccYear.Text = MdlAuto.StrAccYear;
            ProdProcessCostReport.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                ProdProcessCostReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP1.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(DTP1.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                DTP1.Text = "";
                //MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(DTP2.Text) > SW.SWDateNow())
            {
                DTP2.Text = "";
            }
        }
        private void LoadReport()
        {
            ProdProcessCostReport.Clear();
            ProdProcessCostReport.AllowMerging = AllowMergingEnum.Free;
            ProdProcessCostReport.Rows = 0;
            ProdProcessCostReport.Rows = 1;
            ProdProcessCostReport.FixedRows = 1;
            int ColsCount = 22;
            ProdProcessCostReport.Cols = ColsCount;
            ProdProcessCostReport.WordWrap = true;

            ProdProcessCostReport[0, 0] = "S.No";
            ProdProcessCostReport[0, 1] = "Description";
            ProdProcessCostReport[0, 2] = "Length";
            ProdProcessCostReport[0, 3] = "Width";
            ProdProcessCostReport[0, 4] = "RM Thick";
            ProdProcessCostReport[0, 5] = "Coating Thick";
            ProdProcessCostReport[0, 6] = "TOTAL THK - MS+HF";
            ProdProcessCostReport[0, 7] = "SQM / Plate";
            ProdProcessCostReport[0, 8] = "Weight - MS";
            ProdProcessCostReport[0, 9] = "Weight - HF";
            ProdProcessCostReport[0, 10] = "WEIGHT - MS+HF";
            ProdProcessCostReport[0, 11] = "Workorder Quantity";
            ProdProcessCostReport[0, 12] = "Total Weight - MS";
            ProdProcessCostReport[0, 13] = "Total Weight - HF";
            ProdProcessCostReport[0, 14] = "TOTAL WEIGHT - MS+HF";
            ProdProcessCostReport[0, 15] = "SQM * TOTAL QTY";
            ProdProcessCostReport[0, 16] = "4MM/ LAYER.";
            ProdProcessCostReport[0, 17] = "TOTAL PRODUCED SQM";
            ProdProcessCostReport[0, 18] = "COIL/ SQM";
            ProdProcessCostReport[0, 19] = "TOTAL COIL";
            ProdProcessCostReport[0, 20] = "PLATE QTY";
            ProdProcessCostReport[0, 21] = "JOBCARD QTY";

            DataTable dt = new DataTable();
            dt = BL.ProductionProcessCostReport(TxtLocationCode.Text,TxtItemCode.Text, TxtMachineCode.Text, TxtWorkOrderNo.Text, TxtAccYear.Text, TxtProcessCost.Text, "ProcessCost", DTP1.Text, DTP2.Text);

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ProdProcessCostReport.Rows = ProdProcessCostReport.Rows + 1;
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 1] = dt.Rows[i]["Description"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 2] = dt.Rows[i]["Length"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 3] = dt.Rows[i]["Width"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 4] = dt.Rows[i]["RMThick"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 5] = dt.Rows[i]["CoatingThick"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 6] = dt.Rows[i]["TOTALTHK"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 7] = dt.Rows[i]["SQMPlate"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 8] = dt.Rows[i]["WeightMS"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 9] = dt.Rows[i]["WeightHF"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 10] = dt.Rows[i]["WEIGHTMSHF"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 11] = dt.Rows[i]["WorkorderQuantity"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 12] = dt.Rows[i]["TotalWeightMS"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 13] = dt.Rows[i]["TotalWeightHF"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 14] = dt.Rows[i]["TOTALWEIGHTMSHF"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 15] = dt.Rows[i]["SQMTOTALQTY"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 16] = dt.Rows[i]["FOURMMLAYER"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 17] = dt.Rows[i]["TOTALPRODUCEDSQM"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 18] = dt.Rows[i]["COILSQM"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 19] = dt.Rows[i]["TOTALCOIL"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 20] = dt.Rows[i]["BOM"].ToString();
                    ProdProcessCostReport[ProdProcessCostReport.Rows - 1, 21] = dt.Rows[i]["JobCardQty"].ToString();
                }
            }
            ProdProcessCostReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdProcessCostReport.Rows - 1, 0, ProdProcessCostReport.Rows - 1, ProdProcessCostReport.Cols - 1, Color.DarkGray);
            ProdProcessCostReport.AllowMerging = AllowMergingEnum.Free;
            ProdProcessCostReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdProcessCostReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            
        }

        private void CmbShift_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbShift.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectShiftMaster("", "Fill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbShift.Items.Add(StrGradeName);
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

        private void TxtWorkOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("WorkOrderNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("WorkOrderNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("WorkOrderNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCostReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
