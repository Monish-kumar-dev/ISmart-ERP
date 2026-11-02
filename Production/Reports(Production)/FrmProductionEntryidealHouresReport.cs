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
    public partial class FrmProductionEntryidealHouresReport : Form
    {
         string CurrentData = "";
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmProductionEntryidealHouresReport()
        {
            InitializeComponent();
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CNLOCATION", "Location", MdlAuto.StrUserName, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;

                    case "JobcardNo":
                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CJOBCARDNO", "JobcardNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtMacCode.Text, DTP1.Text, DTP2.Text, TxtProdEntryNo.Text, TxtRetCode.Text, TxtOperatorCode.Text);
                        break;

                    case "ItemCode":

                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CITEMCODE", "ItemCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtJobCardNo.Text, TxtMacCode.Text, DTP1.Text, DTP2.Text, TxtProdEntryNo.Text, TxtRetCode.Text, TxtOperatorCode.Text);
                        break;

                    case "MachineCode":

                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CMACHINECODE", "MachineCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtJobCardNo.Text, TxtItemCode.Text, DTP1.Text, DTP2.Text, TxtProdEntryNo.Text, TxtRetCode.Text, TxtOperatorCode.Text);
                        break;
                    case "ReItemCode":
                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CREITEMCODE", "ReItemCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtJobCardNo.Text, TxtItemCode.Text, DTP1.Text, DTP2.Text, TxtProdEntryNo.Text, TxtMacCode.Text, TxtOperatorCode.Text);

                        break;
                    case "PrdentryNo":
                        SW.SWComSearch("PrdentyIdealReportcallsearch", "CPRDENTRYNO", "PrdentryNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtJobCardNo.Text, TxtItemCode.Text, DTP1.Text, DTP2.Text, TxtRetCode.Text, TxtMacCode.Text, TxtOperatorCode.Text);

                        break;
                    case "Operator":
                        SW.SWComSearch("PrdentyIdealReportcallsearch", "COPERATOR", "Operator", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtJobCardNo.Text, TxtItemCode.Text, DTP1.Text, DTP2.Text, TxtRetCode.Text, TxtMacCode.Text, TxtProdEntryNo.Text);

                        break;
                        



                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "JobcardNo":
                    TxtJobCardNo.Text = FrmViewNew.listvar;
                    break;
                case "ItemCode":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;
                case "MachineCode":
                    TxtMacCode.Text = FrmViewNew.listvar;
                    TxtMacName.Text = FrmViewNew.ListSubVar;
                    break;
                case "ReItemCode":
                    TxtRetCode.Text = FrmViewNew.listvar;
                    TxtRetName.Text = FrmViewNew.ListSubVar;
                    break;
                case "PrdentryNo":
                    TxtProdEntryNo.Text = FrmViewNew.listvar;
                   // TxtRetName.Text = FrmViewNew.ListSubVar;
                    break;
                case "Operator":
                    TxtOperatorCode.Text = FrmViewNew.listvar;
                    TxtOpName.Text = FrmViewNew.ListSubVar;
                    break;
                    
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobcardNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobcardNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobcardNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            Lblhp1.Visible = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            Lblhp1.Visible = false;
        }

        private void TxtMacCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MachineCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCode_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtMacCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MachineCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtMacCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MachineCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCode_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void TxtRetCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ReItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtRetCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtRetCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtProdEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PrdentryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdEntryNo_Enter(object sender, EventArgs e)
        {
            label9.Visible = true;
        }

        private void TxtProdEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PrdentryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtProdEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PrdentryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdEntryNo_Leave(object sender, EventArgs e)
        {
            label9.Visible = false;
        }

        private void TxtOperatorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperatorCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtOperatorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Operator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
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

        private void TxtOperatorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntryIdealReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperatorCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridSc.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
             TxtLocationCode.Clear();
             TxtLocationName.Clear();
             TxtJobCardNo.Clear();
             TxtItemCode.Clear();
             TxtItemName.Clear();
             TxtMacCode.Clear();
             TxtMacName.Clear();
             TxtOperatorCode.Clear();
             TxtOpName.Clear();
             TxtRetCode.Clear();
             TxtRetName.Clear();
             TxtProdEntryNo.Clear();
             GridSc.Rows = 1;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridSc.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridSc.PrintGrid("ProductionentryIdeal",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                LoadReport();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport()
        {
            DataTable Data = new DataTable();
            String IdealTime;
            Double TotalCycleTm = 0,CTSh = 0, CTSm = 0, CTSs = 0;
            TimeSpan TotalTime = new TimeSpan(0, 0, 0);
            TimeSpan TmpTime = new TimeSpan(0, 0, 0);
            double TotalTimeHours = 0.00;
            double TotalTimeMIN = 0.00;
            double TmpTimeHours = 0.00;
            double TmpTimeMin = 0.00;
            string Othours = "0";
            string Othours1 = "0";
            String Total = "00:00:00";
            Data = BL.SelectPrdentyIdealRptNew(TxtLocationCode.Text, TxtProdEntryNo.Text, TxtMacCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, TxtRetCode.Text, TxtOperatorCode.Text, DTP1.Text, DTP2.Text, "btnProcess", MdlAuto.StrAccYear);
            if (Data.Rows.Count > 0)
            {

                GridSc.Rows = 1;
                GridSc.FixedRows = 1;
                GridSc.Cols = 1;
                GridSc.Cols = 16;

                GridSc[GridSc.Rows - 1, 0] = "SL NO";
                GridSc[GridSc.Rows - 1, 1] = "Machine Name";
                GridSc[GridSc.Rows - 1, 2] = "Machine Code";
                GridSc[GridSc.Rows - 1, 3] = "Production No";
                GridSc[GridSc.Rows - 1, 4] = "Production Date";
                GridSc[GridSc.Rows - 1, 5] = "Shift";
                GridSc[GridSc.Rows - 1, 6] = "JobCard No";
                GridSc[GridSc.Rows - 1, 7] = "Part No";
                GridSc[GridSc.Rows - 1, 8] = "Part Name";
                GridSc[GridSc.Rows - 1, 9] = "Customer Part No";
                GridSc[GridSc.Rows - 1, 10] = "Ret Item Code";
                GridSc[GridSc.Rows - 1, 11] = "Ret Item Name";
                GridSc[GridSc.Rows - 1, 12] = "Operator Name";
                GridSc[GridSc.Rows - 1, 13] = "Reason Code";
                GridSc[GridSc.Rows - 1, 14] = "Reason Name";
                GridSc[GridSc.Rows - 1, 15] = "Idle Hours";
                //GridSc[0, 11] = "Delivery Performance";

                for (int i = 0; i < Data.Rows.Count; i++)
                {
                    GridSc.Rows = GridSc.Rows + 1;
                    GridSc[GridSc.Rows - 1, 1] = Data.Rows[i]["MachineName"];
                    GridSc[GridSc.Rows - 1, 2] = Data.Rows[i]["MachineCode"];
                    GridSc[GridSc.Rows - 1, 3] = Data.Rows[i]["ProductionNo"];
                    GridSc[GridSc.Rows - 1, 4] = Data.Rows[i]["ProductionDate"];
                    GridSc[GridSc.Rows - 1, 5] = Data.Rows[i]["Shift"];
                    GridSc[GridSc.Rows - 1, 6] = Data.Rows[i]["JobCardNo"];
                    GridSc[GridSc.Rows - 1, 7] = Data.Rows[i]["PartNo"];
                    GridSc[GridSc.Rows - 1, 8] = Data.Rows[i]["PartName"];
                    GridSc[GridSc.Rows - 1, 9] = Data.Rows[i]["CustomerPartNo"];
                    GridSc[GridSc.Rows - 1, 10] = Data.Rows[i]["RetItemCode"];
                    GridSc[GridSc.Rows - 1, 11] = Data.Rows[i]["RetItemName"];
                    GridSc[GridSc.Rows - 1, 12] = Data.Rows[i]["OperatorName"];
                    GridSc[GridSc.Rows - 1, 13] = Data.Rows[i]["ReasonCode"];
                    GridSc[GridSc.Rows - 1, 14] = Data.Rows[i]["ReasonName"];
                    GridSc[GridSc.Rows - 1, 15] = Data.Rows[i]["IdleHours"];
                    IdealTime = Convert.ToString(Data.Rows[i]["IdleHours"]);

                    Othours = Convert.ToString(IdealTime).Substring(0, 2);
                    Othours1 = Convert.ToString(IdealTime).Substring(3, 2);
                    TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                    TmpTimeHours = int.Parse(Othours);
                    TmpTimeMin = int.Parse(Othours1);
                    TotalTimeHours += TmpTimeHours;
                    TotalTimeMIN += TmpTimeMin;
                    if (TotalTimeMIN > 60)
                    {
                        double n = (TotalTimeMIN) % 60;
                        TotalTimeMIN = n;
                        TotalTimeHours = TotalTimeHours + 1;
                        Total = TotalTimeHours + ":" + TotalTimeMIN + ":" + 00;
                    }

                    else
                    {
                        Total = TotalTimeHours + ":" + TotalTimeMIN + ":" + 00;
                    }

                }
                GridSc.Rows = GridSc.Rows + 1;
                GridSc[GridSc.Rows - 1, 15] = Total;
                //GridSc.Rows.Fixed = 1;
                //GridSc.DataSource = Data;

                SW.SWRowHeaderNoComp(GridSc);
                GridSc.AutoSizeCols();
                GridSc.AllowMerging = AllowMergingEnum.Free;
            }
            else
            {
                GridSc.DataSource = null;
            }
        }

       
    }
}
