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

namespace SWOT_MFG
{
    public partial class FrmProgramMasterReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataSet dt = new DataSet();
        DataTable SelectData = new DataTable();
        public FrmProgramMasterReport()
        {
            InitializeComponent();
        }

        private void FrmProgramMasterReport_Load(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "PendingPrograms":
                        SW.SWComSearch("TrainingCallSearch", "PendingPrograms", "PendingPrograms", "", "", "", "", "", "", "", "", "");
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
                    case "PendingPrograms":
                        TxtProgramName.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (TxtProgramName.Text != "")
            {
                FLXMaintenPlanActual.AllowMerging = AllowMergingEnum.Free;
                FLXMaintenPlanActual.Rows = 1;
                FLXMaintenPlanActual.Rows = 2;
                FLXMaintenPlanActual.FixedRows = 2;
                FLXMaintenPlanActual.Cols = 1;
                FLXMaintenPlanActual.Cols = 6;
                FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, FLXMaintenPlanActual.Rows - 2, 0, FLXMaintenPlanActual.Rows - 2, FLXMaintenPlanActual.Cols - 1, TxtProgramName.Text);
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = "Day";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = "Day";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 2] = "Topics";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 3] = "Time in Hrs";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 4] = "Concept";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 5] = "Responsibility";
                FLXMaintenPlanActual.set_MergeRow(0, true);
                FLXMaintenPlanActual.set_MergeRow(1, true);
                FLXMaintenPlanActual.set_MergeCol(0, true);
                FLXMaintenPlanActual.set_MergeCol(1, true);
                FLXMaintenPlanActual.set_MergeCol(FLXMaintenPlanActual.Cols - 1, true);
                DataTable dt = new DataTable();
                dt = BL.SelectProgramMasterReport(TxtProgramName.Text, "Data");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FLXMaintenPlanActual.Rows += 1;
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["DayName"]);
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["Day"]);
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 2] = Convert.ToString(dt.Rows[i]["Topic"]);
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 3] = Convert.ToString(dt.Rows[i]["Duration"]);
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 4] = Convert.ToString(dt.Rows[i]["Concept"]);
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 5] = Convert.ToString(dt.Rows[i]["Responsibility"]);
                    }
                }
                for (int i = FLXMaintenPlanActual.Rows-5; i < FLXMaintenPlanActual.Rows; i++)
                {
                    FLXMaintenPlanActual.set_MergeRow(i, true);
                }
                FLXMaintenPlanActual.Rows += 2;
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 0] = "Note:";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = "Note:";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = "Prepared by";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 2] = "Prepared by";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 3] = "Verified by";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 4] = "Approved by";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 5] = "Approved by";
                FLXMaintenPlanActual.set_MergeRow(FLXMaintenPlanActual.Rows - 1, true);
                FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FLXMaintenPlanActual.Rows - 1, 0, FLXMaintenPlanActual.Rows - 1, FLXMaintenPlanActual.Cols - 1, TextAlignEnum.CenterCenter);
                FLXMaintenPlanActual.AutoSizeCols();

            }
            else
            {
                MessageBox.Show("ProgramName should not be empty", SW.strCompanyName);
                TxtProgramName.Focus();
            }
        }

        private void TxtProgramName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PendingPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProgramMasterRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PendingPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProgramMasterRpt");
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

        private void TxtProgramName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PendingPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProgramMasterRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtProgramName_Enter(object sender, EventArgs e)
        {
            LblF1Help.Visible = true;
        }

        private void TxtProgramName_Leave(object sender, EventArgs e)
        {
            LblF1Help.Visible = false;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FLXMaintenPlanActual.Rows = 1;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FLXMaintenPlanActual.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            System.Drawing.Printing.Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FLXMaintenPlanActual.PrintGrid("ProgramDetails", PrintGridFlags.ShowPrintDialog);
        }
    }
}
