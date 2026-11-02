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
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmExamDetailReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmExamDetailReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Employee":
                        SW.SWComSearch("EmployeeDetails", "Emp", "Employee", TxtProgramName.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "ProgramName":
                        SW.SWComSearch("EmployeeDetails", "Program", "ProgramName", TxtEmployeeCode.Text, "", "", "", "", "", "", "", "");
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
                    case "Employee":
                        TxtEmployeeCode.Text = FrmViewNew.listvar;
                        TxtEmployeeName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ProgramName":
                        TxtProgramName.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProgramName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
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
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ProgramName");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProgramName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmExamDetailReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_Validated(object sender, EventArgs e)
        {

        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("FromDate", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmExamDetailReport_Load(object sender, EventArgs e)
        {
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            TxtProgramName.Clear();
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxGrdEmpDetails.Clear();
            FlxGrdEmpDetails.Rows.Count = 1;
        }

        private void FrmExamDetailReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            TxtProgramName.Clear();
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxGrdEmpDetails.Clear();
            FlxGrdEmpDetails.Rows.Count = 1;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            //PrintDocument pd = FlxGrdEmpDetails.PrintParameters.PrintDocument;
            //pd.DefaultPageSettings.Landscape = true;
            //Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            //FlxGrdEmpDetails.PrintGrid("Subtotals",
            //    FlxGrdEmpDetails.ShowPreviewDialog |
            //    FlxGrdEmpDetails.ActualSize);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdEmpDetails.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxGrdEmpDetails.Rows.Count = 1;
            FlxGrdEmpDetails.Cols.Count = 6;
            FlxGrdEmpDetails.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

            FlxGrdEmpDetails.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            DataTable dt = new DataTable();
            dt = BL.EmployeeReportDetail(TxtEmployeeCode.Text,TxtEmployeeName.Text, TxtProgramName.Text, TxtFromDate.Text, TxtToDate.Text, "select");
            Double Avg = 0;
            if (dt.Rows.Count > 0)
            {
                FlxGrdEmpDetails[0, 1] = "Employee Code";
                FlxGrdEmpDetails[0, 2] = "Name";
                FlxGrdEmpDetails[0, 3] = "Program Name";
                FlxGrdEmpDetails[0, 4] = "Exam Date";
                FlxGrdEmpDetails[0, 5] = "Batch No";




                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdEmpDetails.Rows.Add();
                    FlxGrdEmpDetails[i + 1, 0] = i + 1;
                    FlxGrdEmpDetails[i + 1, 1] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                    FlxGrdEmpDetails[i + 1, 2] = Convert.ToString(dt.Rows[i]["EmployeeName"]);
                    FlxGrdEmpDetails[i + 1, 3] = Convert.ToString(dt.Rows[i]["ProgramName"]);
                    if (Convert.ToString(dt.Rows[i]["EntryDate"]) != "")
                    {
                        FlxGrdEmpDetails[i + 1, 4] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        FlxGrdEmpDetails[i + 1, 4] = "";
                    }
                    FlxGrdEmpDetails[i + 1, 5] = Convert.ToString(dt.Rows[i]["BatchNo"]);


                    //if (Convert.ToString(dt.Rows[i]["Rate"]) != "")
                    //{
                    //     Avg = Avg + Convert.ToDouble(dt.Rows[i]["Rate"]);
                    //}

                }
            }
            FlxGrdEmpDetails.AutoSizeCols();
        }








    }
}
