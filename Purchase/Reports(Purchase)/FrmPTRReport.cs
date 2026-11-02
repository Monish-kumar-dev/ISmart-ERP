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
    public partial class FrmPTRReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public FrmPTRReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridIndent.Rows.Count = 1;
            GridIndent.Cols.Count = 20;
            GridIndent.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            GridIndent.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            DataTable dt = new DataTable();
            dt = BL.PTRReport(TxtLocationCode.Text, TxtEmpCode.Text,TxtProjectCode.Text, TxtFromDate.Text, TxtToDate.Text, TxtMacCode.Text, "Fill");

            if (dt.Rows.Count > 0)
            {
                GridIndent[0, 0] = "Sl No";
                GridIndent[0, 1] = "Date";
                GridIndent[0, 2] = "Machine No";
                GridIndent[0, 3] = "Machine Code";
                GridIndent[0, 4] = "Unit Code";
                GridIndent[0, 5] = "Serial No";
                GridIndent[0, 6] = "Drawing No";
                GridIndent[0, 7] = "Item Code";
                GridIndent[0, 8] = "Part Name";
                GridIndent[0, 9] = "Qty";
                GridIndent[0, 10] = "Process No";
                GridIndent[0, 11] = "Process Name";
                GridIndent[0, 12] = "Entry Start Date";
                GridIndent[0, 13] = "Finish Start Date";
                GridIndent[0, 14] = "Employee No";
                GridIndent[0, 15] = "Employee Name";
                GridIndent[0, 16] = "Start Time ";
                GridIndent[0, 17] = "End Time ";
                GridIndent[0, 18] = "Time Difference";
                GridIndent[0, 19] = "Hours";
                
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridIndent.Rows.Add();
                    //Convert.ToDateTime(dt.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    //GridIndent[i + 1, 0] = Convert.ToString(dt.Rows[i]["RowNumber"]);
                    GridIndent[i + 1, 1] = Convert.ToDateTime(dt.Rows[i]["Entrydate"]).ToString("dd/MM/yyyy");
                    GridIndent[i + 1, 2] = Convert.ToString(dt.Rows[i]["MachineCode"]);
                    GridIndent[i + 1, 3] = Convert.ToString(dt.Rows[i]["MachineName"]);
                    GridIndent[i + 1, 4] = Convert.ToString(dt.Rows[i]["UNIT"]);
                    GridIndent[i + 1, 5] = Convert.ToString(dt.Rows[i]["SINOS"]);
                    GridIndent[i + 1, 6] = Convert.ToString(dt.Rows[i]["DN"]);
                    GridIndent[i + 1, 7] = Convert.ToString(dt.Rows[i]["ItemCode"]);
                    GridIndent[i + 1, 8] = Convert.ToString(dt.Rows[i]["Itemname"]);
                    GridIndent[i + 1, 9] = Convert.ToString(dt.Rows[i]["Qty"]);
                    GridIndent[i + 1, 10] = Convert.ToString(dt.Rows[i]["OperationNo"]);
                    GridIndent[i + 1, 11] = Convert.ToString(dt.Rows[i]["OperationCode"]);
                    GridIndent[i + 1, 12] = Convert.ToString(dt.Rows[i]["StartTime"]);
                    GridIndent[i + 1, 13] = Convert.ToString(dt.Rows[i]["EndTime"]);
                    GridIndent[i + 1, 14] = Convert.ToString(dt.Rows[i]["OperatorCOde"]);
                    GridIndent[i + 1, 15] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(dt.Rows[i]["OperatorCOde"]));
                    GridIndent[i + 1, 16] = Convert.ToString(dt.Rows[i]["StartTime"]);
                    GridIndent[i + 1, 17] = Convert.ToString(dt.Rows[i]["EndTime"]);
                    GridIndent[i + 1, 18] = Convert.ToString(dt.Rows[i]["TimeDiff"]);
                    GridIndent[i + 1, 19] = Convert.ToString(dt.Rows[i]["Hrs"]);
                }
            }
            GridIndent.AutoSizeCols();
            SW.SWRowHeaderNocomp(GridIndent);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "IndLocation":
                        SW.SWComSearch("PTRCallSearch", "LOCATIONIND", "IndLocation", TxtMacCode.Text, TxtProjectCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "ItemCodeInd":
                        SW.SWComSearch("PTRCallSearch", "ITEMCODEIND", "ItemCodeInd", TxtLocationCode.Text, TxtProjectCode.Text, TxtMacCode.Text, TxtEmpCode.Text, "", "", "", "", "");
                        break;

                    case "Maingroup":
                        SW.SWComSearch("PTRCallSearch", "Maingroup", "Maingroup", TxtLocationCode.Text, TxtProjectCode.Text, "", TxtEmpCode.Text, "", "", "", "", "");
                        break;

                    case "Subgroup":
                        SW.SWComSearch("PTRCallSearch", "Subgroup", "Subgroup", TxtLocationCode.Text, TxtProjectCode.Text,TxtMacCode.Text, "", "", "", "", "", "");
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
                    case "IndLocation":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ItemCodeInd":
                        TxtProjectCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Maingroup":
                        TxtMacCode.Text = FrmViewNew.listvar;
                        TxtMachineName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Subgroup":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmpName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("IndLocation");
               SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIndNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Maingroup");
               SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
                FrmV.Show(this);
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
                Callsearch("ItemCodeInd");
               SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("IndLocation");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Maingroup");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCodeInd");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("IndLocation");
                   SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try 
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Maingroup");
                   SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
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
                    Callsearch("ItemCodeInd");
                   SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFromDate.Text != "")
            //    {
            //        if (TxtToDate.Text != "")
            //        {
            //            if (SW.EntryDtChkGrt("FromDate", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
            //            {
            //                TxtFromDate.Text = "";
            //                TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFromDate.Text != "")
            //    {
            //        if (TxtToDate.Text != "")
            //        {
            //            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
            //            {
            //                TxtFromDate.Text = "";
            //                TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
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

        private void IndentVsPORpt_Load(object sender, EventArgs e)
        {
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
          //  TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GridIndent.Clear();
            GridIndent.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocName.Clear();
            TxtMacCode.Clear();
            TxtMachineName.Clear();
            TxtProjectCode.Clear();
            TxtItemName.Clear();


        }

        private void IndentVsPORpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GridIndent.Clear();
            GridIndent.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocName.Clear();
            TxtMacCode.Clear();
            TxtMachineName.Clear();
            TxtProjectCode.Clear();
            TxtItemName.Clear();
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";


                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GridIndent.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridIndent.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridIndent.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSubGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Subgroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Subgroup");
                   SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtSubGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Subgroup");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PTRRpt");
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

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFromDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtToDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }



        }
    }
}
