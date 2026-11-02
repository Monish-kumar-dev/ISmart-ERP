using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmTurnOverRpt : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmTurnOverRpt()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadColumnHeader();
            DataSet DTData = BL.SelectTurnOver(CmbState.Text, Convert.ToInt32(CmbJCState.Text), TxtStateFromDt.Text, TxtStateToDt.Text, "Process",MdlAuto.StrAccYear);
            
            if (DTData.Tables[0].Rows.Count > 0)
            {
                for (int a = 0; a < DTData.Tables[0].Rows.Count; a++)
                {
                    FlxGrdTurnOver.Rows = FlxGrdTurnOver.Rows + 1;
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 0] = DTData.Tables[0].Rows[a]["CustCode"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 1] = DTData.Tables[0].Rows[a]["CustName"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 2] = DTData.Tables[0].Rows[a]["AccTarget"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 3] = DTData.Tables[0].Rows[a]["AccQty"].ToString();
                    double AccAch = 0;
                    if (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 2].ToString()) > 0 && Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 3].ToString()) > 0)
                    {
                        AccAch = (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 3].ToString()) / Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 2].ToString())) * 100;
                        FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 4] = Math.Ceiling(AccAch) + "%";
                    }
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 5] = DTData.Tables[0].Rows[a]["AccValue"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 6] = DTData.Tables[0].Rows[a]["GasTarget"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 7] = DTData.Tables[0].Rows[a]["GasQty"].ToString();
                    double GasAch = 0;
                    if (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 6].ToString()) > 0 && Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 7].ToString()) > 0)
                    {
                        GasAch = (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 7].ToString()) / Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 6].ToString())) * 100;
                        FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 8] = Math.Ceiling(GasAch) + "%";
                    }
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 9] = DTData.Tables[0].Rows[a]["GasValue"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 10] = DTData.Tables[0].Rows[a]["CookerTarget"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 11] = DTData.Tables[0].Rows[a]["CookerQty"].ToString();
                    double CookerAch = 0;
                    if (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 10].ToString()) > 0 && Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 11].ToString()) > 0)
                    {
                        CookerAch = (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 11].ToString()) / Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 10].ToString())) * 100;
                        FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 12] = Math.Ceiling(CookerAch) + "%";
                    }
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 13] = DTData.Tables[0].Rows[a]["CookerValue"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 14] = DTData.Tables[0].Rows[a]["GrinderTarget"].ToString();
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 15] = DTData.Tables[0].Rows[a]["GrinderQty"].ToString();
                    double GrinderAch = 0;
                    if (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 14].ToString()) > 0 && Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 15].ToString()) > 0)
                    {
                        GrinderAch = (Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 15].ToString()) / Convert.ToDouble(FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 14].ToString())) * 100;
                        FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 16] = Math.Ceiling(GrinderAch) + "%";
                    }
                    FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 17] = DTData.Tables[0].Rows[a]["GrinderValue"].ToString();
                    

                    //var Results = from row in DTData.AsEnumerable()
                    //      where ((row.Field<string>("CustomerCode") == DTData.Rows[a]["CustomerCode"].ToString()))
                    //      select row;
                    //DataTable Found = new DataTable();
                    //if(Results.Any())
                    //{
                    //    Found.Results.CopyToDataTable();
                    //}
                    //if (Found.Rows.Count > 0)
                    //{

                    //}


                }
                FlxGrdTurnOver.Rows = FlxGrdTurnOver.Rows + 1;
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 1] = "    TOTAL : ";
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 2] = DTData.Tables[1].Rows[0]["AccTarget"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 3] = DTData.Tables[1].Rows[0]["AccQty"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 5] = DTData.Tables[1].Rows[0]["AccValue"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 6] = DTData.Tables[1].Rows[0]["GasTarget"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 7] = DTData.Tables[1].Rows[0]["GasQty"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 9] = DTData.Tables[1].Rows[0]["GasValue"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 10] = DTData.Tables[1].Rows[0]["CookerTarget"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 11] = DTData.Tables[1].Rows[0]["CookerQty"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 13] = DTData.Tables[1].Rows[0]["CookerValue"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 14] = DTData.Tables[1].Rows[0]["GrinderTarget"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 15] = DTData.Tables[1].Rows[0]["GrinderQty"].ToString();
                FlxGrdTurnOver[FlxGrdTurnOver.Rows - 1, 17] = DTData.Tables[1].Rows[0]["GrinderValue"].ToString();

                FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlxGrdTurnOver.Rows - 1, 0, FlxGrdTurnOver.Rows - 1, FlxGrdTurnOver.Cols - 1, true);
                    
            }
            else
            {
                MessageBox.Show("Records Not Found", SW.strCompanyName, MessageBoxButtons.OK);
            }
        }

        private void LoadColumnHeader()
        {
            DataTable DT = new DataTable();

            //DT = BL.SelectTurnOver(CmbState.Text,0, TxtStateFromDt.Text, TxtStateToDt.Text, "Load");

            FlxGrdTurnOver.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlxGrdTurnOver.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

            //set merging, dragging and freezing permissions
            FlxGrdTurnOver.AllowMerging = AllowMergingEnum.RestrictCols;
            FlxGrdTurnOver.AllowDragging = AllowDraggingEnum.Both;
            FlxGrdTurnOver.AllowFreezing = AllowFreezingEnum.Both;
            FlxGrdTurnOver.Rows = 3;
            FlxGrdTurnOver.Cols = 18;
            FlxGrdTurnOver.WordWrap = true;
                    

            //if (DT.Rows.Count > 0)
            {

                //DtJC = BL.SelectMovementAnalysis(MdlAuto.StrEmployeeCode, 0, TxtItemCode.Text, TxtDealCode.Text, TxtFrom.Text, TxtTo.Text, "", "ALL");
                FlxGrdTurnOver[1, 0] = "CODE";
                FlxGrdTurnOver[1, 1] = "NAME";
                FlxGrdTurnOver[2, 0] = "CODE";
                FlxGrdTurnOver[2, 1] = "NAME";

                FlxGrdTurnOver[1, 2] = "ACCESSORIES";
                FlxGrdTurnOver[1, 3] = "ACCESSORIES";
                FlxGrdTurnOver[1, 4] = "ACCESSORIES";
                FlxGrdTurnOver[1, 5] = "ACCESSORIES";

                FlxGrdTurnOver[1, 6] = "GAS STOVE";
                FlxGrdTurnOver[1, 7] = "GAS STOVE";
                FlxGrdTurnOver[1, 8] = "GAS STOVE";
                FlxGrdTurnOver[1, 9] = "GAS STOVE";

                FlxGrdTurnOver[1, 10] = "PRESSURE COOKER";
                FlxGrdTurnOver[1, 11] = "PRESSURE COOKER";
                FlxGrdTurnOver[1, 12] = "PRESSURE COOKER";
                FlxGrdTurnOver[1, 13] = "PRESSURE COOKER";

                FlxGrdTurnOver[1, 14] = "WET GRINDER";
                FlxGrdTurnOver[1, 15] = "WET GRINDER";
                FlxGrdTurnOver[1, 16] = "WET GRINDER";
                FlxGrdTurnOver[1, 17] = "WET GRINDER";

                FlxGrdTurnOver[2, 2] = "Target";
                FlxGrdTurnOver[2, 3] = "Qty";
                FlxGrdTurnOver[2, 4] = "% of Ach.";
                FlxGrdTurnOver[2, 5] = "Value";

                FlxGrdTurnOver[2, 6] = "Target";
                FlxGrdTurnOver[2, 7] = "Qty";
                FlxGrdTurnOver[2, 8] = "% of Ach.";
                FlxGrdTurnOver[2, 9] = "Value";

                FlxGrdTurnOver[2, 10] = "Target";
                FlxGrdTurnOver[2, 11] = "Qty";
                FlxGrdTurnOver[2, 12] = "% of Ach.";
                FlxGrdTurnOver[2, 13] = "Value";


                FlxGrdTurnOver[2, 14] = "Target";
                FlxGrdTurnOver[2, 15] = "Qty";
                FlxGrdTurnOver[2, 16] = "% of Ach.";
                FlxGrdTurnOver[2, 17] = "Value";
                //int r = 2;
                //for (int i = 0; i < DT.Rows.Count; i++)
                //{
                //    FlxGrdTurnOver.Cols = FlxGrdTurnOver.Cols + 4;
                //    FlxGrdTurnOver[1, r] = DT.Rows[i]["SubGroupName"].ToString();
                //    FlxGrdTurnOver[1, r + 1] = DT.Rows[i]["SubGroupName"].ToString();
                //    FlxGrdTurnOver[1, r + 2] = DT.Rows[i]["SubGroupName"].ToString();
                //    FlxGrdTurnOver[1, r + 3] = DT.Rows[i]["SubGroupName"].ToString();
                //    FlxGrdTurnOver[2, r] = "Proj.";
                //    FlxGrdTurnOver[2, r + 1] = "Ach.";
                //    FlxGrdTurnOver[2, r + 2] = "%Ach";
                //    FlxGrdTurnOver[2, r + 3] = "Value";
                //    r = r + 4;
                //}

            }
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlxGrdTurnOver.Cols - 1, "Turn Over | Date From  '" + Convert.ToDateTime(TxtStateFromDt.Text).ToString("dd/MM/yyyy") + "'| To '" + Convert.ToDateTime(TxtStateToDt.Text).ToString("dd/MM/yyyy") + "'");
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, FlxGrdTurnOver.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, FlxGrdTurnOver.Cols - 1, true);
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, FlxGrdTurnOver.Rows - 1, FlxGrdTurnOver.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            FlxGrdTurnOver.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, FlxGrdTurnOver.Rows - 1, FlxGrdTurnOver.Cols - 1, true);
            FlxGrdTurnOver.set_MergeRow(0, true);
            FlxGrdTurnOver.set_MergeRow(1, true);
            FlxGrdTurnOver.set_MergeRow(2, true);

            FlxGrdTurnOver.AutoSizeCols();
            FlxGrdTurnOver.set_ColWidth(0, 110);
            FlxGrdTurnOver.set_ColWidth(1, 300);
            //FlxGrdTurnOver.set_ColWidth(2, 100);
            //FlxGrdTurnOver.set_ColWidth(3, 100);
            //FlxGrdTurnOver.set_ColWidth(4, 100);
            //FlxGrdTurnOver.set_ColWidth(5, 100);
            //FlxGrdTurnOver.set_ColWidth(6, 100);
            //FlxGrdTurnOver.set_ColWidth(7, 100);
            //FlxGrdTurnOver.set_ColWidth(8, 100);
            //FlxGrdTurnOver.set_ColWidth(9, 100);
        }

        private void FrmTurnOverRpt_Load(object sender, EventArgs e)
        {
            //Combbox fill State
            DataSet DtState = new DataSet();
            DtState = BL.SelectTurnOver("",0, "", "", "State",MdlAuto.StrAccYear);
            if (DtState.Tables[0].Rows.Count > 0)
            {
                CmbState.Items.Clear();
                for (int i = 0; i < DtState.Tables[0].Rows.Count; i++)
                {
                    CmbState.Items.Add(DtState.Tables[0].Rows[i]["StateName"].ToString());
                }
            }

            radbtnJC.Checked = true;
            LoadColumnHeader();
        }

        private void CmbJCState_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(CmbJCState.Text))
            {
                DataSet DtJC = new DataSet();
                DtJC = BL.SelectTurnOver(CmbJCState.Text, Convert.ToInt32(CmbJCState.Text), "", "", "JC", MdlAuto.StrAccYear);
                TxtStateFromDt.Clear();
                TxtStateToDt.Clear();
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    TxtStateFromDt.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                    TxtStateToDt.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                }
                LoadColumnHeader();
            }
        }

        private void radbtnNormal_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void SelectType()
        {
            if (radbtnJC.Checked == true)
            {
                CmbJCState.Enabled = true;
                CmbJCState.Text = "1";
                radbtnNormal.Checked = false;
                TxtStateFromDt.Enabled = false;
                TxtStateToDt.Enabled = false;
                DTPState1.Enabled = false;
                DTPState2.Enabled = false;
            }
            else if (radbtnNormal.Checked == true)
            {
                CmbJCState.SelectedIndex = -1;
                TxtStateFromDt.Clear();
                TxtStateToDt.Clear();
                TxtStateFromDt.Enabled = true;
                TxtStateToDt.Enabled = true;
                DTPState1.Enabled = true;
                DTPState2.Enabled = true;
                TxtStateFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtStateToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CmbJCState.Enabled = false;
                radbtnJC.Checked = false;
            }

            LoadColumnHeader();
        }

        private void radbtnJC_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            radbtnJC.Checked = true;
            LoadColumnHeader();
        }

        private void CmbState_SelectedIndexChanged(object sender, EventArgs e)
        {
            radbtnJC.Checked = true;
            LoadColumnHeader();
        }

        private void FrmTurnOverRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTurnOverRpt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdTurnOver.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void DTPState1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtStateFromDt.Text = Convert.ToDateTime(DTPState1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtStateFromDt.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtStateFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTPState1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtStateFromDt.Text != "")
                {
                    if (TxtStateToDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtStateToDt.Text), Convert.ToDateTime(TxtStateFromDt.Text), "To Date") == false)
                        {
                            TxtStateFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            TxtStateFromDt.Focus();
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

        private void TxtStateFromDt_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtStateFromDt.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtStateFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void TxtStateToDt_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtStateToDt.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtStateToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void DTPState2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtStateToDt.Text = Convert.ToDateTime(DTPState2.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtStateToDt.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtStateToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void DTPState2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtStateToDt.Text != "")
                {
                    if (TxtStateFromDt.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtStateFromDt.Text), Convert.ToDateTime(TxtStateToDt.Text), "From Date") == false)
                        {
                            TxtStateToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtStateToDt.Focus();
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
    }
}
