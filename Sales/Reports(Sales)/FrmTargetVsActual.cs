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
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmTargetVsActual : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet DtJC = new DataSet();

        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtAllocate = new DataTable();
        String State, BMCode, ASOCode, ASMCode = "";
        int Count = 0;

        public FrmTargetVsActual()
        {
            InitializeComponent();
        }

        private void FrmTargetVsActual_Load(object sender, EventArgs e)
        {
            DtJC = new DataSet();
            SW.SWRowHeaderNoComp(GrdTargetVsActual);
            //radbtnNormal.Checked = true;
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            //{
            //    TxtTo.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
            //}
            //radbtnNormal.Checked = true;
            //CmbJCFrom.Text = "1";
            LoadProductList();
            //DS = BL.SelectDealerAnalysis("", 0, "", "", "", "", "", "DeleteTemp_Tbl");
            //chkALLCate.Checked = true;
            //ChkOpenClose.Checked = true;
            //if (chkALLCate.Checked == true)
            //{
            //    for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            //}
            //MaintainChkList();
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Dealer":
                        SW.SWComSearch("SELECT DISTINCT A.CustomerCode,B.CustomerName FROM MayaARD.dbo.Tbl_InvoiceHd A,MayaErp1314.dbo.Tbl_CustomerHt B where A.CustomerCode = B.CustomerCode COLLATE DATABASE_DEFAULT and LEFT(A.InvoiceNo,6) = '" + MdlAuto.StrEmployeeCode + "'", "Dealer", "A.CustomerCode", "B.CustomerName", this, "where", "Dealer Code", "Dealer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":
                        SW.SWComSearch("SELECT DISTINCT LocationCode,LocationName FROM VIWInward where LEFT(InwardNo,6) = '" + MdlAuto.StrEmployeeCode + "'", "Supplier", "LocationCode", "LocationName", this, "where", "Code", "Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Dealer":
                        TxtDealCode.Text = FrmView.listvar;
                        TxtDealName.Text = FrmView.ListSubVar;
                        GrdTargetVsActual.Rows = 4;
                        break;

                    case "Supplier":                        
                        TxtDealCode.Text = FrmView.listvar;
                        TxtDealName.Text = FrmView.ListSubVar;
                        GrdTargetVsActual.Rows = 3;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmTargetVsActual_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmTargetVsActual_KeyPress(object sender, KeyPressEventArgs e)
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
                GrdTargetVsActual.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
            GrdTargetVsActual.Rows = 2;
            GrdTargetVsActual.Cols = 7;
            ChkAll.Checked = false;
            radbtnNormal.Checked = true;
            //FillCategory();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTargetVsActual.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTargetVsActual.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }


        private void CmbJC_SelectedValueChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(CmbJCFrom.Text))
            {
                CmbJCTo.SelectedIndex = -1;
                //DtJC = BL.SelectDealerAnalysis(MdlAuto.StrEmployeeCode, Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "JC", DtAllocate, Convert.ToInt16(CmbJCFrom.Text), TxtDealCode.Text,"");
                //TxtFrom.Clear();
                //TxtTo.Clear();
                //if (DtJC.Tables[0].Rows.Count > 0)
                //{
                //    TxtFrom.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                //    TxtTo.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                //}
                CmbJCTo.Enabled = true;
                ////dt = BL.SelectDealerAnalysis("", Convert.ToInt16(CmbJC.Text), RadType);
                //DtJC = BL.SelectDealerAnalysis(MdlAuto.StrEmployeeCode, Convert.ToInt16(CmbJC.Text),TxtItemCode.Text,TxtDealCode.Text, TxtFrom.Text, TxtTo.Text,"", "LoadData");
                ////FillCategory();
            }
            else
            {
                CmbJCTo.Enabled = false;
            }
        }

        private void radbtnCategory_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void radbtnState_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void SelectType()
        {
            if (radbtnJC.Checked == true)
            {
                CmbJCFrom.Enabled = true;
                CmbJCFrom.Text = "1";
                radbtnNormal.Checked = false;
                TxtFrom.Enabled = false;
                TxtTo.Enabled = false;
                DTP1.Enabled = false;
                DTP2.Enabled = false;
            }
            else if (radbtnNormal.Checked == true)
            {
                CmbJCFrom.SelectedIndex = -1;
                TxtFrom.Clear();
                TxtTo.Clear();
                TxtFrom.Enabled = true;
                TxtTo.Enabled = true;
                DTP1.Enabled = true;
                DTP2.Enabled = true;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtTo.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }
                CmbJCFrom.Enabled = false;
                radbtnJC.Checked = false;
            }

            //FillCategory();
        }

        private void FillCategory()
        {
            
        }

        private void ColumnHeader()
        {
            GrdTargetVsActual.Rows = 5;
            GrdTargetVsActual.FixedRows = 5;
            if (Count == 0)
            {
                GrdTargetVsActual.FixedCols = 1;
                GrdTargetVsActual.Cols = 1;
            }
            else if (Count == 1)
            {
                GrdTargetVsActual.FixedCols = 3;
                GrdTargetVsActual.Cols = 3;
            }
            else if (Count == 2)
            {
                GrdTargetVsActual.FixedCols = 5;
                GrdTargetVsActual.Cols = 5;
            }
            else if (Count == 3)
            {
                GrdTargetVsActual.FixedCols = 7;
                GrdTargetVsActual.Cols = 7;
            }
            else if (Count == 4)
            {
                GrdTargetVsActual.FixedCols = 9;
                GrdTargetVsActual.Cols = 9;
            }
            
            for (int a = Convert.ToInt32(CmbJCFrom.Text); a <= Convert.ToInt32(CmbJCTo.Text); a++)
            {
                if (ChkProj.Checked == true)
                {
                    GrdTargetVsActual.Cols += 1;
                    GrdTargetVsActual[2, GrdTargetVsActual.Cols - 1] = a;
                    GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = "JC - " + a;
                    GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Proj";
                }
                if (ChkAchtual.Checked == true)
                {
                    GrdTargetVsActual.Cols += 1;
                    GrdTargetVsActual[2, GrdTargetVsActual.Cols - 1] = a;
                    GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = "JC - " + a;
                    GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Ach";
                }
            }

            if (ChkProj.Checked == true)
            {
                GrdTargetVsActual.Cols += 1;
                GrdTargetVsActual[2, GrdTargetVsActual.Cols - 1] = Convert.ToInt32(CmbJCTo.Text) + 1;
                GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = "JC > " + CmbJCTo.Text;
                GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Proj";
            }
            if (ChkAchtual.Checked == true)
            {
                GrdTargetVsActual.Cols += 1;
                GrdTargetVsActual[2, GrdTargetVsActual.Cols - 1] = Convert.ToInt32(CmbJCTo.Text) + 1;
                GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = "JC > " + CmbJCTo.Text;
                GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Ach";
            }

            if (ChkActualPer.Checked == true)
            {
                GrdTargetVsActual.Cols += 1;
                GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = " % of ";
                GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Achivement";
            }
            if (ChkGrowth.Checked == true)
            {
                GrdTargetVsActual.Cols += 1;
                GrdTargetVsActual[3, GrdTargetVsActual.Cols - 1] = " % of ";
                GrdTargetVsActual[4, GrdTargetVsActual.Cols - 1] = "Growth";
            }

            GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, GrdTargetVsActual.FixedCols, 0, GrdTargetVsActual.Cols - 1, "STATE WISE PROJECTION AND PRIMARY SALES ACHIEVED : '" + MdlAuto.StrAccYear + "'");
            GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, GrdTargetVsActual.FixedCols, 1, (GrdTargetVsActual.Cols - 1) / 2, "PRODUCT : '" + CmbProduct.Text + "'");
            GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, (GrdTargetVsActual.Cols) / 2, 1, GrdTargetVsActual.Cols - 1, "JC : '" + CmbJCFrom.Text + "' TO '" + CmbJCTo.Text + "'");
            GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, GrdTargetVsActual.Cols - 1, true);
            GrdTargetVsActual.set_MergeRow(0, true);
            GrdTargetVsActual.set_MergeRow(1, true);
            GrdTargetVsActual.set_MergeRow(2, true);
            GrdTargetVsActual.set_MergeRow(3, true);
            GrdTargetVsActual.set_MergeRow(4, true);
            GrdTargetVsActual.set_MergeCol(0, true);
            GrdTargetVsActual.set_MergeCol(1, true);
            GrdTargetVsActual.set_MergeCol(2, true);

            // GrdTargetVsActual.AutoSizeCols();

            GrdTargetVsActual.set_ColWidth(0, 80);
            GrdTargetVsActual.set_ColWidth(1, 250);
            GrdTargetVsActual.set_ColWidth(2, 120);
            int licolwidth = 0;
            for (int i = 0; i < GrdTargetVsActual.Cols; i++)
            {
                if (i != 3)
                {
                    licolwidth = licolwidth + GrdTargetVsActual.get_ColWidth(i);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
            GrdTargetVsActual.Rows = 2;
            CmbJCFrom.SelectedIndex = -1;
            radbtnNormal.Checked = false;
            radbtnJC.Checked = false;
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "" && TxtTo.Text != "")
            {
                if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                }
                //FillCategory();
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            TxtFrom.Focus();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "" && TxtTo.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                    //FillCategory();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
                TxtTo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtTo.Focus();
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

        private void chkALLCate_CheckedChanged(object sender, EventArgs e)
        {
            //if (chkALLCate.Checked == true)
            //{
            //    for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            //}
            //else
            //{
            //    for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            //}
            //MaintainChkList();
        }


        private void GrdTargetVsActual_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (Count == 0 || Count == 1 || Count == 2 || Count == 3)
                {
                    Count++;
                    if (Count == 1)
                    {
                        if (Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]) != "")
                        {
                            State = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                        }
                        else
                        {
                            Count--;
                        }
                    }
                    else if (Count == 2)
                    {
                        if (Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 1]) != "")
                        {
                            BMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 1]);
                        }
                        else
                        {
                            Count--;
                        }
                    }
                    else if (Count == 3)
                    {
                        if (Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 3]) != "")
                        {
                            ASMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 3]);
                        }
                        else
                        {
                            Count--;
                        }
                    }
                    else if (Count == 4)
                    {
                        if (Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 5]) != "")
                        {
                            ASOCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 5]);
                        }
                        else
                        {
                            Count--;
                        }
                    }
                    ManagementView();
                }
            }
            else if (e.KeyCode == Keys.Escape)
            {
                if (Count > 0 && Count < 5)
                {
                    Count--;
                    if (Count == 1)
                    {
                        State = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                    }
                    else if (Count == 2)
                    {
                        BMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 1]);
                    }
                    else if (Count == 3)
                    {
                        ASMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 3]);
                    }
                    else if (Count == 4)
                    {
                        ASOCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 5]);
                    }
                    ManagementView();
                }
                else if (Count != 0)
                {
                    Count--;
                }
            }
        }

        private void ManagementView()
        {
            if (Count == 0)
            {
                GrdTargetVsActual.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                GrdTargetVsActual.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTargetVsActual.AllowDragging = AllowDraggingEnum.Both;
                GrdTargetVsActual.AllowFreezing = AllowFreezingEnum.Both;
                ColumnHeader();
                DtJC = BL.GetTargetVsActual(MdlAuto.StrUserName, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "STATE",CmbProduct.Text);
                if (DtJC.Tables[0].Rows.Count > 0)
                {

                    for (int k = 0; k < GrdTargetVsActual.Cols; k++) GrdTargetVsActual[0, k] = "STATE WISE TARGET VS ACTUAL - JC BETWEEN : '" + CmbJCFrom.Text + " - " + CmbJCTo.Text + "'";
                    //if (ChkOpenClose.Checked == true)
                    {
                        // GrdTargetVsActual.Cols = 3;

                        GrdTargetVsActual[2, 0] = "State";
                        GrdTargetVsActual[3, 0] = "State";
                        GrdTargetVsActual[4, 0] = "State";
                        GrdTargetVsActual.set_RowHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(0, false);


                        for (int j = 0; j < DtJC.Tables[0].Rows.Count; j++)
                        {
                            GrdTargetVsActual.Rows += 1;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = DtJC.Tables[0].Rows[j]["StateName"].ToString();
                        }

                        for (int i = 0; i < DtJC.Tables[1].Rows.Count; i++)
                        {
                            if (GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0].ToString() == DtJC.Tables[1].Rows[i]["StateName"].ToString())
                            {
                                for (int r = 1; r < GrdTargetVsActual.Cols; r++)
                                {
                                    if (GrdTargetVsActual[2, r] != null)
                                    {
                                        if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Ach"))
                                        {
                                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, r] = DtJC.Tables[1].Rows[i]["Ach"].ToString();
                                        }
                                        if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Proj"))
                                        {
                                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, r] = DtJC.Tables[1].Rows[i]["Proj"].ToString();
                                        }
                                    }
                                }
                            }
                        }
                    }
                    GrdTargetVsActual.set_ColWidth(0, 120);


                }
                else
                {
                    MessageBox.Show("Record Not Found", SW.strCompanyName, MessageBoxButtons.OK);
                    GrdTargetVsActual.set_RowHidden(2, true);
                    Count--;
                    return;
                }
            }
            if (Count == 1)
            {
                GrdTargetVsActual.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                GrdTargetVsActual.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTargetVsActual.AllowDragging = AllowDraggingEnum.Both;
                GrdTargetVsActual.AllowFreezing = AllowFreezingEnum.Both;
                //String State = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                ColumnHeader();

                DtJC = BL.GetTargetVsActual(State, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "BM", CmbProduct.Text);
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    for (int k = GrdTargetVsActual.FixedCols; k < GrdTargetVsActual.Cols; k++) GrdTargetVsActual[0, k] = "BM WISE TARGET VS ACTUAL - JC BETWEEN : '" + CmbJCFrom.Text + " - " + CmbJCTo.Text + "'";
                    //if (ChkOpenClose.Checked == true)
                    {
                        // GrdTargetVsActual.Cols = 3;

                        GrdTargetVsActual[2, 0] = "State";
                        GrdTargetVsActual[3, 0] = "State";
                        GrdTargetVsActual[4, 0] = "State";
                        GrdTargetVsActual[2, 1] = "BM Code";
                        GrdTargetVsActual[3, 1] = "BM Code";
                        GrdTargetVsActual[4, 1] = "BM Code";
                        GrdTargetVsActual[2, 2] = "BM Name";
                        GrdTargetVsActual[3, 2] = "BM Name";
                        GrdTargetVsActual[4, 2] = "BM Name";
                        GrdTargetVsActual.set_RowHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(0, true);
                        GrdTargetVsActual.set_ColHidden(1, false);

                        for (int j = 0; j < DtJC.Tables[0].Rows.Count; j++)
                        {
                            GrdTargetVsActual.Rows += 1;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = DtJC.Tables[0].Rows[j]["BMCode"].ToString();
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 2] = DtJC.Tables[0].Rows[j]["BMName"].ToString();
                        }

                        for (int j = 5; j < GrdTargetVsActual.Rows; j++)
                        {
                            for (int i = 0; i < DtJC.Tables[1].Rows.Count; i++)
                            {
                                if (GrdTargetVsActual[j, 1].ToString() == DtJC.Tables[1].Rows[i]["BMCode"].ToString())
                                {
                                    for (int r = 1; r < GrdTargetVsActual.Cols; r++)
                                    {
                                        if (GrdTargetVsActual[2, r] != null)
                                        {
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Ach"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Ach"].ToString();
                                            }
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Proj"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Proj"].ToString();
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    GrdTargetVsActual.set_ColWidth(2, 150);

                }
                else
                {
                    MessageBox.Show("Record Not Found", SW.strCompanyName, MessageBoxButtons.OK);
                    GrdTargetVsActual.Rows += 1;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                    GrdTargetVsActual.set_RowHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(0, true);
                    GrdTargetVsActual.set_ColHidden(1, false);
                    Count--;
                    return;
                }
            }
            if (Count == 2)
            {
                GrdTargetVsActual.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                GrdTargetVsActual.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTargetVsActual.AllowDragging = AllowDraggingEnum.Both;
                GrdTargetVsActual.AllowFreezing = AllowFreezingEnum.Both;

                //String BMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                ColumnHeader();

                DtJC = BL.GetTargetVsActual(BMCode, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "ASM", CmbProduct.Text);
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    for (int k = GrdTargetVsActual.FixedCols; k < GrdTargetVsActual.Cols; k++) GrdTargetVsActual[0, k] = "ASM WISE TARGET VS ACTUAL - JC BETWEEN : '" + CmbJCFrom.Text + " - " + CmbJCTo.Text + "'";
                    //if (ChkOpenClose.Checked == true)
                    {
                        // GrdTargetVsActual.Cols = 3;

                        //GrdTargetVsActual[2, 0] = "State";
                        //GrdTargetVsActual[3, 0] = "State";
                        //GrdTargetVsActual[4, 0] = "State";
                        GrdTargetVsActual[2, 3] = "ASM Code";
                        GrdTargetVsActual[3, 3] = "ASM Code";
                        GrdTargetVsActual[4, 3] = "ASM Code";
                        GrdTargetVsActual[2, 4] = "ASM Name";
                        GrdTargetVsActual[3, 4] = "ASM Name";
                        GrdTargetVsActual[4, 4] = "ASM Name";
                        GrdTargetVsActual.set_RowHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(0, true);
                        GrdTargetVsActual.set_ColHidden(1, true);
                        GrdTargetVsActual.set_ColHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(3, false);

                        for (int j = 0; j < DtJC.Tables[0].Rows.Count; j++)
                        {
                            GrdTargetVsActual.Rows += 1;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 3] = DtJC.Tables[0].Rows[j]["ASMCode"].ToString();
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 4] = DtJC.Tables[0].Rows[j]["ASMName"].ToString();
                        }

                        for (int j = 5; j < GrdTargetVsActual.Rows; j++)
                        {
                            for (int i = 0; i < DtJC.Tables[1].Rows.Count; i++)
                            {
                                if (GrdTargetVsActual[j, 3].ToString() == DtJC.Tables[1].Rows[i]["ASMCode"].ToString())
                                {
                                    for (int r = 1; r < GrdTargetVsActual.Cols; r++)
                                    {
                                        if (GrdTargetVsActual[2, r] != null)
                                        {
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Ach"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Ach"].ToString();
                                            }
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Proj"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Proj"].ToString();
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    GrdTargetVsActual.set_ColWidth(4, 150);

                }
                else
                {
                    MessageBox.Show("Record Not Found", SW.strCompanyName, MessageBoxButtons.OK);
                    GrdTargetVsActual.Rows += 1;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                    GrdTargetVsActual.set_RowHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(0, true);
                    GrdTargetVsActual.set_ColHidden(1, true);
                    GrdTargetVsActual.set_ColHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(3, false);
                    Count--;
                    return;
                }
            }
            if (Count == 3)
            {
                GrdTargetVsActual.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                GrdTargetVsActual.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTargetVsActual.AllowDragging = AllowDraggingEnum.Both;
                GrdTargetVsActual.AllowFreezing = AllowFreezingEnum.Both;
                //String ASMCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                ColumnHeader();

                DtJC = BL.GetTargetVsActual(ASMCode, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "ASO", CmbProduct.Text);
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    for (int k = GrdTargetVsActual.FixedCols; k < GrdTargetVsActual.Cols; k++) GrdTargetVsActual[0, k] = "ASO WISE TARGET VS ACTUAL - JC BETWEEN : '" + CmbJCFrom.Text + " - " + CmbJCTo.Text + "'";
                    //if (ChkOpenClose.Checked == true)
                    {
                        // GrdTargetVsActual.Cols = 3;

                        //GrdTargetVsActual[2, 0] = "State";
                        //GrdTargetVsActual[3, 0] = "State";
                        //GrdTargetVsActual[4, 0] = "State";
                        GrdTargetVsActual[2, 5] = "ASO Code";
                        GrdTargetVsActual[3, 5] = "ASO Code";
                        GrdTargetVsActual[4, 5] = "ASO Code";
                        GrdTargetVsActual[2, 6] = "ASO Name";
                        GrdTargetVsActual[3, 6] = "ASO Name";
                        GrdTargetVsActual[4, 6] = "ASO Name";
                        GrdTargetVsActual.set_RowHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(0, true);
                        GrdTargetVsActual.set_ColHidden(1, true);
                        GrdTargetVsActual.set_ColHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(3, true);
                        GrdTargetVsActual.set_ColHidden(4, true);

                        for (int j = 0; j < DtJC.Tables[0].Rows.Count; j++)
                        {
                            GrdTargetVsActual.Rows += 1;

                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 3] = ASMCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 5] = DtJC.Tables[0].Rows[j]["ASOCode"].ToString();
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 6] = DtJC.Tables[0].Rows[j]["ASOName"].ToString();
                        }

                        for (int j = 5; j < GrdTargetVsActual.Rows; j++)
                        {
                            for (int i = 0; i < DtJC.Tables[1].Rows.Count; i++)
                            {
                                if (GrdTargetVsActual[j, 5].ToString() == DtJC.Tables[1].Rows[i]["ASOCode"].ToString())
                                {
                                    for (int r = 1; r < GrdTargetVsActual.Cols; r++)
                                    {
                                        if (GrdTargetVsActual[2, r] != null)
                                        {
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Ach"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Ach"].ToString();
                                            }
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Proj"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Proj"].ToString();
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    GrdTargetVsActual.set_ColWidth(5, 150);

                }
                else
                {
                    MessageBox.Show("Record Not Found", SW.strCompanyName, MessageBoxButtons.OK); 
                    GrdTargetVsActual.Rows += 1;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 3] = ASMCode;
                    GrdTargetVsActual.set_RowHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(0, true);
                    GrdTargetVsActual.set_ColHidden(1, true);
                    GrdTargetVsActual.set_ColHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(3, true);
                    GrdTargetVsActual.set_ColHidden(4, true);
                    Count--;
                    return;
                }
            }
            if (Count == 4)
            {
                GrdTargetVsActual.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTargetVsActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTargetVsActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                GrdTargetVsActual.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTargetVsActual.AllowDragging = AllowDraggingEnum.Both;
                GrdTargetVsActual.AllowFreezing = AllowFreezingEnum.Both;
                //String ASOCode = Convert.ToString(GrdTargetVsActual[Convert.ToInt16(GrdTargetVsActual.Row.ToString()), 0]);
                ColumnHeader();

                DtJC = BL.GetTargetVsActual(ASOCode, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "DEALER", CmbProduct.Text);
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    for (int k = GrdTargetVsActual.FixedCols; k < GrdTargetVsActual.Cols; k++) GrdTargetVsActual[0, k] = "DEALER WISE TARGET VS ACTUAL - JC BETWEEN : '" + CmbJCFrom.Text + " - " + CmbJCTo.Text + "'";
                    //if (ChkOpenClose.Checked == true)
                    {
                        // GrdTargetVsActual.Cols = 3;

                        //GrdTargetVsActual[2, 0] = "State";
                        //GrdTargetVsActual[3, 0] = "State";
                        //GrdTargetVsActual[4, 0] = "State";
                        GrdTargetVsActual[2, 7] = "Dealer Code";
                        GrdTargetVsActual[3, 7] = "Dealer Code";
                        GrdTargetVsActual[4, 7] = "Dealer Code";
                        GrdTargetVsActual[2, 8] = "Dealer Name";
                        GrdTargetVsActual[3, 8] = "Dealer Name";
                        GrdTargetVsActual[4, 8] = "Dealer Name";
                        GrdTargetVsActual.set_RowHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(0, true);
                        GrdTargetVsActual.set_ColHidden(1, true);
                        GrdTargetVsActual.set_ColHidden(2, true);
                        GrdTargetVsActual.set_ColHidden(3, true);
                        GrdTargetVsActual.set_ColHidden(4, true);
                        GrdTargetVsActual.set_ColHidden(5, true);
                        GrdTargetVsActual.set_ColHidden(6, true);

                        for (int j = 0; j < DtJC.Tables[0].Rows.Count; j++)
                        {
                            GrdTargetVsActual.Rows += 1;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 3] = ASMCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 5] = ASOCode;
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 7] = DtJC.Tables[0].Rows[j]["DEALERCode"].ToString();
                            GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 8] = DtJC.Tables[0].Rows[j]["DEALERName"].ToString();
                        }

                        for (int j = 5; j < GrdTargetVsActual.Rows; j++)
                        {
                            for (int i = 0; i < DtJC.Tables[1].Rows.Count; i++)
                            {
                                if (GrdTargetVsActual[j, 7].ToString() == DtJC.Tables[1].Rows[i]["DEALERCode"].ToString())
                                {
                                    for (int r = 1; r < GrdTargetVsActual.Cols; r++)
                                    {
                                        if (GrdTargetVsActual[2, r] != null)
                                        {
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Ach"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Ach"].ToString();
                                            }
                                            if (GrdTargetVsActual[2, r].ToString() == DtJC.Tables[1].Rows[i]["JCNo"].ToString() && (GrdTargetVsActual[4, r].ToString() == "Proj"))
                                            {
                                                GrdTargetVsActual[j, r] = DtJC.Tables[1].Rows[i]["Proj"].ToString();
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    GrdTargetVsActual.set_ColWidth(7, 150);

                }
                else
                {
                    MessageBox.Show("Record Not Found", SW.strCompanyName, MessageBoxButtons.OK);
                    GrdTargetVsActual.Rows += 1;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = State;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = BMCode;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 3] = ASMCode;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 5] = ASOCode;
                    GrdTargetVsActual.set_RowHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(0, true);
                    GrdTargetVsActual.set_ColHidden(1, true);
                    GrdTargetVsActual.set_ColHidden(2, true);
                    GrdTargetVsActual.set_ColHidden(3, true);
                    GrdTargetVsActual.set_ColHidden(4, true);
                    GrdTargetVsActual.set_ColHidden(5, true);
                    GrdTargetVsActual.set_ColHidden(6, true);
                    Count--;
                    return;
                }
            }
        }
        
      
        private void BtnProcessData_Click(object sender, EventArgs e)
        {
           /* DtData = new DataTable();
            DRow = null;
            DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("SubGroupName", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["SubGroupName"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }*/

           // MANAGEMENT REPORT WILL PEND//


            //if (SW.SWGet_Name("Level", "SalesStructureDt", "EmployeeCode", MdlAuto.StrUserName) != "MANAGEMENT")
            //{
            //    FillEmployeeData();
            //}
            //else
            //{
            if (MdlAuto.StrUserName == "SWOT")
            {
                ManagementView();
            }
            else
            {
                FillCategory();
            }
            //}
        }

        private void FillEmployeeData()
        {
            ColumnHeader();
            DS = BL.GetTargetVsActual(MdlAuto.StrUserName, MdlAuto.StrAccYear, Convert.ToInt32(CmbJCFrom.Text), Convert.ToInt32(CmbJCTo.Text), "LoadEmployee", CmbProduct.Text);

            if (SW.SWGet_Name("Level", "SalesStructureDt", "EmployeeCode", MdlAuto.StrUserName) == "BM")
            {
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdTargetVsActual[2, 0] = "BM Code";
                    GrdTargetVsActual[2, 1] = "BM Name";
                    GrdTargetVsActual[3, 0] = "BM Code";
                    GrdTargetVsActual[3, 1] = "BM Name";
                    GrdTargetVsActual[4, 0] = "BM Code";
                    GrdTargetVsActual[4, 1] = "BM Name";
                    GrdTargetVsActual.set_RowHidden(2, true);

                    GrdTargetVsActual.Rows += 1;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] = MdlAuto.StrUserName;
                    GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 1] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrUserName);

                    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                    {
                        if (GrdTargetVsActual[GrdTargetVsActual.Rows - 1, 0] == DS.Tables[0].Rows[i]["BMCode"].ToString())
                        {

                        }
                    }
                }
                else
                {
                    MessageBox.Show("Records Not Found", SW.strCompanyName, MessageBoxButtons.OK);
                }
            }
            else if (SW.SWGet_Name("Level", "SalesStructureDt", "EmployeeCode", MdlAuto.StrUserName) == "ASM")
            {

            }
            else if (SW.SWGet_Name("Level", "SalesStructureDt", "EmployeeCode", MdlAuto.StrUserName) == "ASO")
            {

            }
            else 
            {

            }
        }

        private void TxtDealName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Dealer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DealerAnalysis");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDealName_Enter(object sender, EventArgs e)
        {
            Lblhp1.Visible = true;
        }

        private void TxtDealName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Dealer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DealerAnalysis");
                    FrmV.Show(this);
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

        private void TxtDealName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Dealer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DealerAnalysis");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDealName_Leave(object sender, EventArgs e)
        {
            Lblhp1.Visible = false;
        }        

        private void ChkProductList_SelectedIndexChanged(object sender, EventArgs e)
        {
            MaintainChkList();
        }

        private void MaintainChkList()
        {
            /*
            DataSet DS = new DataSet();
            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DS = BL.SelectDealerAnalysis("", 0, str, "", "", "", "", "ChkList");
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                    DS = BL.SelectDealerAnalysis("", 0, str, "", "", "", "", "ChkListDelete");
                }
             }
            */
        }

        private void CmbJCTo_SelectedValueChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(CmbJCTo.Text) && !string.IsNullOrEmpty(CmbJCFrom.Text))
            {
                if (Convert.ToInt32(CmbJCTo.Text) >= Convert.ToInt32(CmbJCFrom.Text))
                {
                    //DtJC = BL.SelectDealerAnalysis(MdlAuto.StrEmployeeCode, Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "JC", DtAllocate, Convert.ToInt16(CmbJCTo.Text), TxtDealCode.Text,"");
                    //TxtFrom.Clear();
                    //TxtTo.Clear();
                    //if (DtJC.Tables[0].Rows.Count > 0)
                    //{
                    //    TxtTo.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                    //}
                }
                else
                {
                    MessageBox.Show("To JC Should not Less than From JC", SW.strCompanyName, MessageBoxButtons.OK);
                    CmbJCTo.SelectedIndex = -1;
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            LoadProductList();
            CmbJCFrom.Text = "1";
            TxtDealCode.Clear();
            TxtDealName.Clear();
            GrdTargetVsActual.Rows = 1;
            GrdTargetVsActual.Rows = 3;
        }


        private void LoadProductList()
        {
            DtJC = BL.GetTargetVsActual(MdlAuto.StrUserName, MdlAuto.StrAccYear, 0, 0, "ProductList", CmbProduct.Text);
            if (DtJC.Tables[0].Rows.Count > 0)
            {
                for (int a = 0; a < DtJC.Tables[0].Rows.Count; a++)
                {
                    CmbProduct.Items.Add(DtJC.Tables[0].Rows[a]["SubGroupCode"].ToString() + " | " + DtJC.Tables[0].Rows[a]["SubGroupName"].ToString());
                }
            }
        }


        private void ChkSAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSAll.Checked == true)
            {
                ChkProj.Checked = true;
                ChkAchtual.Checked = true;
                ChkActualPer.Checked = true;
                ChkGrowth.Checked = true;
            }
            else if (ChkSAll.Checked == false)
            {
                ChkProj.Checked = false;
                ChkAchtual.Checked = false;
                ChkActualPer.Checked = false;
                ChkGrowth.Checked = false;
            }
        }
    }
}