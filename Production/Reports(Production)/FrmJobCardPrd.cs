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
    public partial class FrmJobCardPrd : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        String S;
        public FrmJobCardPrd()
        {
            InitializeComponent();
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 2; y++)
                {
                    GV[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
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

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "JobCard":
                        if (TxtItemName.Text != "")
                        {
                            SW.SWComSearch("select distinct a.JobCardNo,a.JobCardDate from Tbl_JobCard a where  a.productType='FG' and a.ItemCode='" + TxtItemCode.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "'", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.JobCardNo,a.JobCardDate from Tbl_JobCard a where a.productType='FG' and a.AccYear='" + MdlAuto.StrAccYear + "'", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Item":
                        if (TxtJobCardNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.Itemcode,b.CustomerPartNo,b.Itemname from Tbl_JobCard a ,tbl_itemhd b where a.productType='FG' and a.ItemCode=b.ItemCode and  a.JobCardNo='" + TxtJobCardNo.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "'", "Item", "a.Itemcode", "b.CustomerPartNo", this, "where", "Item code", "Customer Part No", "Asc", "b.Itemname", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.Itemcode,b.CustomerPartNo,b.Itemname from Tbl_JobCard a ,tbl_itemhd b where a.productType='FG' and a.ItemCode=b.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "'", "Item", "a.Itemcode", "b.CustomerPartNo", this, "where", "Item code", "Customer Part No", "Asc", "b.Itemname", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar;
                        break;
                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar1;
                       // TxtJobCardNo.Text = FrmView.listvar;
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdAnne1.Rows.Count = 1;
                if (TxtJobCardNo.Text != "")
                {
                    this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    ChainStore("");
                    ChainStore1("");
                }
                else
                {
                    MessageBox.Show("Please Select JobCard No");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChainStore(string State)
        {
          
            DataSet DS2 = new DataSet();
             DataSet DS5 = new DataSet();
             DataSet DS6 = new DataSet();
            DS5 = BL.JobCardProductionReport("FindFlowProcess", TxtJobCardNo.Text);
            if (DS5.Tables[0].Rows.Count > 0)
            {
                S = DS5.Tables[0].Rows[0]["Coun"].ToString();
            }

            if ( Convert.ToInt16(S) > 0)
            {
                DS2 = BL.JobCardProductionReport("Process", TxtJobCardNo.Text);
            }
            else
            {
                DS2 = BL.JobCardProductionReport("Process3", TxtJobCardNo.Text);
            }
            GrdAnne1.Rows.Count = 4;
            GrdAnne1.Rows.Fixed = 4;

            //GrdAnne1.Cols.Count = DS2.Tables[0].Rows.Count + 12;
            GrdAnne1.Cols.Count = 16;
            // allow merging (that's the whole point)

            //set merging, dragging and freezing permissions
            GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < 16; i++)
            GrdAnne1[0, i] = "JOBCARD AND DAILY PRODUCTION REPORT ";

            GrdAnne1[1, 0] = "CUSTOMER NAME :";
            GrdAnne1[1, 4] = "JOBCARD NO :";
            GrdAnne1[1, 8] = "JOBCARD DATE :";
            GrdAnne1[1, 12] = "MRS NO :";
            GrdAnne1[2, 0] = "PART NO :";
            GrdAnne1[2, 4] = "PART NAME :";
            GrdAnne1[2, 8] = "CUSTOMER PART NO :";
            GrdAnne1[2, 12] = "JOBCARD QTY :";
            GrdAnne1[3, 0] = "OPERATION NO";
            GrdAnne1[3, 1] = "OPERATIONS";
            GrdAnne1[3, 2] = "DATE";
            GrdAnne1[3, 3] = "START TIME";
            GrdAnne1[3, 4] = "END TIME";
            GrdAnne1[3, 5] = "TOTAL HOURS";
            GrdAnne1[3, 6] = "PLAN QTY";
            GrdAnne1[3, 7] = "ACTUAL QTY";
            GrdAnne1[3, 8] = "ACCEPTED QTY";
            GrdAnne1[3, 9] = "CUMULATIVE QTY";
            GrdAnne1[3, 10] = "NCP QTY";
            GrdAnne1[3, 11] = "MACHINE CODE";
            GrdAnne1[3, 12] = "OPERATOR NAME";
            GrdAnne1[3, 13] = "SIGNATURE";
            GrdAnne1[3, 14] = "IDLE HOURS";
            GrdAnne1[3, 15] = "REMARKS";
           

                GrdAnne1[1, 1] = DS2.Tables[0].Rows[0]["CustomerName"].ToString();
                GrdAnne1[1, 5] = DS2.Tables[0].Rows[0]["JobCardNo"].ToString();
                GrdAnne1[1, 9] = Convert.ToDateTime(DS2.Tables[0].Rows[0]["JobCardDate"]).ToString("dd/MM/yyyy");
                GrdAnne1[2, 1] = DS2.Tables[0].Rows[0]["ItemCode"].ToString();
                GrdAnne1[2, 5] = DS2.Tables[0].Rows[0]["ItemName"].ToString();
                GrdAnne1[2, 9] = DS2.Tables[0].Rows[0]["CustomerPartNo"].ToString();
                GrdAnne1[2, 13] = DS2.Tables[0].Rows[0]["JobCardQty"].ToString();
         

            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Cols[1].AllowMerging = true;
            GrdAnne1.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            if (Convert.ToInt16(S) != 0)
            {
                this.GrdAnne1.Styles["Fixed"].WordWrap = true;

                if (DS2.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < DS2.Tables[0].Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = DS2.Tables[0].Rows[i]["OpNo"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = DS2.Tables[0].Rows[i]["OperationName"].ToString();
                        if (Convert.ToString(DS2.Tables[0].Rows[i]["ProductionDate"]) == "01/01/1900 00:00:00")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToDateTime(DS2.Tables[0].Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = DS2.Tables[0].Rows[i]["StartTime"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = DS2.Tables[0].Rows[i]["EndTime"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = DS2.Tables[0].Rows[i]["TotalHours"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = DS2.Tables[0].Rows[i]["PrdQty"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = DS2.Tables[0].Rows[i]["AcceptQty"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = DS2.Tables[0].Rows[i]["MachineCode"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = DS2.Tables[0].Rows[i]["OperatorName"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = DS2.Tables[0].Rows[i]["IdleHours"].ToString();
                    }
                    //GrdAnne1.AutoSizeCol(3);
                    GrdAnne1.AutoSizeCols();
                    //RowHeaderNoComp(GrdAnne1);
                }
            }
        }

        private void ChainStore1(string State)
        {
            DataSet DS3 = new DataSet();
            DS3 = BL.JobCardProductionReport("jobcard", TxtJobCardNo.Text);
            
            if (DS3.Tables[0].Rows.Count > 0)
            {
                for(int j=0;j<DS3.Tables[0].Rows.Count;j++)
                {
                DataSet DS4 = new DataSet();
                DS4 = BL.JobCardProductionReport("Process1", DS3.Tables[0].Rows[j]["SubAssJobCardNo"].ToString());
                if (DS4.Tables[0].Rows.Count > 0)
                {
                    int rowcount = GrdAnne1.Rows.Count+2;
                    //C1.Win.C1FlexGrid.CellStyle rs = this.GrdAnne1.Styles.Add("RowColor");
                    //rs.BackColor = Color.CadetBlue;
                    //GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = rs;
                    GrdAnne1.Rows.Count = rowcount+4;
                      C1.Win.C1FlexGrid.CellStyle rs = this.GrdAnne1.Styles.Add("RowColor");
                    rs.BackColor = Color.CadetBlue;
                    GrdAnne1.Rows[GrdAnne1.Rows.Count - 6].Style = rs;

                    //GrdAnne1.Cols.Count = DS4.Tables[0].Rows.Count + 12;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                    GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;

                    for (int i = 0; i < 16; i++)
                        GrdAnne1[rowcount, i] = "JOBCARD AND DAILY PRODUCTION REPORT ";

                    GrdAnne1[rowcount+1, 0] = "CUSTOMER NAME :";
                    GrdAnne1[rowcount + 1, 4] = "JOBCARD NO :";
                    GrdAnne1[rowcount + 1, 8] = "JOBCARD DATE :";
                    GrdAnne1[rowcount + 1, 12] = "MRS NO :";
                    GrdAnne1[rowcount + 2, 0] = "PART NO :";
                    GrdAnne1[rowcount + 2, 4] = "PART NAME :";
                    GrdAnne1[rowcount + 2, 8] = "CUSTOMER PART NO :";
                    GrdAnne1[rowcount + 2, 12] = "JOBCARD QTY :";
                    GrdAnne1[rowcount + 3, 0] = "OPERATION NO";
                    GrdAnne1[rowcount + 3, 1] = "OPERATIONS";
                    GrdAnne1[rowcount + 3, 2] = "DATE";
                    GrdAnne1[rowcount + 3, 3] = "START TIME";
                    GrdAnne1[rowcount + 3, 4] = "END TIME";
                    GrdAnne1[rowcount + 3, 5] = "TOTAL HOURS";
                    GrdAnne1[rowcount + 3, 6] = "PLAN QTY";
                    GrdAnne1[rowcount + 3, 7] = "ACTUAL QTY";
                    GrdAnne1[rowcount + 3, 8] = "ACCEPTED QTY";
                    GrdAnne1[rowcount + 3, 9] = "CUMULATIVE QTY";
                    GrdAnne1[rowcount + 3, 10] = "NCP QTY";
                    GrdAnne1[rowcount + 3, 11] = "MACHINE CODE";
                    GrdAnne1[rowcount + 3, 12] = "OPERATOR NAME";
                    GrdAnne1[rowcount + 3, 13] = "SIGNATURE";
                    GrdAnne1[rowcount + 3, 14] = "IDLE HOURS";
                    GrdAnne1[rowcount + 3, 15] = "REMARKS";

                    GrdAnne1[rowcount + 1, 1] = DS4.Tables[0].Rows[0]["CustomerName"].ToString();
                    GrdAnne1[rowcount + 1, 5] = DS4.Tables[0].Rows[0]["SubAssJobCardNo"].ToString();
                    GrdAnne1[rowcount + 1, 9] = Convert.ToDateTime(DS4.Tables[0].Rows[0]["JobCardDate"]).ToString("dd/MM/yyyy");
                    GrdAnne1[rowcount + 2, 1] = DS4.Tables[0].Rows[0]["ItemCode"].ToString();
                    GrdAnne1[rowcount + 2, 5] = DS4.Tables[0].Rows[0]["ItemName"].ToString();
                    GrdAnne1[rowcount + 2, 9] = DS4.Tables[0].Rows[0]["CustomerPartNo"].ToString();
                    GrdAnne1[rowcount + 2, 13] = DS4.Tables[0].Rows[0]["JobCardQty"].ToString();

                    GrdAnne1.Rows[rowcount].AllowMerging = true;
                    GrdAnne1.Rows[rowcount].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    //GrdAnne1.Cols[1].AllowMerging = true;
                    //GrdAnne1.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    this.GrdAnne1.Styles["Fixed"].WordWrap = true;


                    for (int i = 0; i < DS4.Tables[0].Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = DS4.Tables[0].Rows[i]["OpNo"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = DS4.Tables[0].Rows[i]["OperationName"].ToString();
                        if (Convert.ToString(DS4.Tables[0].Rows[i]["ProductionDate"]) == "01/01/1900 00:00:00")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToDateTime(DS4.Tables[0].Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = DS4.Tables[0].Rows[i]["StartTime"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = DS4.Tables[0].Rows[i]["EndTime"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = DS4.Tables[0].Rows[i]["TotalHours"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = DS4.Tables[0].Rows[i]["PrdQty"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = DS4.Tables[0].Rows[i]["AcceptQty"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = DS4.Tables[0].Rows[i]["MachineCode"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = DS4.Tables[0].Rows[i]["OperatorName"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = DS4.Tables[0].Rows[i]["IdleHours"].ToString();
                    }
                    //GrdAnne1.AutoSizeCol(3);
                    GrdAnne1.AutoSizeCols();
                }
                GrdAnne1.Rows.Add();
                    //RowHeaderNoComp(GrdAnne1);
                }
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //CmbJC.SelectedIndex = -1;
            //CmbCategory.SelectedIndex = -1;
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtJobCardNo.Clear();
            GrdAnne1.Rows.Count = 1;
            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdAnne1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdAnne1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void FrmJobCardPrd_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmJobCardPrd_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmJobCardPrd_Load(object sender, EventArgs e)
        {
            try
            {
                //TxtAccountYear.Text = SW.AccountYear();
                //CmbJCNO();
                //GrdTrial.Rows.Count = 2;
                CmbPrint.Text = "Export To Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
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
            try
            {
                lblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            item.Visible = false;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            item.Visible = true;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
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

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCardPrd");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
