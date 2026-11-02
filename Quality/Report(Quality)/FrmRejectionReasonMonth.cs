using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmRejectionReasonMonth : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable SelectData = new DataTable();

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
        public FrmRejectionReasonMonth()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            DataTable dt4 = new DataTable();
            DataTable dt5 = new DataTable();
            DataTable dt6 = new DataTable();
            DataTable dt7 = new DataTable();

            DataTable DtDataAcc = new DataTable();
            DataRow DRows = null;
            DataTable DtAllocateAcc = new DataTable();
            DataTable DtDataAcc1 = new DataTable();
            DataRow DRows1 = null;
            DataTable DtAllocateAcc1 = new DataTable();
            Double PrdQty = 0.0;

            DataTable DtDataAcc2 = new DataTable();
            DataRow DRows2 = null;
            DataTable DtAllocateAcc2 = new DataTable();

            DtDataAcc.Columns.Add(new DataColumn("Operation", typeof(String)));

            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                if (ChkListCategory.GetItemChecked(i))
                {
                    string str = (string)ChkListCategory.Items[i];
                    DRows = DtDataAcc.NewRow();
                    DRows["Operation"] = str;
                    DtDataAcc.Rows.Add(DRows);
                    DtAllocateAcc = DtDataAcc;
                }
                else
                {
                    string str = (string)ChkListCategory.Items[i];
                }
            }
            DtDataAcc1.Columns.Add(new DataColumn("RptType", typeof(String)));
            for (int i = 0; i < ChkListType.Items.Count; i++)
            {
                if (ChkListType.GetItemChecked(i))
                {
                    string str1 = (string)ChkListType.Items[i];
                    DRows1 = DtDataAcc1.NewRow();
                    DRows1["RptType"] = str1;
                    DtDataAcc1.Rows.Add(DRows1);
                    DtAllocateAcc1 = DtDataAcc1;
                }
                else
                {
                    string str1 = (string)ChkListType.Items[i];
                }
            }

            DtDataAcc2.Columns.Add(new DataColumn("RejType", typeof(String)));
            for (int i = 0; i < ChkListRejType.Items.Count; i++)
            {
                if (ChkListRejType.GetItemChecked(i))
                {
                    string str2 = (string)ChkListRejType.Items[i];
                    DRows2 = DtDataAcc2.NewRow();
                    DRows2["RejType"] = str2;
                    DtDataAcc2.Rows.Add(DRows2);
                    DtAllocateAcc2 = DtDataAcc2;
                }
                else
                {
                    string str2 = (string)ChkListRejType.Items[i];
                }
            }

            dt = BL.SelectProductionOperationMonth("", "", "Opearation1", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
            if (CmbRType.Text == "Month Wise")
            {
                dt1 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ReasonData", DtAllocateAcc, DtAllocateAcc1,DtDataAcc2);
                dt2 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ReasonPart", DtAllocateAcc, DtAllocateAcc1,DtDataAcc2);
                dt4 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ReasonPartNew", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt3 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "FinalReasonPart", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt7 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "OperationReasonPart", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt6 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ProductionQty", DtDataAcc, DtAllocateAcc1,DtDataAcc2);
            }
            else
            {
                dt1 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "ReasonDataDatewise", DtAllocateAcc, DtAllocateAcc1,DtDataAcc2);
                dt2 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "ReasonPartDatewise", DtAllocateAcc, DtAllocateAcc1,DtDataAcc2);
                dt4 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "ReasonPartDatewiseNew", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt3 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "FinalReasonPartDatewise", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt7 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "OperationReasonPartDatewise", DtAllocateAcc, DtAllocateAcc1, DtDataAcc2);
                dt6 = BL.SelectProductionOperationMonth(txtFromDate.Text, TxtToDate.Text, "ProductionQtyDatewise", DtDataAcc, DtAllocateAcc1,DtDataAcc2);
            }

            if (dt6.Rows.Count > 0)
            {
                if (dt6.Rows[0]["PrdQty"].ToString() != "")
                {
                    PrdQty = Convert.ToDouble(dt6.Rows[0]["PrdQty"]);
                }
            }
            else
            {
                PrdQty = 0;
            }



            GrdSummary.Rows = 3;
            GrdSummary.FixedRows = 3;
            GrdSummary.Cols= 4;
            GrdSummary[0, 0] = "Monthly Rejection PPM";
            GrdSummary[1, 0] = "SL No";
            GrdSummary[2, 0] = "SL No";

            GrdSummary[0, 1] = "Monthly Rejection PPM";
            GrdSummary[1, 1] = "Reason Code";
            GrdSummary[2, 1] = "Reason Code";


            GrdSummary[0, 2] = "Monthly Rejection PPM";
            GrdSummary[1, 2] = "Reason Name";
            GrdSummary[2, 2] = "Reason Name";


            GrdSummary[0, 3] = "Monthly Rejection PPM";
            GrdSummary[1, 3] = "Total Inspected Qty";
            GrdSummary[2, 3] = "Total Inspected Qty";

            if (dt.Rows.Count > 0)
            {
               
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSummary.Cols = GrdSummary.Cols + 1;
                    GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
                    GrdSummary[1, GrdSummary.Cols - 1] = "Inspection";
                    GrdSummary[2, GrdSummary.Cols - 1] = dt.Rows[i]["OperationName"].ToString();
                   
                }
            }
            int colscount = GrdSummary.Cols;
            GrdSummary.Cols = GrdSummary.Cols + 1;
            GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
            GrdSummary[1, GrdSummary.Cols - 1] = "Final Inspection";
            GrdSummary[2, GrdSummary.Cols - 1] = "Final Inspection";
            GrdSummary.Cols = GrdSummary.Cols + 1;
            GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
            GrdSummary[1, GrdSummary.Cols - 1] = "PPM";
            GrdSummary[2, GrdSummary.Cols - 1] = "Rej Qty";
            GrdSummary.Cols = GrdSummary.Cols + 1;
            GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
            GrdSummary[1, GrdSummary.Cols - 1] = "PPM";
            GrdSummary[2, GrdSummary.Cols - 1] = "PPM";
            if (dt4.Rows.Count > 0)
            {
                for (int j = 0; j < dt4.Rows.Count; j++)
                {
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 0] = j + 1;
                    GrdSummary[GrdSummary.Rows - 1, 1] = dt4.Rows[j]["ReasonCode"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 2] = dt4.Rows[j]["ReasonName"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 3] = dt4.Rows[j]["ProdQty"].ToString();
                
                    for (int k = 4; k < colscount ; k++)
                    {

                        var Results1 = from row in dt2.AsEnumerable()
                                       where ((row.Field<string>("ReasonName") == Convert.ToString(GrdSummary[2, k])) && (row.Field<string>("ReasonCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])))
                                       select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"]),0);
                            }
                            
                    }
                    GrdSummary[GrdSummary.Rows - 1, GrdSummary.Cols - 2] = Math.Round(Convert.ToDouble(dt4.Rows[j]["RejQty"].ToString()), 0);
                    GrdSummary[GrdSummary.Rows - 1, GrdSummary.Cols - 1] = Math.Round(Convert.ToDouble(dt4.Rows[j]["PPM"].ToString()), 0);
                }
            }
            //operation
            if (dt7.Rows.Count > 0)
            {
                for (int j = 3; j < GrdSummary.Rows - 1; j++)
                {
                    for (int k = 4; k < colscount; k++)
                    {

                        var Results1 = from row in dt7.AsEnumerable()
                                       where ((row.Field<string>("ReasonName") == Convert.ToString(GrdSummary[j, 2])) && (row.Field<string>("Operation") == Convert.ToString(GrdSummary[2,k])))
                                       select row;

                        DataTable Found1 = new DataTable();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdSummary[j, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"]), 0);
                        }

                    }
                }
            }
            /////

        //Final Inspection
            int colscount1 = GrdSummary.Cols;
            if (dt3.Rows.Count > 0)
            {
                for (int j = 3; j < GrdSummary.Rows - 1; j++)
                {

                    for (int k = 4; k < colscount1; k++)
                        {
                            if (Convert.ToString(GrdSummary[2, k]) == "Final Inspection")
                            {

                                var Results1 = from row in dt3.AsEnumerable()
                                               where ((row.Field<string>("ReasonCode") == Convert.ToString(GrdSummary[j, 1])))
                                               select row;

                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    GrdSummary[j, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"]), 0);
                                }
                            }
                        }
                    
                }
            }
            //total for operation76

            for (int i = 3; i < GrdSummary.Cols; i++)
            {
                double Day = 0.00;
                double TotalQty = 0.00;
                for (int j = 3; j < GrdSummary.Rows - 1; j++)
                {
                    if (Convert.ToString(GrdSummary[j, i]) != "")
                    {
                        Day = Convert.ToDouble(GrdSummary[j, i]);
                        TotalQty += Day;
                    }
                }
                GrdSummary[GrdSummary.Rows - 1, i] = TotalQty;
            }

            //
                int PPMcolscount=0;
                int PPMRowsscount = 0;
            if (dt4.Rows.Count > 0)
            {
                 PPMcolscount = GrdSummary.Cols;
                 PPMRowsscount = GrdSummary.Rows;
            }
            else
            {
                 PPMcolscount = GrdSummary.Cols;
                 PPMRowsscount = 5;
            }


            GrdSummary.Rows = GrdSummary.Rows + 1;

            GrdSummary[GrdSummary.Rows - 1, 4] = "Production Qty";
            GrdSummary[GrdSummary.Rows - 1, 5] = PrdQty.ToString();

            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 5, Color.LightBlue );
        

            GrdSummary.Rows = GrdSummary.Rows + 1;
            GrdSummary.Rows = GrdSummary.Rows + 1;

            //GrdSummary[GrdSummary.Rows - 1, 4] = "PPM Details";
            //GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 4, GrdSummary.Rows - 1, 5, Color.LightGreen);
            //GrdSummary.Rows = GrdSummary.Rows + 1;
            //if (dt.Rows.Count > 0)
            //{
                
            //    for (int l = 0; l < dt.Rows.Count; l++)
            //    {
                   
            //        GrdSummary.Rows = GrdSummary.Rows + 1;
            //        GrdSummary[GrdSummary.Rows - 1, 4] = dt.Rows[l]["ReasonName"].ToString() + "   " + "PPM";
                    
            //        if (string.IsNullOrEmpty(Convert.ToString(GrdSummary[PPMRowsscount - 1, (4 + l)])))
            //        {
            //            GrdSummary[PPMRowsscount - 1, (4 + l)] = "0";
            //        }
                  
            //        if (Convert.ToDouble(GrdSummary[PPMRowsscount-1, (4 + l)]) > 0.00)
            //        {
                      
            //           // GrdSummary[GrdSummary.Rows - 1, 4] = Math.Round((Convert.ToDouble(GrdSummary[PPMRowsscount-1, (4 + l)]) / Convert.ToDouble(GrdSummary[PPMRowsscount - 1, 3])) * 1000000);
            //           GrdSummary[GrdSummary.Rows - 1, 5] = Math.Round((Convert.ToDouble(GrdSummary[PPMRowsscount-1, (4 + l)]) / Convert.ToDouble(PrdQty)) * 1000000);
                  
                    
            //        }
            //        else
            //        {
            //            GrdSummary[GrdSummary.Rows - 1, 5] = "0.00";
            //        }
            //        if (l % 2 == 0)
            //        {
            //            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 5, Color.LightGray);
            //        }
            //        else
            //        {
            //            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 5, Color.LightBlue);
            //        }
            //    }
            //}
            //SW.SWRowHeaderNocomp(GrdSummary);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, PPMRowsscount - 1, 0, PPMRowsscount - 1, GrdSummary.Cols - 1, Color.LightCoral);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdSummary.Cols - 2, PPMRowsscount - 2, GrdSummary.Cols - 1, Color.LavenderBlush);
          //  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 10, GrdSummary.Rows - 1, 13, Color.LavenderBlush);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 1, PPMRowsscount - 2, 2, Color.LightCyan);
           // GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 17, GrdSummary.Rows - 1, 18, Color.LightCoral);
            GrdSummary.AutoSizeCols();
            GrdSummary.set_MergeRow(0, true);
            GrdSummary.set_MergeRow(1, true);
            GrdSummary.set_MergeCol(0, true);
            GrdSummary.set_MergeCol(1, true);
            GrdSummary.set_MergeCol(2, true);

            GrdSummary.set_ColHidden(3, true);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }

        private void FrmRejectionReasonMonth_Load(object sender, EventArgs e)
        {
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            CategoryList();
            ChkCategoryAll.Checked = true;
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
        }
        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "OpearationQuality", DtTmp, DtTmp1, dt);
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["OperationName"].ToString());
                }
            }
        }

        private void ChktypeAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChktypeAll.Checked == true)
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, false);
                }
            }
           
        }

        private void CmbRType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRType.Text == "Month Wise")
            {
                label13.Visible = false;
                label14.Visible = false;
                txtFromDate.Visible = false;
                TxtToDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                TxtYear.Visible = true;
                label1.Visible = true;
                Cmbmonth.Visible = true;
                label2.Visible = true;
                
            }
            else
            {
                label13.Visible = true;
                label14.Visible = true;
                txtFromDate.Visible = true;
                TxtToDate.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                TxtYear.Visible = false;
                label1.Visible = false;
                Cmbmonth.Visible = false;
                label2.Visible = false;
            }

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {

                if (txtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(txtFromDate.Text), "To Date") == false)
                        {
                            txtFromDate.Text = "";
                            txtFromDate.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtToDate.Text != "")
                {
                    if (txtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            CategoryList();
            ChkCategoryAll.Checked = true;
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
            GrdSummary.Rows = 0;
            GrdSummary.Rows = 1;
            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                ChkListCategory.SetItemChecked(i, false);
            }
            for (int i = 0; i < ChkListType.Items.Count; i++)
            {
                ChkListType.SetItemChecked(i, false);
            }
        }

        private void ChkRejAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRejAll.Checked == true)
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, false);
                }
            }
        }
       



    }
}
