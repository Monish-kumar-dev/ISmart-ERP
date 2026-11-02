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
    public partial class FrmTopRejectionMis : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        String Machine = "";
        public FrmTopRejectionMis()
        {
            InitializeComponent();
        }

        private void FrmDailywiseRejection_Load(object sender, EventArgs e)
        {
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            LoadReport();
            GrdRejection.AllowSorting = AllowSortingEnum.None; 
            //this.GrdRejection.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            //DataSet Dt = new DataSet();
            //DataTable Dt1 = new DataTable();
            //DataTable Dt2 = new DataTable();
            //Double total = 0.00;
            //Double total1 = 0.00;
            //Double total2 = 0.00;
         
            //C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdRejection.Styles.Add("ColumnColor5");
            //cc3.BackColor = Color.PapayaWhip;
           
            //    GrdRejection.Cols = 12;
            //    GrdRejection.Rows = 3;
            //    GrdRejection.FixedRows = 3;
            //    GrdRejection.FixedCols= 0;


            //    DataTable DtData = new DataTable();
            //    DataRow DRow = null;
            //    DataTable DtAllocate = new DataTable();
            //    DtData.Columns.Add(new DataColumn("Inspection", typeof(String)));

            //    for (int i = 0; i < ChkProductList.Items.Count; i++)
            //    {
            //        if (ChkProductList.GetItemChecked(i))
            //        {
            //            string str = (string)ChkProductList.Items[i];
            //            DRow = DtData.NewRow();
            //            DRow["Inspection"] = str;
            //            DtData.Rows.Add(DRow);
            //            DtAllocate = DtData;
            //        }
            //        else
            //        {
            //            string str = (string)ChkProductList.Items[i];
            //        }
            //    }


            //    DataTable DtData1 = new DataTable();
            //    DataRow DRow1 = null;
            //    DataTable DtAllocate1 = new DataTable();
            //    DtData1.Columns.Add(new DataColumn("RejType", typeof(String)));

            //    for (int i = 0; i < ChkListRejType.Items.Count; i++)
            //    {
            //        if (ChkListRejType.GetItemChecked(i))
            //        {
            //            string str1 = (string)ChkListRejType.Items[i];
            //            DRow1 = DtData1.NewRow();
            //            DRow1["RejType"] = str1;
            //            DtData1.Rows.Add(DRow1);
            //            DtAllocate1 = DtData1;
            //        }
            //        else
            //        {
            //            string str1 = (string)ChkListRejType.Items[i];
            //        }
            //    }
                
               
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, GrdRejection.Rows - 3, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

            //    GrdRejection[2, 0] = "Reason Code";
            //    GrdRejection[2, 1] = "Reason Name";
            //    GrdRejection[2, 2] = "Rejected Qty";
            //    GrdRejection[2, 3] = " ";
            //    //GrdRejection[2, 4] = "Process Code ";
            //    //GrdRejection[2, 5] = "Process Name";
            //    //GrdRejection[2, 6] = "Rejected Qty";
            //    //GrdRejection[2, 7] = "";
            //    GrdRejection[2, 4] = "Item Code ";
            //    GrdRejection[2, 5] = "Item Name";
            //    GrdRejection[2, 6] = "CustomerPartNo";
            //    GrdRejection[2, 7] = "Rejected Qty";

            //    GrdRejection[2, 8] = " ";
            //    GrdRejection[2, 9] = "Machine Code";
            //    GrdRejection[2, 10] = "Machine Name";
            //    GrdRejection[2, 11] = "Rejected Qty";
            //    int a = 0, b = 0, c = 0;


            //    if (CmbRType.Text == "Month Wise")
            //    {
            //        Dt = BL.TopRejection("Reason", CmbMonth.Text, TxtYear.Text, DtAllocate, DtData1);
            //    }
            //    else
            //    {
            //        Dt = BL.TopRejection("Reasondatewise", txtFromDate.Text, TxtToDate.Text, DtAllocate, DtData1);
            //    }
            //    a = Dt.Tables[0].Rows.Count;
            //    b = Dt.Tables[1].Rows.Count;
            //    c = Dt.Tables[2].Rows.Count;

            //    if (a > b)
            //    {
            //        if (a > c)
            //        {
            //            GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[0].Rows.Count + 2;
            //        }
            //        else
            //        {
            //            GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
            //        }
            //    }
            //    else
            //    {
            //        if (b > c)
            //        {
            //            GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[1].Rows.Count + 2;
            //        }
            //        else
            //        {
            //            GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
            //        }
            //    }
            //    for (int i = 0; i < GrdRejection.Cols; i++)
            //    {
            //        GrdRejection.AllowMerging = AllowMergingEnum.FixedOnly;
            //        GrdRejection[0, i] = SW.strCompanyName;
            //        GrdRejection[1, i] = "Top Rejection    "+CmbMonth.Text + " - " + SW.SWDateNow().ToString("yy");

            //    }
            //    if (Dt.Tables[0].Rows.Count > 0)
            //    {
            //        for (int y = 0; y < Dt.Tables[0].Rows.Count; y++)
            //        {
                       
                       
            //            GrdRejection[y + 3, 0] = Dt.Tables[0].Rows[y]["ReasonCode"].ToString();
            //            GrdRejection[y + 3, 1] = Dt.Tables[0].Rows[y]["ReasonName"].ToString();
            //            GrdRejection[y + 3, 2] = Math.Round(Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString()), 0);
            //            total = total + Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString());
            //        }

            //        GrdRejection[GrdRejection.Rows - 1, 1] = "TOTAL";
            //        GrdRejection[GrdRejection.Rows - 1, 2] = Math.Round(Convert.ToDouble(total.ToString()),0);
            //    }

             
                
            //    //if (Dt.Tables[1].Rows.Count > 0)
            //    //{
            //    //    for (int y = 0; y < Dt.Tables[1].Rows.Count; y++)
            //    //    {


            //    //        GrdRejection[y + 3, 4] = Dt.Tables[1].Rows[y]["OpCode"].ToString();
            //    //        GrdRejection[y + 3, 5] = Dt.Tables[1].Rows[y]["OperationName"].ToString();
            //    //        GrdRejection[y + 3, 6] = Math.Round(Convert.ToDouble(Dt.Tables[1].Rows[y]["RejQty"].ToString()),0);
            //    //        if (Dt.Tables[1].Rows[y]["RejQty"].ToString() =="")
            //    //        {
            //    //            Dt.Tables[1].Rows[y]["RejQty"] = 0;
            //    //        }
            //    //        total1 = total1 + Convert.ToDouble(Dt.Tables[1].Rows[y]["RejQty"].ToString());
                        
            //    //    }
                  
            //    //    GrdRejection[GrdRejection.Rows - 1, 4] = "TOTAL";
            //    //    GrdRejection[GrdRejection.Rows - 1, 6] = Math.Round(Convert.ToDouble(total1.ToString()),0);
            //    //}
            //    if (Dt.Tables[2].Rows.Count > 0)
            //    {
            //        for (int y = 0; y < Dt.Tables[2].Rows.Count; y++)
            //        {

            //            GrdRejection[y + 3, 4] = Dt.Tables[2].Rows[y]["ItemCode"].ToString();
            //            GrdRejection[y + 3, 5] = Dt.Tables[2].Rows[y]["ItemName"].ToString();
            //            GrdRejection[y + 3, 6] = Dt.Tables[2].Rows[y]["CustomerPartNo"].ToString();
            //            GrdRejection[y + 3, 7] = Math.Round(Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString()),0);
            //            total2 = total2 + Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString());
            //        }

            //        GrdRejection[GrdRejection.Rows - 1, 4] = "TOTAL";
            //        GrdRejection[GrdRejection.Rows - 1, 7] = Math.Round(Convert.ToDouble(total2.ToString()),0);
            //    }

            //    if (Dt.Tables[3].Rows.Count > 0)
            //    {
            //        for (int y = 0; y < Dt.Tables[3].Rows.Count; y++)
            //        {

            //            GrdRejection[y + 3, 9] = Dt.Tables[3].Rows[y]["machinecode"].ToString();
            //            GrdRejection[y + 3, 10] = Dt.Tables[3].Rows[y]["MachineName"].ToString();
            //            GrdRejection[y + 3, 11] = Math.Round(Convert.ToDouble(Dt.Tables[3].Rows[y]["RejQty"].ToString()), 0);
            //            total1 = total1 + Convert.ToDouble(Dt.Tables[3].Rows[y]["RejQty"].ToString());
            //        }

            //        GrdRejection[GrdRejection.Rows - 1, 8] = "TOTAL";
            //        GrdRejection[GrdRejection.Rows - 1, 11] = Math.Round(Convert.ToDouble(total1.ToString()), 0);
            //    }


            //    GrdRejection.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            //    GrdRejection.set_MergeRow(0, true);
            //    GrdRejection.set_MergeRow(1, true);
            //    GrdRejection.set_MergeRow(2, true);
            //    GrdRejection.set_MergeCol(7, true);
            //    GrdRejection.set_MergeCol(3, true);
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 0, GrdRejection.Rows - 2, 2, Color.LawnGreen);
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 4, GrdRejection.Rows - 2, 7, Color.OliveDrab);
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 9, GrdRejection.Rows - 2, 11, Color.PapayaWhip);
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.Maroon);
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold,  GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, true);
               
            //    GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor,  GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.White);
            //    GrdRejection.AutoSizeCols();
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            GrdRejection.Rows = 1;
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRejection.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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
                CmbMonth.Visible = true;
                LblYear.Visible = true;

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
                CmbMonth.Visible = false;
                LblYear.Visible = false;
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

        private void ChktypeAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChktypeAll.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++)
                {
                    ChkProductList.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++)
                {
                    ChkProductList.SetItemChecked(i, false);
                }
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

        private void LoadReport()
        {
            this.GrdRejection.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataSet Dt = new DataSet();
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            Double total = 0.00;
            Double total1 = 0.00;
            Double total2 = 0.00;

            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdRejection.Styles.Add("ColumnColor5");
            cc3.BackColor = Color.PapayaWhip;

            GrdRejection.Cols = 12;
            GrdRejection.Rows = 3;
            GrdRejection.FixedRows = 3;
            GrdRejection.FixedCols = 0;


            DataTable DtData = new DataTable();
            DataRow DRow = null;
            DataTable DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("Inspection", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["Inspection"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }


            DataTable DtData1 = new DataTable();
            DataRow DRow1 = null;
            DataTable DtAllocate1 = new DataTable();
            DtData1.Columns.Add(new DataColumn("RejType", typeof(String)));

            for (int i = 0; i < ChkListRejType.Items.Count; i++)
            {
                if (ChkListRejType.GetItemChecked(i))
                {
                    string str1 = (string)ChkListRejType.Items[i];
                    DRow1 = DtData1.NewRow();
                    DRow1["RejType"] = str1;
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                else
                {
                    string str1 = (string)ChkListRejType.Items[i];
                }
            }


            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, GrdRejection.Rows - 3, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

            GrdRejection[2, 0] = "Reason Code";
            GrdRejection[2, 1] = "Reason Name";
            GrdRejection[2, 2] = "Rejected Qty";
            GrdRejection[2, 3] = " ";
            //GrdRejection[2, 4] = "Process Code ";
            //GrdRejection[2, 5] = "Process Name";
            //GrdRejection[2, 6] = "Rejected Qty";
            //GrdRejection[2, 7] = "";
            GrdRejection[2, 4] = "Item Code ";
            GrdRejection[2, 5] = "Item Name";
            GrdRejection[2, 6] = "CustomerPartNo";
            GrdRejection[2, 7] = "Rejected Qty";

            GrdRejection[2, 8] = " ";
            GrdRejection[2, 9] = "Machine Code";
            GrdRejection[2, 10] = "Machine Name";
            GrdRejection[2, 11] = "Rejected Qty";
            int a = 0, b = 0, c = 0;


            if (CmbRType.Text == "Month Wise")
            {
                Dt = BL.TopRejection("Reason", CmbMonth.Text, TxtYear.Text, DtAllocate, DtData1,"");
            }
            else
            {
                Dt = BL.TopRejection("Reasondatewise", txtFromDate.Text, TxtToDate.Text, DtAllocate, DtData1,"");
            }
            a = Dt.Tables[0].Rows.Count;
            b = Dt.Tables[1].Rows.Count;
            c = Dt.Tables[2].Rows.Count;

            if (a > b)
            {
                if (a > c)
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[0].Rows.Count + 2;
                }
                else
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
                }
            }
            else
            {
                if (b > c)
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[1].Rows.Count + 2;
                }
                else
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
                }
            }
            for (int i = 0; i < GrdRejection.Cols; i++)
            {
                GrdRejection.AllowMerging = AllowMergingEnum.FixedOnly;
                GrdRejection[0, i] = SW.strCompanyName;
                GrdRejection[1, i] = "Top Rejection    " + CmbMonth.Text + " - " + SW.SWDateNow().ToString("yy");

            }
            if (Dt.Tables[0].Rows.Count > 0)
            {
                for (int y = 0; y < Dt.Tables[0].Rows.Count; y++)
                {


                    GrdRejection[y + 3, 0] = Dt.Tables[0].Rows[y]["ReasonCode"].ToString();
                    GrdRejection[y + 3, 1] = Dt.Tables[0].Rows[y]["ReasonName"].ToString();
                    GrdRejection[y + 3, 2] = Math.Round(Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString()), 0);
                    total = total + Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 1] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 2] = Math.Round(Convert.ToDouble(total.ToString()), 0);
            }



            //if (Dt.Tables[1].Rows.Count > 0)
            //{
            //    for (int y = 0; y < Dt.Tables[1].Rows.Count; y++)
            //    {


            //        GrdRejection[y + 3, 4] = Dt.Tables[1].Rows[y]["OpCode"].ToString();
            //        GrdRejection[y + 3, 5] = Dt.Tables[1].Rows[y]["OperationName"].ToString();
            //        GrdRejection[y + 3, 6] = Math.Round(Convert.ToDouble(Dt.Tables[1].Rows[y]["RejQty"].ToString()),0);
            //        if (Dt.Tables[1].Rows[y]["RejQty"].ToString() =="")
            //        {
            //            Dt.Tables[1].Rows[y]["RejQty"] = 0;
            //        }
            //        total1 = total1 + Convert.ToDouble(Dt.Tables[1].Rows[y]["RejQty"].ToString());

            //    }

            //    GrdRejection[GrdRejection.Rows - 1, 4] = "TOTAL";
            //    GrdRejection[GrdRejection.Rows - 1, 6] = Math.Round(Convert.ToDouble(total1.ToString()),0);
            //}
            if (Dt.Tables[2].Rows.Count > 0)
            {
                for (int y = 0; y < Dt.Tables[2].Rows.Count; y++)
                {

                    GrdRejection[y + 3, 4] = Dt.Tables[2].Rows[y]["ItemCode"].ToString();
                    GrdRejection[y + 3, 5] = Dt.Tables[2].Rows[y]["ItemName"].ToString();
                    GrdRejection[y + 3, 6] = Dt.Tables[2].Rows[y]["CustomerPartNo"].ToString();
                    GrdRejection[y + 3, 7] = Math.Round(Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString()), 0);
                    total2 = total2 + Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 4] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 7] = Math.Round(Convert.ToDouble(total2.ToString()), 0);
            }

            if (Dt.Tables[3].Rows.Count > 0)
            {
                for (int y = 0; y < Dt.Tables[3].Rows.Count; y++)
                {

                    GrdRejection[y + 3, 9] = Dt.Tables[3].Rows[y]["machinecode"].ToString();
                    GrdRejection[y + 3, 10] = Dt.Tables[3].Rows[y]["MachineName"].ToString();
                    GrdRejection[y + 3, 11] = Math.Round(Convert.ToDouble(Dt.Tables[3].Rows[y]["RejQty"].ToString()), 0);
                    total1 = total1 + Convert.ToDouble(Dt.Tables[3].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 8] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 11] = Math.Round(Convert.ToDouble(total1.ToString()), 0);
            }


            GrdRejection.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GrdRejection.set_MergeRow(0, true);
            GrdRejection.set_MergeRow(1, true);
            GrdRejection.set_MergeRow(2, true);
            GrdRejection.set_MergeCol(7, true);
            GrdRejection.set_MergeCol(3, true);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 0, GrdRejection.Rows - 2, 2, Color.LawnGreen);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 4, GrdRejection.Rows - 2, 7, Color.OliveDrab);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 9, GrdRejection.Rows - 2, 11, Color.PapayaWhip);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.Maroon);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, true);

            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.White);
            GrdRejection.AutoSizeCols();
        }

        private void LoadReport1()
        {
            this.GrdRejection.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataSet Dt = new DataSet();
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataSet Dt3 = new DataSet();
            Double total = 0.00;
            Double total1 = 0.00;
            Double total2 = 0.00;

            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdRejection.Styles.Add("ColumnColor5");
            cc3.BackColor = Color.PapayaWhip;

            GrdRejection.Cols = 15;
            GrdRejection.Rows = 3;
            GrdRejection.FixedRows = 3;
            GrdRejection.FixedCols = 0;


            DataTable DtData = new DataTable();
            DataRow DRow = null;
            DataTable DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("Inspection", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["Inspection"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }


            DataTable DtData1 = new DataTable();
            DataRow DRow1 = null;
            DataTable DtAllocate1 = new DataTable();
            DtData1.Columns.Add(new DataColumn("RejType", typeof(String)));

            for (int i = 0; i < ChkListRejType.Items.Count; i++)
            {
                if (ChkListRejType.GetItemChecked(i))
                {
                    string str1 = (string)ChkListRejType.Items[i];
                    DRow1 = DtData1.NewRow();
                    DRow1["RejType"] = str1;
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                else
                {
                    string str1 = (string)ChkListRejType.Items[i];
                }
            }


            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, GrdRejection.Rows - 3, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

            GrdRejection[2, 0] = "Reason Code";
            GrdRejection[2, 1] = "Reason Name";
            GrdRejection[2, 2] = "Rejected Qty";
            GrdRejection[2, 3] = " ";
           
            GrdRejection[2, 4] = "Item Code";
            GrdRejection[2, 5] = "Item Name";
            GrdRejection[2, 6] = "CustomerPartNo";
            GrdRejection[2, 7] = "Rejected Qty";

            GrdRejection[2, 8] = " ";
            GrdRejection[2, 9] = "Item Code";
            GrdRejection[2, 10] = "Item Name";
            GrdRejection[2, 11] = "Reason Code";
            GrdRejection[2, 12] = "Reason Name";
            GrdRejection[2, 13] = "Rejected Qty";
            int a = 0, b = 0, c = 0;


            if (CmbRType.Text == "Month Wise")
            {
                Dt = BL.TopRejection("MachineWiseReason", CmbMonth.Text, TxtYear.Text, DtAllocate, DtData1,"");
                Dt3 = BL.TopRejection("MachineWise", CmbMonth.Text, TxtYear.Text, DtAllocate, DtData1, Machine);
            }
            else
            {
                Dt = BL.TopRejection("Reasondatewise", txtFromDate.Text, TxtToDate.Text, DtAllocate, DtData1,"");
                Dt3 = BL.TopRejection("MachineWise", txtFromDate.Text, TxtToDate.Text, DtAllocate, DtData1, Machine);
            }
            a = Dt.Tables[0].Rows.Count;
            b = Dt.Tables[1].Rows.Count;
            c = Dt.Tables[2].Rows.Count;

            if (a > b)
            {
                if (a > c)
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[0].Rows.Count + 2;
                }
                else
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
                }
            }
            else
            {
                if (b > c)
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[1].Rows.Count + 2;
                }
                else
                {
                    GrdRejection.Rows = GrdRejection.Rows + Dt.Tables[2].Rows.Count + 2;
                }
            }
            for (int i = 0; i < GrdRejection.Cols; i++)
            {
                GrdRejection.AllowMerging = AllowMergingEnum.FixedOnly;
                GrdRejection[0, i] = SW.strCompanyName;
                GrdRejection[1, i] = "Top Rejection    " + CmbMonth.Text + " - " + SW.SWDateNow().ToString("yy");

            }
            if (Dt.Tables[0].Rows.Count > 0)
            {
                for (int y = 0; y < Dt.Tables[0].Rows.Count; y++)
                {


                    GrdRejection[y + 3, 0] = Dt.Tables[0].Rows[y]["ReasonCode"].ToString();
                    GrdRejection[y + 3, 1] = Dt.Tables[0].Rows[y]["ReasonName"].ToString();
                    GrdRejection[y + 3, 2] = Math.Round(Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString()), 0);
                    total = total + Convert.ToDouble(Dt.Tables[0].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 1] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 2] = Math.Round(Convert.ToDouble(total.ToString()), 0);
            }


            if (Dt.Tables[2].Rows.Count > 0)
            {
                for (int y = 0; y < Dt.Tables[2].Rows.Count; y++)
                {

                    GrdRejection[y + 3, 4] = Dt.Tables[2].Rows[y]["ItemCode"].ToString();
                    GrdRejection[y + 3, 5] = Dt.Tables[2].Rows[y]["ItemName"].ToString();
                    GrdRejection[y + 3, 6] = Dt.Tables[2].Rows[y]["CustomerPartNo"].ToString();
                    GrdRejection[y + 3, 7] = Math.Round(Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString()), 0);
                    total2 = total2 + Convert.ToDouble(Dt.Tables[2].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 4] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 7] = Math.Round(Convert.ToDouble(total2.ToString()), 0);
            }

            if (Dt3.Tables[0].Rows.Count > 0)
            {
                for (int y = 0; y < Dt3.Tables[0].Rows.Count; y++)
                {

                    GrdRejection[y + 3, 9] = Dt3.Tables[0].Rows[y]["PartNo"].ToString();
                    GrdRejection[y + 3, 10] = Dt3.Tables[0].Rows[y]["itemname"].ToString();
                    GrdRejection[y + 3, 11] = Dt3.Tables[0].Rows[y]["ReasonCode"].ToString();
                    GrdRejection[y + 3, 12] = Dt3.Tables[0].Rows[y]["ReasonName"].ToString();
                    GrdRejection[y + 3, 13] = Math.Round(Convert.ToDouble(Dt3.Tables[0].Rows[y]["RejQty"].ToString()), 0);
                    total1 = total1 + Convert.ToDouble(Dt3.Tables[0].Rows[y]["RejQty"].ToString());
                }

                GrdRejection[GrdRejection.Rows - 1, 8] = "TOTAL";
                GrdRejection[GrdRejection.Rows - 1, 13] = Math.Round(Convert.ToDouble(total1.ToString()), 0);
            }


            GrdRejection.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GrdRejection.set_MergeRow(0, true);
            GrdRejection.set_MergeRow(1, true);
            GrdRejection.set_MergeRow(2, true);
            GrdRejection.set_MergeCol(7, true);
            GrdRejection.set_MergeCol(3, true);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 0, GrdRejection.Rows - 2, 2, Color.LawnGreen);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 4, GrdRejection.Rows - 2, 7, Color.OliveDrab);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 9, GrdRejection.Rows - 2, 13, Color.PapayaWhip);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.Maroon);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, true);

            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.White);
            GrdRejection.AutoSizeCols();
        }

        private void GrdRejection_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdRejection.ColSel == 9)
            {
                if(e.KeyValue == (char)Keys.Enter)
                {
                    int Rowcount = GrdRejection.Row;
                    Machine = Convert.ToString(GrdRejection[Rowcount, 9]);
                    LoadReport1();
                }
                else if (e.KeyValue == (char)Keys.Back)
                {
                    LoadReport();
                }
               
            }
            else if(e.KeyValue == (char)Keys.Back)
            {
                LoadReport();
            }
        }
    }
}
