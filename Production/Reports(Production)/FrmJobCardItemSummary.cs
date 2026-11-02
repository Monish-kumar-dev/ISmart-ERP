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
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmJobCardItemSummary : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        String S;
        public FrmJobCardItemSummary()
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
                    GrdAnne12.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
                        if (cmbType.Text == "Ason Date")
                        {
                            if (TxtItemName.Text != "")
                            {
                                SW.SWComSearch("select distinct A.JobCardNo,B.JobCardDate from ViwJCItemWise A, Tbl_JobCard B where  A.JobCardNo=B.JobCardNo And A.Flag='Summary'  and A.ItemCode='" + TxtItemCode.Text + "'", "JobCard", "A.JobCardNo", "B.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct A.JobCardNo,B.JobCardDate from ViwJCItemWise A, Tbl_JobCard B where  A.JobCardNo=B.JobCardNo And A.Flag='Summary' ", "JobCard", "A.JobCardNo", "B.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "Item":
                        if (cmbType.Text != "")
                        {
                            if (cmbType.Text == "Ason Date")
                            {
                                if (TxtJobCardNo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.ItemCode,b.Itemname from ViwJCItemWise a ,Tbl_ItemHd b where  a.ItemCode=b.ItemCode And A.Flag='Summary' and a.JobCardNo='" + TxtJobCardNo.Text + "'", "Item", "a.ItemCode", "b.Itemname", this, "where", "Item code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    SW.SWComSearch("select distinct a.ItemCode,b.Itemname from ViwJCItemWise a ,Tbl_ItemHd b where  a.ItemCode=b.ItemCode and  A.Flag='Summary'", "Item", "a.ItemCode", "b.Itemname", this, "where", "Item code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from  Tbl_PartStockTrans a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and b.MainGroup='FG' and a.LocationCode='" + TxtLocationCode.Text + "'and a.TransDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                        }
                        else
                        {
                            MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                        }
                         break;
                    case "LocationCode":
                         if (cmbType.Text != "")
                         {
                             if (cmbType.Text == "Date Wise")
                             {
                                 SW.SWComSearch("select distinct a.LocationCode,b.LocationName from Tbl_PartStockTrans a,Tbl_Location b where a.LocationCode=b.LocationCode", "LocationCode", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                         else
                         {
                             MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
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
                        TxtItemName.Text = FrmView.ListSubVar;
                       // TxtJobCardNo.Text = FrmView.listvar;
                        break;
                    case "LocationCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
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
        private void LoadReport()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    DataTable dtLoad = new DataTable();
                    dt = BL.JobCardProductionDateWise(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, "BtnProcess");
                    //GrdAnne12.Cols.Count = 5;
                    //GrdAnne12.Rows.Count = 1;


                    if (dt.Rows.Count > 0)
                    {

                        //GrdAnne12.AllowDragging = AllowDraggingEnum.Columns;
                        //GrdAnne12.AllowFreezing = AllowFreezingEnum.Both;
                        //GrdAnne12.AutoSizeCols();
                        //GrdAnne12[0, 0] = "SL No";
                        //GrdAnne12[0, 1] = "Item Code";
                        //GrdAnne12[0, 2] = "Item Name";
                        //GrdAnne12[0, 3] = "Customer Part No";
                        //GrdAnne12[0, 4] = "Quantity";
                        //GrdAnne12.AllowMerging = AllowMergingEnum.RestrictCols;
                        //GrdAnne12.AllowDragging = AllowDraggingEnum.Both;
                        //GrdAnne12.AllowFreezing = AllowFreezingEnum.Both;
                        //GrdAnne12.Rows[0].AllowMerging = true;
                        //GrdAnne12.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        //GrdAnne12.Rows[1].AllowMerging = true;
                        //GrdAnne12.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        //int Row1 = dt.Rows.Count;
                        //for (int i = 0; i < Row1; i++)
                        //{
                        //    GrdAnne12.Cols.Add();
                        //    GrdAnne12[0, i + 5] = SW.strCompanyName.ToUpper();
                        //    GrdAnne12[1, i + 5] = dt.Rows[i]["OperationName"].ToString();
                        //}
                       // dt.Rows[0][4].ToString();
                    
                        GrdAnne12.DataSource = dt;
                        int indexOld = 4;
                        int indexNew = dt.Columns.Count;
                        GrdAnne12.Cols.Move(indexOld, indexNew);
               
                        //SetColumns("Four;GrdAnne12.Cols.Count-1");
                        //for (int i = 4; i < dt.Rows.Count; i++)
                        //{
                        //      GrdAnne12[i - 2, GrdAnne12.Cols.Count - 1]= 
                        //}
                    }

                        //////*** Level One ***//
                        ////int j = 0;
                        ////for (int i = 0; i < dt.Rows.Count; i++)
                        ////{


                        ////    if (dt.Rows.Count > 0)
                        ////    {

                        ////        GrdAnne12.Rows.Count = GrdAnne12.Rows.Count + 1;
                        ////        GrdAnne12[GrdAnne12.Rows.Count - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        ////        GrdAnne12[GrdAnne12.Rows.Count - 1, 2] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        ////        GrdAnne12[GrdAnne12.Rows.Count - 1, 3] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        ////        GrdAnne12[GrdAnne12.Rows.Count - 1, 4] = dt.Rows[i]["Quantity"].ToString();

                        ////    }
                        ////}

                    GrdAnne12.AutoSizeCols();
                    RowHeaderNoComp(GrdAnne12);
                        //j++;
                    //}
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void SetColumns(string cols)
        {
            // rearrange columns
            int indexNew = GrdAnne12.Cols.Fixed;
            foreach (string Total in cols.Split(';'))
            {
                int indexOld = GrdAnne12.Cols[Total].Index;
                GrdAnne12.Cols.Move(indexOld, indexNew);
                indexNew++;
            }

            // get rid of columns we don't want
            GrdAnne12.Cols.Count = indexNew;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdAnne12.DataSource = null;
                if (cmbType.Text != "")
                {
                    if (cmbType.Text == "Ason Date")
                    {

                        if (TxtItemCode.Text == "" && TxtJobCardNo.Text == "")
                        {
                            GrdAnne12.Rows.Count = 1;

                            this.GrdAnne12.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                            ChainStore1("");
                        }
                        else
                        {
                            GrdAnne12.Rows.Count = 1;

                            this.GrdAnne12.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                            ChainStore("");
                        }
                    }
                    else
                    {
                        LoadReport();
                        GrdAnne12.Subtotal(AggregateEnum.Clear);
                        for (int c = 4; c < GrdAnne12.Cols.Count; c++)
                        {
                            GrdAnne12.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                            GrdAnne12.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                        RowHeaderNoComp(GrdAnne12);
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                }
                GrdAnne12.AllowEditing = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChainStore(string State)
        {
          
             DataSet DS5 = new DataSet();
             DS5 = BL.JobCardProductionItemWise("Column1", TxtJobCardNo.Text,TxtItemCode.Text);
           
            GrdAnne12.Rows.Count = 2;
            GrdAnne12.Rows.Fixed = 2;

            //GrdAnne1.Cols.Count = DS2.Tables[0].Rows.Count + 12;
            GrdAnne12.Cols.Count = 6;
            for (int u = 0; u < 6; u++)
            {
                GrdAnne12[0, u] = SW.strCompanyName.ToUpper();               
            }
            GrdAnne12[1, 0] = "SI.No";
            GrdAnne12[1, 1] = "JobCard No";
            GrdAnne12[1, 2] = "Item Code";
            GrdAnne12[1, 3] = "Customer Partno";
            GrdAnne12[1, 4] = "Item Name";
            GrdAnne12[1, 5] = "JobCard Qty";
            // allow merging (that's the whole point)

            //set merging, dragging and freezing permissions
            GrdAnne12.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdAnne12.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne12.AllowFreezing = AllowFreezingEnum.Both;
            GrdAnne12.Rows[0].AllowMerging = true;
            GrdAnne12.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne12.Rows[1].AllowMerging = true;
            GrdAnne12.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            int Row1 = DS5.Tables[0].Rows.Count;
            for (int i = 0; i < Row1; i++)
            {
                GrdAnne12.Cols.Add();
                GrdAnne12[0, i+6] = SW.strCompanyName.ToUpper();
                GrdAnne12[1, i+6] = DS5.Tables[0].Rows[i]["OperationName"].ToString();
            }
           


            DataTable dtf = new DataTable();
            DataTable D = DS5.Tables[2];

            for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
            {
                GrdAnne12.Rows.Add();
                GrdAnne12[z + 2, 0] = z+1;
                GrdAnne12[z + 2, 1] = DS5.Tables[1].Rows[z]["JobCardNo"].ToString();
                GrdAnne12[z + 2, 2] = DS5.Tables[1].Rows[z]["ItemCode"].ToString();
                GrdAnne12[z + 2, 3] = DS5.Tables[1].Rows[z]["CustomerPartNo"].ToString();
                GrdAnne12[z + 2, 4] = DS5.Tables[1].Rows[z]["ItemName"].ToString();
                GrdAnne12[z + 2, 5] = DS5.Tables[1].Rows[z]["Quantity"].ToString();

                for (int j = 6; j < GrdAnne12.Cols.Count; j++)
                {
                    string a = DS5.Tables[0].Rows[j - 6]["RetItemCode"].ToString();

                    var Results = from Row in D.AsEnumerable()
                                  where Row.Field<string>("RetItemCode") == a.ToString() && Row.Field<string>("JobCardNo")==Convert.ToString(GrdAnne12[z + 2, 1])
                                  select Row;
                    if (Results.Any())
                    {
                        dtf = Results.CopyToDataTable();
                    }
                    if (dtf.Rows.Count > 0)
                    {
                        GrdAnne12[z + 2, j] = dtf.Rows[0]["Quantity"].ToString();
                        dtf.Rows.Clear();
                    }
                    else
                    {
                        GrdAnne12[z + 2, j] = "0.00";
                    }
                }
            }

            GrdAnne12.AutoSizeCols();

          
        }

        private void ChainStore1(string State)
        {

            DataSet DS5 = new DataSet();
            DS5 = BL.JobCardProductionItemWise("Column1", TxtJobCardNo.Text, TxtItemCode.Text);

            GrdAnne12.Rows.Count = 3;
            GrdAnne12.Rows.Fixed = 3;

            //GrdAnne1.Cols.Count = DS2.Tables[0].Rows.Count + 12;
            GrdAnne12.Cols.Count = 6;
            for (int u = 0; u < 6; u++)
            {
                GrdAnne12[0, u] = SW.strCompanyName.ToUpper();
            }
            GrdAnne12[1, 0] = "SI.No";
            GrdAnne12[1, 1] = "JobCard No";
            GrdAnne12[1, 2] = "Item Code";
            GrdAnne12[1, 3] = "Customer Partno";
            GrdAnne12[1, 4] = "Item Name";
            GrdAnne12[1, 5] = "JobCard Qty";
            // allow merging (that's the whole point)

            //set merging, dragging and freezing permissions
            GrdAnne12.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdAnne12.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne12.AllowFreezing = AllowFreezingEnum.Both;
            GrdAnne12.Rows[0].AllowMerging = true;
            GrdAnne12.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne12.Rows[1].AllowMerging = true;
            GrdAnne12.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            DataTable df = new DataTable();
            int k=0;
            int Row1 = DS5.Tables[0].Rows.Count;
            for (int i = 0; i < Row1; i++)
            {
                GrdAnne12.Cols.Add();
                GrdAnne12[0, i + 6] = SW.strCompanyName.ToUpper();
                GrdAnne12[1, i + 6] = DS5.Tables[0].Rows[i]["OpNo"].ToString();
                GrdAnne12[2, i + 6] = DS5.Tables[0].Rows[i]["OperationName"].ToString();
            }




            DataTable D = DS5.Tables[2];

            for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
            {
                GrdAnne12.Rows.Add();
                GrdAnne12[z + 3, 0] = z + 1;
                GrdAnne12[z + 3, 1] = DS5.Tables[1].Rows[z]["JobCardNo"].ToString();
                GrdAnne12[z + 3, 2] = DS5.Tables[1].Rows[z]["ItemCode"].ToString();
                GrdAnne12[z + 3, 3] = DS5.Tables[1].Rows[z]["CustomerPartNo"].ToString();
                GrdAnne12[z + 3, 4] = DS5.Tables[1].Rows[z]["ItemName"].ToString();
                GrdAnne12[z + 3, 5] = DS5.Tables[1].Rows[z]["Quantity"].ToString();

                for (int j = 6; j < GrdAnne12.Cols.Count; j++)
                {
                    //string a = DS5.Tables[3].Rows[j - 5]["OpNo"].ToString();

                    var Results = from Row in D.AsEnumerable()
                                  where Row.Field<decimal>("OpNo") == Convert.ToDecimal(GrdAnne12[1,j].ToString()) && Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne12[z + 3, 1]) && Row.Field<string>("OperationName") == Convert.ToString(GrdAnne12[2,j]) 
                                  select Row;
                    DataTable dtf = new DataTable();
                    if (Results.Any())
                    {
                        dtf = Results.CopyToDataTable();
                    }
                    if (dtf.Rows.Count > 0)
                    {
                        GrdAnne12[z + 3, j] = dtf.Rows[0]["Quantity"].ToString();
                        //  dtf.Rows.Clear();
                    }
                    else
                    {
                        GrdAnne12[z + 3, j] = "0.00";
                    }
                }
            }

            GrdAnne12.AutoSizeCols();

        }
    
      
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //CmbJC.SelectedIndex = -1;
            //CmbCategory.SelectedIndex = -1;
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtJobCardNo.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
           // GrdAnne12.Rows.Count = 1;
            GrdAnne12.DataSource = null;
            cmbType.SelectedIndex = -1;        
            this.GrdAnne12.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            //if (TxtLocationCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            //}
            SW.AccyearValidation(TxtFrom, TxtTo, DTP1, DTP2);
            cmbType.Text = "Date Wise";
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdAnne12.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdAnne12.PrintGrid("Subtotals",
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
                cmbType.Text = "Date Wise";
               // SW.SWFormColor(this);
                SW.AccyearValidation(TxtFrom, TxtTo, DTP1, DTP2);
               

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
                if (cmbType.Text != "")
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                }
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
                if (cmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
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
                if (cmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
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
                if (cmbType.Text != "")
                {
                    if (cmbType.Text == "Date Wise")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                        FrmV.Show(this);
                    }
                  
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);

                }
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
                if (cmbType.Text != "")
                {
                    if (cmbType.Text == "Date Wise")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);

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
                if (cmbType.Text != "")
                {
                    if (cmbType.Text == "Date Wise")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                                FrmV.Show(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                            TxtFrom.Text = "";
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                            TxtTo.Text = "";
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAnne12_Click(object sender, EventArgs e)
        {

        }

        private void cmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbType.Text != "")
            {
                if (cmbType.Text == "Ason Date")
                {
                    TxtFrom.Visible = false;
                    DTP1.Visible = false;
                    LblFrom.Visible = false;
                    LblSDate.Visible = false;
                    TxtTo.Visible = false;
                    DTP2.Visible = false;
                    LblTo.Visible = false;
                    label3.Visible = false;
                    TxtLocationCode.Visible = false;
                    TxtLocationName.Visible = false;
                }
                else
                {
                    TxtFrom.Visible = true;
                    DTP1.Visible = true;
                    LblFrom.Visible = true;
                    LblSDate.Visible = true;
                    TxtTo.Visible = true;
                    DTP2.Visible = true;
                    LblTo.Visible = true;
                    label3.Visible = true;
                    TxtLocationCode.Visible = true;
                    TxtLocationName.Visible = true;
                }
            }
            else
            {
                MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbType.Text != "")
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);

                }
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
                if (cmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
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
                if (cmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWiseSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
