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
    public partial class FrmJobCardItemWise : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        String S;
        public FrmJobCardItemWise()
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
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "JobCard":

                        string str1 = "select distinct A.JobCardNo,B.JobCardDate from ViwJCItemWise A, ViwJobCard B where  A.JobCardNo=B.SubAssJobCardNo ";

                        if (TxtItemCode.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                          }
                        if (TxtLocationCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                        SW.SWComSearch(str1, "JobCard", "A.JobCardNo", "B.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");  
                        break;

                    case "Item":
                        string str2 = "select distinct a.ItemCode,B.ItemName,B.CustomerPartNo from ViwJCItemWise a ,Tbl_ItemHd b where  a.ItemCode=b.ItemCode  ";
                        if (TxtJobCardNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "A.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "Item", "a.ItemCode", "b.Itemname", this, "where", "Item code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                if (TxtItemCode.Text == "" && TxtJobCardNo.Text == "")
                {
                    GrdAnne1.Rows.Count = 1;

                    this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    ChainStore1("");
                }
                else
                {
                    GrdAnne1.Rows.Count = 1;

                    this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    ChainStore("");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChainStore1(string State)
        {

            DataSet DS5 = new DataSet();
            DS5 = BL.JobCardProductionItemWise("Column", TxtJobCardNo.Text, TxtItemCode.Text);

            GrdAnne1.Rows.Count = 3;
            GrdAnne1.Rows.Fixed = 3;

            //GrdAnne1.Cols.Count = DS2.Tables[0].Rows.Count + 12;
            GrdAnne1.Cols.Count = 6;
            for (int u = 0; u < 6; u++)
            {
                GrdAnne1[0, u] = SW.strCompanyName.ToUpper();
            }
            GrdAnne1[1, 0] = "SI.No";
            GrdAnne1[1, 1] = "JobCard No";
            GrdAnne1[1, 2] = "Item Code";
            GrdAnne1[1, 3] = "Customer Partno";
            GrdAnne1[1, 4] = "Item Name";
            GrdAnne1[1, 5] = "JobCard Qty";
            // allow merging (that's the whole point)

            //set merging, dragging and freezing permissions
            GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;
            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[1].AllowMerging = true;
            GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            DataTable df = new DataTable();
            int k = 0;
            int Row1 = DS5.Tables[0].Rows.Count;
            for (int i = 0; i < Row1; i++)
            {
                GrdAnne1.Cols.Add();
                GrdAnne1[0, i + 6] = SW.strCompanyName.ToUpper();
                GrdAnne1[1, i + 6] = DS5.Tables[0].Rows[i]["OpNo"].ToString();
                GrdAnne1[2, i + 6] = DS5.Tables[0].Rows[i]["OperationName"].ToString();
            }
            GrdAnne1.Cols.Count += 2;
            GrdAnne1[0, GrdAnne1.Cols.Count - 2] = SW.strCompanyName.ToUpper();
            GrdAnne1[1, GrdAnne1.Cols.Count - 2] = "Final Stock";
            GrdAnne1[1, GrdAnne1.Cols.Count - 1] = "Return To Store";




            DataTable D = DS5.Tables[2];
            DataTable D3 = DS5.Tables[3];
            DataTable D4 = DS5.Tables[4];

            for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
            {
                GrdAnne1.Rows.Add();
                GrdAnne1[z + 3, 0] = z + 1;
                GrdAnne1[z + 3, 1] = DS5.Tables[1].Rows[z]["JobCardNo"].ToString();
                GrdAnne1[z + 3, 2] = DS5.Tables[1].Rows[z]["ItemCode"].ToString();
                GrdAnne1[z + 3, 3] = DS5.Tables[1].Rows[z]["CustomerPartNo"].ToString();
                GrdAnne1[z + 3, 4] = DS5.Tables[1].Rows[z]["ItemName"].ToString();
                GrdAnne1[z + 2, 5] = DS5.Tables[1].Rows[z]["JobQty"].ToString();
                for (int j = 6; j < GrdAnne1.Cols.Count-2; j++)
                {
                    //string a = DS5.Tables[3].Rows[j - 5]["OpNo"].ToString();

                    var Results = from Row in D.AsEnumerable()
                                  where Row.Field<decimal>("OpNo") == Convert.ToDecimal(GrdAnne1[1, j].ToString()) && Row.Field<string>("JobCardNo")
                   == Convert.ToString(GrdAnne1[z + 3, 1]) && Row.Field<string>("OperationName") == Convert.ToString(GrdAnne1[2, j])
                                  select Row;
                    DataTable dtf = new DataTable();
                    if (Results.Any())
                    {
                        dtf = Results.CopyToDataTable();
                    }
                    if (dtf.Rows.Count > 0)
                    {
                        GrdAnne1[z + 3, j] = dtf.Rows[0]["Quantity"].ToString();
                        //  dtf.Rows.Clear();
                    }
                    else
                    {
                        GrdAnne1[z + 3, j] = "0.00";
                    }
                }
            }
            int Row2 = DS5.Tables[1].Rows.Count;
              if (Row2 > 0)
              {
                  for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
                  {
                      var Results = from Row in D3.AsEnumerable()
                                    where Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 2, 1])
                                select Row;
                  DataTable Found1 = new DataTable();
                  if (Results.Any())
                  {
                      Found1 = Results.CopyToDataTable();
                  }
                  if (Found1.Rows.Count > 0)
                  {
                      
                          //GrdAnne1.Rows.Count += 1;
                          GrdAnne1[z + 2, GrdAnne1.Cols.Count - 2] = Found1.Rows[0]["FinalQuantity"].ToString();
                      
                  }
              }
          
               // GrdAnne1[z + 2, GrdAnne1.Cols.Count - 2] = DS5.Tables[3].Rows[z]["FinalQuantity"].ToString();
            }

              int Row3 = DS5.Tables[1].Rows.Count;
              if (Row3 > 0)
              {
                  for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
                  {
                      var Results = from Row in D4.AsEnumerable()
                                    where Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 2, 1])
                                    select Row;
                      DataTable Found1 = new DataTable();
                      if (Results.Any())
                      {
                          Found1 = Results.CopyToDataTable();
                      }
                      if (Found1.Rows.Count > 0)
                      {

                          GrdAnne1[z + 2, GrdAnne1.Cols.Count - 1] = Found1.Rows[0]["ReturnQuantity"].ToString();

                      }
                  }
              }
        


            GrdAnne1.AutoSizeCols();


        }
        private void ChainStore(string State)
        {
          
             DataSet DS5 = new DataSet();
             DS5 = BL.JobCardProductionItemWise("Column", TxtJobCardNo.Text,TxtItemCode.Text);
           
            GrdAnne1.Rows.Count = 3;
            GrdAnne1.Rows.Fixed = 3;

            //GrdAnne1.Cols.Count = DS2.Tables[0].Rows.Count + 12;
            GrdAnne1.Cols.Count = 6;
            for (int u = 0; u < 6; u++)
            {
                GrdAnne1[0, u] = SW.strCompanyName.ToUpper();               
            }
            GrdAnne1[1, 0] = "SI.No";
            GrdAnne1[1, 1] = "JobCard No";
            GrdAnne1[1, 2] = "Item Code";
            GrdAnne1[1, 3] = "Customer PartNo";
            GrdAnne1[1, 4] = "Item Name";
            GrdAnne1[1, 5] = "JobCard Qty";
            GrdAnne1[2, 0] = "SI.No";
            GrdAnne1[2, 1] = "JobCard No";
            GrdAnne1[2, 2] = "Item Code";
            GrdAnne1[2, 3] = "Customer PartNo";
            GrdAnne1[2, 4] = "Item Name";
            GrdAnne1[2, 5] = "JobCard Qty";
            // allow merging (that's the whole point)

            

            //set merging, dragging and freezing permissions
            GrdAnne1.AllowMerging = AllowMergingEnum.FixedOnly;
            GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;
            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[1].AllowMerging = true;
            GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[2].AllowMerging = true;
            GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            int Row1 = DS5.Tables[0].Rows.Count;
            int row = 0;
            for (int i = 0; i < Row1; i++)
            {
                GrdAnne1.Cols.Add();
                GrdAnne1[0, i + 6 + row] = SW.strCompanyName.ToUpper();
                GrdAnne1[1, i + 6 + row] = DS5.Tables[0].Rows[i]["OperationName"].ToString();
                GrdAnne1[2, i + 6 + row] = "INHOUSE";
                GrdAnne1.Cols.Add();
                row = row + 1;
                GrdAnne1[0, i + 6 + row] = SW.strCompanyName.ToUpper();
                GrdAnne1[1, i + 6 + row] = DS5.Tables[0].Rows[i]["OperationName"].ToString();
                GrdAnne1[2, i + 6 + row] = "SUBCONTRACTOR";
                //row = row + 1;
                
              
                
            }
            GrdAnne1.Cols.Count += 2;
            GrdAnne1[0, GrdAnne1.Cols.Count - 2] = SW.strCompanyName.ToUpper();
            GrdAnne1[1, GrdAnne1.Cols.Count - 2] = "Return To Store";
            GrdAnne1[1, GrdAnne1.Cols.Count - 1] = "Final Stock";
            GrdAnne1[0, GrdAnne1.Cols.Count - 1] = SW.strCompanyName.ToUpper();
            GrdAnne1[2, GrdAnne1.Cols.Count - 2] = "Return To Store";
            GrdAnne1[2, GrdAnne1.Cols.Count - 1] = "Final Stock";


            DataTable dtf = new DataTable();
            DataTable D = DS5.Tables[2];
            DataTable D3 = DS5.Tables[3];
            DataTable D4 = DS5.Tables[4];

            for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
            {
                GrdAnne1.Rows.Add();
                GrdAnne1[z + 3, 0] = z+1;
                GrdAnne1[z + 3, 1] = DS5.Tables[1].Rows[z]["JobCardNo"].ToString();
                GrdAnne1[z + 3, 2] = DS5.Tables[1].Rows[z]["ItemCode"].ToString();
                GrdAnne1[z + 3, 3] = DS5.Tables[1].Rows[z]["CustomerPartNo"].ToString();
                GrdAnne1[z + 3, 4] = DS5.Tables[1].Rows[z]["ItemName"].ToString();
                GrdAnne1[z + 3, 5] = DS5.Tables[1].Rows[z]["JobQty"].ToString();

                row = 6;
                for (int k = 0; k < DS5.Tables[0].Rows.Count; k++)
                {

                    string a = DS5.Tables[0].Rows[k]["RetItemCode"].ToString();
                    for (int j = row; j < row+2; j++)
                    {


                        if ("INHOUSE" == GrdAnne1[2, j])
                        {

                            var Results = from Row in D.AsEnumerable()
                                          where Row.Field<string>("RetItemCode") == a.ToString() && Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 3, 1]) && Row.Field<string>("FLAG") == "INHOUSE"
                                          select Row;
                            if (Results.Any())
                            {
                                dtf = Results.CopyToDataTable();
                            }
                            if (dtf.Rows.Count > 0)
                            {
                                GrdAnne1[z + 3, j] = dtf.Rows[0]["Quantity"].ToString();
                                dtf.Rows.Clear();
                            }
                            else
                            {
                                GrdAnne1[z + 3, j] = "0.00";
                            }
                        }
                        if ("SUBCONTRACTOR" == GrdAnne1[2, j])
                        {
                            var Results1 = from Row in D.AsEnumerable()
                                           where Row.Field<string>("RetItemCode") == a.ToString() && Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 3, 1]) && Row.Field<string>("FLAG") == "SUBCONTRACTOR"
                                           select Row;
                            if (Results1.Any())
                            {
                                dtf = Results1.CopyToDataTable();
                            }
                            if (dtf.Rows.Count > 0)
                            {
                                GrdAnne1[z + 3, j] = dtf.Rows[0]["Quantity"].ToString();
                                dtf.Rows.Clear();
                            }
                            else
                            {
                                GrdAnne1[z + 3, j] = "0.00";
                            }
                        }
                        
                    }
                    row = row + 2;
                }
            }
              int Row2 = DS5.Tables[1].Rows.Count;
              if (Row2 > 0)
              {
                  for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
                  {
                      var Results = from Row in D3.AsEnumerable()
                                    where Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 3, 1])
                                select Row;
                  DataTable Found1 = new DataTable();
                  if (Results.Any())
                  {
                      Found1 = Results.CopyToDataTable();
                  }
                  if (Found1.Rows.Count > 0)
                  {
                      
                          //GrdAnne1.Rows.Count += 1;
                          GrdAnne1[z + 3, GrdAnne1.Cols.Count - 2] = Found1.Rows[0]["FinalQuantity"].ToString();
                      
                  }
              }
          
               // GrdAnne1[z + 2, GrdAnne1.Cols.Count - 2] = DS5.Tables[3].Rows[z]["FinalQuantity"].ToString();
            }

              int Row3 = DS5.Tables[1].Rows.Count;
              if (Row3 > 0)
              {
                  for (int z = 0; z < DS5.Tables[1].Rows.Count; z++)
                  {
                      var Results = from Row in D4.AsEnumerable()
                                    where Row.Field<string>("JobCardNo") == Convert.ToString(GrdAnne1[z + 3, 1])
                                    select Row;
                      DataTable Found1 = new DataTable();
                      if (Results.Any())
                      {
                          Found1 = Results.CopyToDataTable();
                      }
                      if (Found1.Rows.Count > 0)
                      {
                          
                              GrdAnne1[z + 3, GrdAnne1.Cols.Count - 1] = Found1.Rows[0]["ReturnQuantity"].ToString();
                        
                      }
                  }

                  // GrdAnne1[z + 2, GrdAnne1.Cols.Count - 2] = DS5.Tables[3].Rows[z]["FinalQuantity"].ToString();
              }
            //for (int z = 0; z < DS5.Tables[4].Rows.Count; z++)
            //{
            //    GrdAnne1[z + 2, GrdAnne1.Cols.Count - 1] = DS5.Tables[4].Rows[z]["ReturnQuantity"].ToString();
              
            //}


              for (int i = 0; i < GrdAnne1.Cols.Count ; i++)
              {
                  GrdAnne1.Cols[i].AllowMerging = true;
                  GrdAnne1.Cols[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
               }
            GrdAnne1.AutoSizeCols();

          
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
            FrmV.Show(this);
        }

        private void TxtLocationName_Enter(object sender, EventArgs e)
        {

            label2.Visible = true;
        }

        private void TxtLocationName_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JCItemWise");
                FrmV.Show(this);
                e.Handled = true;
            }
        }
    }
}
