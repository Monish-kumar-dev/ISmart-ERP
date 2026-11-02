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
    public partial class FrmTrialBalance : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        public FrmTrialBalance()
        {
            InitializeComponent();
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdTrial);
           //GrdTrial.Rows.Count = 2;
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
              
           }
           BtnProcess.Focus();
           //GrdTrial.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Blue;
          // this.BackColor = Color.FromArgb(191, 219, 255);
           
          
           //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
           //GrdTrial.Rows = 0;
           //GrdTrial.Rows = 5;
           //GrdTrial.FixedRows = 4;
           //GrdTrial.Cols = 14;

           
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdTrial.Cols - 1, "CY MYUTEC ANAND PVT. LTD  " + SW.AccountYear().ToString());
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdTrial.Cols - 1, Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"));
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, GrdTrial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, GrdTrial.Cols - 1, true);
           //GrdTrial.set_MergeRow(0, true);
           //GrdTrial.set_MergeRow(1, true);
           //GrdTrial.set_MergeRow(2, true);
           //GrdTrial.set_MergeRow(3, true);
           ////GrdTrial[2, 0] = "Falls Under";
           ////GrdTrial[2, 1] = "Main Group";
           ////GrdTrial[2, 2] = "Sub Group";
           ////GrdTrial[2, 3] = "Sub Group 1";
           ////GrdTrial[2, 4] = "Account Head";
           ////GrdTrial[2, 5] = "Account Code";
           ////GrdTrial[2, 6] = "Particulars";
           ////GrdTrial[2, 7] = "Opening Balance";
           ////GrdTrial[2, 8] = "Open Type";
           //GrdTrial[2, 9] = "Transactions";
           //GrdTrial[2, 10] = "Transactions";
           ////GrdTrial[2, 11] = "Closing Balance";
           ////GrdTrial[2, 12] = "Closing Type";

           //GrdTrial[3, 0] = "Falls Under";
           //GrdTrial[3, 1] = "Main Group";
           //GrdTrial[3, 2] = "Sub Group";
           //GrdTrial[3, 3] = "Sub Group 1";
           //GrdTrial[3, 4] = "Account Head";
           //GrdTrial[3, 5] = "Account Code";
           //GrdTrial[3, 6] = "Particulars";
           //GrdTrial[3, 7] = "Opening Balance";
           //GrdTrial[3, 8] = "Open Type";
           //GrdTrial[3, 9] = "Debit";
           //GrdTrial[3, 10] = "Credit";
           //GrdTrial[3, 11] = "Closing Balance";
           //GrdTrial[3, 12] = "Closing Type";
           //GrdTrial[3, 13] = "Cr/Dr"; 



         
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd a,Tbl_Location  b where a.LocationCode =b.LocationCode and InvoiceType='Taxable' and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                       
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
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

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdTrial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
            dt = BL.SelectTrialBalance(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"),Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"),TxtAccountYear.Text);
            if (dt.Rows.Count > 0)
            {
                //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                GrdTrial.Rows.Count = 4;
                GrdTrial.Rows.Fixed = 4;
                GrdTrial.Cols.Count = 15;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                GrdTrial.AllowFreezing = AllowFreezingEnum.Both;
                //foreach (Column c in GrdTrial.Cols)
                //{
                //    c.AllowMerging = true;
                //}

                ////GrdTrial.AllowMerging = AllowMergingEnum.Free;
                ////for (int i = 0; i < GrdTrial.Cols.Count; i++)
                ////    GrdTrial.Cols[i].AllowMerging = true;
                ////for (int i = 0; i < GrdTrial.Rows.Fixed; i++)
                ////    GrdTrial.Rows[i].AllowMerging = true;

                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[0, i] = MdlAuto.StrComputerName+" " + SW.AccountYear().ToString();
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");

                GrdTrial[2, 0] = "";
                GrdTrial[2, 10] = "Transactions";
                GrdTrial[2, 11] = "Transactions";

                GrdTrial[3, 0] = "";
                GrdTrial[3, 1] = "Falls Under";
                GrdTrial[3, 2] = "Main Group";
                GrdTrial[3, 3] = "Sub Group";
                GrdTrial[3, 4] = "Sub Group 1";
                GrdTrial[3, 5] = "Account Head";
                GrdTrial[3, 6] = "Account Code";
                GrdTrial[3, 7] = "Particulars";
                GrdTrial[3, 8] = "Opening Balance";
                GrdTrial[3, 9] = "Open Type";
                GrdTrial[3, 10] = "Debit";
                GrdTrial[3, 11] = "Credit";
                GrdTrial[3, 12] = "Closing Balance";
                GrdTrial[3, 13] = "Closing Dr/Cr";
                GrdTrial[3, 14] = "Cr/Dr";

                GrdTrial.Rows[0].AllowMerging = true;
                GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[1].AllowMerging = true;
                GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[2].AllowMerging = true;
                GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                ////GrdTrial.AllowSorting = AllowSortingEnum.None;
                //////GrdTrial.AllowMerging = AllowMergingEnum.Nodes;
                //////c1FlexGrid1.SelectionMode = SelectionModeEnum.Cell;
                GrdTrial.ExtendLastCol = true;
                //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                GrdTrial.Tree.Style = TreeStyleFlags.Simple;
                GrdTrial.Tree.Column = 0;

                // set up grid styles
                ////GrdTrial.Styles.Normal.Border.Style = BorderStyleEnum.None;
                ////GrdTrial.Styles.Normal.Trimming = StringTrimming.EllipsisCharacter;

                // right align Amount column
                //GrdTrial.Cols["ExtendedPrice"].TextAlign = TextAlignEnum.RightCenter;
                //GrdTrial.Cols["ExtendedPrice"].TextAlignFixed = TextAlignEnum.RightCenter;
                //GrdTrial.Cols["ExtendedPrice"].Format = "C";

                //// prevent user from dragging last three columns
                //GrdTrial.Cols[4].AllowDragging = false;
                //GrdTrial.Cols[5].AllowDragging = false;
                //GrdTrial.Cols[6].AllowDragging = false;

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdTrial.Rows.Add();

                    GrdTrial[GrdTrial.Rows.Count - 1, 1] = dt.Rows[i]["FallsUnder"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 2] = dt.Rows[i]["MainGroup"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 3] = dt.Rows[i]["SchCategory"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 4] = dt.Rows[i]["UnderGroupHeaderName"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 5] = dt.Rows[i]["AccHead"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 6] = dt.Rows[i]["AccCode"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 7] = dt.Rows[i]["AccName"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 8] = dt.Rows[i]["OpenAmount"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 9] = dt.Rows[i]["OpenType"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 10] = dt.Rows[i]["DebitAmount"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 11] = dt.Rows[i]["CreditAmount"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 12] = dt.Rows[i]["ClosingAmount"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 13] = dt.Rows[i]["ClosingType"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 14] = dt.Rows[i]["AccMode"].ToString();

                }

                int totalOn = 10; 
                string caption = "{0}";

                // calculate three levels of totals
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, 1, totalOn, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 1, 2, totalOn, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 2, 3, totalOn, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 3, 4, totalOn, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 4, 5, totalOn, caption);

                GrdTrial.Subtotal(AggregateEnum.Sum, 0, 1, 11, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 1, 2, 11, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 2, 3, 11, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 3, 4, 11, caption);
                GrdTrial.Subtotal(AggregateEnum.Sum, 4, 5, 11, caption);

                //int totalOn = fg.Cols.Count - 1;
                //GrdTrial.Subtotal(AggregateEnum.Sum, 0, 0, 10, "Grand Total");
                //GrdTrial.Subtotal(AggregateEnum.Sum, 0, 0, 11, "Grand Total");
                //GrdTrial.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //GrdTrial.Tree.Show(1);

                // auto size the grid to accommodate tree
                GrdTrial.Cols[14].Visible = false;
                GrdTrial.AutoSizeCols();
                GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                GrdTrial.Cols[0].Width = 200;
                GrdTrial.Cols[7].Width = 300;
                GrdTrial.Cols[9].Width = 50;
                GrdTrial.Cols[13].Width = 50;

                double dblGrandDebit = 0;
                double dblGrandCredit = 0;

                double dblTotalDebit = 0;
                double dblTotalCredit = 0;

                double dblOpenDebit = 0;
                double dblOpenCredit = 0;

                for (int i = GrdTrial.Rows.Fixed; i < GrdTrial.Rows.Count; i++)
                {
                    if (GrdTrial.Rows[i].IsNode == true)
                    {
                       var node = GrdTrial.Rows[i].Node; 
                        if (node.Level == 4)
                        { // found a node, calculate the sum of extended price 
                            var range = node.GetCellRange(); 
                            var sum = GrdTrial.Aggregate(AggregateEnum.Sum, range.r1, 12, range.r2, 12, AggregateFlags.ExcludeNodes);
                            double dblDebitAmt = 0;
                            double dblCreditAmt = 0;

                            double dblOpenDebitAmt = 0;
                            double dblOpenCreditAmt = 0;

                            for (int j = range.r1+1; j <= range.r2; j++)
                            {
                                if (GrdTrial[j, 13].ToString() == "Debit")
                                {
                                    dblDebitAmt = dblDebitAmt + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    dblTotalDebit = dblTotalDebit + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                }
                                else if (GrdTrial[j, 13].ToString() == "Credit")
                                {
                                    dblCreditAmt = dblCreditAmt + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    dblTotalCredit = dblTotalCredit + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                }
                                if (GrdTrial[j, 9].ToString() == "Debit")
                                {
                                    dblOpenDebitAmt = dblOpenDebitAmt + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                    dblOpenDebit = dblOpenDebit + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                }
                                else if (GrdTrial[j, 9].ToString() == "Credit")
                                {
                                    dblOpenCreditAmt = dblOpenCreditAmt + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                    dblOpenCredit = dblOpenCredit + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                }
                                dblGrandDebit = dblGrandDebit + Convert.ToDouble(GrdTrial[j, 10].ToString());
                                dblGrandCredit = dblGrandCredit + Convert.ToDouble(GrdTrial[j, 11].ToString());
                            }

                            // show the sum on the grid // (will use the column format automatically) 
                            GrdTrial[i, 12] = dblDebitAmt-dblCreditAmt;
                            GrdTrial[i, 8] = dblOpenDebitAmt - dblOpenCreditAmt;
                        }
                        else if (node.Level == 3)
                        {
                            var range = node.GetCellRange();

                            double dblOpenDebitAmt3 = 0;
                            double dblOpenCreditAmt3 = 0;

                            double dblDebitAmt3 = 0;
                            double dblCreditAmt3 = 0;

                            for (int j = range.r1 + 1; j <= range.r2; j++)
                            {
                                if (GrdTrial.Rows[j].IsNode != true)
                                {
                                    if (GrdTrial[j, 9].ToString() == "Debit")
                                    {
                                        dblOpenDebitAmt3 = dblOpenDebitAmt3 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                       
                                    }
                                    else if (GrdTrial[j, 9].ToString() == "Credit")
                                    {
                                        dblOpenCreditAmt3 = dblOpenCreditAmt3 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                      

                                    }
                                    if (GrdTrial[j, 13].ToString() == "Debit")
                                    {
                                        dblDebitAmt3 = dblDebitAmt3 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                    else if (GrdTrial[j, 13].ToString() == "Credit")
                                    {
                                        dblCreditAmt3 = dblCreditAmt3 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }

                                }
                            }
                            GrdTrial[i, 8] = dblOpenDebitAmt3 - dblOpenCreditAmt3;
                            GrdTrial[i, 12] = dblDebitAmt3 - dblCreditAmt3;
                        }
                        else if (node.Level == 2)
                        {
                            var range = node.GetCellRange();

                            double dblOpenDebitAmt2 = 0;
                            double dblOpenCreditAmt2 = 0;

                            double dblDebitAmt2 = 0;
                            double dblCreditAmt2 = 0;

                            for (int j = range.r1 + 1; j <= range.r2; j++)
                            {
                                if (GrdTrial.Rows[j].IsNode != true)
                                {
                                    if (GrdTrial[j, 9].ToString() == "Debit")
                                    {
                                        dblOpenDebitAmt2 = dblOpenDebitAmt2 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                       
                                    }
                                    else if (GrdTrial[j, 9].ToString() == "Credit")
                                    {
                                        dblOpenCreditAmt2 = dblOpenCreditAmt2 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                        
                                    }
                                    if (GrdTrial[j, 13].ToString() == "Debit")
                                    {
                                        dblDebitAmt2 = dblDebitAmt2 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                    else if (GrdTrial[j, 13].ToString() == "Credit")
                                    {
                                        dblCreditAmt2 = dblCreditAmt2 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                }
                            }
                            GrdTrial[i, 8] = dblOpenDebitAmt2 - dblOpenCreditAmt2;
                            GrdTrial[i, 12] = dblDebitAmt2 - dblCreditAmt2;
                        }
                        else if (node.Level == 1)
                        {
                            var range = node.GetCellRange();

                            double dblOpenDebitAmt1 = 0;
                            double dblOpenCreditAmt1 = 0;

                            double dblDebitAmt1 = 0;
                            double dblCreditAmt1 = 0;

                            for (int j = range.r1 + 1; j <= range.r2; j++)
                            {
                                if (GrdTrial.Rows[j].IsNode != true)
                                {
                                    if (GrdTrial[j, 9].ToString() == "Debit")
                                    {
                                        dblOpenDebitAmt1 = dblOpenDebitAmt1 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                      
                                    }
                                    else if (GrdTrial[j, 9].ToString() == "Credit")
                                    {
                                        dblOpenCreditAmt1 = dblOpenCreditAmt1 + Convert.ToDouble(GrdTrial[j, 8].ToString());
                                       

                                    }
                                    if (GrdTrial[j, 13].ToString() == "Debit")
                                    {
                                        dblDebitAmt1 = dblDebitAmt1 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                    else if (GrdTrial[j, 13].ToString() == "Credit")
                                    {
                                        dblCreditAmt1 = dblCreditAmt1 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                }
                            }
                            GrdTrial[i, 8] = dblOpenDebitAmt1 - dblOpenCreditAmt1;
                            GrdTrial[i, 12] = dblDebitAmt1 - dblCreditAmt1;
                        }
                        else if (node.Level == 0)
                        {
                            var range = node.GetCellRange();

                            double dblOpenDebitAmt0 = 0;
                            double dblOpenCreditAmt0 = 0;

                            double dblDebitAmt0 = 0;
                            double dblCreditAmt0 = 0;

                            for (int j = range.r1 + 1; j <= range.r2; j++)
                            {
                                if (GrdTrial.Rows[j].IsNode != true)
                                {
                                    if (GrdTrial[j, 9].ToString() == "Debit")
                                    {
                                        dblOpenDebitAmt0 = dblOpenDebitAmt0 + Convert.ToDouble(GrdTrial[j, 8].ToString());

                                    }
                                    else if (GrdTrial[j, 9].ToString() == "Credit")
                                    {
                                        dblOpenCreditAmt0 = dblOpenCreditAmt0 + Convert.ToDouble(GrdTrial[j, 8].ToString());


                                    }
                                    if (GrdTrial[j, 13].ToString() == "Debit")
                                    {
                                        dblDebitAmt0 = dblDebitAmt0 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                    else if (GrdTrial[j, 13].ToString() == "Credit")
                                    {
                                        dblCreditAmt0 = dblCreditAmt0 + Convert.ToDouble(GrdTrial[j, 12].ToString());
                                    }
                                }
                            }
                            GrdTrial[i, 8] = dblOpenDebitAmt0 - dblOpenCreditAmt0;
                            GrdTrial[i, 12] = dblDebitAmt0 - dblCreditAmt0;
                        }
                    }
                    string strContent = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 8]), true, 2, "INR").Replace("₹", string.Empty));
                    string strContent1 = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 10]), true, 2, "INR").Replace("₹", string.Empty));
                    string strContent2 = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 11]), true, 2, "INR").Replace("₹", string.Empty));
                    string strContent3 = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 12]), true, 2, "INR").Replace("₹", string.Empty));
             
                    GrdTrial[i, 8] = strContent;
                    GrdTrial[i, 10] =strContent1; 
                    GrdTrial[i, 11] =strContent2 ;
                    GrdTrial[i, 12] = strContent3;
                }

                GrdTrial.Rows.Add();
                GrdTrial[GrdTrial.Rows.Count - 1, 0] = "Grand Total";
                GrdTrial[GrdTrial.Rows.Count - 1, 6] = "Grand Total";
                string strContent4 = (SW.CurrencyFormat(Math.Round((dblGrandDebit), 2), true, 2, "INR").Replace("₹", string.Empty));
                GrdTrial[GrdTrial.Rows.Count - 1, 10] = strContent4;

                string strContent5 = (SW.CurrencyFormat(Math.Round((dblGrandDebit), 2), true, 2, "INR").Replace("₹", string.Empty));
                string strContent6 = (SW.CurrencyFormat(Math.Round((dblTotalDebit - dblTotalCredit),2), true, 2, "INR").Replace("₹", string.Empty));
                string strContent7 = (SW.CurrencyFormat(Math.Round((dblOpenDebit - dblOpenCredit), 2), true, 2, "INR").Replace("₹", string.Empty));
                GrdTrial[GrdTrial.Rows.Count - 1, 11] = strContent5;
                GrdTrial[GrdTrial.Rows.Count - 1, 12] =strContent6 ;
                GrdTrial[GrdTrial.Rows.Count - 1, 8] = strContent7;
//         
                //for (int i = 2; i < GrdTrial.Rows - 1; i++)
                //{
                //    if (GrdTrial.get_RowOutlineLevel(i) == 1)
                //    {
                //        if (GrdTrial.get_IsCollapsed(i) == false)
                //        {
                //            GrdTrial.set_IsCollapsed(i, true);
                //        }
                //    }
                //}

                //for (int i = 2; i < GrdTrial.Rows - 1; i++)
                //{
                //    if (GrdTrial.get_RowOutlineLevel(i) == 2)
                //    {
                //        if (GrdTrial.get_IsCollapsed(i) == false)
                //        {
                //            GrdTrial.set_IsCollapsed(i, true);
                //        }
                //    }
                //}                  

            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTrial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTrial.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void GrdTrial_Click(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_KeyPress(object sender, KeyPressEventArgs e)
        {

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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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

        private void GrdTrial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (Convert.ToString(GrdTrial[GrdTrial.RowSel, 6]) != string.Empty)
                {
                    FrmLedger Ledger = new FrmLedger();
                    Ledger.Show(this);
                    Ledger.TrailBalanceCall(TxtFrom.Text, TxtTo.Text, Convert.ToString(GrdTrial[GrdTrial.RowSel, 6]), e);
                }
            }
        }
    }
}
