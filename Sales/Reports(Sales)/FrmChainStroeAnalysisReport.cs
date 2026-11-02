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
    public partial class FrmChainStroeAnalysisReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        string CurrentRowData1 = "";
        public FrmChainStroeAnalysisReport()
        {
            InitializeComponent();
        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 5; y++)
                {
                    GV[y + 5, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ChainStore":
                        if (CmbState.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ChainStoreNo,a.ChainStoreName from ChainStoreHd a,Tbl_CustomerHt b where a.HeadOffice =b.CustomerCode and b.State='"+CmbState.Text+"'", "ChainStore", "ChainStoreNo", "ChainStoreName", this, "where", "ChainStore No", "ChainStore Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.ChainStoreNo,a.ChainStoreName from ChainStoreHd a,Tbl_CustomerHt b where a.HeadOffice =b.CustomerCode", "ChainStore", "ChainStoreNo", "ChainStoreName", this, "", "ChainStore No", "ChainStore Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "ChainStore":
                         TxtchainGroupname.Text = FrmView.ListSubVar;
                        //TxtLocName.Text = FrmView.ListSubVar;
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdAnne1.Rows.Count = 5;
                if (CmbProduct.Text != "")
                {
                    if (CmbFromJC.Text != "")
                    {
                        if (CmbToJC.Text != "")
                        {
                            if (CmbState.Text != "" && TxtchainGroupname.Text == "")
                            {
                                CurrentRowData1 = CmbState.Text;
                                ChainStore(CmbState.Text);
                            }
                            else if (CmbState.Text == "" && TxtchainGroupname.Text != "")
                            {
                                string HeadOffice = SW.SWGet_Name("HeadOffice", "ChainStoreHd", "ChainStoreName", TxtchainGroupname.Text);
                                CurrentRowData1 = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", HeadOffice);
                                State(CmbState.Text, TxtchainGroupname.Text);
                            }
                            else if (CmbState.Text == "" && TxtchainGroupname.Text == "")
                            {
                                Product();
                            }
                            else if (CmbState.Text != "" && TxtchainGroupname.Text != "")
                            {
                                State(CmbState.Text, TxtchainGroupname.Text);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select To Jc");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select From Jc");
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Product");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChainStore(string State)
        {
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataTable Dt3 = new DataTable();
            Dt1 = BL.SelectChainStoreReport("ProcessStoreJC", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            Dt2 = BL.SelectChainStoreReport("ProcessStoreQty", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            Dt3 = BL.SelectChainStoreReport("ProcessProStoreQty", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            GrdAnne1.Rows.Count = 5;
            GrdAnne1.Rows.Fixed = 5;
            if (Dt3.Rows.Count > 0)
            {
                //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;              
                GrdAnne1.Cols.Count = 29;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;


                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[0, i] = "Dealer Wise Project and Secondary Sales Achieved ";
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[1, i] = "STATE" + " : " + State;
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[2, i] = "PRODUCT " + " : " + CmbProduct.Text + "                    ACC YEAR : " + SW.AccountYear(); ;

                GrdAnne1[3, 0] = "Chain Store Group";
                GrdAnne1[4, 0] = "Chain Store Group";
                int rowcount = 0;
                for (int i = 1; i <= 13; i++)
                {
                    GrdAnne1[3, rowcount + 1] = "JC " + i + "";
                    GrdAnne1[3, rowcount + 2] = "JC " + i + "";
                    GrdAnne1.Cols[rowcount + 1].Visible = false;
                    GrdAnne1.Cols[rowcount + 2].Visible = false;
                    GrdAnne1[4, rowcount + 1] = "Proj";
                    GrdAnne1[4, rowcount + 2] = "Ach";
                    rowcount+=2;
                }
                rowcount = Inc(Convert.ToInt16(CmbFromJC.Text));
                for (int i = Convert.ToInt16(CmbFromJC.Text); i <= Convert.ToInt16(CmbToJC.Text); i++)
                {
                    GrdAnne1.Cols[rowcount + 1].Visible = true;
                    GrdAnne1.Cols[rowcount + 2].Visible = true;
                    rowcount += 2;
                }
                GrdAnne1[3, 27] = "Total";
                GrdAnne1[3, 28] = "Total";
                GrdAnne1[4, 27] = "Proj";
                GrdAnne1[4, 28] = "Ach";

                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].AllowMerging = true;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[3].AllowMerging = true;
                GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[4].AllowMerging = true;
                GrdAnne1.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                GrdAnne1.Cols[0].AllowMerging = true;

                for (int i = 0; i < Dt3.Rows.Count; i++)
                {
                    GrdAnne1.Rows.Add();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt3.Rows[i]["ChainStoreName"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt3.Rows[i]["JC 1"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt3.Rows[i]["JC 2"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt3.Rows[i]["JC 3"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt3.Rows[i]["JC 4"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt3.Rows[i]["JC 5"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt3.Rows[i]["JC 6"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt3.Rows[i]["JC 7"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt3.Rows[i]["JC 8"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt3.Rows[i]["JC 9"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = Dt3.Rows[i]["JC 10"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Dt3.Rows[i]["JC 11"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 23] = Dt3.Rows[i]["JC 12"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 25] = Dt3.Rows[i]["JC 13"].ToString();
                    var Results = from row in Dt2.AsEnumerable()
                                  where ((row.Field<string>("ChainStoreName") == Dt3.Rows[i]["ChainStoreName"].ToString()))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        for (int j = 2; j < GrdAnne1.Cols.Count; j+=2)
                        {
                            var Results1 = from row in Found.AsEnumerable()
                                           where ((row.Field<string>("JcNo") == Convert.ToString(GrdAnne1[3, j])))
                                          select row;
                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] =Convert.ToInt32( Found1.Rows[0]["Qty"]);
                            }
                            else
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] = "0";
                            }
                        }
                    }

                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 1; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        if (GrdAnne1.Cols[j].Visible == true)
                        {
                            int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                            Data = Data + NewRow;
                        }
                    }
                    GrdAnne1[i, 27] = Data;
                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 2; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                        Data = Data + NewRow;
                    }
                    GrdAnne1[i, 28] = Data;
                }
                for (int i = 1; i < GrdAnne1.Cols.Count; i++)
                {
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0, -1, i, "{0}");
                }
                GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = "Total";
                GrdAnne1.AutoSizeCol(0);   
            }
        }

        private void State( string State,String Store)
        {
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataTable Dt3 = new DataTable();
            Dt1 = BL.SelectChainStoreReport("ProcessGroupJC", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, Store, CmbProduct.Text);
            Dt2 = BL.SelectChainStoreReport("ProcessGroupQty", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, Store, CmbProduct.Text);
            Dt3 = BL.SelectChainStoreReport("ProcessProGroupQty", State, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, Store, CmbProduct.Text);
            GrdAnne1.Rows.Count = 5;
            GrdAnne1.Rows.Fixed = 5;
            if (Dt3.Rows.Count > 0)
            {
                //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;              
                GrdAnne1.Cols.Count = 29;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;


                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[0, i] = "Dealer Wise Project and Secondary Sales Achieved ";
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[1, i] = "CHAIN STORE GROUP" + " : " + Store;
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[2, i] = "PRODUCT " + " : " + CmbProduct.Text + "                    ACC YEAR : " + SW.AccountYear(); ;

                GrdAnne1[3, 0] = "Dealer Name";
                GrdAnne1[4, 0] = "Dealer Name";
                int rowcount = 0;
                for (int i = 1; i <= 13; i++)
                {
                    GrdAnne1[3, rowcount + 1] = "JC " + i + "";
                    GrdAnne1[3, rowcount + 2] = "JC " + i + "";
                    GrdAnne1.Cols[rowcount + 1].Visible = false;
                    GrdAnne1.Cols[rowcount + 2].Visible = false;
                    GrdAnne1[4, rowcount + 1] = "Proj";
                    GrdAnne1[4, rowcount + 2] = "Ach";
                    rowcount+=2;
                }
                rowcount = Inc(Convert.ToInt16(CmbFromJC.Text));
                for (int i = Convert.ToInt16(CmbFromJC.Text); i <= Convert.ToInt16(CmbToJC.Text); i++)
                {
                    GrdAnne1.Cols[rowcount + 1].Visible = true;
                    GrdAnne1.Cols[rowcount + 2].Visible = true;
                    rowcount+=2;
                }


                GrdAnne1[3, 27] = "Total";
                GrdAnne1[3, 28] = "Total";
                GrdAnne1[4, 27] = "Proj";
                GrdAnne1[4, 28] = "Ach";
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].AllowMerging = true;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[3].AllowMerging = true;
                GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[4].AllowMerging = true;
                GrdAnne1.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                GrdAnne1.Cols[0].AllowMerging = true;
                for (int i = 0; i < Dt3.Rows.Count; i++)
                {
                    GrdAnne1.Rows.Add();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt3.Rows[i]["CustomerName"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt3.Rows[i]["JC 1"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt3.Rows[i]["JC 2"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt3.Rows[i]["JC 3"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt3.Rows[i]["JC 4"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt3.Rows[i]["JC 5"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt3.Rows[i]["JC 6"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt3.Rows[i]["JC 7"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt3.Rows[i]["JC 8"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt3.Rows[i]["JC 9"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = Dt3.Rows[i]["JC 10"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Dt3.Rows[i]["JC 11"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 23] = Dt3.Rows[i]["JC 12"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 25] = Dt3.Rows[i]["JC 13"].ToString();
                    var Results = from row in Dt2.AsEnumerable()
                                  where ((row.Field<string>("CustomerName") == Dt3.Rows[i]["CustomerName"].ToString()))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        for (int j = 2; j < GrdAnne1.Cols.Count; j += 2)
                        {
                            var Results1 = from row in Found.AsEnumerable()
                                           where ((row.Field<string>("JcNo") == Convert.ToString(GrdAnne1[3, j])))
                                           select row;
                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] =Convert.ToInt32(Found1.Rows[0]["Qty"]);
                            }
                            else
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] = "0";
                            }
                        }
                    }
                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 1; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        if (GrdAnne1.Cols[j].Visible == true)
                        {
                            int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                            Data = Data + NewRow;
                        }
                    }
                    GrdAnne1[i, 27] = Data;
                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 2; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                        Data = Data + NewRow;
                    }
                    GrdAnne1[i, 28] = Data;
                }
                for (int i = 1; i < GrdAnne1.Cols.Count; i++)
                {
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0, -1, i, "{0}");
                }
                GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = "Total";
                GrdAnne1.AutoSizeCol(0);   
            }
        }

        private void Product()
        {
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataTable Dt3 = new DataTable();
            Dt1 = BL.SelectChainStoreReport("ProcessStateJC", CmbState.Text, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            Dt2 = BL.SelectChainStoreReport("ProcessStateQty", CmbState.Text, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            Dt3 = BL.SelectChainStoreReport("ProcessProStateQty", CmbState.Text, CmbFromJC.Text, CmbToJC.Text, TxtAccountYear.Text, TxtchainGroupname.Text, CmbProduct.Text);
            GrdAnne1.Rows.Count = 5;
            GrdAnne1.Rows.Fixed = 5;
            if (Dt3.Rows.Count > 0)
            {
                //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;              
                GrdAnne1.Cols.Count = 29;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;


                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[0, i] = "Dealer Wise Project and Secondary Sales Achieved ";
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[1, i] = "COUNTRY" + " : " + "INDIA";
                for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    GrdAnne1[2, i] = "PRODUCT " + " : " + CmbProduct.Text + "                    ACC YEAR : " + SW.AccountYear(); ;

                GrdAnne1[3, 0] = "State Name";
                GrdAnne1[4, 0] = "State Name";
                int rowcount = 0;
                for (int i = 1; i <= 13; i++)
                {
                    GrdAnne1[3, rowcount + 1] = "JC " + i + "";
                    GrdAnne1[3, rowcount + 2] = "JC " + i + "";
                    GrdAnne1.Cols[rowcount + 1].Visible = false;
                    GrdAnne1.Cols[rowcount + 2].Visible = false;
                    GrdAnne1[4, rowcount + 1] = "Proj";
                    GrdAnne1[4, rowcount + 2] = "Ach";
                    rowcount += 2;
                }
                rowcount = Inc(Convert.ToInt16(CmbFromJC.Text));

                for (int i = Convert.ToInt16(CmbFromJC.Text); i <= Convert.ToInt16(CmbToJC.Text); i++)
                {
                    GrdAnne1.Cols[rowcount + 1].Visible = true;
                    GrdAnne1.Cols[rowcount + 2].Visible = true;
                    rowcount += 2;
                }
                GrdAnne1[3, 27] = "Total";
                GrdAnne1[3, 28] = "Total";
                GrdAnne1[4, 27] = "Proj";
                GrdAnne1[4, 28] = "Ach";
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].AllowMerging = true;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[3].AllowMerging = true;
                GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[4].AllowMerging = true;
                GrdAnne1.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                GrdAnne1.Cols[0].AllowMerging = true;

                for (int i = 0; i < Dt3.Rows.Count; i++)
                {
                    GrdAnne1.Rows.Add();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt3.Rows[i]["State"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt3.Rows[i]["JC 1"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt3.Rows[i]["JC 2"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt3.Rows[i]["JC 3"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt3.Rows[i]["JC 4"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt3.Rows[i]["JC 5"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt3.Rows[i]["JC 6"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt3.Rows[i]["JC 7"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt3.Rows[i]["JC 8"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt3.Rows[i]["JC 9"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = Dt3.Rows[i]["JC 10"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Dt3.Rows[i]["JC 11"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 23] = Dt3.Rows[i]["JC 12"].ToString();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 25] = Dt3.Rows[i]["JC 13"].ToString();
                    var Results = from row in Dt2.AsEnumerable()
                                  where ((row.Field<string>("State") == Dt3.Rows[i]["State"].ToString()))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        for (int j = 2; j < GrdAnne1.Cols.Count; j += 2)
                        {
                            var Results1 = from row in Found.AsEnumerable()
                                           where ((row.Field<string>("JcNo") == Convert.ToString(GrdAnne1[3, j])))
                                           select row;
                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] = Convert.ToInt32(Found1.Rows[0]["Qty"]);
                            }
                            else
                            {
                                GrdAnne1[GrdAnne1.Rows.Count - 1, j] = "0";
                            }
                        }
                    }
                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 1; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        if (GrdAnne1.Cols[j].Visible == true)
                        {
                            int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                            Data = Data + NewRow;
                        }
                    }
                    GrdAnne1[i, 27] = Data;
                }
                for (int i = 5; i < GrdAnne1.Rows.Count; i++)
                {
                    int Data = 0;
                    for (int j = 2; j < GrdAnne1.Cols.Count - 2; j += 2)
                    {
                        int NewRow = Convert.ToString(GrdAnne1[i, j]) == "" ? 0 : Convert.ToInt32(GrdAnne1[i, j]);
                        Data = Data + NewRow;
                    }
                    GrdAnne1[i, 28] = Data;
                }
                for (int i = 1; i < GrdAnne1.Cols.Count; i++)
                {
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0, -1, i, "{0}");
                }
                GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = "Total";
                GrdAnne1.AutoSizeCol(0);   
            }
        }

        private void CmbJCNo()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectChainStoreReport("CmbJC", TxtchainGroupname.Text, "", "", TxtAccountYear.Text, "", "");
            if (dt45.Rows.Count > 0)
            {
                CmbFromJC.Items.Clear();
                CmbToJC.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbFromJC.Items.Add(dt45.Rows[i]["JCNO"].ToString());
                    CmbToJC.Items.Add(dt45.Rows[i]["JCNO"].ToString());
                }
            }
        }

        private void CmbState2()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectChainStoreReport("CmbState", TxtchainGroupname.Text, "", "", "", "", "");
            if (dt45.Rows.Count > 0)
            {
                CmbState.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbState.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }

        private void CmbState1()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectChainStoreReport("CmbProduct", TxtchainGroupname.Text, "", "", "", "", "");
            if (dt45.Rows.Count > 0)
            {
                CmbProduct.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbProduct.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbState1();
            CmbJCNo();
            CmbState2();
            CmbProduct.SelectedIndex = -1;
            GrdAnne1.Rows.Count = 5;
            TxtchainGroupname.Text = "";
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


        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Annexure1");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtPartyName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Annexure1");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Annexure1");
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

        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Annexure1");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAnnexureI_Load(object sender, EventArgs e)
        {
            try
            {
                RowHeaderNoComp(GrdAnne1);
                //GrdTrial.Rows.Count = 2;
                TxtAccountYear.Text = SW.AccountYear();
                CmbState1();
                CmbState2();
                CmbJCNo();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void CmbState_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtchainGroupname_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ChainStore");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChainStoreAnalysis");
            FrmV.ShowDialog(this);
        }

        private void TxtchainGroupname_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ChainStore");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChainStoreAnalysis");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtchainGroupname_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("ChainStore");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChainStoreAnalysis");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtchainGroupname_Validated(object sender, EventArgs e)
        {
            CmbState2();
        }

        private void GrdAnne1_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void GrdAnne1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdAnne1.Rows.Count > 5)
            {
                if (Convert.ToString(GrdAnne1[GrdAnne1.RowSel, 0])!="Total")
                {
                    string CurrentReportData = Convert.ToString(GrdAnne1[3, 0]);
                    string CurrentRowData = Convert.ToString(GrdAnne1[GrdAnne1.RowSel, 0]);
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar == (int)Keys.Enter)
                    {
                        if (CurrentReportData == "State Name")
                        {
                            ChainStore(CurrentRowData);
                        }
                        else if (CurrentReportData == "Chain Store Group")
                        {
                            CurrentRowData1 = Convert.ToString(GrdAnne1[1, 0]).Substring(8);
                            State("", CurrentRowData);
                        }
                    }
                    if (e.KeyChar == (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CurrentReportData == "Dealer Name")
                        {
                            ChainStore(CurrentRowData1);
                        }
                        else if (CurrentReportData == "Chain Store Group")
                        {
                            Product();
                        }
                    }
                }
            }
        }

        public int Inc(int i)
        {
            switch (i)
            {
                case 1:
                    i = 0;
                    break;
                case 2:
                    i = 2;
                    break;
                case 3:
                     i = 4;
                    break;
                case 4:
                     i = 6;
                    break;
                case 5:
                     i = 8;
                    break;
                case 6:
                     i = 10;
                    break;
                case 7:
                     i = 12;
                    break;
                case 8:
                     i = 14;
                    break;
                case 9:
                     i = 16;
                    break;
                case 10:
                     i = 18;
                    break;
                case 11:
                     i = 20;
                    break;
                case 12:
                     i = 22;
                    break;
                case 13:
                     i = 24;
                    break;
            }
            return i;
        }

        private void CmbFromJC_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbFromJC.Text != "" && CmbToJC.Text != "")
            {
                if (Convert.ToInt16(CmbFromJC.Text) > Convert.ToInt16(CmbToJC.Text))
                {
                    CmbFromJC.Text = "1";
                    MessageBox.Show("From JC should not grater than To JC");
                }
            }
        }

        private void CmbToJC_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbFromJC.Text != "" && CmbToJC.Text != "")
            {
                if (Convert.ToInt16(CmbFromJC.Text) > Convert.ToInt16(CmbToJC.Text))
                {
                    CmbFromJC.Text = "1";
                    MessageBox.Show("From JC should not grater than To JC");
                }
            }
        }
    }
}
