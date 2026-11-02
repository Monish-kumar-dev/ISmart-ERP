using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmProductCostRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmProductCostRpt()
        {
            InitializeComponent();
        }
        public void CallSearch(String _stropt)
        {
            try
            {
                switch (_stropt)
                {
                    case "CostCenter":
                        SW.SWComSearch("ProductCostCallsearch", "CostCenter", "CostCenter", TxtItem.Text, "", "", "", "", "", "", "", "");
                             break;
                    case "ItemCode":
                             SW.SWComSearch("ProductCostCallsearch", "PARTITem", "ItemCode", "", "", "", "", "", "", "", "", "");
                             break;
                
                }
            }
            catch
            {
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CostCenter":
                    TxtCostCenter.Text = FrmViewNew.listvar;
                    ///TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;
           
                case "ItemCode":
                    TxtItem.Text = FrmViewNew.listvar;
                    break;
            


            }
        }

     

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
            FrmV.Show(this);

        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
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
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
                FrmV.Show(this);
                e.Handled = true;
            }

        }


        private void TxtItem_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
            FrmV.Show(this);
        }

        private void TxtItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

      
     

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            int maxrowno = 0;
            int maxno = 0;
            string partno="";
            int kk=1;
            if (CmbType.Text != "")
            {

                if (CmbType.Text == "Summary")
                {
                    //GrdInvC.DataSource = null;
                    DataTable dt = new DataTable();
                    DataTable BOMMAIN = new DataTable();
                    DataTable BOMALTER = new DataTable();
                    DataTable OPERATIONCOST = new DataTable();
                    DataTable INVOICECOST = new DataTable();
                    BOMMAIN = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "BOMMAIN", "");
                    BOMALTER = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "BOMALTER", "");
                    OPERATIONCOST = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "OPERATIONCOST", "");
                    INVOICECOST = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "INVOICECOST", "");

                    if (BOMMAIN.Rows.Count > 0)
                    {
                        GrdInvC.Rows = 1;
                        int i = 1;
                       
                        while (i <= BOMMAIN.Rows.Count)
                        {
                            GrdInvC.Rows += 1;                                                      
                            GrdInvC[GrdInvC.Rows - 1, 0] = BOMMAIN.Rows[i - 1]["CostCenter"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 1] = BOMMAIN.Rows[i - 1]["PartCode"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 2] = BOMMAIN.Rows[i - 1]["CustomerPartNo"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 3] = BOMMAIN.Rows[i - 1]["itemname"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 4] = BOMMAIN.Rows[i - 1]["MaterialCode"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 5] = BOMMAIN.Rows[i - 1]["MaterialName"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 6] = BOMMAIN.Rows[i - 1]["Quantity"].ToString();
                            GrdInvC[GrdInvC.Rows - 1, 7] = BOMMAIN.Rows[i - 1]["Rate"].ToString();
                            i += 1;
                        }
                        
                    }
                    if (BOMALTER.Rows.Count > 0)
                    {

                        int i = 1;
                        while (i <= BOMALTER.Rows.Count)
                        {
                            // GrdPrd.Rows.Add();

                            GrdInvC[i, 8] = BOMALTER.Rows[i - 1]["AlterMaterialCode"].ToString();
                            GrdInvC[i, 9] = BOMALTER.Rows[i - 1]["AlterMaterialName"].ToString();
                            GrdInvC[i, 10] = BOMALTER.Rows[i - 1]["Quantity"].ToString();
                            GrdInvC[i, 11] = BOMALTER.Rows[i - 1]["Rate"].ToString();
                            i += 1;
                        }
                    }
                    if (OPERATIONCOST.Rows.Count > 0)
                    {

                        int i = 1;
                        while (i <= OPERATIONCOST.Rows.Count)
                        {
                            // GrdPrd.Rows.Add();

                            GrdInvC[i, 13] = OPERATIONCOST.Rows[i - 1]["Rate"].ToString();

                            i += 1;
                        }
                    }
                    if (INVOICECOST.Rows.Count > 0)
                    {

                        int i = 1;
                        while (i <= INVOICECOST.Rows.Count)
                        {
                            // GrdPrd.Rows.Add();

                            GrdInvC[i, 14] = INVOICECOST.Rows[i - 1]["Rate"].ToString();

                            i += 1;
                        }
                    }
                    GrdInvC.AutoSizeCols();
                }
                else
                {
                    //GrdInvC.DataSource = null;
                    DataTable dt = new DataTable();
                    DataTable BOMMAIN = new DataTable();
                    DataTable BOM = new DataTable();
                    DataTable BOMALTER = new DataTable();
                    DataTable OPERATIONCOST = new DataTable();
                    DataTable INVOICECOST = new DataTable();
                    DataTable Operation = new DataTable();
                   
                    BOM = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "BOM", "");
                    //BOMALTER = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "BOMALTER", "");
                    //OPERATIONCOST = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "OPERATIONCOSTNew", "");
                    //INVOICECOST = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "INVOICECOST", "");
                    //Operation = BL.ProductCost("", "", TxtItem.Text, TxtCostCenter.Text, "", "", "OperationWise", ""); Operation
                    if (BOM.Rows.Count > 0)
                    {

                        GrdInvC.Rows = 1;
                        
                        int maxflowno=2;
                         int maxinvno=2;
                          maxrowno = 0;
                          maxno = 1;
                          while (kk <= BOM.Rows.Count)
                          {
                              partno = BOM.Rows[kk - 1]["PartCode"].ToString();
                              int i = 1;
                              int j = 1;
                              int k = 1;
                              int L = 1;
                              if (kk != 1) { GrdInvC.Rows += 1; maxrowno += 1; maxno += 2; maxflowno += 2; maxinvno += 2; }
                              BOMMAIN = BL.ProductCost("", "", partno, TxtCostCenter.Text, "", "", "MAINBOM", "");
                              while (i <= BOMMAIN.Rows.Count)
                              {
                                  GrdInvC.Rows += 1;
                                 
                                  GrdInvC[GrdInvC.Rows - 1, 0] = BOMMAIN.Rows[i - 1]["CostCenter"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 1] = BOMMAIN.Rows[i - 1]["PartCode"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 2] = BOMMAIN.Rows[i - 1]["CustomerPartNo"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 3] = BOMMAIN.Rows[i - 1]["itemname"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 4] = BOMMAIN.Rows[i - 1]["MaterialCode"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 5] = BOMMAIN.Rows[i - 1]["MaterialName"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 6] = BOMMAIN.Rows[i - 1]["Quantity"].ToString();
                                  GrdInvC[GrdInvC.Rows - 1, 7] = BOMMAIN.Rows[i - 1]["Rate"].ToString();
                                  maxrowno += 1;
                                  i = i + 1;
                              }
                              BOMALTER = BL.ProductCost("", "", partno.ToString(), TxtCostCenter.Text, "", "", "ALTERBOM", "");
                              while (j <= BOMALTER.Rows.Count)
                              {
                                  if (maxno > maxrowno)
                                  {
                                      GrdInvC.Rows += 1;
                                      maxrowno += 1;
                                  }
                                  GrdInvC[maxno, 8] = BOMALTER.Rows[j - 1]["altermaterialcode"].ToString();
                                  GrdInvC[maxno, 9] = BOMALTER.Rows[j - 1]["altermaterialname"].ToString();
                                  GrdInvC[maxno, 10] = BOMALTER.Rows[j - 1]["Quantity"].ToString();
                                  if (BOMALTER.Rows[j - 1]["altermaterialcode"].ToString() != "")
                                  {
                                      GrdInvC[maxno, 11] = Math.Round(Convert.ToDouble(BOMALTER.Rows[j - 1]["Rate"].ToString()), 2);
                                  }
                                  else
                                  {
                                      GrdInvC[maxno, 11] = "";
                                  }
                                  maxno += 1;
                                  j = j + 1;
                              }
                              maxno = maxrowno;
                              Operation = BL.ProductCost("", "", partno.ToString(), TxtCostCenter.Text, "", "", "Operation", "");
                              while (k <= Operation.Rows.Count)
                              {
                                  if (maxflowno > maxrowno)
                                  {
                                      GrdInvC.Rows += 1;
                                      maxrowno += 1;
                                      
                                  }
                                  GrdInvC[maxflowno, 12] = Operation.Rows[k - 1]["OperationName"].ToString();
                                  GrdInvC[maxflowno, 13] = Operation.Rows[k - 1]["Rate"].ToString();
                                  maxflowno += 1;
                                  k = k + 1;
                              }
                              maxflowno = maxrowno;

                              L = 1;
                              INVOICECOST = BL.ProductCost("", "", partno.ToString(), TxtCostCenter.Text, "", "", "INVOICECOST", "");
                              while (L <= INVOICECOST.Rows.Count)
                              {
                                  if (maxinvno > maxrowno)
                                  {
                                      GrdInvC.Rows += 1;
                                      maxrowno += 1;
                                  }
                                  GrdInvC[maxinvno, 14] = INVOICECOST.Rows[L - 1]["Rate"].ToString();
                                  maxinvno += 1;
                                  L = L + 1;
                              }
                              maxinvno = maxrowno;
                              //GrdInvC[GrdInvC.Rows - 1, 12] = BOMMAIN.Rows[i - 1]["OperationName"].ToString();
                              //GrdInvC[GrdInvC.Rows - 1, 13] = BOMMAIN.Rows[i - 1]["FlowRate"].ToString();
                              //GrdInvC[GrdInvC.Rows - 1, 14] = BOMMAIN.Rows[i - 1]["InvoiceRate"].ToString();
                              //if (BOMMAIN.Rows[i - 1]["PartCode"].ToString() == "")
                              //{
                              //    GrdInvC[GrdInvC.Rows - 1, 13] = "";
                              //    GrdInvC[GrdInvC.Rows - 1, 10] = "";
                              //    GrdInvC[GrdInvC.Rows - 1, 6] = "";
                              //    GrdInvC[GrdInvC.Rows - 1, 7] = "";
                              //    GrdInvC[GrdInvC.Rows - 1, 11] = "";
                              //    GrdInvC[GrdInvC.Rows - 1, 14] = "";
                              //}
                              kk = kk + 1;
                          }
                        }
                    }
                  
            
                  
                    
                    GrdInvC.set_MergeCol(0, true);
                    GrdInvC.set_MergeCol(1, true);
                    GrdInvC.set_MergeCol(2, true);
                    GrdInvC.set_MergeCol(3, true);
                   // GrdInvC.set_MergeCol(4, true);
                   // GrdInvC.set_MergeCol(5, true);
                   // GrdInvC.set_MergeCol(6, true);
                   // GrdInvC.set_MergeCol(7, true);
                  //  GrdInvC.set_MergeCol(8, true);
                   // GrdInvC.set_MergeCol(9, true);
                   // GrdInvC.set_MergeCol(10, true);
                   // GrdInvC.set_MergeCol(11, true);
                   // GrdInvC.set_MergeCol(12, true);
                    //GrdInvC.set_MergeCol(13, true);
                   // GrdInvC.set_MergeCol(14, true);
                    GrdInvC.set_MergeCol(GrdInvC.Cols - 1, true);
                    GrdInvC.AllowMerging = AllowMergingEnum.Free;
                    GrdInvC.AutoSizeCols();
                
            }
            else
            {
                MessageBox.Show("Select Type", SW.strCompanyName);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //TxtLocationCode.Clear();
            //TxtLocationName.Clear();
            GrdInvC.DataSource = null;
            CmbType.SelectedIndex = -1;
            GrdInvC.Rows = 1;
            TxtItem.Clear();
         
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInvC.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdInvC.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInvC.PrintGrid("Product Cost",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("CostCenter");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
            FrmV.Show(this);
        }

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("CostCenter");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("CostCenter");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductCost");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Summary")
            {
                GrdInvC.set_ColHidden(12, true);
            }
            else
            {
                GrdInvC.set_ColHidden(12, false);
            }
        }
    }

}
