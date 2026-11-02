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
    public partial class FrmAnnexureII : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
         DataTable DtAllocate1 = new DataTable();

        public FrmAnnexureII()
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

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           
        }
        private void CmbState()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectAnnexureI(Cmbstate.Text, "", "", "", "", "State", DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                Cmbstate.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    Cmbstate.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }


        private void ListLocation()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectAnnexureI(Cmbstate.Text, "", "", "", "", "LocationDetails", DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                ChkListCat.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCat.Items.Add(dt45.Rows[i]["LocationName"].ToString());
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  LocationCode,LocationName  from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                    
                            {
                        //        SW.SWComSearch(" Select DISTINCT A.CustomerCode,B.CustomerName from ViwAnnexureIIRep A,Tbl_CustomerHt B where A.CustomerCode=B.CustomerCode and A.LocationCode='" + TxtLocCode.Text + "' and  A.AccYear='" + MdlAuto.StrAccYear + "'", "Customer", "A.CustomerCode", "B.CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void ShowRecords(SWOT_MFG.FrmView Frm)
        //{
        //    try
        //    {
        //        switch (SWOT_MFG.MdlAuto.Tmpfield)
        //        {
        //            case "Location":
        //                TxtLocCode.Text = FrmView.listvar;
        //                TxtLocName.Text = FrmView.ListSubVar;
        //                break;

        //            case "Customer":
        //                TxtCustomerCode.Text = FrmView.listvar;
        //                TxtCustomerName.Text = FrmView.ListSubVar;
        //                break;

        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
       // }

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
            
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdAnneII.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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

        private void BtnProcess_Click(object sender, EventArgs e)        
        {
            if (Cmbstate.Text == "")
            {
                MessageBox.Show("Please Select State");
                return;
            }

              DataTable DtData1 = new DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("Location", typeof(string)));

                string[] miList1 = ChkListCat.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();

                for (int i = 0; i < miList1.Length; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["Location"] = miList1[i].ToString();
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                DataTable dtLoad = new DataTable();
                dt = BL.SelectAnnexureII(Cmbstate.Text, "", Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "BtnProcess1", DtAllocate1);
                dtL1  = BL.SelectAnnexureII(Cmbstate.Text, "", Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "BtnProcess", DtAllocate1);
             
                if (dt.Rows.Count > 0)
                {
                    GrdAnneII.Rows = 5;
                    //GrdAnneII.Rows = 5;
                    GrdAnneII.Cols = 11;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdAnneII.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdAnneII.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdAnneII.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdAnneII.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdAnneII.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdAnneII.AllowDragging = AllowDraggingEnum.Columns;
                    GrdAnneII.AllowFreezing = AllowFreezingEnum.Both;
                    GrdAnneII.AutoSizeCols();
                  

                    for (int i = 0; i < GrdAnneII.Cols; i++)
                        GrdAnneII[0, i] = "ISMART  " + SW.AccountYear().ToString();
                    for (int i = 0; i < GrdAnneII.Cols; i++)
                        GrdAnneII[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdAnneII.Cols; i++)
                        GrdAnneII[2, i] = "ANNEXURE II " +"-" + SW.AccountYear().ToString();

                    GrdAnneII[3, 0] = "SLNo";
                    GrdAnneII[3, 1] = "Name of the buyer";
                    GrdAnneII[3, 2] = "Buyer's TIN";
                    GrdAnneII[3, 3] = "Conmmodity Code";
                    GrdAnneII[3, 4] = "Invoice No";
                    GrdAnneII[3, 5] = "Invoice Date";
                    GrdAnneII[3, 6] = "Sales Value";
                    GrdAnneII[3, 7] = "Rate of tax";
                    GrdAnneII[3, 8] = "VAT/CST paid (Rs.)";
                     GrdAnneII[3, 9] = "SalesType";
                    GrdAnneII[3, 10] = "Category";

                    GrdAnneII[4, 0] = "[1]";
                    GrdAnneII[4, 1] = "[2]";
                    GrdAnneII[4, 2] = "[3]";
                    GrdAnneII[4, 3] = "[4]";
                    GrdAnneII[4, 4] = "[5]";
                    GrdAnneII[4, 5] = "[6]";
                    GrdAnneII[4, 6] = "[7]";
                    GrdAnneII[4, 7] = "[8]";
                    GrdAnneII[4, 8] = "[9]";
                    GrdAnneII[4,9] = "[10]";
                    GrdAnneII[4, 10] = "[11]";


                    GrdAnneII.set_MergeRow(0, true);
                    GrdAnneII.set_MergeRow(1, true);
                    GrdAnneII.set_MergeRow(2, true);
                    //GrdAnneII.set_MergeRow(3, true);



                    GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdAnneII.Cols-1 , C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, GrdAnneII.Cols-1 , C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 2, 0, 2, GrdAnneII.Cols-1 , C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                 

                    GrdAnneII.OutlineCol = 0;
                    GrdAnneII.set_ColWidth(0, 50);
                    GrdAnneII.set_ColWidth(1, 250);
                    GrdAnneII.set_ColWidth(2, 150);
                    GrdAnneII.set_ColWidth(3, 150);
                    GrdAnneII.set_ColWidth(4, 200);
                    GrdAnneII.set_ColWidth(5, 100);
                    GrdAnneII.set_ColWidth(6, 150);
                    GrdAnneII.set_ColWidth(7, 100);
                    GrdAnneII.set_ColWidth(8, 150);
                    GrdAnneII.set_ColWidth(9, 150);
                    GrdAnneII.set_ColWidth(10, 100);

                    GrdAnneII[0, 0] = "";
                    GrdAnneII[0, 1] = " ";
                    GrdAnneII[0, 2] = " ";

                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        GrdAnneII.Rows = GrdAnneII.Rows + 1;
                        GrdAnneII.set_IsSubtotal(GrdAnneII.Rows - 1, true);
                        GrdAnneII.set_RowOutlineLevel(GrdAnneII.Rows - 1, 0);
                        GrdAnneII[GrdAnneII.Rows - 1, 6] = dt.Rows[i]["Salesvalue"].ToString();

                        GrdAnneII[GrdAnneII.Rows - 1, 8] = dt.Rows[i]["amt"].ToString();


                        GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdAnneII.Rows - 1, 0, GrdAnneII.Rows - 1, GrdAnneII.Cols - 1, true);
                        GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdAnneII.Rows - 1, 0, GrdAnneII.Rows - 1, GrdAnneII.Cols - 1, Color.LightCoral);
                        GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdAnneII.Rows - 1, 0, GrdAnneII.Rows - 1, GrdAnneII.Cols - 1, Color.Black);
                        if (dtL1.Rows.Count > 0)
                        {
                            for (int k = 0; k < dtL1.Rows.Count; k++)
                            {
                                if (dt.Rows[i]["Catergory"].ToString() == dtL1.Rows[k]["Catergory"].ToString())
                                {
                                    GrdAnneII.Rows = GrdAnneII.Rows + 1;
                                    GrdAnneII.set_IsSubtotal(GrdAnneII.Rows - 1, true);
                                    GrdAnneII[GrdAnneII.Rows - 1, 1] = dtL1.Rows[k]["CustomerName"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 2] = dtL1.Rows[k]["buyerTin"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 4] = dtL1.Rows[k]["InvoiceNo"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 5] = Convert.ToDateTime(dtL1.Rows[k]["InvoiceDate"]).ToString("dd/MM/yyyy");
                                    GrdAnneII[GrdAnneII.Rows - 1, 6] = dtL1.Rows[k]["Salesvalue"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 7] = dtL1.Rows[k]["TaxRate"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 8] = dtL1.Rows[k]["vatcstpaid"].ToString();
                                    GrdAnneII[GrdAnneII.Rows - 1, 9] = dtL1.Rows[k]["Description"].ToString();

                                    GrdAnneII[GrdAnneII.Rows - 1, 10] = dtL1.Rows[k]["Catergory"].ToString();
                                }
                                GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdAnneII.Rows - 1, 0, GrdAnneII.Rows - 1, GrdAnneII.Cols - 1, true);
                                GrdAnneII.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdAnneII.Rows - 1, 0, GrdAnneII.Rows - 1, GrdAnneII.Cols - 1, Color.DarkBlue);
                                //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                            }
                            RowHeaderNoComp(GrdAnneII);
                        }
                    }
                    j++;
                 
                   
                }
           









            
            
           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            //dt.Rows.Clear();
            
            GrdAnneII.Rows = 5;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdAnneII.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdAnneII.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }
                

      
        private void FrmAnnexureII_Load(object sender, EventArgs e)
        {
            try
            {
                TxtAccountYear.Text = SW.AccountYear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                CmbState();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAnnexureII_FormClosing(object sender, FormClosingEventArgs e)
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

        private void Cmbstate_SelectedIndexChanged(object sender, EventArgs e)
        {
            ChkStateAll.Checked = false;
            ListLocation();
            ChkStateAll.Checked = true;
        }

        private void ChkStateAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStateAll.Checked == true)
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, false);
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker1.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
    }
}
