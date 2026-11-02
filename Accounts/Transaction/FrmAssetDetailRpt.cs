using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmAssetDetailRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        Double amount;
        DataTable DtAllocate = new DataTable();
        DataTable SelectReceiptData = new DataTable();
        DataTable SelectPaymentData = new DataTable();
       DataTable dt = new DataTable();
       public FrmAssetDetailRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
              
             }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashPayments_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashPayments_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport();
        }
             public void LoadReport()
            {
            try
            {
               
                //if (TxtSGroupHeadName.Text == "")
                //{
                    GrdSuppPay.Cols = 20;
                    GrdSuppPay.Rows = 1;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    int licolwidth = 0;
                    dt = BL.SelectAssetDetail(TxtSGroupHeadName.Text, "", "", "BtnProcessHd");
                    dtL1 = BL.SelectAssetDetail(TxtSGroupHeadName.Text, "", "", "BtnProcess");

                    if (dt.Rows.Count > 0)
                    {
                        GrdSuppPay.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdSuppPay.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdSuppPay.Cols - 1, true);
                        GrdSuppPay.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdSuppPay.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdSuppPay.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdSuppPay.AllowDragging = AllowDraggingEnum.Both;
                        GrdSuppPay.AllowFreezing = AllowFreezingEnum.Both;
                        GrdSuppPay.AllowResizing = AllowResizingEnum.Columns;

                        GrdSuppPay[0, 0] = "Particulars";
                        GrdSuppPay[0, 1] = "Qty";
                        GrdSuppPay[0, 2] = "Location";
                        GrdSuppPay[0, 3] = "Supplier Name";
                        GrdSuppPay[0, 4] = "GRN No/Date";
                        GrdSuppPay[0, 5] = "Inv No";
                        GrdSuppPay[0, 6] = "Inv Date";
                        GrdSuppPay[0, 7] = "Per Unit";
                        GrdSuppPay[0, 8] = "Total";
                        GrdSuppPay[0, 9] = "Ed(%)";
                        GrdSuppPay[0, 10] = "ED Value";
                        GrdSuppPay[0, 11] = "CST(%)";
                        GrdSuppPay[0, 12] = "CST Value";
                        GrdSuppPay[0, 13] = "VAT(%)";
                        GrdSuppPay[0, 14] = "VAT Value";
                        GrdSuppPay[0, 15] = "Service Tax";
                        GrdSuppPay[0, 16] = "Others";
                        GrdSuppPay[0, 17] = "Inv Amount";
                        GrdSuppPay[0, 18] = "Customs Duty";
                        GrdSuppPay[0, 19] = "Others";
                        //GrdSuppPay[0, 18] = " Amount";

                        GrdSuppPay.OutlineCol = 0;
                        GrdSuppPay.set_ColWidth(0, 280);
                        GrdSuppPay.set_ColWidth(1, 100);
                        GrdSuppPay.set_ColWidth(2, 150);
                        GrdSuppPay.set_ColWidth(3, 200);
                        GrdSuppPay.set_ColWidth(4, 200);
                        GrdSuppPay.set_ColWidth(5, 100);
                        GrdSuppPay.set_ColWidth(6, 100);
                        GrdSuppPay.set_ColWidth(7, 100);
                        GrdSuppPay.set_ColWidth(8, 100);
                        GrdSuppPay.set_ColWidth(9, 100);
                        GrdSuppPay.set_ColWidth(10, 100);
                        GrdSuppPay.set_ColWidth(11, 100);
                        GrdSuppPay.set_ColWidth(12, 100);
                        GrdSuppPay.set_ColWidth(13, 100);
                        GrdSuppPay.set_ColWidth(14, 100);
                        GrdSuppPay.set_ColWidth(15, 100);
                        GrdSuppPay.set_ColWidth(16, 100);
                        GrdSuppPay.set_ColWidth(17, 100);
                        GrdSuppPay.set_ColWidth(18, 100);
                        GrdSuppPay.set_ColWidth(19, 100);
                        //*** Level One ***//
                        int j = 0;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            GrdSuppPay.Rows = GrdSuppPay.Rows + 1;
                            GrdSuppPay.set_IsSubtotal(GrdSuppPay.Rows - 1, true);
                            GrdSuppPay.set_RowOutlineLevel(GrdSuppPay.Rows - 1, 0);
                            GrdSuppPay[GrdSuppPay.Rows - 1, 0] = dt.Rows[i]["AccHead"].ToString();
                            GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSuppPay.Rows - 1, 0, GrdSuppPay.Rows-1 , GrdSuppPay.Cols -1 , Color.LightCoral);
                            GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdSuppPay.Rows - 1, 0, GrdSuppPay.Rows - 1, GrdSuppPay.Cols - 1, true);
                           
                            if (dtL1.Rows.Count > 0)
                            {

                                   double Value = 0.00, Value1 = 0.00, Value2 = 0.00, Value3 = 0.00, Value4 = 0.00, Value5 = 0.00, Value6 = 0.00, Value7 = 0.00,
                                    Value8 = 0.00, Value9 = 0.00, Value10 = 0.00, Value11 = 0.00, Value12 = 0.00, Value13 = 0.00, Value14 = 0.00, Value15 = 0.00,
                                     Value16 = 0.00, Value17 = 0.00, Value18 = 0.00, Value19 = 0.00;
                                    
                                int count = 0;
                                for (int k = 0; k < dtL1.Rows.Count; k++)
                                {
                                    if (dt.Rows[i]["AccHead"].ToString() == dtL1.Rows[k]["AccHead"].ToString())
                                    {
                                        GrdSuppPay.Rows = GrdSuppPay.Rows + 1;
                                        GrdSuppPay.set_IsSubtotal(GrdSuppPay.Rows - 1, false);
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 0] = dtL1.Rows[k]["MaterialName"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 1] = dtL1.Rows[k]["qty"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 2] = dtL1.Rows[k]["LocationCode"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 3] = dtL1.Rows[k]["PartyName"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 4] = dtL1.Rows[k]["GrnNo"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 5] = dtL1.Rows[k]["BillNo"].ToString();

                                        if (Convert.ToString(dtL1.Rows[k]["BillDate"]) == "")
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 6] = "";
                                        }
                                        else
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 6] = Convert.ToDateTime(dtL1.Rows[k]["BillDate"]).ToString("dd/MM/yyyy");
                                        }

                                        GrdSuppPay[GrdSuppPay.Rows - 1, 7] = dtL1.Rows[k]["Rate"].ToString();

                                        GrdSuppPay[GrdSuppPay.Rows - 1, 8] = dtL1.Rows[k]["Amount"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 9] = dtL1.Rows[k]["edper"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 10] = dtL1.Rows[k]["Edamt"].ToString();

                                        string taxtype = dtL1.Rows[k]["TaxType"].ToString();
                                        if (taxtype == "CST")
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 11] = dtL1.Rows[k]["taxper"].ToString();
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 12] = dtL1.Rows[k]["taxAmt"].ToString();
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 13] = "";
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 14] = "";
                                        }
                                        else
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 13] = dtL1.Rows[k]["taxper"].ToString();
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 14] = dtL1.Rows[k]["taxAmt"].ToString();
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 11] = "";
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 12] = "";
                                        }


                                        GrdSuppPay[GrdSuppPay.Rows - 1, 15] = dtL1.Rows[k]["servicetaxAmt"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 16] = dtL1.Rows[k]["othercharges"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 18] = dtL1.Rows[k]["CustomesDuty"].ToString();
                                        GrdSuppPay[GrdSuppPay.Rows - 1, 19] = dtL1.Rows[k]["RoundOffValue"].ToString();
                                        amount = 0.00;
                                        if (dtL1.Rows[k]["Amount"].ToString() != "")
                                        {
                                            amount = Convert.ToDouble(dtL1.Rows[k]["Amount"]);
                                        }

                                        if (dtL1.Rows[k]["Edamt"].ToString() != "")
                                        {
                                            amount= amount + Convert.ToDouble(dtL1.Rows[k]["Edamt"]);
                                        }

                                        if (dtL1.Rows[k]["taxAmt"].ToString() != "")
                                        {
                                            amount = amount + Convert.ToDouble(dtL1.Rows[k]["taxAmt"]);
                                        }
                                        if (dtL1.Rows[k]["servicetaxAmt"].ToString() != "")
                                        {
                                            amount = amount + Convert.ToDouble(dtL1.Rows[k]["servicetaxAmt"]);
                                        }
                                        if (dtL1.Rows[k]["othercharges"].ToString() != "")
                                        {
                                            amount = amount + Convert.ToDouble(dtL1.Rows[k]["othercharges"]);
                                        }
                                       //     + Convert.ToDouble(dtL1.Rows[k]["Edamt"].ToString());



                                       //   dtL1.Rows[k]["taxAmt"].ToString()) + 
                                       //dtL1.Rows[k]["servicetaxAmt"].ToString() + 
                                       // dtL1.Rows[k]["othercharges"].ToString() ;


                                        if (amount != 0.00)
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 17] = Convert.ToString(amount);
                                        }
                                        else
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows - 1, 17] = "";
                                        }
                                        if (amount != 0.00)
                                        {
                                            Value = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 17]);
                                            Value1 = SW.STRndFormatNo(Value1, 2) + SW.STRndFormatNo(Value, 2);
                                          
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 8].ToString() != "")
                                        {
                                            Value2 =Convert.ToDouble( GrdSuppPay[GrdSuppPay.Rows - 1, 8]);
                                            Value3 = SW.STRndFormatNo(Value3, 2) + SW.STRndFormatNo(Value2, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 7].ToString() != "")
                                        {
                                            Value4 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 7]);
                                            Value5 = SW.STRndFormatNo(Value5, 2) + SW.STRndFormatNo(Value4, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 10].ToString() != "")
                                        {
                                            Value6 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 10]);
                                            Value7 = SW.STRndFormatNo(Value7, 2) + SW.STRndFormatNo(Value6, 2);
                                        }

                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 12].ToString() != "")
                                        {
                                            Value8 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 12]);
                                            Value9 = SW.STRndFormatNo(Value9, 2) + SW.STRndFormatNo(Value8, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 14].ToString() != "")
                                        {
                                            Value10 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 14]);
                                            Value11 = SW.STRndFormatNo(Value11, 2) + SW.STRndFormatNo(Value10, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 15].ToString() != "")
                                        {
                                            Value12 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 15]);
                                            Value13 = SW.STRndFormatNo(Value13, 2) + SW.STRndFormatNo(Value12, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 16].ToString() != "")
                                        {
                                            Value14 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 16]);
                                            Value15 = SW.STRndFormatNo(Value15, 2) + SW.STRndFormatNo(Value14, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 18].ToString() != "")
                                        {
                                            Value16 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 18]);
                                            Value17 = SW.STRndFormatNo(Value17, 2) + SW.STRndFormatNo(Value16, 2);
                                        }
                                        if (GrdSuppPay[GrdSuppPay.Rows - 1, 19].ToString() != "")
                                        {
                                            Value18 = Convert.ToDouble(GrdSuppPay[GrdSuppPay.Rows - 1, 19]);
                                            Value19 = SW.STRndFormatNo(Value19, 2) + SW.STRndFormatNo(Value18, 2);
                                        }

                                        count = count + 1;
                                        //GrdSuppPay[GrdSuppPay.Rows - 1, 18] = dtL1.Rows[k]["InvAmt"].ToString();

                                    
                                        GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GrdSuppPay.Rows - 1, 0, GrdSuppPay.Rows - 1, GrdSuppPay.Cols - 1, true);
                                        GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdSuppPay.Rows - 1, 0, GrdSuppPay.Rows - 1, GrdSuppPay.Cols - 1, Color.DarkBlue);
                                        //GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSuppPay.Rows - 1, 0, GrdSuppPay.Rows-1 , GrdSuppPay.Cols -1 , Color.CornflowerBlue);
                                        GrdSuppPay.set_IsCollapsed(GrdSuppPay.Rows - 1, true);
                                    }
                                }

                                double totamt = SW.STRndFormatNo(Value1, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 17] = totamt.ToString("C", CultureInfo.CurrentCulture);
                                double number= SW.STRndFormatNo(Value3, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 8] = number.ToString("C", CultureInfo.CurrentCulture);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 7] = SW.STRndFormatNo(Value5, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 10] = SW.STRndFormatNo(Value7, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 12] = SW.STRndFormatNo(Value9, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 14] = SW.STRndFormatNo(Value11, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 15] = SW.STRndFormatNo(Value13, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 16] = SW.STRndFormatNo(Value15, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 18] = SW.STRndFormatNo(Value17, 2);
                                GrdSuppPay[GrdSuppPay.Rows - count - 1, 19] = SW.STRndFormatNo(Value19, 2);
                            }

                            j++;
                        }
                        for (int i = 0; i < GrdSuppPay.Cols; i++)
                        {
                            if (i != 3)
                            {
                                licolwidth = licolwidth + GrdSuppPay.get_ColWidth(i);
                            }
                        }

                        //GrdSuppPay.set_ColWidth(3, (GrdSuppPay.Width - licolwidth) - 25);

                        for (int i = 1; i < GrdSuppPay.Rows - 1; i++)
                        {
                            if (GrdSuppPay.get_IsSubtotal(i) != true)
                            {
                                GrdSuppPay.set_IsCollapsed(i, true);
                            }
                        }

                    }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

             private void TxtSGroupHeadName_DoubleClick(object sender, EventArgs e)
             {
                 try
                 {


                     Callsearch("VoucherNo");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AssetDetails");
                     FrmV.ShowDialog(this);
                 }
                 catch (Exception ex)
                 {
                     MessageBox.Show(ex.Message.ToString());
                 }
             }
             public void Callsearch(string _strOpt)
             {
                 switch (_strOpt)
                 {


                     case "VoucherNo":
                         MdlAuto.ReplaceSearch = 1;
                         SW.SWComSearch("SELECT DISTINCT AccHead FROM Tbl_Account where SchCategory='TANGIBLE ASSETS' ", "VoucherNo", "AccHead", "", this, "", "Group HeadName", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                         break;

                   
                 }
             }

             public void ShowRecords(SWOT_MFG.FrmView Frm)
             {
                 switch (SWOT_MFG.MdlAuto.Tmpfield)
                 {
                     case "VoucherNo":
                        TxtSGroupHeadName.Text = FrmView.listvar;
                      
                         break;

                     

                 }
             }

             private void BtnRefresh_Click(object sender, EventArgs e)
             {
                 TxtSGroupHeadName.Clear();
                  GrdSuppPay.Rows = 1;
             }

             private void BtnExport_Click(object sender, EventArgs e)
             {
                 SaveFileDialog sfd = new SaveFileDialog();
                 sfd.Filter = "Excel (*.xls)|*.xls";
                 if (sfd.ShowDialog() == DialogResult.OK)
                 {
                     GrdSuppPay.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                     System.Diagnostics.Process.Start(sfd.FileName);
                 }
             }

             private void button1_Click(object sender, EventArgs e)
             {

                 PrintDocument pd = GrdSuppPay.PrintParameters.PrintDocument;
                 pd.DefaultPageSettings.Landscape = true;
                 Margins m = pd.DefaultPageSettings.Margins;
                 m.Left = 25;
                 m.Right = 25;
                 m.Top = 25;
                 m.Bottom = 25;
                 GrdSuppPay.PrintGrid("Subtotals",
                     PrintGridFlags.ShowPreviewDialog |
                     PrintGridFlags.FitToPage);
             }

             private void TxtSGroupHeadName_Enter(object sender, EventArgs e)
             {
                 try
                 {
                     LblHp5.Visible = true;
                 }
                 catch (Exception ex)
                 {
                     MessageBox.Show(ex.Message.ToString());
                 }
             }

             private void TxtSGroupHeadName_Leave(object sender, EventArgs e)
             {
                 try
                 {
                     LblHp5.Visible = false;
                 }
                 catch (Exception ex)
                 {
                     MessageBox.Show(ex.Message.ToString());
                 }
             }

             private void TxtSGroupHeadName_KeyDown(object sender, KeyEventArgs e)
             {

                 try
                 {
                    
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("VoucherNo");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AssetDetails");
                         FrmV.ShowDialog(this);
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

             private void TxtSGroupHeadName_KeyPress(object sender, KeyPressEventArgs e)
             {
                 try
                 {
                     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                     {
                         Callsearch("VoucherNo");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AssetDetails");
                         FrmV.ShowDialog(this);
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