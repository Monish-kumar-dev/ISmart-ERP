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
    public partial class FrmCashFlow : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dtsub = new DataTable();
        DataSet DS = new DataSet();
        int Flagval = 0;

        public FrmCashFlow()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                       /// SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd a,Tbl_Location  b where a.LocationCode =b.LocationCode and InvoiceType='Taxable' and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

       

        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexCashFlow.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
             MainDatas(); 
          
        }

        private void MainDatas()
        {

            if (CmbType.Text != "")
            {
                if (CmbType.Text == "Month Wise")
                {

                    DS = BL.SelectCashFlow(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "", 0, "Process", CmbType.Text);
                    if (DS.Tables[0].Rows.Count > 0)
                    {

                        FlexCashFlow.Rows.Count = 2;
                        FlexCashFlow.Cols.Count = 5;


                        this.FlexCashFlow.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                        C1.Win.C1FlexGrid.CellStyle cs;
                        cs = this.FlexCashFlow.Styles.Add("LargeValue");
                        cs.Font = new Font(Font, FontStyle.Bold);
                        C1.Win.C1FlexGrid.CellStyle cc = this.FlexCashFlow.Styles.Add("ColumnColor");
                        cc.BackColor = Color.DarkBlue;
                        cc.ForeColor = Color.White;

                        FlexCashFlow.Tree.Style = TreeStyleFlags.Simple;
                        FlexCashFlow.AllowMerging = AllowMergingEnum.Free;
                        FlexCashFlow.AllowDragging = AllowDraggingEnum.None;
                        FlexCashFlow.AllowFreezing = AllowFreezingEnum.None;
                        FlexCashFlow.AllowSorting = AllowSortingEnum.None;


                        for (int i = 0; i < FlexCashFlow.Cols.Count; i++)
                            FlexCashFlow[0, i] = SW.strCompanyName.ToUpper() +TxtFrom.Text + " TO  " + TxtTo.Text;

                        FlexCashFlow[1, 0] = "Particulars";
                        FlexCashFlow[1, 1] = "In Flow";
                        FlexCashFlow[1, 2] = "Out Flow";
                        FlexCashFlow[1, 3] = "Net Flow";
                        FlexCashFlow[1, 4] = "Year";

                        FlexCashFlow.Rows[0].AllowMerging = true;
                        FlexCashFlow.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        FlexCashFlow.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



                        FlexCashFlow.Rows[0].Height = 25;
                        FlexCashFlow.Rows[1].Height = 25;


                        if (DS.Tables[0].Rows.Count > 0)
                        {


                            for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                            {
                                FlexCashFlow.Rows.Add();
                                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 0] = DS.Tables[0].Rows[i]["PMonthName"].ToString();
                                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 1] = DS.Tables[0].Rows[i]["Inflow"].ToString();
                                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 2] = DS.Tables[0].Rows[i]["OutFlow"].ToString();
                                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 3] = Math.Round(Convert.ToDouble(DS.Tables[0].Rows[i]["Inflow"].ToString()) - Convert.ToDouble(DS.Tables[0].Rows[i]["OutFlow"].ToString()), 2).ToString();
                                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 4] = DS.Tables[0].Rows[i]["PYear"].ToString();
                            }

                            double dblGrandDebit = 0;
                            double dblGrandCredit = 0;
                            for (int i = 2; i < FlexCashFlow.Rows.Count; i++)
                            {
                                dblGrandDebit = dblGrandDebit + Convert.ToDouble(FlexCashFlow[i, 1].ToString());
                                dblGrandCredit = dblGrandCredit + Convert.ToDouble(FlexCashFlow[i, 2].ToString());
                            }

                            FlexCashFlow.Rows.Add();
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 0] = "Grand Total";
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 1] = Math.Round((dblGrandDebit), 2);
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 2] = Math.Round((dblGrandCredit), 2);
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 3] = Math.Round((dblGrandDebit), 2) - Math.Round((dblGrandCredit), 2);
                            FlexCashFlow.Rows[FlexCashFlow.Rows.Count - 1].StyleNew.BackColor = Color.Gray;
                            FlexCashFlow.Rows[FlexCashFlow.Rows.Count - 1].StyleNew.ForeColor = Color.White;

                            FlexCashFlow.Cols[0].Width = 200;
                            FlexCashFlow.Cols[1].Width = 200;
                            FlexCashFlow.Cols[2].Width = 200;
                            FlexCashFlow.Cols[3].Width = 200;
                            FlexCashFlow.Cols[4].Width = 200;
                            FlexCashFlow.AllowEditing = false;
                        }

                    }
                }
                else
                {
                    Monthwisedetails("", 0, CmbType.Text);

                }


            }
            else
            {
                MessageBox.Show("Please select the Type",SW.strCompanyName);
            }
        }


        private void Monthwisedetails(string MonthName, int year,string RepType)
        {

            DataSet dtsub = new DataSet();
            double Inamt = 0, OutAmt = 0, NetAmt = 0;
            FlexCashFlow.Rows.Count = 2;
            FlexCashFlow.Cols.Count = 15;


            this.FlexCashFlow.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            C1.Win.C1FlexGrid.CellStyle cs;
            cs = this.FlexCashFlow.Styles.Add("LargeValue");
            cs.Font = new Font(Font, FontStyle.Bold);
            C1.Win.C1FlexGrid.CellStyle cc = this.FlexCashFlow.Styles.Add("ColumnColor");
            cc.BackColor = Color.DarkBlue;
            cc.ForeColor = Color.White;

            FlexCashFlow.Tree.Style = TreeStyleFlags.Simple;
            FlexCashFlow.AllowMerging = AllowMergingEnum.Free;
            FlexCashFlow.AllowDragging = AllowDraggingEnum.None;
            FlexCashFlow.AllowFreezing = AllowFreezingEnum.None;
            FlexCashFlow.AllowSorting = AllowSortingEnum.None;

            
            FlexCashFlow.Rows[0].Height = 25;
            FlexCashFlow.Rows[1].Height = 25;

            if (CmbType.Text == "Month Wise")
            {
                for (int i = 0; i < FlexCashFlow.Cols.Count-1; i++)
                    FlexCashFlow[0, i] = SW.strCompanyName.ToUpper() +MonthName + " - " + year;
            }
            else
            {
                for (int i = 0; i < FlexCashFlow.Cols.Count-1; i++)
                    FlexCashFlow[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
            }


            FlexCashFlow.Rows[0].AllowMerging = true;
            FlexCashFlow.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexCashFlow.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexCashFlow[1,0 ] = "Sl No";
            FlexCashFlow[1, 1] = "Falls Under";
            FlexCashFlow[1, 2] = "Main Group";
            FlexCashFlow[1, 3] = "Sub Group";
            FlexCashFlow[1, 4] = "Account Head";
            FlexCashFlow[1, 5] = "Account Code";
            FlexCashFlow[1, 6] = "Particulars";

            FlexCashFlow[1, 7] = "Vocuher Type";
            FlexCashFlow[1, 8] = "Vocuehr No";
            FlexCashFlow[1, 9] = "Voucher Date";
            FlexCashFlow[1, 10] = "Narration";
            FlexCashFlow[1, 11] = "Amount";

            FlexCashFlow[1, 12] = "In Flow";
            FlexCashFlow[1, 13] = "Out Flow";
            FlexCashFlow[1, 14] = "Net Flow";

            dtsub = BL.SelectCashFlow(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, MonthName, year, "MonthWise",RepType);
            if (dtsub.Tables[0].Rows.Count>0)
            {
                for (int i = 0; i < dtsub.Tables[0].Rows.Count; i++)
                {
                    FlexCashFlow.Rows.Add();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 0] = Convert.ToInt16(i+1).ToString(); 
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 1] = dtsub.Tables[0].Rows[i]["FallsUnder"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 2] = dtsub.Tables[0].Rows[i]["MainGroup"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 3] = dtsub.Tables[0].Rows[i]["SchCategory"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 4] = dtsub.Tables[0].Rows[i]["AccHead"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 5] = dtsub.Tables[0].Rows[i]["AccCode"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 6] = dtsub.Tables[0].Rows[i]["AccName"].ToString();

                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 12] = dtsub.Tables[0].Rows[i]["DebitAmount"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 13] = dtsub.Tables[0].Rows[i]["CreditAmount"].ToString();
                    FlexCashFlow[FlexCashFlow.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(dtsub.Tables[0].Rows[i]["DebitAmount"].ToString()) - Convert.ToDouble(dtsub.Tables[0].Rows[i]["CreditAmount"].ToString()), 2).ToString();
                    
                    Inamt = Inamt + Convert.ToDouble(dtsub.Tables[0].Rows[i]["DebitAmount"].ToString());
                    OutAmt = OutAmt + Convert.ToDouble(dtsub.Tables[0].Rows[i]["CreditAmount"].ToString());
                    NetAmt = NetAmt + (Convert.ToDouble(dtsub.Tables[0].Rows[i]["DebitAmount"].ToString()) - Convert.ToDouble(dtsub.Tables[0].Rows[i]["CreditAmount"].ToString()));

                    var Results = from row in dtsub.Tables[1].AsEnumerable() where ((row.Field<string>("AccCode") == dtsub.Tables[0].Rows[i]["AccCode"].ToString())) select row;
                    DataTable DTVocuher = new DataTable();
                    if (Results.Any())
                    {
                        DTVocuher = Results.CopyToDataTable();
                    }

                    if (DTVocuher.Rows.Count > 0)
                    {
                        for (int j = 0; j < DTVocuher.Rows.Count; j++)
                        {
                            FlexCashFlow.Rows.Add();
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 7] = DTVocuher.Rows[j]["voucher"].ToString();
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 8] = DTVocuher.Rows[j]["VoucherNo"].ToString();
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 9] = Convert.ToDateTime(DTVocuher.Rows[j]["VoucherDate"]).ToString("dd/MM/yyyy");
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 10] = DTVocuher.Rows[j]["Narration"].ToString();
                            FlexCashFlow[FlexCashFlow.Rows.Count - 1, 11] = DTVocuher.Rows[j]["Amount"].ToString();
                        }
                    }
                
                }
                
                FlexCashFlow.Rows.Add();
                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 12] = Inamt.ToString();
                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 13] = OutAmt.ToString();
                FlexCashFlow[FlexCashFlow.Rows.Count - 1, 14] = NetAmt.ToString();
                FlexCashFlow.Rows[FlexCashFlow.Rows.Count - 1].Height = 25;
                FlexCashFlow.AutoSizeCols();
                FlexCashFlow.Cols[0].Width = 50;
                FlexCashFlow.Rows[FlexCashFlow.Rows.Count-1].StyleNew.BackColor = Color.Gray;
                FlexCashFlow.Rows[FlexCashFlow.Rows.Count - 1].StyleNew.ForeColor = Color.White;
                FlexCashFlow.Cols[14].Visible = false;
                FlexCashFlow.AllowEditing = false;
           
            }


            

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            dtsub.Rows.Clear();
            FlexCashFlow.Rows.Count = 2;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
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

        private void FlexCashFlow_AfterEdit(object sender, RowColEventArgs e)
        {
     
        }

        private void FlexCashFlow_KeyDown(object sender, KeyEventArgs e)
        {

            if (CmbType.Text == "Month Wise")
            {
                if (e.KeyCode == Keys.Enter && Convert.ToString(FlexCashFlow[1, 0]) != "Sl No")
                {
                     Monthwisedetails(Convert.ToString(FlexCashFlow[FlexCashFlow.RowSel, 0]), Convert.ToInt16(FlexCashFlow[FlexCashFlow.RowSel, 4]),CmbType.Text);
                }
                else if (e.KeyCode == Keys.Escape)
                {
                     MainDatas();
                }
            }

        }

        private void FlexCashFlow_KeyPress(object sender, KeyPressEventArgs e)
        {
             

        }

        private void FrmCashFlow_Load(object sender, EventArgs e)
        {
            TxtAccountYear.Text = SW.AccountYear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            CmbType.Text = "Monthwise";
            CmbType.Focus();

        }

        private void FrmCashFlow_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCashFlow_FormClosing(object sender, FormClosingEventArgs e)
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
    }
}
