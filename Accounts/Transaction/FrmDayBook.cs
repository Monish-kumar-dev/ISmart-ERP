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
    public partial class FrmDayBook : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();

        public FrmDayBook()
        {
            InitializeComponent();
        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           RowHeaderNoComp(GrdDatBook);
           //GrdTrial.Rows.Count = 2;
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy"); //"01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
              
           }
           CmbPrint.SelectedIndex = 0;
           CmbPrint.Enabled = true;
           CmbVouType.Focus();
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
                    GrdDatBook.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
                if (CmbVouType.Text != "")
                {
                    dt = BL.SelectDayBook(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, CmbVouType.Text, "ProcessSelect");
                    if (dt.Rows.Count > 0)
                    {

                        GrdDatBook.Rows.Count = 1;
                        GrdDatBook.Rows.Fixed = 1;
                        GrdDatBook.Cols.Count = 8;

                        GrdDatBook.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdDatBook.AllowDragging = AllowDraggingEnum.Both;
                        GrdDatBook.AllowFreezing = AllowFreezingEnum.Both;

                        GrdDatBook[0, 0] = "SLNo";
                        GrdDatBook[0, 1] = "Voucher Date";
                        GrdDatBook[0, 2] = "Voucher No";
                        GrdDatBook[0, 3] = "Particulars";
                        GrdDatBook[0, 4] = "Voucher Type";
                        GrdDatBook[0, 5] = "Debit";
                        GrdDatBook[0, 6] = "Credit";
                        GrdDatBook[0, 7] = "Amount";

                        GrdDatBook.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        GrdDatBook.Cols[0].Width = 50;
                        GrdDatBook.Cols[1].Width = 100;
                        GrdDatBook.Cols[2].Width = 200;
                        GrdDatBook.Cols[3].Width = 250;
                        GrdDatBook.Cols[4].Width = 200;
                        GrdDatBook.Cols[5].Width = 100;
                        GrdDatBook.Cols[6].Width = 100;
                        GrdDatBook.Cols[7].Width = 100;
                        GrdDatBook.Cols[5].Visible = false;
                        GrdDatBook.Cols[6].Visible = false;

                    }
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDatBook.Rows.Add();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 2] = dt.Rows[i]["VoucherNo"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 3] = dt.Rows[i]["AccName"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 4] = dt.Rows[i]["VoucherType"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 5] = dt.Rows[i]["DbAmount"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 6] = dt.Rows[i]["CrAmount"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 7] = Convert.ToDouble(dt.Rows[i]["DbAmount"].ToString()) + Convert.ToDouble(dt.Rows[i]["CrAmount"].ToString());
                       
                    }
                    RowHeaderNoComp(GrdDatBook);
                    GrdDatBook.Subtotal(AggregateEnum.Sum, 0, -1, 7);
                }
            
            else
            {
                dt = BL.SelectDayBook(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, CmbVouType.Text, "Process");
                    if (dt.Rows.Count > 0)
                    {

                        GrdDatBook.Rows.Count = 1;
                        GrdDatBook.Rows.Fixed = 1;
                        GrdDatBook.Cols.Count = 8;

                        GrdDatBook.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdDatBook.AllowDragging = AllowDraggingEnum.Both;
                        GrdDatBook.AllowFreezing = AllowFreezingEnum.Both;

                        GrdDatBook[0, 0] = "SLNo";
                        GrdDatBook[0, 1] = "Voucher Date";
                        GrdDatBook[0, 2] = "Voucher No";
                        GrdDatBook[0, 3] = "Particulars";
                        GrdDatBook[0, 4] = "Voucher Type";
                        GrdDatBook[0, 5] = "Debit";
                        GrdDatBook[0, 6] = "Credit";
                        GrdDatBook[0, 7] = "Amount";

                        GrdDatBook.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        GrdDatBook.Cols[0].Width = 50;
                        GrdDatBook.Cols[1].Width = 100;
                        GrdDatBook.Cols[2].Width = 200;
                        GrdDatBook.Cols[3].Width = 250;
                        GrdDatBook.Cols[4].Width = 200;
                        GrdDatBook.Cols[5].Width = 100;
                        GrdDatBook.Cols[6].Width = 100;
                        GrdDatBook.Cols[7].Width = 100;
                        GrdDatBook.Cols[5].Visible = false;
                        GrdDatBook.Cols[6].Visible = false;

                    }
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDatBook.Rows.Add();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 2] = dt.Rows[i]["VoucherNo"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 3] = dt.Rows[i]["AccName"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 4] = dt.Rows[i]["VoucherType"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 5] = dt.Rows[i]["DbAmount"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 6] = dt.Rows[i]["CrAmount"].ToString();
                        GrdDatBook[GrdDatBook.Rows.Count - 1, 7] = Convert.ToDouble(dt.Rows[i]["DbAmount"].ToString()) + Convert.ToDouble(dt.Rows[i]["CrAmount"].ToString());
                      
                    }
                    RowHeaderNoComp(GrdDatBook);
                    GrdDatBook.Subtotal(AggregateEnum.Sum, 0, -1, 7);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            //dt.Rows.Clear();
            CmbVouType.Text="";
            GrdDatBook.Rows.Count = 1;
            CmbPrint.SelectedIndex = 0;
            CmbPrint.Enabled = true;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdDatBook.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdDatBook.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void CmbVouType_Enter(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectDayBook("", "", "", "", "VoucherType");
            if (dt.Rows.Count > 0)
            {
                CmbVouType.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbVouType.Items.Add(dt.Rows[i]["VoucherType"].ToString());
                }
            }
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

    }
}
