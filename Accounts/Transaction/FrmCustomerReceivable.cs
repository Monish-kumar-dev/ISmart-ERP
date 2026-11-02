using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmCustomerReceivable : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        
        DataTable dt = new DataTable();
            DataTable DtAllocate =new DataTable();
                DataTable DtData = new DataTable();
        
        
      
        public FrmCustomerReceivable()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                TxtAsonDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                CategoryList();
                ChkCategoryAll.Checked = true;
                //GrdGrnSumm.Rows.Count = 1;
                GrdCustRece.Cols.Count = 12;
                Progress.Visible = false;
                GrpBox1.Visible = false;
                TxtPartyName.Focus();

                GrdFrom.Rows.Count = 2;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataSet dt45 = new DataSet();
            dt45 = BL.SelectCustRece("", "", "", "ACCHEAD", 0, 0, DtTmp, DtTmp1,"","");
            if (dt45.Tables[0].Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Tables[0].Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Tables[0].Rows[i]["AccHead"].ToString());
                }
            }
        }

        public void LoadReport(string ItemCode)
        {
            try
            {

                DataTable DtDataAcc = new DataTable();
                DataRow DRows = null;
                DataTable DtAllocateAcc = new DataTable();
                DtDataAcc.Columns.Add(new DataColumn("AccHead", typeof(String)));

                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    if (ChkListCategory.GetItemChecked(i))
                    {
                        string str = (string)ChkListCategory.Items[i];
                        DRows = DtDataAcc.NewRow();
                        DRows["AccHead"] = str;
                        DtDataAcc.Rows.Add(DRows);
                        DtAllocateAcc = DtDataAcc;
                    }
                    else
                    {
                        string str = (string)ChkListCategory.Items[i];
                    }
                }

                //if (TxtPartyCode.Text == "")
                {
                    DataSet dt = new DataSet();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    //int licolwidth = 0;
                    //dt = BL.SelectCustRece(TxtVoucherNo.Text, TxtPartyCode.Text, MdlAuto.StrAccYear, "BtnProcessHd",0,0);
                    dt = BL.SelectCustRece(TxtVoucherNo.Text, TxtPartyCode.Text, MdlAuto.StrAccYear, "BtnProcess", 0, 0, DtAllocate, DtAllocateAcc, TxtAsonDate.Text, TxtLocationCode.Text);                   
                    
                    if (dt.Tables[0].Rows.Count > 0)
                    {

                        this.Cursor = Cursors.WaitCursor;
                        GrdCustRece.Rows[0].AllowMerging = true;
                        GrdCustRece.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdCustRece.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdCustRece.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdCustRece.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdCustRece.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdCustRece.AllowDragging = AllowDraggingEnum.Both;
                        GrdCustRece.AllowFreezing = AllowFreezingEnum.Both;

                        for (int t = 0; t < GrdCustRece.Cols.Count; t++)
                        {
                            GrdCustRece[0, t] = SW.strCompanyName.ToUpper() + " " +SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        GrdCustRece.Rows[0].Visible = false;
                        GrdCustRece[1, 0] = "Party Code";
                        GrdCustRece[1, 1] = "Party Name";
                        GrdCustRece[1, 2] = "Customer InvoiceNo";
                        GrdCustRece[1, 3] = "Voucher No";
                        GrdCustRece[1, 4] = "Voucher Date";
                        GrdCustRece[1, 5] = "Bill No";
                        GrdCustRece[1, 6] = "Bill Date";
                        GrdCustRece[1, 7] = "Bill Amount";
                        GrdCustRece[1, 8] = "Pending Amount";
                        GrdCustRece[1, 9] = "Debit";
                        GrdCustRece[1, 10] = "Credit";
                        GrdCustRece[1, 11] = "Dr/Cr";

                        GrdCustRece.Cols[0].Width = 100;
                        GrdCustRece.Cols[1].Width = 300;
                        GrdCustRece.Cols[2].Width = 170;
                        GrdCustRece.Cols[3].Width = 170;
                        GrdCustRece.Cols[4].Width = 100;
                        GrdCustRece.Cols[5].Width = 170;
                        GrdCustRece.Cols[6].Width = 80;
                        
                        //*** Level One ***//
                        Progress.Visible = true;
                        Progress.Minimum = 0;
                        Progress.Maximum = dt.Tables[0].Rows.Count;
                        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                        {
                            //if (GrdCustRece[GrdCustRece.Rows.Count - 1, 0].ToString() != dt.Tables[0].Rows[i]["PartyCode"].ToString() && GrdCustRece[GrdCustRece.Rows.Count - 1, 2].ToString() != dt.Tables[0].Rows[i]["VoucherNo"].ToString())
                            {
                                Progress.Value = i;

                                GrdCustRece.Rows.Add();
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 0] = dt.Tables[0].Rows[i]["PartyCode"].ToString();
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 1] = dt.Tables[0].Rows[i]["PartyName"].ToString();
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 2] = dt.Tables[0].Rows[i]["CustInvoiceNo"].ToString();
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 3] = dt.Tables[0].Rows[i]["VoucherNo"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["VoucherDate"]) == "")
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 4] = "";
                                }
                                else
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Tables[0].Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 5] = dt.Tables[0].Rows[i]["BillNo"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["BillDate"]) == "")
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 6] = "";
                                }
                                else
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 6] = Convert.ToDateTime(dt.Tables[0].Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 7] = dt.Tables[0].Rows[i]["BillAmount"].ToString();
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 8] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["CrDr"]) == "Debit")
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 9] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 10] = 0;
                                }
                                else
                                {
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 9] = 0;
                                    GrdCustRece[GrdCustRece.Rows.Count - 1, 10] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                }
                                GrdCustRece[GrdCustRece.Rows.Count - 1, 11] = dt.Tables[0].Rows[i]["CrDr"].ToString();
                            }
                            //if (GrdCustRece[GrdCustRece.Rows.Count - 1, 0].ToString() == dt.Tables[0].Rows[i]["PartyCode"].ToString() &&
                            //   GrdCustRece[GrdCustRece.Rows.Count - 1, 2].ToString() == dt.Tables[0].Rows[i]["VoucherNo"].ToString())
                            {
                                for (int k = 12; k < GrdCustRece.Cols.Count; k++)
                                {
                                    if (GrdCustRece[1, k].ToString() == dt.Tables[0].Rows[i]["Range"].ToString())
                                    {
                                        if (dt.Tables[0].Rows[i]["BalAmt"].ToString() != "")
                                        {
                                            if (Convert.ToString(dt.Tables[0].Rows[i]["CrDr"]) == "Credit")
                                            {
                                                double value, Val = 0;
                                                value = Convert.ToDouble(dt.Tables[0].Rows[i]["BalAmt"].ToString());
                                                Val = 0 - value;
                                                GrdCustRece[GrdCustRece.Rows.Count - 1, k] = Val;
                                            }
                                            else
                                            {
                                                GrdCustRece[GrdCustRece.Rows.Count - 1, k] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                            }
                                        }
                                        else
                                        {
                                            GrdCustRece[GrdCustRece.Rows.Count - 1, k] = 0;
                                        }
                                    }
                                    else
                                    {
                                        GrdCustRece[GrdCustRece.Rows.Count - 1, k] = 0;
                                    }
                                }
                            }
                            Num();
                        }
                        GrdCustRece.Rows[0].AllowMerging = true;
                        GrdCustRece.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdCustRece.Tree.Sort(6, SortFlags.None, 0, 0);
                        GrdCustRece.Subtotal(AggregateEnum.Clear);
                        GrdCustRece.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        GrdCustRece.Subtotal(AggregateEnum.None, 0, 1, 2);
                        //for (int c = 6; c < GrdCustRece.Cols.Count; c++)
                        //{
                        //    GrdCustRece.Subtotal(AggregateEnum.Sum, 0, 1, c);
                        //    GrdCustRece.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //}

                        for (int i = GrdCustRece.Rows.Fixed; i < GrdCustRece.Rows.Count; i++)
                        {
                            if (GrdCustRece.Rows[i].IsNode == true)
                            {
                                var node = GrdCustRece.Rows[i].Node;
                                var range = node.GetCellRange();
                                //var sum = GrdCustRece.Aggregate(AggregateEnum.Sum, range.r1,6, range.r2, 6, AggregateFlags.ExcludeNodes);
                                double dblBillAmtCredit = 0;
                                double dblBillAmtDebit = 0;
                                double dblBillAmt = 0;
                                double dblPendingAmt = 0;
                                double dblDebitAmt = 0;
                                double dblCreditAmt = 0;
                                int Count = GrdCustRece.Cols.Count - 11;
                                double[] dblCol = new double[Count];
                                for (int v = 0; v < Count; v++)
                                {
                                    dblCol[v] = 0;
                                }
                                for (int j = range.r1 + 1; j <= range.r2; j++)
                                {
                                    if (GrdCustRece.Rows[j].IsNode != true)
                                    {
                                        dblBillAmt = dblPendingAmt + Convert.ToDouble(GrdCustRece[j, 7].ToString());
                                        dblDebitAmt = dblDebitAmt + Convert.ToDouble(GrdCustRece[j, 9].ToString());
                                        dblCreditAmt = dblCreditAmt + Convert.ToDouble(GrdCustRece[j, 10].ToString());

                                        if (Convert.ToString(GrdCustRece[j, 11]) == "Debit")
                                        {
                                            dblBillAmtDebit = dblBillAmtDebit + Convert.ToDouble(GrdCustRece[j, 8].ToString());
                                        }
                                        else
                                        {
                                            dblBillAmtCredit = dblBillAmtCredit + Convert.ToDouble(GrdCustRece[j, 8].ToString());
                                        }
                                        dblPendingAmt = dblBillAmtDebit - dblBillAmtCredit;
                                        for (int k = 12; k < GrdCustRece.Cols.Count; k++)
                                        {
                                             dblCol[k - 12] = dblCol[k - 12] + Convert.ToDouble(GrdCustRece[j, k].ToString());
                                        }
                                    }
                                }
                                //GrdCustRece[i, 6] = Math.Round(dblBillAmt,2);
                                GrdCustRece[i, 8] = Math.Round(dblPendingAmt,2);
                                GrdCustRece[i, 9] = Math.Round(dblDebitAmt,2);
                                GrdCustRece[i, 10] = Math.Round(dblCreditAmt,2);
                                for (int k = 12; k < GrdCustRece.Cols.Count; k++)
                                {
                                    GrdCustRece[i, k] = Math.Round(dblCol[k-12],2);
                                }
                            }
                        }

                        //double OutStand = 0;
                        //for (int k = 11; k < GrdCustRece.Cols.Count; k++)
                        //{
                        //    for (int i = GrdCustRece.Rows.Fixed; i < GrdCustRece.Rows.Count; i++)
                        //    {
                        //        if (GrdCustRece.Rows[i].IsNode == true)
                        //        {
                        //            OutStand = OutStand + Convert.ToDouble(GrdCustRece[k, i].ToString());
                        //        }
                        //    }
                        //}

                        for (int b = 0; b < GrdCustRece.Cols.Count; b++)
                        {
                            GrdCustRece.Cols[b].DataType = typeof(Object);
                        }
                        this.Cursor = Cursors.Default;
                        Progress.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Records Not Found..", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        
        }

        private void Num()
        {
            int percent = (int)(((double)Progress.Value / (double)Progress.Maximum) * 100);
            //progressBar1.Refresh();
            Progress.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(Progress.Width / 2 - 10, Progress.Height / 2 - 7));
        }
    

        private void FrmMatReqVsIssue_FormClosing(object sender, FormClosingEventArgs e)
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
                //BtnCancel_Click("Cancel", e);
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

        private void FrmMatReqVsIssue_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "VoucherNo":
                    MdlAuto.ReplaceSearch = 1;
                    if (TxtVoucherNo.Text == "" && TxtPartyCode.Text != "")
                    {
                        SW.SWComSearch("SELECT DISTINCT a.VoucherNo,a.PartyCode,b.CustomerName FROM viwBillDetails A,Tbl_CustomerHt B where a.PartyCode=b.CustomerCode and a.PartyCode= '" + TxtPartyCode.Text + "'", "VoucherNo", "a.VoucherNo", "a.PartyCode", this, "where", "Voucher No", "Party Code", "Asc", "b.CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("SELECT DISTINCT a.VoucherNo,a.PartyCode,b.CustomerName FROM viwBillDetails A,Tbl_CustomerHt B where a.PartyCode=b.CustomerCode", "VoucherNo", "a.VoucherNo", "a.PartyCode", this, "where", "Voucher No", "Party Code", "Asc", "b.CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "PartyCode":
                    MdlAuto.ReplaceSearch = 1;
                    SW.SWComSearch("SELECT distinct B.CustomerCode PartyCode,b.CustomerName FROM Tbl_Account A,Tbl_CustomerHt B where a.AccCode=b.CustomerCode and A.AccYear = '" + MdlAuto.StrAccYear + "'", "PartyCode", "b.CustomerCode", "b.CustomerName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;

                case "Location":
                       MdlAuto.ReplaceSearch = 1;
                       SW.SWComSearch("select LocationCode,LocationName from tbl_location", "Location", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "VoucherNo":
                    TxtVoucherNo.Text = FrmView.listvar;
                    BtnProcess.Focus();
                    break;

                case "PartyCode":
                    TxtPartyCode.Text = FrmView.listvar;
                    TxtPartyName.Text = FrmView.ListSubVar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;
                BetweenRange();
                LoadReport(TxtVoucherNo.Text);
                RangeValue();
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LedgerCall(string Code,string AsonDate)
        {
            TxtPartyCode.Text = Code;
            TxtPartyName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Code);
            TxtAsonDate.Text = AsonDate;
            CategoryList();
            ChkCategoryAll.Checked = true;
            //GrdGrnSumm.Rows.Count = 1;
            GrdCustRece.Cols.Count = 12;
            Progress.Visible = false;
            GrpBox1.Visible = false;
            GrdFrom.Rows.Count = 2;
            BetweenRange();
            LoadReport(TxtVoucherNo.Text);
            RangeValue();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                //SW.SWCntrlsClear(this);
                TxtVoucherNo.Clear();
                TxtPartyCode.Clear();
                TxtPartyName.Clear();
                GrdCustRece.Rows.Count = 1;
                //GrdGrnSumm.Rows.Count = 1; 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdCustRece.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCustRece.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdCustRece.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPageWidth);
        }

        private void TxtVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtVoucherNo.Clear();
                Callsearch("VoucherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                TxtVoucherNo.Clear();
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("VoucherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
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

        private void TxtVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                TxtVoucherNo.Clear();
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("VoucherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                    FrmV.Show(this);
                    e.Handled = true;
                }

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
                Callsearch("PartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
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
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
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

        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void ChkClick_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkClick.Checked == true)
                {
                    GrpBox1.Visible = true;
                    GrdFrom.Visible = true;
                    check();
                    GrpBox1.BringToFront();

                }
                else
                {
                    GrpBox1.Visible = false;
                    GrdFrom.Visible = false;
                    check();
                    GrpBox1.SendToBack();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void check()
        {
            try
            {
                double from = 0;
                for (int i = 0; i < GrdFrom.Rows.Count - 1; i++)
                {
                    if (GrdFrom.Rows.Count > 0)
                    {
                        GrdFrom[i + 1, 1] = from;
                        if (GrdFrom[i + 1, 1] != null)
                        {
                            from = Convert.ToDouble(GrdFrom[i + 1, 2]) + 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdFrom_AfterEdit(object sender, RowColEventArgs e)
        {
            check();
        }

        private void GrdFrom_KeyDown(object sender, KeyEventArgs e)
        {
            int selectrow = GrdFrom.Row;
            if (GrdFrom.ColSel == 2)
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GrdFrom, GrdFrom.Cols.Count, 13);
                    double from = 0;
                    for (int i = 0; i < GrdFrom.Rows.Count - 1; i++)
                    {
                        if (GrdFrom.Rows.Count > 0)
                        {
                            GrdFrom[i + 1, 1] = from;
                            if (GrdFrom[i + 1, 1] != null)
                            {
                                from = Convert.ToDouble(GrdFrom[i + 1, 2]) + 1;
                            }
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdFrom);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdFrom.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdFrom);
                    SW.SWRowHeaderNocomp(GrdFrom);
                }
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            BetweenRange();
        }

        private void BetweenRange()
        {
            GrdCustRece.Rows.Count = 2;
            GrdCustRece.Rows.Fixed = 2;
            GrdCustRece.Cols.Count = 12;
            DataTable DtInsert = new DataTable();
            DtData = new DataTable();
            DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("Range", typeof(String)));
            DtData.Columns.Add(new DataColumn("FromId", typeof(int)));
            DtData.Columns.Add(new DataColumn("ToId", typeof(int)));
            DtData.Columns.Add(new DataColumn("Sino", typeof(int)));

            if (GrdFrom[GrdFrom.Rows.Count - 1, 2] != null)
            {
                GrdFrom.Rows.Add();
                GrdFrom[GrdFrom.Rows.Count - 1, 1] = Convert.ToDouble(GrdFrom[GrdFrom.Rows.Count - 2, 2]) + 1;
            }


            for (int i = 1; i < GrdFrom.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["Range"] = Convert.ToString(GrdFrom[i, 1]) + "-" + Convert.ToString(GrdFrom[i, 2]);
                DRow["FromId"] = Convert.ToInt16(GrdFrom[i, 1]);
                if (Convert.ToString(GrdFrom[i, 2]) == null)
                {
                    GrdFrom[i, 2] = 0;
                }
                DRow["ToId"] = Convert.ToInt16(GrdFrom[i, 2]);
                DRow["Sino"] = i;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (DtAllocate.Rows.Count > 0)
            {
                for (int k = 0; k < DtAllocate.Rows.Count; k++)
                {
                    GrdCustRece.Cols.Add();
                    GrdCustRece[1, GrdCustRece.Cols.Count - 1] = DtAllocate.Rows[k]["Range"].ToString();
                }
            }

            //GrdCustRece.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdCustRece.Cols.Count - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            //RangeValue();
            GrpBox1.Visible = false;
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            GrdFrom.Rows.Count = 2;
            GrpBox1.Visible = false;
            GrdFrom.Rows.Count = 1;
            check();
        }

        private void RangeValue()
        {
            DataTable DtRange = new DataTable();
            if (GrdCustRece.Cols.Count > 12)
            {

                if (Convert.ToString(GrdCustRece[1, 12]) != "")
                {
                    string sp = (Convert.ToString(GrdCustRece[1, 12]));
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());
                    GrdCustRece[1, 12] = "<" + sps[1];
                }
                if (Convert.ToString(GrdCustRece[1, GrdCustRece.Cols.Count - 1]) != "")
                {
                    string sp = (Convert.ToString(GrdCustRece[1, GrdCustRece.Cols.Count - 1]));
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());
                    GrdCustRece[1, GrdCustRece.Cols.Count - 1] = sps[0] + ">";
                }
            }
        }

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }

        private void FrmCustomerReceivable_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtAsonDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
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

        private void TxtLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceivable");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
   
    }
}
