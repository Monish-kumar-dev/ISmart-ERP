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
    public partial class FrmSupplierPayable : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
          DataTable dt = new DataTable();
          String StrAction, StrErrorResult;
          SqlConnection con;
          DataTable DtData;
          DataTable DtAllocate;
          DataTable DtInsert = new DataTable();
        
         
        public FrmSupplierPayable()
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
                TxtVoucherNo.Focus();
                GrdFrom.Visible = false;
                GrpBox1.Visible = false;
                Progress.Visible = false;
                GrdSuppPay.Cols.Count = 11;
                GrdFrom.Rows.Count = 2;
                RadBillDt.Checked = true;
                TxtPartyName.Focus();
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
            dt45 = BL.SelectSuppPay("", "", "", "ACCHEAD", 0, 0, DtTmp, DtTmp1, Convert.ToDateTime(TxtAsonDate.Text), 0, TxtLocationCode.Text);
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
                    //GrdSuppPay.Cols = 11;
                    DataSet dt = new DataSet();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    int a = 0;
                    if (RadDueDt.Checked == true)
                    {
                        a = 1;
                    }
                    //int licolwidth = 0;
                    //dt = BL.SelectSuppPay(TxtVoucherNo.Text, TxtPartyCode.Text, MdlAuto.StrAccYear, "BtnProcessHd",0,0);
                    dt = BL.SelectSuppPay(TxtVoucherNo.Text, TxtPartyCode.Text, MdlAuto.StrAccYear, "BtnProcess", 0, 0, DtAllocate, DtAllocateAcc,
                        Convert.ToDateTime(TxtAsonDate.Text), a, TxtLocationCode.Text);

                    if (dt.Tables[0].Rows.Count > 0)
                    {
                        this.Cursor = Cursors.WaitCursor;
                        GrdSuppPay.Rows[0].AllowMerging = true;
                        GrdSuppPay.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdSuppPay.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdSuppPay.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdSuppPay.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdSuppPay.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdSuppPay.AllowDragging = AllowDraggingEnum.Both;
                        GrdSuppPay.AllowFreezing = AllowFreezingEnum.Both;

                        for (int t = 0; t < GrdSuppPay.Cols.Count; t++)
                        {
                            // GrdSuppPay[0, t] = "CY MYUTEC ANAND PVT. LTD OUTSTANDING AS ON DATE : '" + SW.SWDateNow().ToString("dd/MM/yyyy") + "'";

                            GrdSuppPay[0, t] = SW.strCompanyName.ToUpper() +" " + Convert.ToDateTime(TxtAsonDate.Text).ToString("dd/MM/yyyy");
                        }

                        GrdSuppPay[1, 0] = "Party Code";
                        GrdSuppPay[1, 1] = "Party Name";
                        GrdSuppPay[1, 2] = "Voucher No";
                        GrdSuppPay[1, 3] = "Voucher Date";
                        GrdSuppPay[1, 4] = "Bill No";
                        GrdSuppPay[1, 5] = "Bill Date";
                        GrdSuppPay[1, 6] = "Bill Amount";
                        GrdSuppPay[1, 7] = "Pending Amount";
                        GrdSuppPay[1, 8] = "Debit";
                        GrdSuppPay[1, 9] = "Credit";
                        GrdSuppPay[1, 10] = "Dr/Cr";

                        GrdSuppPay.Cols[0].Width = 100;
                        GrdSuppPay.Cols[1].Width = 300;
                        GrdSuppPay.Cols[2].Width = 170;
                        GrdSuppPay.Cols[3].Width = 100;
                        GrdSuppPay.Cols[4].Width = 170;
                        GrdSuppPay.Cols[5].Width = 80;

                        //*** Level One ***//
                        Progress.Visible = true;
                        Progress.Minimum = 0;
                        Progress.Maximum = dt.Tables[0].Rows.Count;
                        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                        {
                            //if (GrdSuppPay[GrdSuppPay.Rows.Count - 1, 0].ToString() != dt.Tables[0].Rows[i]["PartyCode"].ToString() && GrdSuppPay[GrdSuppPay.Rows.Count - 1, 2].ToString() != dt.Tables[0].Rows[i]["VoucherNo"].ToString())
                            {
                                Progress.Value = i;

                                GrdSuppPay.Rows.Add();
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 0] = dt.Tables[0].Rows[i]["PartyCode"].ToString();
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 1] = dt.Tables[0].Rows[i]["PartyName"].ToString();
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 2] = dt.Tables[0].Rows[i]["VoucherNo"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["VoucherDate"]) == "")
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 3] = "";
                                }
                                else
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 3] = Convert.ToDateTime(dt.Tables[0].Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 4] = dt.Tables[0].Rows[i]["BillNo"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["BillDate"]) == "")
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 5] = "";
                                }
                                else
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 5] = Convert.ToDateTime(dt.Tables[0].Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 6] = dt.Tables[0].Rows[i]["BillAmount"].ToString();
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 7] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                if (Convert.ToString(dt.Tables[0].Rows[i]["CrDr"]) == "Debit")
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 8] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 9] = 0;
                                }
                                else
                                {
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 8] = 0;
                                    GrdSuppPay[GrdSuppPay.Rows.Count - 1, 9] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                }
                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, 10] = dt.Tables[0].Rows[i]["CrDr"].ToString();
                            }
                            //if (GrdSuppPay[GrdSuppPay.Rows.Count - 1, 0].ToString() == dt.Tables[0].Rows[i]["PartyCode"].ToString() &&
                            //   GrdSuppPay[GrdSuppPay.Rows.Count - 1, 2].ToString() == dt.Tables[0].Rows[i]["VoucherNo"].ToString())
                            {
                                for (int k = 11; k < GrdSuppPay.Cols.Count; k++)
                                {
                                    if (GrdSuppPay[1, k].ToString() == dt.Tables[0].Rows[i]["Range"].ToString())
                                    {
                                        if (dt.Tables[0].Rows[i]["BalAmt"].ToString() != "")
                                        {
                                            if (dt.Tables[0].Rows[i]["CrDr"].ToString() == "Credit")
                                            {
                                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, k] = dt.Tables[0].Rows[i]["BalAmt"].ToString();
                                            }
                                            else if (dt.Tables[0].Rows[i]["CrDr"].ToString() == "Debit")
                                            {
                                                GrdSuppPay[GrdSuppPay.Rows.Count - 1, k] = (0 - Convert.ToDouble(dt.Tables[0].Rows[i]["BalAmt"].ToString())).ToString();
                                            }
                                        }
                                        else
                                        {
                                            GrdSuppPay[GrdSuppPay.Rows.Count - 1, k] = 0;
                                        }
                                    }
                                    else
                                    {
                                        GrdSuppPay[GrdSuppPay.Rows.Count - 1, k] = 0;
                                    }
                                }
                            }
                        }
                        GrdSuppPay.Rows[0].AllowMerging = true;
                        GrdSuppPay.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdSuppPay.Tree.Sort(6, SortFlags.None, 0, 0);
                        GrdSuppPay.Subtotal(AggregateEnum.Clear);
                        GrdSuppPay.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        GrdSuppPay.Subtotal(AggregateEnum.None, 0, 1, 2);
                        //for (int c = 6; c < GrdSuppPay.Cols.Count; c++)
                        //{
                        //    GrdSuppPay.Subtotal(AggregateEnum.Sum, 0, 1, c);
                        //    GrdSuppPay.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //}

                        for (int i = GrdSuppPay.Rows.Fixed; i < GrdSuppPay.Rows.Count; i++)
                        {
                            if (GrdSuppPay.Rows[i].IsNode == true)
                            {
                                var node = GrdSuppPay.Rows[i].Node;
                                var range = node.GetCellRange();
                                //var sum = GrdSuppPay.Aggregate(AggregateEnum.Sum, range.r1,6, range.r2, 6, AggregateFlags.ExcludeNodes);
                                double dblBillAmtCredit = 0;
                                double dblBillAmtDebit = 0;
                                double dblBillAmt = 0;
                                double dblPendingAmt = 0;
                                double dblDebitAmt = 0;
                                double dblCreditAmt = 0;
                                int Count = GrdSuppPay.Cols.Count - 10;
                                double[] dblCol = new double[Count];
                                for (int v = 0; v < Count; v++)
                                {
                                    dblCol[v] = 0;
                                }
                                for (int j = range.r1 + 1; j <= range.r2; j++)
                                {
                                    if (GrdSuppPay.Rows[j].IsNode != true)
                                    {
                                        dblBillAmt = dblBillAmt + Convert.ToDouble(GrdSuppPay[j, 6].ToString());
                                        dblDebitAmt = dblDebitAmt + Convert.ToDouble(GrdSuppPay[j, 8].ToString());
                                        dblCreditAmt = dblCreditAmt + Convert.ToDouble(GrdSuppPay[j, 9].ToString());

                                        if (Convert.ToString(GrdSuppPay[j, 10]) == "Debit")
                                        {
                                            dblBillAmtDebit = dblBillAmtDebit + Convert.ToDouble(GrdSuppPay[j, 7].ToString());
                                        }
                                        else
                                        {
                                            dblBillAmtCredit = dblBillAmtCredit + Convert.ToDouble(GrdSuppPay[j, 7].ToString());
                                        }
                                        dblPendingAmt = dblBillAmtCredit - dblBillAmtDebit;
                                        for (int k = 11; k < GrdSuppPay.Cols.Count; k++)
                                        {
                                            dblCol[k - 11] = dblCol[k - 11] + Convert.ToDouble(GrdSuppPay[j, k].ToString());
                                        }
                                    }
                                }
                                //GrdSuppPay[i, 6] = Math.Round(dblBillAmt, 2);
                                GrdSuppPay[i, 7] = Math.Round(dblPendingAmt, 2);
                                GrdSuppPay[i, 8] = Math.Round(dblDebitAmt, 2);
                                GrdSuppPay[i, 9] = Math.Round(dblCreditAmt, 2);
                                for (int k = 11; k < GrdSuppPay.Cols.Count; k++)
                                {
                                    GrdSuppPay[i, k] = Math.Round(dblCol[k - 11], 2);
                                }
                            }
                        }

                        for (int b = 0; b < GrdSuppPay.Cols.Count; b++)
                        {
                            GrdSuppPay.Cols[b].DataType = typeof(Object);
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
                        SW.SWComSearch("SELECT DISTINCT a.VoucherNo,a.PartyCode,b.PartyName FROM viwBillDetails A,Tbl_VendorHd B where a.PartyCode=b.PartyCode and a.PartyCode= '" + TxtPartyCode.Text + "'", "VoucherNo", "a.VoucherNo", "a.PartyCode", this, "where", "Voucher No", "Party Code", "Asc", "b.PartyName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("SELECT DISTINCT a.VoucherNo,a.PartyCode,b.PartyName FROM viwBillDetails A,Tbl_VendorHd B where a.PartyCode=b.PartyCode", "VoucherNo", "a.VoucherNo", "a.PartyCode", this, "where", "Voucher No", "Party Code", "Asc", "b.PartyName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "PartyCode":
                    MdlAuto.ReplaceSearch = 1;
                    if (TxtVoucherNo.Text != "" && TxtPartyCode.Text == "")
                    {
                        SW.SWComSearch("SELECT distinct B.PartyCode,b.PartyName FROM Tbl_Account A,Tbl_VendorHd B where a.AccCode=b.PartyCode and a.VoucherNo= '" + TxtVoucherNo.Text + "' and A.AccYear = '" + MdlAuto.StrAccYear + "'", "PartyCode", "b.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("SELECT distinct B.PartyCode,b.PartyName FROM Tbl_Account A,Tbl_VendorHd B where a.AccCode=b.PartyCode and A.AccYear = '" + MdlAuto.StrAccYear + "' ", "PartyCode", "b.PartyCode", "b.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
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
                    TxtPartyCode.Focus();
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
            this.Cursor = Cursors.WaitCursor;
            BetweenRange();
            LoadReport(TxtVoucherNo.Text);
            //BetweenRange();
            RangeValue();
            this.Cursor = Cursors.Default;
        }

        public void LegderCall(string Code,string asondate)
        {
            TxtPartyCode.Text = Code;
            TxtPartyName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Code);
            TxtAsonDate.Text = asondate;
            CategoryList();
            BetweenRange();
            ChkCategoryAll.Checked = true;
            LoadReport(TxtVoucherNo.Text);
            //BetweenRange();
            RangeValue();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            TxtVoucherNo.Clear();
            TxtPartyCode.Clear();
            TxtPartyName.Clear();
            RadBillDt.Checked = true;
            GrdSuppPay.Rows.Count = 1;
            GrdFrom.Rows.Count = 2;
            //GrdGrnSumm.Rows.Count = 1; 
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSuppPay.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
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
                PrintGridFlags.FitToPageWidth);
        }

        private void TxtVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtVoucherNo.Clear();
                Callsearch("VoucherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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
                LblHp6.Visible = true;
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
                LblHp6.Visible =false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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
                TxtPartyCode.Clear();
                TxtPartyName.Clear();
                Callsearch("PartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
                FrmV.Show(this);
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
                LblHp6.Visible = true;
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
                LblHp6.Visible = false;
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
                TxtPartyCode.Clear();
                TxtPartyName.Clear();
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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
                TxtPartyCode.Clear();
                TxtPartyName.Clear();
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyName_TextChanged(object sender, EventArgs e)
        {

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
                            from = Convert.ToDouble(GrdFrom[i + 1, 2])+1;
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

        private void GrdFrom_MouseClick(object sender, MouseEventArgs e)
        {
            //try
            //{
            //    if (GrdFrom.Rows.Count > 0)
            //    {
            //        double from = 0;
            //        for (int i = 0; i < GrdFrom.Rows.Count - 1; i++)
            //        {
            //            GrdFrom[i + 1, 1] = from;
            //            if (GrdFrom[i + 1, 2] != null)
            //            {
            //                from = Convert.ToDouble(GrdFrom[i + 1, 2]);
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdFrom_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;

            //}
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
                                from = Convert.ToDouble(GrdFrom[i + 1, 2])+1;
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
            //RangeValue();
        }

        private void BetweenRange()
        {
            DtData = new DataTable();
            DtAllocate = new DataTable();
            GrdSuppPay.Rows.Count = 2;
            GrdSuppPay.Rows.Fixed = 2;
            GrdSuppPay.Cols.Count = 11;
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
                    GrdSuppPay.Cols.Add();
                    GrdSuppPay[1, GrdSuppPay.Cols.Count - 1] = DtAllocate.Rows[k]["Range"].ToString();
                }
            }

            //GrdSuppPay.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdSuppPay.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            
            GrpBox1.Visible = false;
        }


        private void RangeValue()
        {
            DataTable DtRange = new DataTable();
            if (GrdSuppPay.Cols.Count > 11)
            {
                 if (Convert.ToString(GrdSuppPay[1, 11]) != "")
                {
                    string sp = (Convert.ToString(GrdSuppPay[1, 11]));
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());
                    GrdSuppPay[1, 11] = "<" + sps[1];
                }
                if (Convert.ToString(GrdSuppPay[1, GrdSuppPay.Cols.Count - 1]) != "")
                {
                    string sp = (Convert.ToString(GrdSuppPay[1, GrdSuppPay.Cols.Count - 1]));
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());
                    GrdSuppPay[1, GrdSuppPay.Cols.Count - 1] = sps[0] + ">";
                }
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            GrdFrom.Rows.Count = 2;
            GrpBox1.Visible = false;
            GrdFrom.Rows.Count = 1;
            check();
        }

        private void FrmSupplierPayable_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtAsonDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
                FrmV.ShowDialog(this);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPayable");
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
